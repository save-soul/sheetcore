package sheetcore

// 确定性函数子集。签名统一为 (上下文, 当前工作表部件, 未求值参数 AST)，
// 便于 IF / IFERROR / AND 等做短路求值，也让「不支持函数」可被显式统计。

import (
	"math"
	"regexp"
	"strconv"
	"strings"
)

type calcFuncImpl func(c *calcContext, part string, args []calcExpr) calcValue

var calcFunctions = map[string]calcFuncImpl{}

func registerCalc(names string, fn calcFuncImpl) {
	for _, n := range strings.Fields(names) {
		calcFunctions[n] = fn
	}
}

func arg(c *calcContext, part string, args []calcExpr, i int) calcValue {
	if i >= len(args) {
		return cvBlank()
	}
	return c.eval(args[i], part)
}

// numericArgs 展开所有参数（含范围），只收集数值型单元格；错误值立即向上传播。
func numericArgs(c *calcContext, part string, args []calcExpr) ([]float64, calcValue) {
	var out []float64
	for i := range args {
		v := c.eval(args[i], part)
		if v.isSkip() || v.isErr() {
			return nil, v
		}
		for _, x := range v.flatten() {
			if x.kind == 'n' || x.kind == 'b' {
				out = append(out, x.num)
			} else if x.kind == 'e' {
				return nil, x
			}
		}
	}
	return out, calcValue{}
}

func allArgs(c *calcContext, part string, args []calcExpr) ([]calcValue, calcValue) {
	var out []calcValue
	for i := range args {
		v := c.eval(args[i], part)
		if v.isSkip() || v.isErr() {
			return nil, v
		}
		out = append(out, v.flatten()...)
	}
	return out, calcValue{}
}

func oneNumber(c *calcContext, part string, args []calcExpr, i int, def float64) (float64, calcValue) {
	if i >= len(args) {
		return def, calcValue{}
	}
	v := c.eval(args[i], part)
	if v.isSkip() || v.isErr() {
		return 0, v
	}
	return v.asNumber()
}

func oneText(c *calcContext, part string, args []calcExpr, i int, def string) (string, calcValue) {
	if i >= len(args) {
		return def, calcValue{}
	}
	v := c.eval(args[i], part)
	if v.isSkip() || v.isErr() {
		return "", v
	}
	return v.asText(), calcValue{}
}

// roundTo 用"远离零"方式取整到 n 位，与 Excel ROUND 一致。
func roundTo(x float64, digits int) float64 {
	p := math.Pow(10, float64(digits))
	return math.Round(x*p) / p
}

func init() {
	// ---------- 聚合 / 数学 ----------
	registerCalc("SUM PRODUCT", func(c *calcContext, p string, a []calcExpr) calcValue {
		ns, bad := numericArgs(c, p, a)
		if bad.kind != 0 {
			return bad
		}
		sum := 0.0
		for _, n := range ns {
			sum += n
		}
		return cvNum(sum)
	})
	calcFunctions["PRODUCT"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		ns, bad := numericArgs(c, p, a)
		if bad.kind != 0 {
			return bad
		}
		v := 1.0
		for _, n := range ns {
			v *= n
		}
		if len(ns) == 0 {
			return cvNum(0)
		}
		return cvNum(v)
	}
	registerCalc("AVERAGE", func(c *calcContext, p string, a []calcExpr) calcValue {
		ns, bad := numericArgs(c, p, a)
		if bad.kind != 0 {
			return bad
		}
		if len(ns) == 0 {
			return cvErr("#DIV/0!")
		}
		sum := 0.0
		for _, n := range ns {
			sum += n
		}
		return cvNum(sum / float64(len(ns)))
	})
	registerCalc("COUNT", func(c *calcContext, p string, a []calcExpr) calcValue {
		ns, bad := numericArgs(c, p, a)
		if bad.kind != 0 {
			return bad
		}
		return cvNum(float64(len(ns)))
	})
	registerCalc("COUNTA", func(c *calcContext, p string, a []calcExpr) calcValue {
		vs, bad := allArgs(c, p, a)
		if bad.kind != 0 {
			return bad
		}
		n := 0
		for _, v := range vs {
			if v.kind != 'z' {
				n++
			}
		}
		return cvNum(float64(n))
	})
	registerCalc("MIN MAX", func(c *calcContext, p string, a []calcExpr) calcValue {
		ns, bad := numericArgs(c, p, a)
		if bad.kind != 0 {
			return bad
		}
		if len(ns) == 0 {
			return cvNum(0)
		}
		v := ns[0]
		for _, n := range ns[1:] {
			if strings.EqualFold(c.funcName, "MAX") {
				if n > v {
					v = n
				}
			} else if n < v {
				v = n
			}
		}
		return cvNum(v)
	})
	registerCalc("ABS SIGN INT TRUNC SQRT", func(c *calcContext, p string, a []calcExpr) calcValue {
		x, bad := oneNumber(c, p, a, 0, 0)
		if bad.kind != 0 {
			return bad
		}
		switch c.funcName {
		case "ABS":
			return cvNum(math.Abs(x))
		case "SIGN":
			if x > 0 {
				return cvNum(1)
			}
			if x < 0 {
				return cvNum(-1)
			}
			return cvNum(0)
		case "INT":
			return cvNum(math.Floor(x))
		case "TRUNC":
			return cvNum(math.Trunc(x))
		case "SQRT":
			if x < 0 {
				return cvErr("#NUM!")
			}
			return cvNum(math.Sqrt(x))
		}
		return cvErr("#VALUE!")
	})
	registerCalc("ROUND", func(c *calcContext, p string, a []calcExpr) calcValue {
		x, bad := oneNumber(c, p, a, 0, 0)
		if bad.kind != 0 {
			return bad
		}
		d, bad := oneNumber(c, p, a, 1, 0)
		if bad.kind != 0 {
			return bad
		}
		return cvNum(roundTo(x, int(d)))
	})
	registerCalc("ROUNDUP ROUNDDOWN", func(c *calcContext, p string, a []calcExpr) calcValue {
		x, bad := oneNumber(c, p, a, 0, 0)
		if bad.kind != 0 {
			return bad
		}
		d, bad := oneNumber(c, p, a, 1, 0)
		if bad.kind != 0 {
			return bad
		}
		y := math.Pow(10, float64(int(d)))
		if c.funcName == "ROUNDUP" {
			return cvNum(math.Ceil(math.Abs(x)*y) / y * signOf(x))
		}
		return cvNum(math.Floor(math.Abs(x)*y) / y * signOf(x))
	})
	registerCalc("MOD POWER CEILING FLOOR", func(c *calcContext, p string, a []calcExpr) calcValue {
		x, bad := oneNumber(c, p, a, 0, 0)
		if bad.kind != 0 {
			return bad
		}
		y, bad := oneNumber(c, p, a, 1, 1)
		if bad.kind != 0 {
			return bad
		}
		switch c.funcName {
		case "MOD":
			if y == 0 {
				return cvErr("#DIV/0!")
			}
			return cvNum(x - y*math.Floor(x/y))
		case "POWER":
			return cvNum(math.Pow(x, y))
		case "CEILING":
			if y == 0 {
				return cvNum(0)
			}
			return cvNum(math.Ceil(x/y) * y)
		case "FLOOR":
			if y == 0 {
				return cvNum(0)
			}
			return cvNum(math.Floor(x/y) * y)
		}
		return cvErr("#VALUE!")
	})
	calcFunctions["PI"] = func(c *calcContext, p string, a []calcExpr) calcValue { return cvNum(math.Pi) }

	// ---------- 逻辑 ----------
	calcFunctions["IF"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		if len(a) < 2 {
			return cvErr("#VALUE!")
		}
		cond := c.eval(a[0], p)
		if cond.isSkip() || cond.isErr() {
			return cond
		}
		b, bad := cond.asBool()
		if bad.isErr() {
			return bad
		}
		if b {
			return c.eval(a[1], p)
		}
		if len(a) > 2 {
			return c.eval(a[2], p)
		}
		return cvBool(false)
	}
	calcFunctions["IFERROR"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		if len(a) < 2 {
			return cvErr("#VALUE!")
		}
		v := c.eval(a[0], p)
		if v.isErr() {
			return c.eval(a[1], p)
		}
		return v
	}
	calcFunctions["IFNA"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		if len(a) < 2 {
			return cvErr("#VALUE!")
		}
		v := c.eval(a[0], p)
		if v.isErr() && v.str == "#N/A" {
			return c.eval(a[1], p)
		}
		return v
	}
	registerCalc("AND OR XOR NOT", func(c *calcContext, p string, a []calcExpr) calcValue {
		vs, bad := allArgs(c, p, a)
		if bad.kind != 0 {
			return bad
		}
		result := c.funcName == "AND"
		seen := false
		for _, v := range vs {
			if v.kind == 'z' || v.kind == 's' {
				continue
			}
			b, e := v.asBool()
			if e.isErr() {
				return e
			}
			seen = true
			switch c.funcName {
			case "AND":
				result = result && b
			case "OR":
				result = result || b
			case "XOR":
				if b {
					result = !result
				}
			case "NOT":
				return cvBool(!b)
			}
		}
		if !seen && (c.funcName == "AND" || c.funcName == "OR") {
			return cvErr("#VALUE!")
		}
		return cvBool(result)
	})

	// ---------- 文本 ----------
	registerCalc("LEN UPPER LOWER TRIM VALUE T N ISBLANK ISNUMBER ISTEXT ISERROR NA TYPE",
		func(c *calcContext, p string, a []calcExpr) calcValue {
			v := cvBlank()
			if len(a) > 0 {
				v = c.eval(a[0], p)
			}
			if v.isSkip() || v.isErr() {
				if v.isErr() && c.funcName == "ISERROR" {
					return cvBool(true)
				}
				return v
			}
			switch c.funcName {
			case "LEN":
				s, bad := oneText(c, p, a, 0, "")
				if bad.kind != 0 {
					return bad
				}
				return cvNum(float64(len([]rune(s))))
			case "UPPER":
				s, bad := oneText(c, p, a, 0, "")
				if bad.kind != 0 {
					return bad
				}
				return cvStr(strings.ToUpper(s))
			case "LOWER":
				s, bad := oneText(c, p, a, 0, "")
				if bad.kind != 0 {
					return bad
				}
				return cvStr(strings.ToLower(s))
			case "TRIM":
				s, bad := oneText(c, p, a, 0, "")
				if bad.kind != 0 {
					return bad
				}
				return cvStr(strings.Join(strings.Fields(s), " "))
			case "VALUE":
				f, e := strconv.ParseFloat(strings.TrimSpace(v.asText()), 64)
				if e != nil {
					return cvErr("#VALUE!")
				}
				return cvNum(f)
			case "T":
				if v.kind == 's' {
					return cvStr(v.str)
				}
				return cvStr("")
			case "N":
				if v.kind == 'n' {
					return cvNum(v.num)
				}
				return cvNum(0)
			case "ISBLANK":
				return cvBool(v.kind == 'z')
			case "ISNUMBER":
				return cvBool(v.kind == 'n')
			case "ISTEXT":
				return cvBool(v.kind == 's')
			case "ISERROR":
				return cvBool(v.kind == 'e')
			case "NA":
				return cvErr("#N/A")
			case "TYPE":
				switch v.kind {
				case 'n':
					return cvNum(1)
				case 's':
					return cvNum(2)
				case 'b':
					return cvNum(4)
				case 'e':
					return cvNum(16)
				default:
					return cvNum(1)
				}
			}
			return cvErr("#VALUE!")
		})
	calcFunctions["LEFT"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		s, bad := oneText(c, p, a, 0, "")
		if bad.kind != 0 {
			return bad
		}
		n, bad := oneNumber(c, p, a, 1, 1)
		if bad.kind != 0 {
			return bad
		}
		r := []rune(s)
		if int(n) < len(r) {
			r = r[:int(n)]
		}
		return cvStr(string(r))
	}
	calcFunctions["RIGHT"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		s, bad := oneText(c, p, a, 0, "")
		if bad.kind != 0 {
			return bad
		}
		n, bad := oneNumber(c, p, a, 1, 1)
		if bad.kind != 0 {
			return bad
		}
		r := []rune(s)
		if int(n) < len(r) {
			r = r[len(r)-int(n):]
		}
		return cvStr(string(r))
	}
	calcFunctions["MID"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		s, bad := oneText(c, p, a, 0, "")
		if bad.kind != 0 {
			return bad
		}
		st, bad := oneNumber(c, p, a, 1, 1)
		if bad.kind != 0 {
			return bad
		}
		n, bad := oneNumber(c, p, a, 2, 1e9)
		if bad.kind != 0 {
			return bad
		}
		r := []rune(s)
		from := int(st) - 1
		if from < 0 {
			from = 0
		}
		if from >= len(r) {
			return cvStr("")
		}
		to := from + int(n)
		if to > len(r) || n >= 1e9 {
			to = len(r)
		}
		return cvStr(string(r[from:to]))
	}
	calcFunctions["CONCATENATE"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		vs, bad := allArgs(c, p, a)
		if bad.kind != 0 {
			return bad
		}
		var b strings.Builder
		for _, v := range vs {
			b.WriteString(v.asText())
		}
		return cvStr(b.String())
	}
	calcFunctions["CONCAT"] = calcFunctions["CONCATENATE"]
	calcFunctions["EXACT"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		x, bad := oneText(c, p, a, 0, "")
		if bad.kind != 0 {
			return bad
		}
		y, bad := oneText(c, p, a, 1, "")
		if bad.kind != 0 {
			return bad
		}
		return cvBool(x == y)
	}
	calcFunctions["REPT"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		s, bad := oneText(c, p, a, 0, "")
		if bad.kind != 0 {
			return bad
		}
		n, bad := oneNumber(c, p, a, 1, 0)
		if bad.kind != 0 {
			return bad
		}
		if n < 0 || n > 10000 {
			return cvErr("#VALUE!")
		}
		return cvStr(strings.Repeat(s, int(n)))
	}
	calcFunctions["SUBSTITUTE"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		s, bad := oneText(c, p, a, 0, "")
		if bad.kind != 0 {
			return bad
		}
		old, bad := oneText(c, p, a, 1, "")
		if bad.kind != 0 {
			return bad
		}
		nw, bad := oneText(c, p, a, 2, "")
		if bad.kind != 0 {
			return bad
		}
		if len(a) > 3 {
			n, bad := oneNumber(c, p, a, 3, 0)
			if bad.kind != 0 {
				return bad
			}
			return cvStr(replaceNth(s, old, nw, int(n)))
		}
		return cvStr(strings.ReplaceAll(s, old, nw))
	}
	registerCalc("FIND SEARCH", func(c *calcContext, p string, a []calcExpr) calcValue {
		needle, bad := oneText(c, p, a, 0, "")
		if bad.kind != 0 {
			return bad
		}
		hay, bad := oneText(c, p, a, 1, "")
		if bad.kind != 0 {
			return bad
		}
		start, bad := oneNumber(c, p, a, 2, 1)
		if bad.kind != 0 {
			return bad
		}
		if c.funcName == "SEARCH" {
			needle, hay = strings.ToLower(needle), strings.ToLower(hay)
		}
		if start < 1 {
			start = 1
		}
		r := []rune(hay)
		from := int(start) - 1
		if from > len(r) {
			return cvErr("#VALUE!")
		}
		nr := []rune(needle)
		idx := -1
		for i := from; i+len(nr) <= len(r); i++ {
			match := true
			for j := range nr {
				if r[i+j] != nr[j] {
					match = false
					break
				}
			}
			if match {
				idx = i
				break
			}
		}
		if idx < 0 {
			return cvErr("#VALUE!")
		}
		return cvNum(float64(idx + 1))
	})
	calcFunctions["TEXT"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		n, bad := oneNumber(c, p, a, 0, 0)
		if bad.kind != 0 {
			return bad
		}
		fmtStr, bad := oneText(c, p, a, 1, "")
		if bad.kind != 0 {
			return bad
		}
		digits := 0
		if k := strings.Index(fmtStr, "."); k >= 0 {
			for k+1+digits < len(fmtStr) && (fmtStr[k+1+digits] == '0' || fmtStr[k+1+digits] == '#') {
				digits++
			}
		}
		return cvStr(strconv.FormatFloat(n, 'f', digits, 64))
	}

	// ---------- 条件统计与查找 ----------
	calcFunctions["COUNTIF"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		if len(a) < 2 {
			return cvErr("#VALUE!")
		}
		rng := c.eval(a[0], p)
		if rng.isSkip() || rng.isErr() {
			return rng
		}
		crit := c.eval(a[1], p)
		if crit.isSkip() || crit.isErr() {
			return crit
		}
		n := 0
		for _, v := range rng.flatten() {
			if matchCriterion(v, crit.asText()) {
				n++
			}
		}
		return cvNum(float64(n))
	}
	calcFunctions["SUMIF"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		if len(a) < 2 {
			return cvErr("#VALUE!")
		}
		rng := c.eval(a[0], p)
		if rng.isSkip() || rng.isErr() {
			return rng
		}
		crit := c.eval(a[1], p)
		if crit.isSkip() || crit.isErr() {
			return crit
		}
		sumRange := rng.flatten()
		if len(a) > 2 {
			sr := c.eval(a[2], p)
			if sr.isSkip() || sr.isErr() {
				return sr
			}
			sumRange = sr.flatten()
		}
		cells := rng.flatten()
		total := 0.0
		for i, v := range cells {
			if matchCriterion(v, crit.asText()) && i < len(sumRange) {
				if n, e := sumRange[i].asNumber(); !e.isErr() {
					total += n
				}
			}
		}
		return cvNum(total)
	}
	calcFunctions["VLOOKUP"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		if len(a) < 3 {
			return cvErr("#VALUE!")
		}
		rng, ok := a[0].(calcRange)
		if !ok {
			return cvErr("#VALUE!")
		}
		table := c.expandRange(rng, p)
		key := c.eval(a[1], p)
		if key.isSkip() || key.isErr() {
			return key
		}
		col, bad := oneNumber(c, p, a, 2, 1)
		if bad.kind != 0 {
			return bad
		}
		exact := false
		if len(a) > 3 {
			v := c.eval(a[3], p)
			if v.isSkip() || v.isErr() {
				return v
			}
			b, e := v.asBool()
			if e.isErr() {
				return e
			}
			exact = b
		}
		c1, c2 := colNumber(rng.from.col), colNumber(rng.to.col)
		if c1 > c2 {
			c1, c2 = c2, c1
		}
		width := c2 - c1 + 1
		idx := int(col) - 1
		if idx < 0 || idx >= width {
			return cvErr("#REF!")
		}
		for row := 0; row*(width) < len(table); row++ {
			cell := table[row*width]
			if compareCalc(cell, key, "=") {
				return table[row*width+idx]
			}
			if !exact && compareCalc(cell, key, ">") {
				if row == 0 {
					return cvErr("#N/A")
				}
				return table[(row-1)*width+idx]
			}
		}
		return cvErr("#N/A")
	}
	calcFunctions["INDEX"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		if len(a) < 2 {
			return cvErr("#VALUE!")
		}
		rng := c.eval(a[0], p)
		if rng.isSkip() || rng.isErr() {
			return rng
		}
		row, bad := oneNumber(c, p, a, 1, 1)
		if bad.kind != 0 {
			return bad
		}
		col, bad := oneNumber(c, p, a, 2, 1)
		if bad.kind != 0 {
			return bad
		}
		cells := rng.flatten()
		r, ok := a[0].(calcRange)
		if !ok {
			if int(row) == 1 && int(col) == 1 && len(cells) > 0 {
				return cells[0]
			}
			return cvErr("#REF!")
		}
		c1, c2 := colNumber(r.from.col), colNumber(r.to.col)
		if c1 > c2 {
			c1, c2 = c2, c1
		}
		width := c2 - c1 + 1
		i := (int(row)-1)*width + int(col) - 1
		if i < 0 || i >= len(cells) {
			return cvErr("#REF!")
		}
		return cells[i]
	}
	calcFunctions["MATCH"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		if len(a) < 2 {
			return cvErr("#VALUE!")
		}
		rng := c.eval(a[0], p)
		if rng.isSkip() || rng.isErr() {
			return rng
		}
		key := c.eval(a[1], p)
		if key.isSkip() || key.isErr() {
			return key
		}
		for i, v := range rng.flatten() {
			if compareCalc(v, key, "=") {
				return cvNum(float64(i + 1))
			}
		}
		return cvErr("#N/A")
	}
	calcFunctions["ROW"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		if len(a) > 0 {
			if r, ok := a[0].(calcRef); ok {
				return cvNum(float64(r.row))
			}
		}
		return cvNum(1)
	}
	calcFunctions["COLUMN"] = func(c *calcContext, p string, a []calcExpr) calcValue {
		if len(a) > 0 {
			if r, ok := a[0].(calcRef); ok {
				return cvNum(float64(colNumber(r.col)))
			}
		}
		return cvNum(1)
	}
}

// callCalcFunc 在调用前把函数名写入上下文并恢复，支持嵌套调用且无全局竞态。
func callCalcFunc(name string, c *calcContext, part string, args []calcExpr) calcValue {
	fn := calcFunctions[name]
	if fn == nil {
		c.report.Unsupported[name]++
		return cvSkip()
	}
	prev := c.funcName
	c.funcName = name
	v := fn(c, part, args)
	c.funcName = prev
	return v
}

func signOf(x float64) float64 {
	if x < 0 {
		return -1
	}
	return 1
}

func replaceNth(s, old, nw string, n int) string {
	if n <= 0 || old == "" {
		return s
	}
	count := 0
	for i := 0; i+n <= len(s); {
		if strings.HasPrefix(s[i:], old) {
			count++
			if count == n {
				return s[:i] + nw + s[i+len(old):]
			}
			i += len(old)
			continue
		}
		i++
	}
	return s
}

func matchCriterion(v calcValue, crit string) bool {
	crit = strings.TrimSpace(crit)
	if crit == "" {
		return v.kind == 'z'
	}
	for _, op := range []string{">=", "<=", "<>", "=", ">", "<"} {
		if strings.HasPrefix(crit, op) {
			rhs := strings.TrimSpace(strings.TrimPrefix(crit, op))
			var other calcValue
			if f, err := strconv.ParseFloat(rhs, 64); err == nil {
				other = cvNum(f)
			} else {
				other = cvStr(rhs)
			}
			return compareCalc(v, other, op)
		}
	}
	if strings.ContainsAny(crit, "*?") {
		// 简化通配符：* 任意字符，? 单字符
		re, err := regexp.Compile("(?i)^" + regexpQuoteMetaWildcard(crit) + "$")
		if err != nil {
			return false
		}
		return re.MatchString(v.asText())
	}
	if f, err := strconv.ParseFloat(crit, 64); err == nil {
		return compareCalc(v, cvNum(f), "=")
	}
	return strings.EqualFold(strings.TrimSpace(v.asText()), crit)
}

func regexpQuoteMetaWildcard(s string) string {
	var b strings.Builder
	for _, r := range strings.ToUpper(s) {
		switch r {
		case '*':
			b.WriteString(".*")
		case '?':
			b.WriteByte('.')
		default:
			b.WriteString(regexp.QuoteMeta(string(r)))
		}
	}
	return b.String()
}
