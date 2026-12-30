package sheetcore

// 公式表达式的词法分析与语法分析（轻量求值器的前端）。
//
// 只解析 OOXML <f> 中存的**公式文本**（不含前导 =），产出 AST；
// 求值在 calc_eval.go。设计上刻意保持"确定性函数子集"：
// 易失函数（RAND/NOW/TODAY/OFFSET/INDIRECT 等）与外部链接不支持，
// 遇到未知函数保留原缓存值并计入覆盖率报告，绝不猜测结果。

import (
	"fmt"
	"strconv"
	"strings"
	"unicode"
)

// ---------- AST ----------

type calcExpr interface{ calcNode() }

type calcNumber float64
type calcString string
type calcBool bool
type calcError string

// calcRef 是一个单元格引用。sheet 为空时表示当前表。
type calcRef struct {
	sheet          string
	col            string
	row            int
	absCol, absRow bool
}

type calcRange struct{ from, to calcRef }
type calcUnary struct {
	op string
	x  calcExpr
}
type calcBinary struct {
	op   string
	a, b calcExpr
}
type calcFunc struct {
	name string
	args []calcExpr
}

func (calcNumber) calcNode() {}
func (calcString) calcNode() {}
func (calcBool) calcNode()   {}
func (calcError) calcNode()  {}
func (calcRef) calcNode()    {}
func (calcRange) calcNode()  {}
func (calcUnary) calcNode()  {}
func (calcBinary) calcNode() {}
func (calcFunc) calcNode()   {}

// ---------- 词法 ----------

type calcTokenKind int

const (
	tkNumber calcTokenKind = iota
	tkString
	tkIdent // 单元格 / 函数名 / 表名 / TRUE / FALSE
	tkOp
	tkComma
	tkLParen
	tkRParen
	tkColon
	tkPercent
	tkEOF
)

type calcToken struct {
	kind calcTokenKind
	text string
}

func calcLex(src string) ([]calcToken, error) {
	var out []calcToken
	for i := 0; i < len(src); {
		c := src[i]
		if c == ' ' || c == '\t' || c == '\r' || c == '\n' {
			i++
			continue
		}
		switch c {
		case '"':
			j := i + 1
			var b strings.Builder
			closed := false
			for j < len(src) {
				if src[j] == '"' {
					if j+1 < len(src) && src[j+1] == '"' {
						b.WriteByte('"')
						j += 2
						continue
					}
					j++
					closed = true
					break
				}
				b.WriteByte(src[j])
				j++
			}
			if !closed {
				return nil, fmt.Errorf("未闭合的字符串字面量")
			}
			out = append(out, calcToken{tkString, b.String()})
			i = j
		case '\'':
			// 带引号的表名：'My Sheet'!A1
			j := i + 1
			var b strings.Builder
			closed := false
			for j < len(src) {
				if src[j] == '\'' {
					if j+1 < len(src) && src[j+1] == '\'' {
						b.WriteByte('\'')
						j += 2
						continue
					}
					j++
					closed = true
					break
				}
				b.WriteByte(src[j])
				j++
			}
			if !closed {
				return nil, fmt.Errorf("未闭合的表名引用")
			}
			name := b.String()
			// 'My Sheet'!A1 合并为一个 ident，交由 parsePrimary 按最后一个 '!' 拆分
			if j < len(src) && src[j] == '!' {
				j++
				start := j
				for j < len(src) {
					r := rune(src[j])
					if unicode.IsLetter(r) || unicode.IsDigit(r) || r == '_' || r == '.' || r == '$' || r >= 0x80 {
						j++
						continue
					}
					break
				}
				name += "!" + src[start:j]
			}
			out = append(out, calcToken{tkIdent, name})
			i = j
		case '(':
			out = append(out, calcToken{tkLParen, "("})
			i++
		case ')':
			out = append(out, calcToken{tkRParen, ")"})
			i++
		case ',', ';':
			out = append(out, calcToken{tkComma, ","})
			i++
		case ':':
			out = append(out, calcToken{tkColon, ":"})
			i++
		case '%':
			out = append(out, calcToken{tkPercent, "%"})
			i++
		case '+', '-', '*', '/', '^', '&', '=', '<', '>':
			op := string(c)
			if i+1 < len(src) {
				two := src[i : i+2]
				if two == "<=" || two == ">=" || two == "<>" {
					op = two
					i++
				}
			}
			out = append(out, calcToken{tkOp, op})
			i++
		default:
			if c >= '0' && c <= '9' || c == '.' {
				j := i
				for j < len(src) && (src[j] >= '0' && src[j] <= '9' || src[j] == '.') {
					j++
				}
				// 科学计数法
				if j < len(src) && (src[j] == 'e' || src[j] == 'E') {
					k := j + 1
					if k < len(src) && (src[k] == '+' || src[k] == '-') {
						k++
					}
					if k < len(src) && src[k] >= '0' && src[k] <= '9' {
						j = k
						for j < len(src) && src[j] >= '0' && src[j] <= '9' {
							j++
						}
					}
				}
				out = append(out, calcToken{tkNumber, src[i:j]})
				i = j
				continue
			}
			// 标识符：字母、数字、下划线、点、$，以及中文表名字符
			j := i
			for j < len(src) {
				r := rune(src[j])
				if unicode.IsLetter(r) || unicode.IsDigit(r) || r == '_' || r == '.' || r == '$' || r == '!' || r >= 0x80 {
					// '!' 属于表名限定符（Sheet1!$A$1），随 ident 一起吸收；
					// 多字节 UTF-8 逐字节推进即可（>=0x80 已放行）。
					j++
					continue
				}
				break
			}
			if j == i {
				return nil, fmt.Errorf("无法识别的字符 %q", string(c))
			}
			out = append(out, calcToken{tkIdent, src[i:j]})
			i = j
		}
	}
	out = append(out, calcToken{tkEOF, ""})
	return out, nil
}

// ---------- 语法（Pratt /  precedence climbing） ----------

type calcParser struct {
	toks []calcToken
	pos  int
}

func (p *calcParser) peek() calcToken { return p.toks[p.pos] }
func (p *calcParser) next() calcToken {
	t := p.toks[p.pos]
	if p.pos < len(p.toks)-1 {
		p.pos++
	}
	return t
}
func (p *calcParser) expect(k calcTokenKind, what string) (calcToken, error) {
	t := p.peek()
	if t.kind != k {
		return calcToken{}, fmt.Errorf("期望 %s，得到 %q", what, t.text)
	}
	return p.next(), nil
}

// Excel 运算符优先级（从小到大）：
// 比较 < 连接(&) < 加减 < 乘除 < 幂(^) < 一元正负 < 百分号 < 引用范围(:)
var calcPrecedence = map[string]int{
	"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1,
	"&": 2,
	"+": 3, "-": 3,
	"*": 4, "/": 4,
	"^": 5,
}

func parseCalcExpr(src string) (calcExpr, error) {
	toks, err := calcLex(src)
	if err != nil {
		return nil, err
	}
	p := &calcParser{toks: toks}
	e, err := p.parse(1)
	if err != nil {
		return nil, err
	}
	if p.peek().kind != tkEOF {
		return nil, fmt.Errorf("公式末尾有多余内容 %q", p.peek().text)
	}
	return e, nil
}

func (p *calcParser) parse(minPrec int) (calcExpr, error) {
	left, err := p.parseUnary()
	if err != nil {
		return nil, err
	}
	for {
		t := p.peek()
		if t.kind == tkColon {
			// 引用范围比所有算术运算符绑定更紧
			p.next()
			from, ok := left.(calcRef)
			if !ok {
				return nil, fmt.Errorf("范围运算符左侧不是单元格引用")
			}
			right, err := p.parseUnary()
			if err != nil {
				return nil, err
			}
			to, ok := right.(calcRef)
			if !ok {
				return nil, fmt.Errorf("范围运算符右侧不是单元格引用")
			}
			left = calcRange{from: from, to: to}
			continue
		}
		if t.kind == tkPercent {
			p.next()
			left = calcUnary{op: "%", x: left}
			continue
		}
		if t.kind != tkOp {
			break
		}
		prec, ok := calcPrecedence[t.text]
		if !ok || prec < minPrec {
			break
		}
		p.next()
		// 幂运算右结合；其余左结合
		nextMin := prec + 1
		if t.text == "^" {
			nextMin = prec
		}
		right, err := p.parse(nextMin)
		if err != nil {
			return nil, err
		}
		left = calcBinary{op: t.text, a: left, b: right}
	}
	return left, nil
}

func (p *calcParser) parseUnary() (calcExpr, error) {
	t := p.peek()
	if t.kind == tkOp && (t.text == "-" || t.text == "+") {
		p.next()
		x, err := p.parseUnary()
		if err != nil {
			return nil, err
		}
		return calcUnary{op: t.text, x: x}, nil
	}
	return p.parsePrimary()
}

// parseCalcRef 匹配 A1 / $A$1 / AB12 等（大小写不敏感）。
func parseCalcRef(s string) (col string, row int, absCol, absRow, ok bool) {
	i := 0
	if i < len(s) && s[i] == '$' {
		absCol = true
		i++
	}
	start := i
	for i < len(s) && s[i] >= 'A' && s[i] <= 'Z' {
		i++
	}
	if i == start || i-start > 3 {
		return "", 0, false, false, false
	}
	col = s[start:i]
	if i < len(s) && s[i] == '$' {
		absRow = true
		i++
	}
	rs := i
	for i < len(s) && s[i] >= '0' && s[i] <= '9' {
		i++
	}
	if i == rs || i != len(s) {
		return "", 0, false, false, false
	}
	n, err := strconv.Atoi(s[rs:i])
	if err != nil || n < 1 || n > 1048576 {
		return "", 0, false, false, false
	}
	return col, n, absCol, absRow, true
}

func (p *calcParser) parsePrimary() (calcExpr, error) {
	t := p.next()
	switch t.kind {
	case tkNumber:
		v, err := strconv.ParseFloat(t.text, 64)
		if err != nil {
			return nil, fmt.Errorf("无效数字 %q", t.text)
		}
		return calcNumber(v), nil
	case tkString:
		return calcString(t.text), nil
	case tkLParen:
		e, err := p.parse(1)
		if err != nil {
			return nil, err
		}
		if _, err := p.expect(tkRParen, ")"); err != nil {
			return nil, err
		}
		return e, nil
	case tkIdent:
		name := t.text
		upper := strings.ToUpper(name)
		if p.peek().kind == tkLParen {
			p.next()
			var args []calcExpr
			if p.peek().kind != tkRParen {
				for {
					a, err := p.parse(1)
					if err != nil {
						return nil, err
					}
					args = append(args, a)
					if p.peek().kind != tkComma {
						break
					}
					p.next()
				}
			}
			if _, err := p.expect(tkRParen, ")"); err != nil {
				return nil, err
			}
			return calcFunc{name: upper, args: args}, nil
		}
		if upper == "TRUE" {
			return calcBool(true), nil
		}
		if upper == "FALSE" {
			return calcBool(false), nil
		}
		// '!' 随 ident 一起吸收（Sheet1!$A$1 / 'My Sheet'!A1），此处拆出表名前缀。
		sheet := ""
		body := name
		if k := strings.LastIndex(name, "!"); k >= 0 {
			sheet = strings.Trim(name[:k], "'")
			body = name[k+1:]
		}
		if strings.HasPrefix(upper, "#") {
			return calcError(upper), nil
		}
		col, row, ac, ar, ok := parseCalcRef(strings.ToUpper(body))
		if !ok {
			// 命名区域或不支持的标识符：作为错误值传播，绝不猜测
			return calcError("#NAME?"), nil
		}
		return calcRef{sheet: sheet, col: col, row: row, absCol: ac, absRow: ar}, nil
	default:
		return nil, fmt.Errorf("意外的记号 %q", t.text)
	}
}
