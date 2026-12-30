package sheetcore

// 轻量公式重算引擎：读取 <f> 公式文本并写回 <v> 缓存值。
//
// 定位说明（重要）：这是**确定性函数子集**求值器，不是 Excel 全语义引擎。
//   - 只处理可由单元格内容与公式文本确定的函数；易失函数、外部链接、动态数组、
//     迭代计算不在范围内。
//   - 遇到不支持的函数 / 命名区域 / 循环引用时，返回内部 skip 标记，
//     **保留原有缓存值不覆盖**，并计入覆盖率报告。这样 Recalculate 永不破坏保真性。
//   - 显式调用，不自动触发；主库其余行为完全不变。

import (
	"fmt"
	"math"
	"regexp"
	"strconv"
	"strings"
)

// RecalcReport 是一次重算的可观测结果。
type RecalcReport struct {
	Cells       int            // 扫描到的单元格总数
	Formulas    int            // 含 <f> 的单元格数
	Rewritten   int            // 成功写回缓存值的单元格数
	Skipped     int            // 保留原缓存（不支持/循环/求值失败）的单元格数
	Unsupported map[string]int // 不支持的函数名 -> 出现次数
	Circular    []string       // 检测到的循环引用（sheet!ref）
	Errors      map[string]string
}

// calcValue 是求值器的统一值类型。
// kind: n=数值, s=字符串, b=布尔, e=错误, r=范围, z=空单元格, x=跳过(保留原缓存)
type calcValue struct {
	kind byte
	num  float64
	str  string
	list []calcValue
}

func cvNum(v float64) calcValue { return calcValue{kind: 'n', num: v} }
func cvStr(s string) calcValue  { return calcValue{kind: 's', str: s} }
func cvBool(b bool) calcValue {
	return calcValue{kind: 'b', str: strconv.FormatBool(b), num: boolNum(b)}
}
func cvErr(code string) calcValue     { return calcValue{kind: 'e', str: code} }
func cvBlank() calcValue              { return calcValue{kind: 'z'} }
func cvRange(l []calcValue) calcValue { return calcValue{kind: 'r', list: l} }
func cvSkip() calcValue               { return calcValue{kind: 'x'} }

func boolNum(b bool) float64 {
	if b {
		return 1
	}
	return 0
}

func (v calcValue) isErr() bool  { return v.kind == 'e' }
func (v calcValue) isSkip() bool { return v.kind == 'x' }

// asNumber 按 Excel 的隐式转换取数值：空/文本型数字/布尔可转，其他文本报 #VALUE!。
func (v calcValue) asNumber() (float64, calcValue) {
	switch v.kind {
	case 'n':
		return v.num, calcValue{}
	case 'b':
		return v.num, calcValue{}
	case 'z':
		return 0, calcValue{}
	case 'e':
		return 0, v
	case 's':
		if f, err := strconv.ParseFloat(strings.TrimSpace(v.str), 64); err == nil {
			return f, calcValue{}
		}
		return 0, cvErr("#VALUE!")
	default:
		return 0, cvErr("#VALUE!")
	}
}

func (v calcValue) asText() string {
	switch v.kind {
	case 'n':
		return strconv.FormatFloat(v.num, 'f', -1, 64)
	case 's', 'e':
		return v.str
	case 'b':
		if v.num != 0 {
			return "TRUE"
		}
		return "FALSE"
	default:
		return ""
	}
}

func (v calcValue) asBool() (bool, calcValue) {
	switch v.kind {
	case 'b':
		return v.num != 0, calcValue{}
	case 'n':
		return v.num != 0, calcValue{}
	case 'z':
		return false, calcValue{}
	case 'e':
		return false, v
	case 's':
		u := strings.ToUpper(v.str)
		if u == "TRUE" {
			return true, calcValue{}
		}
		if u == "FALSE" {
			return false, calcValue{}
		}
		return false, cvErr("#VALUE!")
	default:
		return false, cvErr("#VALUE!")
	}
}

// flatten 把范围参数展开为值列表（函数通用）。
func (v calcValue) flatten() []calcValue {
	if v.kind == 'r' {
		return v.list
	}
	return []calcValue{v}
}

// ---------- 单元格原始结构 ----------

type calcCell struct {
	xml     string // 原始 <c ...>...</c> 或自闭合标签
	ref     string
	t       string
	formula string
	hasF    bool
	v       string
	hasV    bool
	inline  string
}

var calcCellTagRe = regexp.MustCompile(`<c\b[^>]*(?:/>|>.*?</c>)`)
var calcRefAttrRe = regexp.MustCompile(`\br="([A-Za-z$]*[0-9]+)"`)
var calcTAttrRe = regexp.MustCompile(`\bt="([^"]*)"`)
var calcFormulaRe = regexp.MustCompile(`<f\b[^>]*(?:/>|>(.*?)</f>)`)
var calcVRe = regexp.MustCompile(`<v>(.*?)</v>|<v\s*/>`)
var calcInlineRe = regexp.MustCompile(`<is>.*?<t[^>]*>(.*?)</t>.*?</is>`)

func parseCalcCells(ws string) map[string]*calcCell {
	out := map[string]*calcCell{}
	for _, m := range calcCellTagRe.FindAllString(ws, -1) {
		r := calcRefAttrRe.FindStringSubmatch(m)
		if r == nil {
			continue
		}
		c := &calcCell{xml: m, ref: strings.ToUpper(strings.ReplaceAll(r[1], "$", ""))}
		if t := calcTAttrRe.FindStringSubmatch(m); t != nil {
			c.t = t[1]
		}
		if f := calcFormulaRe.FindStringSubmatch(m); f != nil {
			c.hasF = true
			c.formula = unescapeXML(f[1])
		}
		if v := calcVRe.FindStringSubmatch(m); v != nil {
			c.hasV = true
			c.v = unescapeXML(v[1])
		}
		if is := calcInlineRe.FindStringSubmatch(m); is != nil {
			c.inline = unescapeXML(is[1])
		}
		out[c.ref] = c
	}
	return out
}

// ---------- 求值上下文 ----------

type calcContext struct {
	fm       map[string][]byte
	sheets   map[string]string // 表名小写 -> worksheet 部件路径
	parts    map[string]string // 部件路径 -> 表名
	sst      []string
	cells    map[string]map[string]*calcCell
	cache    map[string]calcValue
	visiting map[string]bool
	results  map[string]map[string]calcValue // 部件路径 -> ref -> 结果
	report   *RecalcReport
	funcName string // 当前正在执行的函数（上下文内，无全局状态）
}

func newCalcContext(fm map[string][]byte, report *RecalcReport) (*calcContext, error) {
	c := &calcContext{
		fm: fm, sheets: map[string]string{}, parts: map[string]string{},
		cells: map[string]map[string]*calcCell{}, cache: map[string]calcValue{},
		visiting: map[string]bool{}, results: map[string]map[string]calcValue{},
		report: report,
	}
	wb := &Workbook{}
	if err := getXMLFromMap(fm, "xl/workbook.xml", wb); err != nil {
		return nil, err
	}
	rels := &Relationships{}
	if err := getXMLFromMap(fm, "xl/_rels/workbook.xml.rels", rels); err != nil {
		return nil, err
	}
	for _, s := range wb.Sheets.Sheet {
		for _, r := range rels.Relationship {
			if r.ID != s.RID || r.Type != worksheetRelType {
				continue
			}
			part := resolveTarget("xl", r.Target)
			if !fileExistsInMap(fm, part) {
				continue
			}
			c.sheets[strings.ToLower(s.Name)] = part
			c.parts[part] = s.Name
			c.cells[part] = parseCalcCells(string(fm[part]))
			report.Cells += len(c.cells[part])
			break
		}
	}
	c.sst = readSharedStrings(fm)
	return c, nil
}

// readSharedStrings 读取 sharedStrings.xml 的 <si> 文本（含富文本 run）。
func readSharedStrings(fm map[string][]byte) []string {
	data, ok := fm["xl/sharedStrings.xml"]
	if !ok {
		return nil
	}
	var out []string
	for _, m := range regexp.MustCompile(`<si>(.*?)</si>`).FindAllStringSubmatch(string(data), -1) {
		var b strings.Builder
		for _, t := range regexp.MustCompile(`<t[^>]*>(.*?)</t>`).FindAllStringSubmatch(m[1], -1) {
			b.WriteString(unescapeXML(t[1]))
		}
		out = append(out, b.String())
	}
	return out
}

func (c *calcContext) partOf(sheet string) (string, bool) {
	if sheet == "" {
		return "", false
	}
	p, ok := c.sheets[strings.ToLower(strings.Trim(sheet, "'"))]
	return p, ok
}

func (c *calcContext) key(part, ref string) string { return part + "!" + ref }

// literalValue 把单元格的缓存值（或内联字符串）转为求值器值。
func (c *calcContext) literalValue(cell *calcCell) calcValue {
	if cell == nil {
		return cvBlank()
	}
	var raw string
	if cell.inline != "" {
		raw = cell.inline
	} else if cell.hasV {
		raw = cell.v
	} else {
		return cvBlank()
	}
	switch cell.t {
	case "s":
		i, err := strconv.Atoi(raw)
		if err != nil || i < 0 || i >= len(c.sst) {
			return cvErr("#REF!")
		}
		return cvStr(c.sst[i])
	case "str", "inlineStr":
		return cvStr(raw)
	case "b":
		return cvBool(raw == "1" || strings.EqualFold(raw, "true"))
	case "e":
		return cvErr(raw)
	default:
		f, err := strconv.ParseFloat(raw, 64)
		if err != nil {
			if raw == "" {
				return cvBlank()
			}
			return cvStr(raw)
		}
		return cvNum(f)
	}
}

// valueAt 取单元格值；含公式时递归求值（带循环检测与记忆化）。
func (c *calcContext) valueAt(sheet, ref string) calcValue {
	part, ok := c.partOf(sheet)
	if !ok {
		return cvErr("#REF!")
	}
	ref = strings.ToUpper(ref)
	key := c.key(part, ref)
	if v, ok := c.cache[key]; ok {
		return v
	}
	if c.visiting[key] {
		c.report.Circular = append(c.report.Circular, c.parts[part]+"!"+ref)
		return cvSkip()
	}
	cell := c.cells[part][ref]
	if cell == nil || !cell.hasF {
		v := c.literalValue(cell)
		c.cache[key] = v
		return v
	}
	c.visiting[key] = true
	expr, err := parseCalcExpr(cell.formula)
	var v calcValue
	if err != nil {
		v = cvSkip()
		c.report.Errors[c.parts[part]+"!"+ref] = err.Error()
	} else {
		v = c.eval(expr, part)
	}
	delete(c.visiting, key)
	if v.isSkip() {
		// 保留原缓存：不写回、也不把 skip 记为最终值（下次遇到同一格重新尝试）
		c.report.Skipped++
		return v
	}
	c.cache[key] = v
	if c.results[part] == nil {
		c.results[part] = map[string]calcValue{}
	}
	c.results[part][ref] = v
	return v
}

func (c *calcContext) eval(e calcExpr, curPart string) calcValue {
	switch x := e.(type) {
	case calcNumber:
		return cvNum(float64(x))
	case calcString:
		return cvStr(string(x))
	case calcBool:
		return cvBool(bool(x))
	case calcError:
		return cvErr(string(x))
	case calcRef:
		sheet := x.sheet
		if sheet == "" {
			sheet = c.parts[curPart]
		}
		return c.valueAt(sheet, x.col+strconv.Itoa(x.row))
	case calcRange:
		return cvRange(c.expandRange(x, curPart))
	case calcUnary:
		return c.evalUnary(x, curPart)
	case calcBinary:
		return c.evalBinary(x, curPart)
	case calcFunc:
		return callCalcFunc(x.name, c, curPart, x.args)
	}
	return cvSkip()
}

func colNumber(col string) int {
	n := 0
	for i := 0; i < len(col); i++ {
		n = n*26 + int(col[i]-'A') + 1
	}
	return n
}

func colLetters(n int) string {
	var b []byte
	for n > 0 {
		n--
		b = append([]byte{byte('A' + n%26)}, b...)
		n /= 26
	}
	return string(b)
}

func (c *calcContext) expandRange(r calcRange, curPart string) []calcValue {
	sheet := r.from.sheet
	if sheet == "" {
		sheet = c.parts[curPart]
	}
	c1, c2 := colNumber(r.from.col), colNumber(r.to.col)
	r1, r2 := r.from.row, r.to.row
	if c1 > c2 {
		c1, c2 = c2, c1
	}
	if r1 > r2 {
		r1, r2 = r2, r1
	}
	// 防御：范围过大时截断，避免恶意公式耗尽内存
	const maxCells = 100000
	count := (c2 - c1 + 1) * (r2 - r1 + 1)
	if count > maxCells {
		count = maxCells
	}
	out := make([]calcValue, 0, count)
	for row := r1; row <= r2 && len(out) < count; row++ {
		for col := c1; col <= c2 && len(out) < count; col++ {
			out = append(out, c.valueAt(sheet, colLetters(col)+strconv.Itoa(row)))
		}
	}
	return out
}

func (c *calcContext) evalUnary(u calcUnary, part string) calcValue {
	v := c.eval(u.x, part)
	if v.isSkip() || v.isErr() {
		return v
	}
	n, errv := v.asNumber()
	if errv.isErr() {
		return errv
	}
	switch u.op {
	case "-":
		return cvNum(-n)
	case "+":
		return cvNum(n)
	case "%":
		return cvNum(n / 100)
	}
	return cvErr("#VALUE!")
}

func (c *calcContext) evalBinary(b calcBinary, part string) calcValue {
	a := c.eval(b.a, part)
	if a.isSkip() {
		return cvSkip()
	}
	if a.isErr() {
		return a
	}
	bb := c.eval(b.b, part)
	if bb.isSkip() {
		return cvSkip()
	}
	if bb.isErr() {
		return bb
	}
	if b.op == "&" {
		return cvStr(a.asText() + bb.asText())
	}
	switch b.op {
	case "=", "<>", "<", ">", "<=", ">=":
		return cvBool(compareCalc(a, bb, b.op))
	case "^":
		x, e1 := a.asNumber()
		y, e2 := bb.asNumber()
		if e1.isErr() {
			return e1
		}
		if e2.isErr() {
			return e2
		}
		return cvNum(math.Pow(x, y))
	}
	x, e1 := a.asNumber()
	y, e2 := bb.asNumber()
	if e1.isErr() {
		return e1
	}
	if e2.isErr() {
		return e2
	}
	switch b.op {
	case "+":
		return cvNum(x + y)
	case "-":
		return cvNum(x - y)
	case "*":
		return cvNum(x * y)
	case "/":
		if y == 0 {
			return cvErr("#DIV/0!")
		}
		return cvNum(x / y)
	}
	return cvErr("#VALUE!")
}

func compareCalc(a, b calcValue, op string) bool {
	// Excel 比较：数值<文本<布尔；同类型按值比较（文本大小写不敏感）
	rank := func(v calcValue) int {
		switch v.kind {
		case 'z':
			return 0
		case 'n':
			return 1
		case 's', 'e':
			return 2
		case 'b':
			return 3
		}
		return 1
	}
	cmp := 0
	if rank(a) == rank(b) {
		switch a.kind {
		case 'n':
			if a.num < b.num {
				cmp = -1
			} else if a.num > b.num {
				cmp = 1
			}
		case 's':
			cmp = strings.Compare(strings.ToUpper(a.str), strings.ToUpper(b.str))
		case 'b':
			if a.num != b.num {
				cmp = -1
				if a.num > b.num {
					cmp = 1
				}
			}
		case 'z':
			cmp = 0
		}
	} else if rank(a) < rank(b) {
		cmp = -1
	} else {
		cmp = 1
	}
	switch op {
	case "=":
		return cmp == 0
	case "<>":
		return cmp != 0
	case "<":
		return cmp < 0
	case ">":
		return cmp > 0
	case "<=":
		return cmp <= 0
	case ">=":
		return cmp >= 0
	}
	return false
}

// ---------- 写回 ----------

// rewriteCachedValue 把 <c> 内的旧 <v>/<is> 换成新缓存值，保留 <f> 与样式属性 s=。
func rewriteCachedValue(tag string, v calcValue) string {
	startEnd := strings.Index(tag, ">")
	if startEnd == -1 {
		return tag
	}
	open := tag[:startEnd]
	selfClose := strings.HasSuffix(strings.TrimSpace(open), "/")
	inner := ""
	if !selfClose {
		if i := strings.LastIndex(tag, "</c>"); i >= startEnd {
			inner = tag[startEnd+1 : i]
		}
	}
	// 保留公式定义（含数组公式的 t/ref 属性）
	fTag := ""
	if m := calcFormulaRe.FindString(inner); m != "" {
		fTag = m
	}
	var val string
	var tAttr string
	switch v.kind {
	case 'n':
		if math.IsNaN(v.num) || math.IsInf(v.num, 0) {
			return tag // 非有限数值不写回，保留原缓存
		}
		val = strconv.FormatFloat(v.num, 'f', -1, 64)
	case 's':
		val = safeText(v.str)
		tAttr = "str"
	case 'b':
		if v.num != 0 {
			val = "1"
		} else {
			val = "0"
		}
		tAttr = "b"
	case 'e':
		val = safeText(v.str)
		tAttr = "e"
	default:
		return tag
	}
	// 重建 t 属性：数字/空结果去掉 t，其余设为对应类型
	open = regexp.MustCompile(`\s+t="[^"]*"`).ReplaceAllString(open, "")
	if tAttr != "" {
		open = strings.TrimSuffix(strings.TrimSpace(open), "/")
		open += ` t="` + tAttr + `"`
	}
	return open + ">" + fTag + "<v>" + val + "</v></c>"
}

// Recalculate 对 filename 中所有工作表的公式做一次重算并写回缓存值。
func Recalculate(filename string) (*RecalcReport, error) {
	fm, err := readZipToMap(filename)
	if err != nil {
		return nil, err
	}
	report, err := recalculateMap(fm)
	if err != nil {
		return nil, err
	}
	if report.Rewritten > 0 {
		if err := writeMapToZip(filename, fm); err != nil {
			return nil, err
		}
	}
	return report, nil
}

// Recalculate 对已打开的工作簿做重算（调用 Save 才落盘）。
func (b *Book) Recalculate() (*RecalcReport, error) {
	return recalculateMap(b.fileMap)
}

func recalculateMap(fm map[string][]byte) (*RecalcReport, error) {
	report := &RecalcReport{
		Unsupported: map[string]int{}, Errors: map[string]string{},
	}
	c, err := newCalcContext(fm, report)
	if err != nil {
		return nil, err
	}
	for part, cells := range c.cells {
		sheet := c.parts[part]
		for ref, cell := range cells {
			if !cell.hasF {
				continue
			}
			report.Formulas++
			c.valueAt(sheet, ref)
		}
	}
	for part, results := range c.results {
		ws := string(fm[part])
		for ref, v := range results {
			cell := c.cells[part][ref]
			if cell == nil {
				continue
			}
			newTag := rewriteCachedValue(cell.xml, v)
			if newTag == cell.xml {
				continue
			}
			ws = strings.Replace(ws, cell.xml, newTag, 1)
			report.Rewritten++
		}
		fm[part] = []byte(ws)
	}
	return report, nil
}

// RecalculateSheet 只重算 sheetRef 指定的工作表（其余表完全不动）。
func RecalculateSheet(filename, sheetRef string) (*RecalcReport, error) {
	b, err := Open(filename)
	if err != nil {
		return nil, err
	}
	report, err := recalculateSheetMap(b.fileMap, sheetRef)
	if err != nil {
		return nil, err
	}
	if report.Rewritten > 0 {
		if err := b.Save(); err != nil {
			return nil, err
		}
	}
	return report, nil
}

func recalculateSheetMap(fm map[string][]byte, sheetRef string) (*RecalcReport, error) {
	wb := &Workbook{}
	if err := getXMLFromMap(fm, "xl/workbook.xml", wb); err != nil {
		return nil, err
	}
	file, name, _, _, err := locateSheetInMap(fm, wb, sheetRef)
	if err != nil {
		return nil, err
	}
	report := &RecalcReport{Unsupported: map[string]int{}, Errors: map[string]string{}}
	c, err := newCalcContext(fm, report)
	if err != nil {
		return nil, err
	}
	cells := c.cells[file]
	for ref, cell := range cells {
		if cell.hasF {
			report.Formulas++
			c.valueAt(name, ref)
		}
	}
	results := c.results[file]
	ws := string(fm[file])
	for ref, v := range results {
		cell := cells[ref]
		if cell == nil {
			continue
		}
		newTag := rewriteCachedValue(cell.xml, v)
		if newTag != cell.xml {
			ws = strings.Replace(ws, cell.xml, newTag, 1)
			report.Rewritten++
		}
	}
	if report.Rewritten > 0 {
		fm[file] = []byte(ws)
	}
	return report, nil
}

// String 给出便于日志/CLI 展示的一行摘要。
func (r *RecalcReport) String() string {
	return fmt.Sprintf("公式 %d，写回 %d，保留 %d，不支持函数 %d 种，循环引用 %d",
		r.Formulas, r.Rewritten, r.Skipped, len(r.Unsupported), len(r.Circular))
}
