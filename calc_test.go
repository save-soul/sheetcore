package sheetcore

import (
	"strings"
	"testing"
)

func TestRecalculateBasic(t *testing.T) {
	p := newBlank(t)
	b, err := Open(p)
	if err != nil {
		t.Fatal(err)
	}
	s, err := b.MustSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	_ = s.SetCellValue("A1", 10)
	_ = s.SetCellValue("A2", 20)
	_ = s.SetCellValue("A3", 30)
	_ = s.SetCellValue("B1", "hello")
	// 公式（无缓存值）
	if err := s.SetCellFormula("C1", "SUM(A1:A3)", ""); err != nil {
		t.Fatal(err)
	}
	if err := s.SetCellFormula("C2", "AVERAGE(A1:A3)*2", ""); err != nil {
		t.Fatal(err)
	}
	if err := s.SetCellFormula("C3", `IF(SUM(A1:A3)>50,"ok","no")`, ""); err != nil {
		t.Fatal(err)
	}
	if err := s.SetCellFormula("C4", `B1&"-"&ROUND(PI(),2)`, ""); err != nil {
		t.Fatal(err)
	}
	if err := s.SetCellFormula("C5", "A1/0", ""); err != nil {
		t.Fatal(err)
	}
	if err := s.SetCellFormula("C6", "UNKNOWNFN(A1)", ""); err != nil {
		t.Fatal(err)
	}
	if err := b.Save(); err != nil {
		t.Fatal(err)
	}
	report, err := Recalculate(p)
	if err != nil {
		t.Fatal(err)
	}
	if report.Formulas != 6 {
		t.Fatalf("应扫描 6 个公式，得到 %d", report.Formulas)
	}
	if report.Unsupported["UNKNOWNFN"] != 1 {
		t.Fatalf("不支持函数应被统计，得到 %v", report.Unsupported)
	}
	// 用类型化读取验证缓存值
	rows, err := GetSheetData(p, "Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	get := func(ref string) interface{} {
		col := int(ref[0] - 'A')
		row := int(ref[1] - '1')
		if row < len(rows) && col < len(rows[row]) {
			return rows[row][col]
		}
		return nil
	}
	for ref, want := range map[string]interface{}{
		"C1": 60, "C2": 40, "C3": "ok",
		"C4": "hello-3.14", "C5": "#DIV/0!",
	} {
		got := get(ref)
		if got != want {
			t.Errorf("%s = %v (%T)，期望 %v (%T)", ref, got, got, want, want)
		}
	}
	// 不支持函数必须保留原缓存（此处原本无缓存，应为 "="+公式 文本）
	if got := get("C6"); got != "=UNKNOWNFN(A1)" {
		t.Errorf("不支持函数不应覆盖缓存，得到 %v", got)
	}
	// 结构：文本结果 t="str"，数值无 t
	ws := readZipPart(t, p, "xl/worksheets/sheet1.xml")
	assertWellFormedXML(t, "sheet1.xml", ws)
	if !strings.Contains(ws, `t="str"><f>IF(`) ||
		!strings.Contains(ws, `<v>ok</v>`) {
		t.Fatal("公式缓存写回后应保留 <f> 且设置 t=\"str\"")
	}
	if !strings.Contains(ws, `<f>SUM(A1:A3)</f><v>60</v>`) {
		t.Fatal("数值缓存应写为 <v>60</v> 且不带 t 属性")
	}
}

func TestRecalculateCrossSheetAndCircular(t *testing.T) {
	p := newBlank(t)
	if _, err := NewSheet(p, "Data"); err != nil {
		t.Fatal(err)
	}
	if err := SetCellValue(p, "Data", "A1", 7); err != nil {
		t.Fatal(err)
	}
	if err := SetCellFormula(p, "Sheet1", "A1", "Data!A1*3", ""); err != nil {
		t.Fatal(err)
	}
	if err := SetCellFormula(p, "Sheet1", "A2", "A1+1", ""); err != nil {
		t.Fatal(err)
	}
	// 循环引用
	if err := SetCellFormula(p, "Sheet1", "B1", "B2+1", ""); err != nil {
		t.Fatal(err)
	}
	if err := SetCellFormula(p, "Sheet1", "B2", "B1+1", ""); err != nil {
		t.Fatal(err)
	}
	report, err := Recalculate(p)
	if err != nil {
		t.Fatal(err)
	}
	rows, err := GetSheetData(p, "Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	if rows[0][0] != 21 || rows[1][0] != 22 {
		t.Fatalf("跨表引用/依赖链计算错误: %v", rows)
	}
	if len(report.Circular) == 0 {
		t.Fatal("应检测到循环引用")
	}
	if !strings.Contains(readZipPart(t, p, "xl/worksheets/sheet1.xml"), "<f>B2+1</f>") {
		t.Fatal("循环引用不得删除公式定义")
	}
}

func TestRecalculateSheetScoped(t *testing.T) {
	p := newBlank(t)
	if _, err := NewSheet(p, "Other"); err != nil {
		t.Fatal(err)
	}
	if err := SetCellFormula(p, "Sheet1", "A1", "1+1", ""); err != nil {
		t.Fatal(err)
	}
	if err := SetCellFormula(p, "Other", "A1", "2+2", ""); err != nil {
		t.Fatal(err)
	}
	before := readZipPart(t, p, "xl/worksheets/sheet2.xml")
	report, err := RecalculateSheet(p, "Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	if report.Rewritten != 1 {
		t.Fatalf("应只写回 1 格，得到 %d", report.Rewritten)
	}
	if got := readZipPart(t, p, "xl/worksheets/sheet2.xml"); got != before {
		t.Fatal("RecalculateSheet 不应改动其他工作表")
	}
}

func TestCalcExprParser(t *testing.T) {
	cases := []string{
		"1+2*3", "SUM(A1:B3)", `IF(A1>0,"yes","no")`,
		"Sheet1!$A$1+'My Sheet'!B2", "(1+2)^2", "A1&\"x\"", "-5%",
		"COUNTIF(A1:A10,\">5\")", "1<=2",
	}
	for _, src := range cases {
		if _, err := parseCalcExpr(src); err != nil {
			t.Errorf("解析 %q 失败: %v", src, err)
		}
	}
}
