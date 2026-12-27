package sheetcore

import (
	"encoding/xml"
	"path/filepath"
	"regexp"
	"strings"
	"testing"
)

// 本文件覆盖 2026-12-27 审计中修复的 Go 版同源缺陷（G1/G2/G3）与新增 API。
// 断言落在生成的 OOXML 结构上，而非仅校验高层返回值。

func newBlank(t *testing.T) string {
	t.Helper()
	p := filepath.Join(t.TempDir(), "wb.xlsx")
	if err := Create2(p); err != nil {
		t.Fatal(err)
	}
	return p
}

func assertWellFormedXML(t *testing.T, name, s string) {
	t.Helper()
	d := xml.NewDecoder(strings.NewReader(s))
	for {
		_, err := d.Token()
		if err != nil {
			if err.Error() == "EOF" {
				return
			}
			t.Fatalf("部件 %s 不是良构 XML: %v", name, err)
		}
	}
}

// G1: 跨界列定义插入时扩 hi、删除时切分并合并相邻同属性段。
func TestShiftColDefsCrossPivotRegression(t *testing.T) {
	p := newBlank(t)
	if err := SetColWidthRange(p, "Sheet1", 1, 10, 20); err != nil {
		t.Fatal(err)
	}
	if err := InsertCols(p, "Sheet1", 5, 2); err != nil {
		t.Fatal(err)
	}
	got := extractCols(readZipPart(t, p, "xl/worksheets/sheet1.xml"))
	if !strings.Contains(got, `min="1"`) || !strings.Contains(got, `max="12"`) {
		t.Fatalf("插入后跨界列定义应扩为 1-12，得到 %s", got)
	}
	if err := RemoveCols(p, "Sheet1", 5, 2); err != nil {
		t.Fatal(err)
	}
	got = extractCols(readZipPart(t, p, "xl/worksheets/sheet1.xml"))
	cols := regexp.MustCompile(`min="(\d+)"[^>]*max="(\d+)"`).FindAllStringSubmatch(got, -1)
	if len(cols) != 1 || cols[0][1] != "1" || cols[0][2] != "10" {
		t.Fatalf("删除后应合并回单个 1-10 定义，得到 %s", got)
	}
	assertWellFormedXML(t, "sheet1.xml", readZipPart(t, p, "xl/worksheets/sheet1.xml"))
}

// G2: 散点/气泡图必须使用 xVal/yVal，气泡图还需 bubbleSize。
func TestScatterBubbleChartSeriesRegression(t *testing.T) {
	p := newBlank(t)
	if err := AddChart(p, "Sheet1", ChartOptions{
		Type: ChartScatter, Anchor: "E2",
		Series: []ChartSeries{{Name: "S", Categories: "Sheet1!$A$2:$A$4", Values: "Sheet1!$B$2:$B$4"}},
	}); err != nil {
		t.Fatal(err)
	}
	chart := readZipPart(t, p, "xl/charts/chart1.xml")
	if chart == "" {
		t.Fatal("未生成 chart1.xml")
	}
	for _, want := range []string{"<c:xVal>", "<c:yVal>"} {
		if !strings.Contains(chart, want) {
			t.Fatalf("散点图缺少 %s", want)
		}
	}
	if strings.Contains(chart, "<c:cat>") {
		t.Fatal("散点图不应使用分类图的 <c:cat>")
	}
	assertWellFormedXML(t, "chart1.xml", chart)

	p2 := newBlank(t)
	if err := AddChart(p2, "Sheet1", ChartOptions{
		Type: ChartBubble,
		Series: []ChartSeries{{Name: "S", Categories: "Sheet1!$A$2:$A$4",
			Values: "Sheet1!$B$2:$B$4", BubbleSize: "Sheet1!$C$2:$C$4"}},
	}); err != nil {
		t.Fatal(err)
	}
	bubble := readZipPart(t, p2, "xl/charts/chart1.xml")
	for _, want := range []string{"<c:xVal>", "<c:yVal>", "<c:bubbleSize>"} {
		if !strings.Contains(bubble, want) {
			t.Fatalf("气泡图缺少 %s", want)
		}
	}
	assertWellFormedXML(t, "chart1.xml", bubble)
}

// G3: 公式缓存值按结果推断 t，数值结果不得标 t="str"。
func TestFormulaTypeFollowsResultRegression(t *testing.T) {
	p := newBlank(t)
	if err := SetCellFormula(p, "Sheet1", "A1", "1+2", "3"); err != nil {
		t.Fatal(err)
	}
	if err := SetCellFormula(p, "Sheet1", "A2", `"x"&"y"`, "xy"); err != nil {
		t.Fatal(err)
	}
	ws := readZipPart(t, p, "xl/worksheets/sheet1.xml")
	if !regexp.MustCompile(`<c r="A1"[^>]*><f>1\+2</f><v>3</v></c>`).MatchString(ws) {
		t.Fatalf("数值公式缓存被错误标注类型: %s", ws)
	}
	if !regexp.MustCompile(`<c r="A2"[^>]*t="str"`).MatchString(ws) {
		t.Fatalf("文本公式缓存应标 t=\"str\": %s", ws)
	}
	assertWellFormedXML(t, "sheet1.xml", ws)
}

// 新增 API: SetSheetData 以 A1 为左上角整块写入，是 GetSheetData 的写入端。
func TestSetSheetDataRegression(t *testing.T) {
	p := newBlank(t)
	if err := SetSheetData(p, "Sheet1", [][]interface{}{{1, 2, 3}, {"a", "b", "c"}}); err != nil {
		t.Fatal(err)
	}
	got, err := GetSheetData(p, "Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	if len(got) != 2 || len(got[0]) != 3 || got[0][0] != 1 || got[0][2] != 3 || got[1][0] != "a" || got[1][2] != "c" {
		t.Fatalf("SetSheetData/GetSheetData 不对称: %#v", got)
	}
	assertWellFormedXML(t, "sheet1.xml", readZipPart(t, p, "xl/worksheets/sheet1.xml"))
}

// GetSheetData 返回类型化矩阵（nil/bool/int/float64/string），与 Python get_sheet_data 一致；
// GetRows 仍返回字符串矩阵。
func TestGetSheetDataTypedParity(t *testing.T) {
	p := newBlank(t)
	if err := SetSheetData(p, "Sheet1", [][]interface{}{
		{1, 2.5, "文本", true, nil},
		{"=A1+1", "=A1&\"x\"", nil, false, 7},
	}); err != nil {
		t.Fatal(err)
	}
	got, err := GetSheetData(p, "Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	want := [][]interface{}{
		{1, 2.5, "文本", true, nil},
		{"=A1+1", "=A1&\"x\"", nil, false, 7},
	}
	if len(got) != len(want) || len(got[0]) != 5 || len(got[1]) != 5 {
		t.Fatalf("行列形状不符: %#v", got)
	}
	for r := range want {
		for c := range want[r] {
			if got[r][c] != want[r][c] {
				t.Fatalf("(%d,%d) 类型化值不符: got %#v (%T), want %#v (%T)",
					r, c, got[r][c], got[r][c], want[r][c], want[r][c])
			}
		}
	}
	// GetRows 保持字符串矩阵语义
	rows, err := GetRows(p, "Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	if rows[0][0] != "1" || rows[0][1] != "2.5" || rows[0][3] != "TRUE" || rows[0][4] != "" {
		t.Fatalf("GetRows 应保持字符串矩阵: %#v", rows[0])
	}
	assertWellFormedXML(t, "sheet1.xml", readZipPart(t, p, "xl/worksheets/sheet1.xml"))
}
