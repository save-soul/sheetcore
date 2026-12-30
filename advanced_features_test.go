package sheetcore

import (
	"regexp"
	"strings"
	"testing"
)

// 本文件覆盖新增的高级能力：图表高级特性、图表工作表、公式重算、
// 数据透视表、DEVMODE 合成与图表 SVG 导出。断言落在生成的 OOXML 结构上。

func findPart(t *testing.T, p, prefix string) (string, string) {
	t.Helper()
	fm, err := readZipToMap(p)
	if err != nil {
		t.Fatal(err)
	}
	for name, data := range fm {
		if strings.HasPrefix(name, prefix) {
			return name, string(data)
		}
	}
	t.Fatalf("找不到 %s* 部件", prefix)
	return "", ""
}

func TestAdvancedChartFeatures(t *testing.T) {
	p := newBlank(t)
	err := AddChart(p, "Sheet1", ChartOptions{
		Type:      ChartBar,
		Title:     "组合图",
		DataTable: true,
		Plots: []ChartPlot{
			{Type: ChartBar, Series: []ChartSeries{
				{Name: "产值", Values: "Sheet1!$B$2:$B$7",
					Trendline: &TrendlineOptions{Type: "linear", DispEquation: true, DispRSqr: true}},
			}},
			{Type: ChartLine, Secondary: true, Series: []ChartSeries{
				{Name: "增长率", Values: "Sheet1!$C$2:$C$7"},
			}},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	_, chart := findPart(t, p, "xl/charts/chart")
	assertWellFormedXML(t, "chart1.xml", chart)
	for _, want := range []string{
		"<c:barChart>", "<c:lineChart>", "<c:trendlineType val=\"linear\"/>",
		"<c:dispEq val=\"1\"/>", "<c:dispRSqr val=\"1\"/>",
		"<c:dTable>", `<c:axId val="1"/>`, `<c:axId val="3"/>`,
		`<c:axPos val="r"/>`, `<c:crosses val="max"/>`,
	} {
		if !strings.Contains(chart, want) {
			t.Fatalf("图表缺少 %q", want)
		}
	}
	// CT_Trendline 必须早于 cat/val
	if strings.Index(chart, "<c:trendline>") > strings.Index(chart, "<c:val>") {
		t.Fatal("trendline 必须位于 cat/val 之前")
	}
	// 显式 Plots 时每个组独立编号
	if strings.Count(chart, "<c:idx val=") != 2 {
		t.Fatal("两个图表组应各有自己的系列编号")
	}
}

func TestSecondaryAxisFromSeries(t *testing.T) {
	p := newBlank(t)
	if err := AddChart(p, "Sheet1", ChartOptions{
		Type: ChartLine,
		Series: []ChartSeries{
			{Name: "A", Values: "Sheet1!$B$2:$B$7"},
			{Name: "B", Values: "Sheet1!$C$2:$C$7", Secondary: true},
		},
	}); err != nil {
		t.Fatal(err)
	}
	_, chart := findPart(t, p, "xl/charts/chart")
	assertWellFormedXML(t, "chart1.xml", chart)
	if strings.Count(chart, "<c:lineChart>") != 2 {
		t.Fatal("Secondary 系列应自动拆成第二个图表组")
	}
	if !strings.Contains(chart, `<c:axId val="4"/>`) {
		t.Fatal("缺少次数值轴 axId=4")
	}
}

func TestInvalidTrendlineRejected(t *testing.T) {
	p := newBlank(t)
	err := AddChart(p, "Sheet1", ChartOptions{
		Series: []ChartSeries{{Name: "A", Values: "Sheet1!$B$2:$B$7",
			Trendline: &TrendlineOptions{Type: "magic"}}},
	})
	if err == nil || !strings.Contains(err.Error(), "趋势线") {
		t.Fatalf("非法趋势线应被拒绝，得到 %v", err)
	}
}

func TestChartsheetCreation(t *testing.T) {
	p := newBlank(t)
	name, err := func() (string, error) {
		b, e := Open(p)
		if e != nil {
			return "", e
		}
		n, e := b.AddChartsheet("销售图表", ChartOptions{
			Type: ChartBar, Title: "全幅图表",
			Series: []ChartSeries{{Name: "产值", Values: "Sheet1!$B$2:$B$7"}},
		})
		if e != nil {
			return "", e
		}
		return n, b.Save()
	}()
	if err != nil {
		t.Fatal(err)
	}
	if name != "销售图表" {
		t.Fatalf("返回名称异常: %q", name)
	}
	csPath, cs := findPart(t, p, "xl/chartsheets/sheet")
	assertWellFormedXML(t, csPath, cs)
	if !strings.Contains(cs, `<drawing r:id="rId1"/>`) {
		t.Fatal("chartsheet 缺少 drawing 引用")
	}
	fm, err := readZipToMap(p)
	if err != nil {
		t.Fatal(err)
	}
	wbRels := string(fm["xl/_rels/workbook.xml.rels"])
	if !strings.Contains(wbRels, chartsheetRelType) {
		t.Fatal("workbook.xml.rels 缺少 chartsheet 关系类型")
	}
	ct := string(fm["[Content_Types].xml"])
	if !strings.Contains(ct, ctChartsheet) {
		t.Fatal("[Content_Types].xml 缺少 chartsheet Override")
	}
	// <sheet> 不应带 type 属性（CT_Sheet 无此属性）
	if strings.Contains(string(fm["xl/workbook.xml"]), `type="chartsheet"`) {
		t.Fatal("CT_Sheet 没有 type 属性，不能写入")
	}
	ok, err := IsChartsheet(p, "销售图表")
	if err != nil || !ok {
		t.Fatalf("IsChartsheet 应为 true，得到 %v / %v", ok, err)
	}
	ok, err = IsChartsheet(p, "Sheet1")
	if err != nil || ok {
		t.Fatalf("普通表应为 false，得到 %v / %v", ok, err)
	}
	// 普通工作表操作必须拒绝 chartsheet，且给出明确提示
	b, err := Open(p)
	if err != nil {
		t.Fatal(err)
	}
	if _, err := b.Sheet("销售图表"); err == nil {
		t.Fatal("对 chartsheet 调用 Sheet 应报错")
	} else if !strings.Contains(err.Error(), "图表工作表") {
		t.Fatalf("错误信息应指明 chartsheet，得到 %v", err)
	}
	for _, part := range []string{"xl/charts/chart", "xl/drawings/drawing"} {
		_, data := findPart(t, p, part)
		assertWellFormedXML(t, part, data)
	}
}

func TestPivotTableCreateReadAndCopy(t *testing.T) {
	p := newBlank(t)
	if err := SetRange(p, "Sheet1", "A1:C4", [][]interface{}{
		{"地区", "月份", "金额"},
		{"华东", "1月", 100},
		{"华东", "2月", 200},
		{"华南", "1月", 50},
	}); err != nil {
		t.Fatal(err)
	}
	if err := AddPivotTable(p, PivotOptions{
		SourceSheet: "Sheet1", SourceRef: "A1:C4", DestRef: "E1",
		RowFields: []string{"地区"}, DataFields: []string{"金额"},
	}); err != nil {
		t.Fatal(err)
	}
	infos, err := GetPivotTables(p)
	if err != nil {
		t.Fatal(err)
	}
	if len(infos) != 1 {
		t.Fatalf("应有 1 个透视表，得到 %d", len(infos))
	}
	info := infos[0]
	if info.Location != "E1" || info.CacheID != 1 || info.Sheet != "Sheet1" {
		t.Fatalf("透视表信息异常: %+v", info)
	}
	if len(info.RowFields) != 1 || info.RowFields[0] != "地区" {
		t.Fatalf("行字段应为 地区，得到 %v", info.RowFields)
	}
	if len(info.DataFields) != 1 || info.DataFields[0].Field != "金额" || info.DataFields[0].Subtotal != "sum" {
		t.Fatalf("值字段解析异常: %+v", info.DataFields)
	}
	fm, err := readZipToMap(p)
	if err != nil {
		t.Fatal(err)
	}
	for _, part := range []string{"xl/pivotTables/pivotTable1.xml",
		"xl/pivotCache/pivotCacheDefinition1.xml", "xl/pivotCache/pivotCacheRecords1.xml"} {
		if _, ok := fm[part]; !ok {
			t.Fatalf("缺少部件 %s", part)
		}
		assertWellFormedXML(t, part, string(fm[part]))
	}
	ct := string(fm["[Content_Types].xml"])
	for _, want := range []string{ctPivotTable, ctPivotCacheDef, ctPivotCacheRecords} {
		if !strings.Contains(ct, want) {
			t.Fatalf("Content_Types 缺少 %s", want)
		}
	}
	wb := string(fm["xl/workbook.xml"])
	if !strings.Contains(wb, `<pivotCache cacheId="1"`) {
		t.Fatal("workbook.xml 缺少 pivotCaches 注册")
	}

	// 复制含透视表的工作表：cacheId 必须重新分配且两边都注册
	b, err := Open(p)
	if err != nil {
		t.Fatal(err)
	}
	if _, err := b.CopySheet("Sheet1", "副本"); err != nil {
		t.Fatal(err)
	}
	if err := b.Save(); err != nil {
		t.Fatal(err)
	}
	fm2, err := readZipToMap(p)
	if err != nil {
		t.Fatal(err)
	}
	ids := regexp.MustCompile(`<pivotCache\b[^>]*cacheId="(\d+)"`).FindAllStringSubmatch(
		string(fm2["xl/workbook.xml"]), -1)
	if len(ids) != 2 || ids[0][1] == ids[1][1] {
		t.Fatalf("复制后 cacheId 应唯一且注册 2 项，得到 %v", ids)
	}
	ptCount := 0
	for k := range fm2 {
		if strings.HasPrefix(k, "xl/pivotTables/pivotTable") && strings.HasSuffix(k, ".xml") {
			ptCount++
			assertWellFormedXML(t, k, string(fm2[k]))
		}
	}
	if ptCount != 2 {
		t.Fatalf("应有两个 pivotTable 部件，得到 %d", ptCount)
	}
}

func TestChartSVGExport(t *testing.T) {
	p := newBlank(t)
	if err := SetRange(p, "Sheet1", "A1:B4", [][]interface{}{
		{"月份", "数值"}, {"1月", 10}, {"2月", 20}, {"3月", 30},
	}); err != nil {
		t.Fatal(err)
	}
	if err := AddChart(p, "Sheet1", ChartOptions{
		Type: ChartBar, Title: "月度",
		Series: []ChartSeries{{Name: "数值", Categories: "Sheet1!$A$2:$A$4",
			Values: "Sheet1!$B$2:$B$4"}},
	}); err != nil {
		t.Fatal(err)
	}
	parts, err := ChartParts(p)
	if err != nil {
		t.Fatal(err)
	}
	if len(parts) != 1 {
		t.Fatalf("应有 1 个图表，得到 %v", parts)
	}
	svg, err := ExportChartSVG(p, 1, SVGRenderOptions{})
	if err != nil {
		t.Fatal(err)
	}
	assertWellFormedXML(t, "chart.svg", svg)
	for _, want := range []string{"<svg", "<rect", "月度", "数值", "1月"} {
		if !strings.Contains(svg, want) {
			t.Fatalf("SVG 缺少 %q", want)
		}
	}
	if strings.Count(svg, "<rect") < 5 {
		t.Fatal("柱状图应输出多个数据矩形")
	}
}

func TestNewPrinterSettings(t *testing.T) {
	data, err := NewPrinterSettings(PrinterOptions{
		DeviceName: "Test Printer", Orientation: 2, Copies: 3,
	})
	if err != nil {
		t.Fatal(err)
	}
	if len(data) != 4+devmodeWSize {
		t.Fatalf("blob 长度应为 %d，得到 %d", 4+devmodeWSize, len(data))
	}
	if int(uint32(data[0])|uint32(data[1])<<8|uint32(data[2])<<16|uint32(data[3])<<24) != devmodeWSize {
		t.Fatal("长度前缀应为 DEVMODEW 大小")
	}
	if int(uint16(data[4+68])|uint16(data[4+69])<<8) != devmodeWSize {
		t.Fatal("dmSize 应为 220")
	}
	p := newBlank(t)
	if err := CreatePrinterSettings(p, "Sheet1", PrinterOptions{}); err != nil {
		t.Fatal(err)
	}
	got, err := GetPrinterSettings(p, "Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	if len(got) != 4+devmodeWSize {
		t.Fatalf("挂载后读回长度异常: %d", len(got))
	}
	fm, err := readZipToMap(p)
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(string(fm["[Content_Types].xml"]), `Extension="bin"`) {
		t.Fatal("缺少 bin 的 Default 内容类型声明")
	}
	if !strings.Contains(readZipPart(t, p, "xl/worksheets/sheet1.xml"), `r:id=`) {
		t.Fatal("pageSetup 应带 r:id 指向 printerSettings")
	}
	if _, err := NewPrinterSettings(PrinterOptions{Orientation: 9}); err == nil {
		t.Fatal("非法方向应被拒绝")
	}
}
