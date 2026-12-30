package sheetcore

// 图表工作表（Chartsheet）创建。
//
// OOXML 中 chartsheet 不是 worksheet：它由 workbook.xml.rels 里关系 Type 区分，
// <sheet> 元素本身**没有** type 属性（CT_Sheet 只有 name / sheetId / state / r:id）。
// 部件链：
//
//	workbook.xml --r:id--> xl/chartsheets/sheetN.xml (CT_Chartsheet)
//	chartsheet   --r:id--> xl/drawings/drawingN.xml
//	drawing      --r:id--> xl/charts/chartN.xml
//
// chart XML 与 drawing 生成复用 chart_create.go 的 buildChartXML / 锚点设施，
// 因此图表的高级特性（组合图、双轴、趋势线、数据表）在 chartsheet 上同样可用。

import (
	"fmt"
	"path"
	"strconv"
	"strings"
)

const (
	chartsheetRelType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet"
	ctChartsheet      = "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"
	ctChart           = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
	ctDrawing         = "application/vnd.openxmlformats-officedocument.drawing+xml"
)

// AddChartsheet 在 filename 中新建一个图表工作表，并用 opts 生成其中的图表。
// 这是文件级便捷 API；对象式入口为 (*Book).AddChartsheet。
func AddChartsheet(filename, name string, opts ChartOptions) error {
	b, err := Open(filename)
	if err != nil {
		return err
	}
	_, err = b.AddChartsheet(name, opts)
	if err != nil {
		return err
	}
	return b.Save()
}

// AddChartsheet 新建一个图表工作表，返回其最终名称（同名时自动避让）。
func (b *Book) AddChartsheet(name string, opts ChartOptions) (string, error) {
	if err := validateSheetName(name); err != nil {
		return "", err
	}
	if err := validateChartOptions(&opts); err != nil {
		return "", err
	}
	return b.addChartsheetInMap(name, opts)
}

func (b *Book) addChartsheetInMap(name string, opts ChartOptions) (string, error) {
	fm := b.fileMap
	wb := &Workbook{}
	if err := getXMLFromMap(fm, "xl/workbook.xml", wb); err != nil {
		return "", err
	}
	// 与 newSheetInMap 一致的同名避让策略
	finalName := name
	for {
		conflict := false
		for _, s := range wb.Sheets.Sheet {
			if s.Name == finalName {
				conflict = true
				break
			}
		}
		if !conflict {
			break
		}
		finalName += "_new"
	}

	// 1) chart 部件
	chartPath := fmt.Sprintf("xl/charts/chart%d.xml",
		nextFreeNumber(fm, "xl/charts/chart", ".xml"))
	fm[chartPath] = []byte(buildChartXML(opts))
	fm["[Content_Types].xml"] = insertOverrideInContentTypes(fm["[Content_Types].xml"],
		"/"+chartPath, ctChart)

	// 2) drawing 部件（chartsheet 用 absoluteAnchor 全幅铺满）
	drawingPath := fmt.Sprintf("xl/drawings/drawing%d.xml",
		nextFreeNumber(fm, "xl/drawings/drawing", ".xml"))
	fm[drawingPath] = []byte(buildChartsheetDrawing(opts.Width, opts.Height))
	fm["[Content_Types].xml"] = insertOverrideInContentTypes(fm["[Content_Types].xml"],
		"/"+drawingPath, ctDrawing)

	// 3) drawing -> chart
	drawingRelsPath := path.Join(path.Dir(drawingPath), "_rels", path.Base(drawingPath)+".rels")
	fm[drawingRelsPath] = serializeRelationships(&Relationships{
		XMLName: xmlNameRelationships(),
		Relationship: []Relationship{{
			ID:     "rId1",
			Type:   "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
			Target: "/" + chartPath,
		}},
	})

	// 4) chartsheet 部件 + 指向 drawing 的关系
	csPath := fmt.Sprintf("xl/chartsheets/sheet%d.xml",
		nextFreeNumber(fm, "xl/chartsheets/sheet", ".xml"))
	fm[csPath] = []byte(buildChartsheetXML())
	fm["[Content_Types].xml"] = insertOverrideInContentTypes(fm["[Content_Types].xml"],
		"/"+csPath, ctChartsheet)
	csRelsPath := path.Join(path.Dir(csPath), "_rels", path.Base(csPath)+".rels")
	fm[csRelsPath] = serializeRelationships(&Relationships{
		XMLName: xmlNameRelationships(),
		Relationship: []Relationship{{
			ID:     "rId1",
			Type:   "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
			Target: "/" + drawingPath,
		}},
	})

	// 5) workbook.xml.rels + workbook.xml + sheetId
	rels := &Relationships{}
	if err := getXMLFromMap(fm, "xl/_rels/workbook.xml.rels", rels); err != nil {
		return "", err
	}
	rid := fmt.Sprintf("rId%d", getMaxRId(rels)+1)
	fm["xl/_rels/workbook.xml.rels"] = insertRelationshipInRels(
		fm["xl/_rels/workbook.xml.rels"], rid, chartsheetRelType,
		strings.TrimPrefix(csPath, "xl/"))
	fm["xl/workbook.xml"] = insertSheetInWorkbookXML(
		fm["xl/workbook.xml"], finalName, getMaxSheetID(wb)+1, rid)

	return finalName, nil
}

func buildChartsheetXML() string {
	return xmlDecl +
		`<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ` +
		`xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
		`<sheetViews><sheetView workbookViewId="0" zoomToFit="1"/></sheetViews>` +
		`<drawing r:id="rId1"/></chartsheet>`
}

// buildChartsheetDrawing 生成全幅 absoluteAnchor 的图表 graphicFrame。
// 坐标单位为 EMU（1 px = 9525 EMU），与 Excel 默认 chartsheet 布局一致。
func buildChartsheetDrawing(width, height int) string {
	cx := strconv.Itoa(width * 9525)
	cy := strconv.Itoa(height * 9525)
	return xmlDecl +
		`<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ` +
		`xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
		`xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
		`<xdr:absoluteAnchor>` +
		`<xdr:pos x="0" y="0"/><xdr:ext cx="` + cx + `" cy="` + cy + `"/>` +
		`<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>` +
		`<xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/>` +
		`</xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/>` +
		`<a:ext cx="` + cx + `" cy="` + cy + `"/></xdr:xfrm>` +
		`<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
		`<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ` +
		`xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>` +
		`</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/>` +
		`</xdr:absoluteAnchor></xdr:wsDr>`
}

// IsChartsheet 判断 sheetRef（名称或 1 基索引）是否为图表工作表。
func IsChartsheet(filename, sheetRef string) (bool, error) {
	fileMap, err := readZipToMap(filename)
	if err != nil {
		return false, err
	}
	return isChartsheetInMap(fileMap, sheetRef)
}

func isChartsheetInMap(fileMap map[string][]byte, sheetRef string) (bool, error) {
	wb := &Workbook{}
	if err := getXMLFromMap(fileMap, "xl/workbook.xml", wb); err != nil {
		return false, err
	}
	if len(wb.Sheets.Sheet) == 0 {
		return false, fmt.Errorf("工作簿中没有工作表")
	}
	idx := -1
	if n, e := strconv.Atoi(sheetRef); e == nil {
		if n >= 1 && n <= len(wb.Sheets.Sheet) {
			idx = n - 1
		} else {
			return false, fmt.Errorf("工作表索引 %d 超出范围 (1-%d)", n, len(wb.Sheets.Sheet))
		}
	} else {
		for i, s := range wb.Sheets.Sheet {
			if s.Name == sheetRef {
				idx = i
				break
			}
		}
		if idx == -1 {
			return false, fmt.Errorf("找不到名称为 %q 的工作表", sheetRef)
		}
	}
	rels := &Relationships{}
	if err := getXMLFromMap(fileMap, "xl/_rels/workbook.xml.rels", rels); err != nil {
		return false, err
	}
	for _, r := range rels.Relationship {
		if r.ID == wb.Sheets.Sheet[idx].RID {
			return r.Type == chartsheetRelType, nil
		}
	}
	return false, nil
}
