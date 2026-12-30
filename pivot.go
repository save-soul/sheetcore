package sheetcore

// 数据透视表（PivotTable）支持。
//
// OOXML 透视表的部件链比普通部件长，且带**工作簿级唯一约束**：
//
//	worksheet --r:id--> xl/pivotTables/pivotTableN.xml
//	pivotTable --r:id--> xl/pivotCache/pivotCacheDefinitionN.xml
//	cacheDefinition --r:id--> xl/pivotCache/pivotCacheRecordsN.xml
//	workbook.xml <pivotCaches> --r:id--> cacheDefinition（cacheId 唯一）
//
// 本文件提供三层能力：
//  1. 保真搬运：复制/合并含透视表的工作表时重映射 cacheId、补 Content_Types；
//  2. 定义读取：GetPivotTables 读出行/列/数据/页字段与聚合方式；
//  3. 基础创建：AddPivotTable 生成完整的定义 + 缓存部件链（结果单元格仍由
//     Excel/WPS 打开时刷新，纯离线不合成透视结果）。

import (
	"fmt"
	"path"
	"regexp"
	"strconv"
	"strings"
)

const (
	ctPivotTable        = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"
	ctPivotCacheDef     = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"
	ctPivotCacheRecords = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"
	pivotTableRelType   = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable"
	pivotCacheDefRel    = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition"
	pivotCacheRecRel    = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords"
)

// PivotTableInfo 是透视表定义的可读摘要。
type PivotTableInfo struct {
	Name       string
	Part       string // xl/pivotTables/pivotTableN.xml
	Sheet      string // 所在工作表名
	Location   string // 位置区域（如 "E1:G8"）
	CacheID    int
	RowFields  []string
	ColFields  []string
	DataFields []PivotDataField
	PageFields []string
}

// PivotDataField 是一个值字段。
type PivotDataField struct {
	Name     string
	Field    string
	Subtotal string // sum / count / average / max / min
}

// PivotOptions 是创建基础透视表的选项。
type PivotOptions struct {
	// Name 透视表名称（工作簿级唯一，默认 "PivotTable1"）
	Name string
	// SourceSheet / SourceRef 源数据区域（含表头行）
	SourceSheet string
	SourceRef   string
	// DestSheet / DestRef 透视表放置位置（默认 DestSheet 的 "E1"）
	DestSheet string
	DestRef   string
	// RowFields / ColFields / DataFields / PageFields 为字段名（须与源数据首行一致）
	RowFields  []string
	ColFields  []string
	DataFields []string
	PageFields []string
	// Subtotal 值字段聚合方式，默认 "sum"
	Subtotal string
}

// ---------- 1) 搬运重映射 ----------

// remapPivotTablesForSheet 在复制/合并完成后，为 worksheet 上挂着的透视表
// 分配新的 cacheId 并补齐工作簿级注册与 Content_Types。幂等：已注册的跳过。
func remapPivotTablesForSheet(fm map[string][]byte, sheetPart string) {
	sheetRels := loadRels(fm, path.Join(path.Dir(sheetPart), "_rels", path.Base(sheetPart)+".rels"))
	if sheetRels == nil {
		return
	}
	for _, rel := range sheetRels.Relationship {
		if rel.Type != pivotTableRelType {
			continue
		}
		ptPart := resolveTarget(path.Dir(sheetPart), rel.Target)
		if !fileExistsInMap(fm, ptPart) {
			continue
		}
		registerPivotCache(fm, ptPart)
	}
}

// registerPivotCache 为单个 pivotTable 部件分配唯一 cacheId 并注册到 workbook.xml。
func registerPivotCache(fm map[string][]byte, ptPart string) {
	// 该 pivotTable 的 cacheDefinition 部件
	ptRels := loadRels(fm, path.Join(path.Dir(ptPart), "_rels", path.Base(ptPart)+".rels"))
	var cachePart string
	if ptRels != nil {
		for _, r := range ptRels.Relationship {
			if r.Type == pivotCacheDefRel {
				cachePart = resolveTarget(path.Dir(ptPart), r.Target)
				break
			}
		}
	}
	if cachePart == "" || !fileExistsInMap(fm, cachePart) {
		return
	}
	wbXML := string(fm["xl/workbook.xml"])
	// 已注册（r:id 指向同一个 cacheDefinition）则跳过，保证幂等
	rels := &Relationships{}
	_ = getXMLFromMap(fm, "xl/_rels/workbook.xml.rels", rels)
	relTarget := strings.TrimPrefix(cachePart, "xl/")
	for _, r := range rels.Relationship {
		if strings.TrimPrefix(resolveTarget("xl", r.Target), "xl/") == relTarget {
			if strings.Contains(wbXML, fmt.Sprintf(`r:id="%s"`, r.ID)) &&
				strings.Contains(wbXML, "<pivotCaches") {
				ensurePivotContentTypes(fm, ptPart, cachePart)
				return
			}
		}
	}
	newID := maxPivotCacheID(wbXML) + 1
	// 改写 pivotTable 的 cacheId 与 name
	pt := string(fm[ptPart])
	pt = regexp.MustCompile(`\s+cacheId="\d+"`).ReplaceAllString(pt, "")
	pt = regexp.MustCompile(`(<pivotTableDefinition\b)`).ReplaceAllString(pt,
		fmt.Sprintf(`${1} cacheId="%d"`, newID))
	if !strings.Contains(pt, `name=`) {
		pt = regexp.MustCompile(`(<pivotTableDefinition\b)`).ReplaceAllString(pt,
			`${1} name="`+safeText(path.Base(ptPart))+`"`)
	}
	fm[ptPart] = []byte(pt)

	// workbook.xml.rels + <pivotCaches>
	wbRels := &Relationships{}
	_ = getXMLFromMap(fm, "xl/_rels/workbook.xml.rels", wbRels)
	rid := fmt.Sprintf("rId%d", getMaxRId(wbRels)+1)
	fm["xl/_rels/workbook.xml.rels"] = insertRelationshipInRels(
		fm["xl/_rels/workbook.xml.rels"], rid, pivotCacheDefRel, relTarget)
	wbXML = string(fm["xl/workbook.xml"])
	entry := fmt.Sprintf(`<pivotCache cacheId="%d" r:id="%s"/>`, newID, rid)
	if strings.Contains(wbXML, "<pivotCaches>") {
		wbXML = strings.Replace(wbXML, "</pivotCaches>", entry+"</pivotCaches>", 1)
	} else if i := strings.LastIndex(wbXML, "</workbook>"); i >= 0 {
		wbXML = wbXML[:i] + "<pivotCaches>" + entry + "</pivotCaches>" + wbXML[i:]
	}
	fm["xl/workbook.xml"] = []byte(wbXML)
	ensurePivotContentTypes(fm, ptPart, cachePart)
}

func ensurePivotContentTypes(fm map[string][]byte, ptPart, cachePart string) {
	ct := fm["[Content_Types].xml"]
	ct = insertOverrideInContentTypes(ct, "/"+ptPart, ctPivotTable)
	ct = insertOverrideInContentTypes(ct, "/"+cachePart, ctPivotCacheDef)
	// cacheDefinition 的 rels 指向 records 部件
	if r := loadRels(fm, path.Join(path.Dir(cachePart), "_rels", path.Base(cachePart)+".rels")); r != nil {
		for _, rel := range r.Relationship {
			if rel.Type == pivotCacheRecRel {
				rp := resolveTarget(path.Dir(cachePart), rel.Target)
				if fileExistsInMap(fm, rp) {
					ct = insertOverrideInContentTypes(ct, "/"+rp, ctPivotCacheRecords)
				}
			}
		}
	}
	fm["[Content_Types].xml"] = ct
}

func maxPivotCacheID(wbXML string) int {
	mx := 0
	for _, m := range regexp.MustCompile(`<pivotCache\b[^>]*cacheId="(\d+)"`).FindAllStringSubmatch(wbXML, -1) {
		if n, err := strconv.Atoi(m[1]); err == nil && n > mx {
			mx = n
		}
	}
	return mx
}

// ---------- 2) 定义读取 ----------

var pivotDefAttrRe = regexp.MustCompile(`<pivotTableDefinition\b([^>]*)>`)
var pivotLocationRe = regexp.MustCompile(`<location\b[^>]*ref="([^"]*)"`)
var pivotFieldXRe = regexp.MustCompile(`<field\s+x="(\d+)"`)
var pivotDataFieldRe = regexp.MustCompile(`<dataField\b([^>]*)/>`)
var pivotCacheFieldsRe = regexp.MustCompile(`<cacheField\b[^>]*name="([^"]*)"`)

// Go regexp 不支持反向引用，故闭合标签用非捕获枚举。
var pivotBlockRe = regexp.MustCompile(`<(rowFields|colFields|pageFields)\b[^>]*>(.*?)</(?:rowFields|colFields|pageFields)>`)

// GetPivotTables 读取工作簿中所有透视表的定义摘要。
func GetPivotTables(filename string) ([]PivotTableInfo, error) {
	fm, err := readZipToMap(filename)
	if err != nil {
		return nil, err
	}
	return getPivotTablesInMap(fm)
}

func getPivotTablesInMap(fm map[string][]byte) ([]PivotTableInfo, error) {
	var out []PivotTableInfo
	// 表字段名字来自 cacheDefinition 的 <cacheField name>
	fieldNames := map[string][]string{}
	for part := range fm {
		if strings.HasPrefix(part, "xl/pivotCache/pivotCacheDefinition") && strings.HasSuffix(part, ".xml") {
			var names []string
			for _, m := range pivotCacheFieldsRe.FindAllStringSubmatch(string(fm[part]), -1) {
				names = append(names, unescapeXML(m[1]))
			}
			fieldNames[part] = names
		}
	}
	// 工作表归属
	sheetOf := map[string]string{}
	wb := &Workbook{}
	_ = getXMLFromMap(fm, "xl/workbook.xml", wb)
	rels := &Relationships{}
	_ = getXMLFromMap(fm, "xl/_rels/workbook.xml.rels", rels)
	for _, s := range wb.Sheets.Sheet {
		for _, r := range rels.Relationship {
			if r.ID == s.RID {
				sheetOf[resolveTarget("xl", r.Target)] = s.Name
			}
		}
	}
	for part, data := range fm {
		if !strings.HasPrefix(part, "xl/pivotTables/") || !strings.HasSuffix(part, ".xml") {
			continue
		}
		xml := string(data)
		m := pivotDefAttrRe.FindStringSubmatch(xml)
		if m == nil {
			continue
		}
		info := PivotTableInfo{Part: part, Name: unescapeXML(attrOf(m[0], "name"))}
		if id := attrOf(m[0], "cacheId"); id != "" {
			info.CacheID, _ = strconv.Atoi(id)
		}
		if loc := pivotLocationRe.FindStringSubmatch(xml); loc != nil {
			info.Location = loc[1]
		}
		// cacheDefinition 的字段名（经 pivotTable rels 找到）
		var names []string
		if pr := loadRels(fm, path.Join(path.Dir(part), "_rels", path.Base(part)+".rels")); pr != nil {
			for _, r := range pr.Relationship {
				if r.Type == pivotCacheDefRel {
					names = fieldNames[resolveTarget(path.Dir(part), r.Target)]
				}
			}
		}
		nameOf := func(i int) string {
			if i >= 0 && i < len(names) {
				return names[i]
			}
			return fmt.Sprintf("field%d", i)
		}
		for _, block := range pivotBlockRe.FindAllStringSubmatch(xml, -1) {
			var target *[]string
			switch block[1] {
			case "rowFields":
				target = &info.RowFields
			case "colFields":
				target = &info.ColFields
			case "pageFields":
				target = &info.PageFields
			}
			for _, f := range pivotFieldXRe.FindAllStringSubmatch(block[2], -1) {
				i, _ := strconv.Atoi(f[1])
				*target = append(*target, nameOf(i))
			}
		}
		for _, df := range pivotDataFieldRe.FindAllStringSubmatch(xml, -1) {
			fld, _ := strconv.Atoi(attrOf(df[0], "fld"))
			sub := unescapeXML(attrOf(df[0], "subtotal"))
			if sub == "" {
				sub = "sum"
			}
			info.DataFields = append(info.DataFields, PivotDataField{
				Name: unescapeXML(attrOf(df[0], "name")), Field: nameOf(fld), Subtotal: sub,
			})
		}
		// 归属工作表：反查哪个 worksheet rels 指向本部件
		for sheetPart, sheetName := range sheetOf {
			if sr := loadRels(fm, path.Join(path.Dir(sheetPart), "_rels", path.Base(sheetPart)+".rels")); sr != nil {
				for _, r := range sr.Relationship {
					if r.Type == pivotTableRelType && resolveTarget(path.Dir(sheetPart), r.Target) == part {
						info.Sheet = sheetName
					}
				}
			}
		}
		out = append(out, info)
	}
	return out, nil
}

// ---------- 3) 基础创建 ----------

// AddPivotTable 在 filename 中创建一个基础透视表定义（含完整缓存部件链）。
func AddPivotTable(filename string, opts PivotOptions) error {
	fm, err := readZipToMap(filename)
	if err != nil {
		return err
	}
	if err := addPivotTableInMap(fm, opts); err != nil {
		return err
	}
	return writeMapToZip(filename, fm)
}

// AddPivotTable 在已打开工作簿中创建基础透视表（调用 Save 落盘）。
func (b *Book) AddPivotTable(opts PivotOptions) error {
	return addPivotTableInMap(b.fileMap, opts)
}

func addPivotTableInMap(fm map[string][]byte, opts PivotOptions) error {
	if opts.SourceSheet == "" || opts.SourceRef == "" {
		return fmt.Errorf("需要指定 SourceSheet 与 SourceRef（含表头的源数据区域）")
	}
	if opts.DestSheet == "" {
		opts.DestSheet = opts.SourceSheet
	}
	if opts.DestRef == "" {
		opts.DestRef = "E1"
	}
	if opts.Subtotal == "" {
		opts.Subtotal = "sum"
	}
	switch opts.Subtotal {
	case "sum", "count", "average", "max", "min":
	default:
		return fmt.Errorf("不支持的聚合方式 %q", opts.Subtotal)
	}
	if opts.Name == "" {
		opts.Name = fmt.Sprintf("PivotTable%d", nextFreeNumber(fm, "xl/pivotTables/pivotTable", ".xml"))
	}
	wb := &Workbook{}
	if err := getXMLFromMap(fm, "xl/workbook.xml", wb); err != nil {
		return err
	}
	destFile, _, _, _, err := locateSheetInMap(fm, wb, opts.DestSheet)
	if err != nil {
		return err
	}
	// 读取源数据（缓存值，类型化）
	rows, err := getSheetDataInMap(fm, opts.SourceSheet, opts.SourceRef)
	if err != nil {
		return err
	}
	if len(rows) < 2 {
		return fmt.Errorf("源数据至少需要表头行与一行数据")
	}
	headers := make([]string, len(rows[0]))
	for i, v := range rows[0] {
		headers[i] = fmt.Sprint(v)
	}
	indexOf := func(name string) (int, error) {
		for i, h := range headers {
			if h == name {
				return i, nil
			}
		}
		return -1, fmt.Errorf("源数据首行找不到字段 %q", name)
	}
	toIdx := func(names []string) ([]int, error) {
		var out []int
		for _, n := range names {
			i, err := indexOf(n)
			if err != nil {
				return nil, err
			}
			out = append(out, i)
		}
		return out, nil
	}
	rowIdx, err := toIdx(opts.RowFields)
	if err != nil {
		return err
	}
	colIdx, err := toIdx(opts.ColFields)
	if err != nil {
		return err
	}
	dataIdx, err := toIdx(opts.DataFields)
	if err != nil {
		return err
	}
	pageIdx, err := toIdx(opts.PageFields)
	if err != nil {
		return err
	}
	if len(dataIdx) == 0 {
		return fmt.Errorf("至少需要指定一个 DataFields 值字段")
	}

	num := nextFreeNumber(fm, "xl/pivotTables/pivotTable", ".xml")
	ptPart := fmt.Sprintf("xl/pivotTables/pivotTable%d.xml", num)
	cdPart := fmt.Sprintf("xl/pivotCache/pivotCacheDefinition%d.xml", num)
	crPart := fmt.Sprintf("xl/pivotCache/pivotCacheRecords%d.xml", num)

	// 1) 缓存定义：字符串列写 sharedItems，数值列不写
	fm[cdPart] = []byte(buildPivotCacheDefinition(opts, headers, rows))
	fm[crPart] = []byte(buildPivotCacheRecords(rows, headers))
	fm[ptPart] = []byte(buildPivotTableDefinition(opts, headers, rowIdx, colIdx, dataIdx, pageIdx,
		maxPivotCacheID(string(fm["xl/workbook.xml"]))+1))

	// 2) 三层关系
	ptRels := path.Join(path.Dir(ptPart), "_rels", path.Base(ptPart)+".rels")
	fm[ptRels] = serializeRelationships(&Relationships{
		XMLName:      xmlNameRelationships(),
		Relationship: []Relationship{{ID: "rId1", Type: pivotCacheDefRel, Target: "/" + cdPart}},
	})
	cdRels := path.Join(path.Dir(cdPart), "_rels", path.Base(cdPart)+".rels")
	fm[cdRels] = serializeRelationships(&Relationships{
		XMLName:      xmlNameRelationships(),
		Relationship: []Relationship{{ID: "rId1", Type: pivotCacheRecRel, Target: "/" + crPart}},
	})
	// worksheet -> pivotTable
	sheetRelsPath := path.Join(path.Dir(destFile), "_rels", path.Base(destFile)+".rels")
	sRels := loadRels(fm, sheetRelsPath)
	if sRels == nil {
		sRels = &Relationships{XMLName: xmlNameRelationships()}
	}
	rid := fmt.Sprintf("rId%d", getMaxRId(sRels)+1)
	sRels.Relationship = append(sRels.Relationship, Relationship{
		ID: rid, Type: pivotTableRelType, Target: "/" + ptPart,
	})
	fm[sheetRelsPath] = serializeRelationships(sRels)

	// 3) 工作簿级注册（复用搬运模块的重映射入口，保证 cacheId 唯一）
	registerPivotCache(fm, ptPart)

	// 4) Content_Types（registerPivotCache 已覆盖 3 类部件）
	return nil
}

// getSheetDataInMap 读取矩形区域的缓存值（沿用类型化读取语义）。
func getSheetDataInMap(fm map[string][]byte, sheetRef, area string) ([][]interface{}, error) {
	c, err := newCalcContext(fm, &RecalcReport{Unsupported: map[string]int{}, Errors: map[string]string{}})
	if err != nil {
		return nil, err
	}
	expr, err := parseCalcExpr(area)
	if err != nil {
		return nil, fmt.Errorf("无效的源数据区域 %q: %w", area, err)
	}
	r, ok := expr.(calcRange)
	if !ok {
		return nil, fmt.Errorf("源数据区域须为矩形引用，如 A1:C10")
	}
	part, ok := c.partOf(sheetRef)
	if !ok {
		return nil, fmt.Errorf("找不到工作表 %q", sheetRef)
	}
	c1, c2 := colNumber(r.from.col), colNumber(r.to.col)
	r1, r2 := r.from.row, r.to.row
	if c1 > c2 {
		c1, c2 = c2, c1
	}
	if r1 > r2 {
		r1, r2 = r2, r1
	}
	var out [][]interface{}
	for row := r1; row <= r2; row++ {
		var line []interface{}
		for col := c1; col <= c2; col++ {
			ref := colLetters(col) + strconv.Itoa(row)
			v := c.literalValue(c.cells[part][ref])
			switch v.kind {
			case 'n':
				line = append(line, v.num)
			case 'b':
				line = append(line, v.num != 0)
			case 'z':
				line = append(line, nil)
			default:
				line = append(line, v.asText())
			}
		}
		out = append(out, line)
	}
	return out, nil
}

func buildPivotCacheDefinition(opts PivotOptions, headers []string, rows [][]interface{}) string {
	var b strings.Builder
	b.WriteString(xmlDecl)
	b.WriteString(`<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" `)
	b.WriteString(`xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" `)
	fmt.Fprintf(&b, `r:id="rId1" refreshOnLoad="1" refreshedBy="sheetcore" refreshedVersion="6" createdVersion="6" minRefreshableVersion="3" recordCount="%d">`, len(rows)-1)
	fmt.Fprintf(&b, `<cacheSource type="worksheet"><worksheetSource ref="%s" sheet="%s"/></cacheSource>`,
		safeAttr(opts.SourceRef), safeAttr(opts.SourceSheet))
	fmt.Fprintf(&b, `<cacheFields count="%d">`, len(headers))
	for i, h := range headers {
		// 收集该列的字符串共享项
		var items []string
		seen := map[string]bool{}
		for _, r := range rows[1:] {
			if i < len(r) && r[i] != nil {
				if _, ok := r[i].(float64); !ok {
					s := fmt.Sprint(r[i])
					if !seen[s] {
						seen[s] = true
						items = append(items, s)
					}
				}
			}
		}
		fmt.Fprintf(&b, `<cacheField name="%s" numFmtId="0">`, safeAttr(h))
		if len(items) > 0 {
			fmt.Fprintf(&b, `<sharedItems containsSemiMixedTypes="0" containsString="1" containsNumber="0" containsInteger="0" count="%d">`, len(items))
			for _, s := range items {
				b.WriteString(`<s v="` + safeText(s) + `"/>`)
			}
			b.WriteString(`</sharedItems>`)
		}
		b.WriteString(`</cacheField>`)
	}
	b.WriteString(`</cacheFields></pivotCacheDefinition>`)
	return b.String()
}

func buildPivotCacheRecords(rows [][]interface{}, headers []string) string {
	// 每列字符串值 -> sharedItems 索引
	shared := make([]map[string]int, len(headers))
	for i := range headers {
		shared[i] = map[string]int{}
		for _, r := range rows[1:] {
			if i < len(r) && r[i] != nil {
				if _, ok := r[i].(float64); !ok {
					s := fmt.Sprint(r[i])
					if _, exists := shared[i][s]; !exists {
						shared[i][s] = len(shared[i])
					}
				}
			}
		}
	}
	var b strings.Builder
	b.WriteString(xmlDecl)
	b.WriteString(`<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" `)
	fmt.Fprintf(&b, `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" count="%d">`, len(rows)-1)
	for _, r := range rows[1:] {
		b.WriteString(`<r>`)
		for i := range headers {
			if i >= len(r) || r[i] == nil {
				b.WriteString(`<m/>`)
				continue
			}
			if f, ok := r[i].(float64); ok {
				fmt.Fprintf(&b, `<n v="%s"/>`, strconv.FormatFloat(f, 'f', -1, 64))
			} else {
				fmt.Fprintf(&b, `<x v="%d"/>`, shared[i][fmt.Sprint(r[i])])
			}
		}
		b.WriteString(`</r>`)
	}
	b.WriteString(`</pivotCacheRecords>`)
	return b.String()
}

func buildPivotTableDefinition(opts PivotOptions, headers []string,
	rowIdx, colIdx, dataIdx, pageIdx []int, cacheID int) string {
	var b strings.Builder
	b.WriteString(xmlDecl)
	fmt.Fprintf(&b, `<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" `+
		`name="%s" cacheId="%d" applyNumberFormats="0" applyBorderFormats="0" `+
		`applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" `+
		`applyWidthHeightFormats="1" dataCaption="值" updatedVersion="6" `+
		`minRefreshableVersion="3" createdVersion="6" indent="0" outline="1" `+
		`outlineData="1" multipleFieldFilters="0">`, safeAttr(opts.Name), cacheID)
	fmt.Fprintf(&b, `<location ref="%s" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>`,
		safeAttr(opts.DestRef))
	// pivotFields：按轴标记
	axis := make([]string, len(headers))
	for _, i := range rowIdx {
		axis[i] = "axisRow"
	}
	for _, i := range colIdx {
		axis[i] = "axisCol"
	}
	for _, i := range pageIdx {
		axis[i] = "axisPage"
	}
	fmt.Fprintf(&b, `<pivotFields count="%d">`, len(headers))
	for i, a := range axis {
		field := "showAll=\"0\""
		if a != "" {
			field = `axis="` + a + `" ` + field
		}
		_ = i
		fmt.Fprintf(&b, `<pivotField %s/>`, field)
	}
	b.WriteString(`</pivotFields>`)
	writeFields := func(tag string, idx []int) {
		if len(idx) == 0 {
			return
		}
		fmt.Fprintf(&b, `<%s count="%d">`, tag, len(idx))
		for _, i := range idx {
			fmt.Fprintf(&b, `<field x="%d"/>`, i)
		}
		fmt.Fprintf(&b, `</%s>`, tag)
	}
	writeFields("rowFields", rowIdx)
	writeFields("colFields", colIdx)
	writeFields("pageFields", pageIdx)
	// 简化行/列项：结果单元格由 Excel 打开时刷新，这里只给合法占位
	if len(rowIdx) > 0 {
		b.WriteString(`<rowItems count="1"><i><x/></i></rowItems>`)
	}
	if len(colIdx) > 0 {
		b.WriteString(`<colItems count="1"><i/></colItems>`)
	}
	fmt.Fprintf(&b, `<dataFields count="%d">`, len(dataIdx))
	for _, i := range dataIdx {
		fmt.Fprintf(&b, `<dataField name="%s" fld="%d" subtotal="%s" baseField="0" baseItem="0"/>`,
			safeAttr(opts.Subtotal+"项:"+headers[i]), i, safeAttr(opts.Subtotal))
	}
	b.WriteString(`</dataFields>`)
	b.WriteString(`<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" ` +
		`showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>`)
	b.WriteString(`</pivotTableDefinition>`)
	return b.String()
}
