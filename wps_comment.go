package sheetcore

// wps_comment.go 实现 WPS/Excel 兼容的批注写入：
// 除 xl/comments/commentsN.xml 外，同时维护 xl/drawings/vmlDrawingN.vml
// 与 worksheet 中的 <legacyDrawing r:id="..."/>，并在 <comment> 上写入
// shapeId 与 VML 中的 <x:Row>/<x:Column>、显式宽高。
//
// 仅写 comments.xml 而不生成 VML 会导致 WPS 中批注内容为空（已由真实 WPS 截图确认），
// 本实现与 Python 版 pysheetcore 的 _media.py:sheet_add_comment 保持一致。

import (
	"fmt"
	"path"
	"regexp"
	"strconv"
	"strings"
)

const (
	relTypeVMLDrawing = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing"
	relTypeComments   = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
	ctVMLDrawing      = "application/vnd.openxmlformats-officedocument.vmlDrawing"
	ctComments        = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"
)

var reLegacyDrawing = regexp.MustCompile(`(?s)<legacyDrawing\b[^>]*/>`)

// addCommentWithVML 写入单元格批注，并同步重建该工作表的 VML 批注锚点。
func addCommentWithVML(s *WorkSheet, cell, text, author string) error {
	cref := newCellRef(cell)
	if cref == "" {
		return fmt.Errorf("无效的单元格引用: %q", cell)
	}
	if author == "" {
		author = "Author"
	}
	fm := s.fm()
	comments := make([]Comment, 0, len(readComments(fm, s.file))+1)
	for _, c := range readComments(fm, s.file) {
		if c.Cell != string(cref) {
			comments = append(comments, c)
		}
	}
	comments = append(comments, Comment{Cell: string(cref), Text: text, Author: author})

	// 作者表按批注顺序去重，authorId 与 shapeId 共用索引
	authors := make([]string, 0, len(comments))
	authorIdx := make(map[string]int, len(comments))
	for _, c := range comments {
		a := c.Author
		if a == "" {
			a = "Author"
		}
		if _, ok := authorIdx[a]; !ok {
			authorIdx[a] = len(authors)
			authors = append(authors, a)
		}
	}
	var items strings.Builder
	for i, c := range comments {
		aid := authorIdx[c.Author]
		if c.Author == "" {
			aid = authorIdx["Author"]
		}
		items.WriteString(`<comment ref="` + safeAttr(c.Cell) +
			`" authorId="` + strconv.Itoa(aid) +
			`" shapeId="` + strconv.Itoa(i) +
			`"><text><t xml:space="preserve">` + safeText(c.Text) + `</t></text></comment>`)
	}
	var ab strings.Builder
	ab.WriteString("<authors>")
	for _, a := range authors {
		ab.WriteString("<author>" + safeText(a) + "</author>")
	}
	ab.WriteString("</authors>")

	commentsFile, vmlFile, commentsRID, vmlRID, err := ensureCommentsParts(fm, s.file)
	if err != nil {
		return err
	}
	fm[commentsFile] = []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<comments xmlns="` + spreadsheetMainNS + `">` +
		ab.String() + `<commentList>` + items.String() + `</commentList></comments>`)
	fm[vmlFile] = []byte(buildCommentsVML(comments))

	ws := string(s.ws())
	ws = ensureWorksheetNamespaces(ws)
	commentsTag := frag(`<comments r:id="` + safeAttr(commentsRID) + `"/>`)
	if re := regexp.MustCompile(`<comments\b[^>]*/>`); re.MatchString(ws) {
		ws = re.ReplaceAllString(ws, string(commentsTag))
	} else {
		ws = insertAfterSheetData(ws, commentsTag)
	}
	ws = reLegacyDrawing.ReplaceAllString(ws, "")
	legacyTag := frag(`<legacyDrawing r:id="` + safeAttr(vmlRID) + `"/>`)
	if idx := strings.Index(ws, "<drawing"); idx != -1 {
		ws = ws[:idx] + string(legacyTag) + ws[idx:]
	} else if idx := strings.LastIndex(ws, "</worksheet>"); idx != -1 {
		ws = ws[:idx] + string(legacyTag) + ws[idx:]
	} else {
		ws += string(legacyTag)
	}
	s.setWS(ws)
	return nil
}

// ensureCommentsParts 定位或创建批注 XML 与 VML 部件，返回路径与工作表关系 ID。
func ensureCommentsParts(fm map[string][]byte, sheetFile string) (
	commentsFile, vmlFile, commentsRID, vmlRID string, err error) {
	sheetRelsFile := sheetRelsPath(sheetFile)
	rels := loadRels(fm, sheetRelsFile)
	if rels == nil {
		rels = &Relationships{XMLName: xmlNameRelationships()}
	}
	baseDir := path.Dir(sheetFile)
	for _, r := range rels.Relationship {
		switch r.Type {
		case relTypeComments:
			commentsFile = resolveTarget(baseDir, r.Target)
			commentsRID = r.ID
		case relTypeVMLDrawing:
			vmlFile = resolveTarget(baseDir, r.Target)
			vmlRID = r.ID
		}
	}
	if commentsFile == "" {
		num := nextFreeNumber(fm, "xl/comments/comments", ".xml")
		commentsFile = fmt.Sprintf("xl/comments/comments%d.xml", num)
		commentsRID = fmt.Sprintf("rId%d", getMaxRId(rels)+1)
		rels.Relationship = append(rels.Relationship, Relationship{
			ID:     commentsRID,
			Type:   relTypeComments,
			Target: "../comments/" + path.Base(commentsFile),
		})
		fm[commentsFile] = []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
			`<comments xmlns="` + spreadsheetMainNS + `"><authors></authors><commentList></commentList></comments>`)
		fm["[Content_Types].xml"] = insertOverrideInContentTypes(
			fm["[Content_Types].xml"], "/"+commentsFile, ctComments)
	}
	if vmlFile == "" {
		num := nextFreeNumber(fm, "xl/drawings/vmlDrawing", ".vml")
		vmlFile = fmt.Sprintf("xl/drawings/vmlDrawing%d.vml", num)
		vmlRID = fmt.Sprintf("rId%d", getMaxRId(rels)+1)
		rels.Relationship = append(rels.Relationship, Relationship{
			ID:     vmlRID,
			Type:   relTypeVMLDrawing,
			Target: "../drawings/" + path.Base(vmlFile),
		})
		fm["[Content_Types].xml"] = insertOverrideInContentTypes(
			fm["[Content_Types].xml"], "/"+vmlFile, ctVMLDrawing)
	}
	fm[sheetRelsFile] = serializeRelationships(rels)
	return commentsFile, vmlFile, commentsRID, vmlRID, nil
}

// buildCommentsVML 生成标准 Excel/WPS VML 批注锚点（无 <v:group> 包装，
// 每个 v:shape 显式给出 position/width/height 与 <x:Row>/<x:Column>）。
func buildCommentsVML(comments []Comment) string {
	var b strings.Builder
	b.WriteString(`<xml xmlns:v="urn:schemas-microsoft-com:vml" ` +
		`xmlns:o="urn:schemas-microsoft-com:office:office" ` +
		`xmlns:x="urn:schemas-microsoft-com:office:excel">`)
	b.WriteString(`<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>`)
	b.WriteString(`<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" ` +
		`path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/>` +
		`<v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>`)
	for i, c := range comments {
		col, row, err := parseCellRef(c.Cell)
		if err != nil {
			continue
		}
		b.WriteString(fmt.Sprintf(
			`<v:shape id="_x0000_s%d" type="#_x0000_t202" `+
				`style="position:absolute; margin-left:59.25pt;margin-top:1.5pt;width:144px;height:79px;`+
				`z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">`+
				`<v:fill color2="#ffffe1"/><v:shadow color="black" obscured="t"/>`+
				`<v:path o:connecttype="none"/>`+
				`<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>`+
				`<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>`+
				`<x:AutoFill>False</x:AutoFill><x:Row>%d</x:Row><x:Column>%d</x:Column>`+
				`</x:ClientData></v:shape>`,
			1026+i, row, col))
	}
	b.WriteString("</xml>")
	return b.String()
}
