package sheetcore

// wps_media.go 实现 WPS「图片嵌入单元格」的真实存储格式：
//
//	单元格 <f>_xlfn.DISPIMG("ID_xxx",1)</f>
//	  → xl/cellimages.xml（<etc:cellImage> 条目，含图片 EMU 尺寸）
//	  → xl/_rels/cellimages.xml.rels（指向 xl/media/imageN.png）
//	  → [Content_Types].xml Override
//	  → xl/_rels/workbook.xml.rels 私有关系（cellImage）
//
// 这与 Python 版 pysheetcore 的 _media.py 保持完全一致的部件链，
// 确保 WPS 与 Excel 都能真实显示内嵌图片，且复制/合并工作表时图片不丢失。

import (
	"bytes"
	"crypto/rand"
	"encoding/hex"
	"fmt"
	"image"
	"path"
	"regexp"
	"strconv"
	"strings"
)

const (
	nsWpsETC       = "http://www.wps.cn/officeDocument/2017/etCustomData"
	nsCellImageRel = "http://www.wps.cn/officeDocument/2020/cellImage"
	ctCellImages   = "application/vnd.wps-officedocument.cellimage+xml"

	cellImagesPart = "xl/cellimages.xml"
	cellImagesRels = "xl/_rels/cellimages.xml.rels"
	relTypeImage   = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
)

var (
	reCellImageBlock = regexp.MustCompile(`(?s)<etc:cellImage\b[^>]*>.*?</etc:cellImage>`)
	reCNvPrID        = regexp.MustCompile(`<xdr:cNvPr\b[^>]*\bid="(\d+)"`)
	reCNvPrName      = regexp.MustCompile(`<xdr:cNvPr\b[^>]*\bname="([^"]+)"`)
	reBlipEmbed      = regexp.MustCompile(`<a:blip\b[^>]*\br:embed="([^"]+)"`)
	reDispImgID      = regexp.MustCompile(`(?i)_xlfn\.DISPIMG\s*\(\s*(?:&quot;|")([^"&]+)`)
	reDispImgCell    = regexp.MustCompile(`(?si)<c\b[^>]*\br="([^"]+)"[^>]*>\s*<f[^>]*>\s*_xlfn\.DISPIMG\s*\(\s*(?:&quot;|")([^"&]+)`)
	reExtCXCY        = regexp.MustCompile(`<a:ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"`)
)

type cellImageEntry struct {
	ID     string // xdr:cNvPr/@name，即 DISPIMG 引用的 ID_xxx
	PicID  int    // xdr:cNvPr/@id，工作簿内唯一
	RID    string // a:blip/@r:embed，指向 cellimages.xml.rels
	XML    string // 完整的 <etc:cellImage>...</etc:cellImage> 片段
	Width  int    // EMU
	Height int    // EMU
}

// ensureCellImageParts 确保工作簿级 cellimages 五部件链中的三个工作簿级部件与关系存在。
// 已存在时原样复用，仅补齐缺失项。
func ensureCellImageParts(fm map[string][]byte) (string, string) {
	if _, ok := fm[cellImagesPart]; !ok {
		fm[cellImagesPart] = []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
			`<etc:cellImages` +
			` xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"` +
			` xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"` +
			` xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"` +
			` xmlns:etc="` + nsWpsETC + `"></etc:cellImages>`)
		fm["[Content_Types].xml"] = insertOverrideInContentTypes(
			fm["[Content_Types].xml"], "/"+cellImagesPart, ctCellImages)
	}
	if _, ok := fm[cellImagesRels]; !ok {
		fm[cellImagesRels] = serializeRelationships(&Relationships{XMLName: xmlNameRelationships()})
	}
	wbRelsFile := "xl/_rels/workbook.xml.rels"
	wbRels := loadRels(fm, wbRelsFile)
	has := false
	if wbRels != nil {
		for _, r := range wbRels.Relationship {
			if r.Type == nsCellImageRel {
				has = true
				break
			}
		}
	}
	if !has {
		rid := "rId1"
		if wbRels != nil {
			rid = fmt.Sprintf("rId%d", getMaxRId(wbRels)+1)
		}
		fm[wbRelsFile] = insertRelationshipInRels(fm[wbRelsFile], rid, nsCellImageRel, "cellimages.xml")
	}
	return cellImagesPart, cellImagesRels
}

// parseCellImageEntries 解析 xl/cellimages.xml 中的所有 <etc:cellImage> 条目。
func parseCellImageEntries(ciXML string) []cellImageEntry {
	var out []cellImageEntry
	for _, block := range reCellImageBlock.FindAllString(ciXML, -1) {
		cnv := reCNvPrName.FindStringSubmatch(block)
		blip := reBlipEmbed.FindStringSubmatch(block)
		if cnv == nil || blip == nil {
			continue
		}
		e := cellImageEntry{ID: cnv[1], RID: blip[1], XML: block}
		if m := reCNvPrID.FindStringSubmatch(block); m != nil {
			e.PicID, _ = strconv.Atoi(m[1])
		}
		if m := reExtCXCY.FindStringSubmatch(block); m != nil {
			e.Width, _ = strconv.Atoi(m[1])
			e.Height, _ = strconv.Atoi(m[2])
		}
		out = append(out, e)
	}
	return out
}

// dispimgIDsInSheet 提取工作表 XML 中 DISPIMG 引用的所有图片 ID（去重且保持顺序）。
func dispimgIDsInSheet(wsXML string) []string {
	seen := map[string]bool{}
	var ids []string
	for _, m := range reDispImgID.FindAllStringSubmatch(wsXML, -1) {
		if !seen[m[1]] {
			seen[m[1]] = true
			ids = append(ids, m[1])
		}
	}
	return ids
}

func nextCellImagePicID(ciXML string) int {
	max := 0
	for _, e := range parseCellImageEntries(ciXML) {
		if e.PicID > max {
			max = e.PicID
		}
	}
	return max + 1
}

func nextCellImageRID(fm map[string][]byte, relsFile string) string {
	max := 0
	for id := range readRelsMap(fm, relsFile) {
		if strings.HasPrefix(id, "rId") {
			if n, err := strconv.Atoi(id[3:]); err == nil && n > max {
				max = n
			}
		}
	}
	return fmt.Sprintf("rId%d", max+1)
}

func newCellImageID(entries []cellImageEntry) string {
	used := make(map[string]bool, len(entries))
	for _, e := range entries {
		used[e.ID] = true
	}
	for {
		buf := make([]byte, 16)
		if _, err := rand.Read(buf); err != nil {
			// 加密随机不可用时退化为固定序号，仍保证唯一
			for i := 1; ; i++ {
				id := fmt.Sprintf("ID_%016X", i)
				if !used[id] {
					return id
				}
			}
		}
		id := "ID_" + strings.ToUpper(hex.EncodeToString(buf))
		if !used[id] {
			return id
		}
	}
}

func imageContentType(ext string) string {
	switch strings.ToLower(ext) {
	case ".jpg", ".jpeg":
		return "image/jpeg"
	case ".webp":
		return "image/webp"
	default:
		return "image/png"
	}
}

func buildCellImageBlock(picID int, imgID, rid string, cx, cy int) string {
	return fmt.Sprintf(`<etc:cellImage><xdr:pic><xdr:nvPicPr>`+
		`<xdr:cNvPr id="%d" name="%s" descr="%s"/><xdr:cNvPicPr/>`+
		`</xdr:nvPicPr>`+
		`<xdr:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>`+
		`<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm>`+
		`<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>`+
		`</xdr:pic></etc:cellImage>`, picID, imgID, imgID, rid, cx, cy)
}

func appendCellImageBlock(ciXML, block string) string {
	if i := strings.LastIndex(ciXML, "</etc:cellImages>"); i != -1 {
		return ciXML[:i] + block + ciXML[i:]
	}
	return ciXML + block
}

// updateCellImageEntry 在搬运已有条目时重映射 cNvPr id 与 r:embed，避免与目标簿冲突。
func updateCellImageEntry(block string, picID int, oldRID, newRID string) string {
	block = reCNvPrID.ReplaceAllString(block, fmt.Sprintf(`<xdr:cNvPr id="%d"`, picID))
	return strings.Replace(block, `r:embed="`+oldRID+`"`, `r:embed="`+newRID+`"`, 1)
}

// addCellPictureInMap 在内存 fileMap 中插入 WPS DISPIMG 单元格内嵌图片。
func addCellPictureInMap(fm map[string][]byte, sheetFile, cell string, data []byte) error {
	if len(data) == 0 {
		return fmt.Errorf("图片数据为空")
	}
	if _, _, err := parseCellRef(cell); err != nil {
		return err
	}
	bounds, _, err := image.DecodeConfig(bytes.NewReader(data))
	if err != nil {
		return fmt.Errorf("无法解析图片尺寸（需 PNG/JPEG）: %w", err)
	}
	ext := imageExtFromData(data)
	if ext != ".png" && ext != ".jpg" {
		return fmt.Errorf("仅支持 PNG / JPEG 图片格式")
	}
	cx := bounds.Width * EMUPerPixel
	cy := bounds.Height * EMUPerPixel
	if cx < 1 {
		cx = 1
	}
	if cy < 1 {
		cy = 1
	}

	mediaPath := generateUniqueName(fm, "xl/media", "image", ext)
	fm[mediaPath] = data
	fm["[Content_Types].xml"] = insertOverrideInContentTypes(
		fm["[Content_Types].xml"], "/"+mediaPath, imageContentType(ext))

	ciFile, ciRelsFile := ensureCellImageParts(fm)
	ciXML := string(fm[ciFile])
	entries := parseCellImageEntries(ciXML)
	imgID := newCellImageID(entries)
	rid := nextCellImageRID(fm, ciRelsFile)
	fm[ciRelsFile] = insertRelationshipInRels(fm[ciRelsFile], rid, relTypeImage, "media/"+path.Base(mediaPath))
	fm[ciFile] = []byte(appendCellImageBlock(ciXML,
		buildCellImageBlock(nextCellImagePicID(ciXML), imgID, rid, cx, cy)))

	cellXML := fmt.Sprintf(`<c r="%s" t="str">`+
		`<f>_xlfn.DISPIMG(&quot;%s&quot;,1)</f>`+
		`<v>=DISPIMG(&quot;%s&quot;,1)</v></c>`,
		safeAttr(cell), imgID, imgID)
	fm[sheetFile] = []byte(replaceOrInsertCell(string(fm[sheetFile]), cell, cellXML))
	return nil
}

// findMediaByContent 在 fm 中查找与 data 字节一致的已有 media 部件（MediaShared 复用）。
func findMediaByContent(fm map[string][]byte, data []byte) string {
	for p, b := range fm {
		if strings.HasPrefix(p, "xl/media/") && bytes.Equal(b, data) {
			return p
		}
	}
	return ""
}

// copyCellImagesForSheet 跨簿复制/合并工作表时，把该表 DISPIMG 引用的
// cellimages 条目与图片二进制迁移到目标簿；ID 冲突时直接复用。
func copyCellImagesForSheet(srcMap, dstMap map[string][]byte, wsXML string, media MediaStrategy) {
	ids := dispimgIDsInSheet(wsXML)
	if len(ids) == 0 {
		return
	}
	srcCI := string(srcMap[cellImagesPart])
	if srcCI == "" {
		return
	}
	srcRels := readRelsMap(srcMap, cellImagesRels)
	entries := map[string]cellImageEntry{}
	for _, e := range parseCellImageEntries(srcCI) {
		entries[e.ID] = e
	}
	ensureCellImageParts(dstMap)
	have := map[string]bool{}
	for _, e := range parseCellImageEntries(string(dstMap[cellImagesPart])) {
		have[e.ID] = true
	}
	for _, id := range ids {
		if have[id] {
			continue
		}
		e, ok := entries[id]
		if !ok {
			continue
		}
		rel, ok := srcRels[e.RID]
		if !ok {
			continue
		}
		srcMedia := resolveRel(cellImagesRels, rel.Target)
		if _, ok := srcMap[srcMedia]; !ok {
			continue
		}
		dstMedia := srcMedia
		if media == MediaShared {
			if found := findMediaByContent(dstMap, srcMap[srcMedia]); found != "" {
				dstMedia = found
			} else {
				dstMedia = ""
			}
		}
		if dstMedia == "" {
			ext := path.Ext(srcMedia)
			if ext == "" {
				ext = imageExtFromData(srcMap[srcMedia])
			}
			dstMedia = generateUniqueName(dstMap, "xl/media", "image", ext)
			dstMap[dstMedia] = srcMap[srcMedia]
			dstMap["[Content_Types].xml"] = insertOverrideInContentTypes(
				dstMap["[Content_Types].xml"], "/"+dstMedia, imageContentType(ext))
		}
		ensureCellImageParts(dstMap)
		ciXML := string(dstMap[cellImagesPart])
		rid := nextCellImageRID(dstMap, cellImagesRels)
		dstMap[cellImagesRels] = insertRelationshipInRels(dstMap[cellImagesRels], rid, relTypeImage,
			"media/"+path.Base(dstMedia))
		block := updateCellImageEntry(e.XML, nextCellImagePicID(ciXML), e.RID, rid)
		dstMap[cellImagesPart] = []byte(appendCellImageBlock(ciXML, block))
		have[id] = true
	}
}

// duplicateCellImagesInBook 同簿 MediaIndependent 复制时，为副本建立独立的
// cellimages 条目与媒体副本，并改写副本 worksheet 中的 DISPIMG ID。
func duplicateCellImagesInBook(fm map[string][]byte, wsXML string) string {
	ids := dispimgIDsInSheet(wsXML)
	if len(ids) == 0 {
		return wsXML
	}
	srcCI := string(fm[cellImagesPart])
	if srcCI == "" {
		return wsXML
	}
	srcRels := readRelsMap(fm, cellImagesRels)
	entries := map[string]cellImageEntry{}
	for _, e := range parseCellImageEntries(srcCI) {
		entries[e.ID] = e
	}
	for _, oldID := range ids {
		e, ok := entries[oldID]
		if !ok {
			continue
		}
		rel, ok := srcRels[e.RID]
		if !ok {
			continue
		}
		srcMedia := resolveRel(cellImagesRels, rel.Target)
		data, ok := fm[srcMedia]
		if !ok {
			continue
		}
		ext := path.Ext(srcMedia)
		if ext == "" {
			ext = imageExtFromData(data)
		}
		dstMedia := generateUniqueName(fm, "xl/media", "image", ext)
		fm[dstMedia] = data
		fm["[Content_Types].xml"] = insertOverrideInContentTypes(
			fm["[Content_Types].xml"], "/"+dstMedia, imageContentType(ext))
		ensureCellImageParts(fm)
		ciXML := string(fm[cellImagesPart])
		newID := newCellImageID(parseCellImageEntries(ciXML))
		rid := nextCellImageRID(fm, cellImagesRels)
		fm[cellImagesRels] = insertRelationshipInRels(fm[cellImagesRels], rid, relTypeImage,
			"media/"+path.Base(dstMedia))
		cx, cy := e.Width, e.Height
		if cx < 1 {
			cx = 1
		}
		if cy < 1 {
			cy = 1
		}
		fm[cellImagesPart] = []byte(appendCellImageBlock(ciXML,
			buildCellImageBlock(nextCellImagePicID(ciXML), newID, rid, cx, cy)))
		wsXML = strings.ReplaceAll(wsXML, `&quot;`+oldID+`&quot;`, `&quot;`+newID+`&quot;`)
		wsXML = strings.ReplaceAll(wsXML, `"`+oldID+`"`, `"`+newID+`"`)
	}
	return wsXML
}
