package sheetcore

// wps_compat_test.go 针对真实 WPS 兼容性问题（批注内容为空、单元格内嵌图片不可见）
// 做纯 Go 回归验证：不依赖 Python，覆盖五部件链、VML 锚点、读取与复制/合并保真。

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"io"
	"path/filepath"
	"strings"
	"testing"
)

func wpsNewBook(t *testing.T, p string) {
	t.Helper()
	b, err := Create()
	if err != nil {
		t.Fatal(err)
	}
	if err := b.SaveAs(p); err != nil {
		t.Fatal(err)
	}
}

func wpsReadMap(t *testing.T, p string) map[string][]byte {
	t.Helper()
	fm, err := readZipToMap(p)
	if err != nil {
		t.Fatal(err)
	}
	return fm
}

// assertWPSPackageWellFormed 校验包内所有 XML / rels / VML 部件良构，且无悬空关系。
func assertWPSPackageWellFormed(t *testing.T, p string) {
	t.Helper()
	r, err := zip.OpenReader(p)
	if err != nil {
		t.Fatal(err)
	}
	defer r.Close()
	exists := map[string]bool{}
	for _, f := range r.File {
		exists[f.Name] = true
		if !strings.HasSuffix(f.Name, ".xml") && !strings.HasSuffix(f.Name, ".rels") && !strings.HasSuffix(f.Name, ".vml") {
			continue
		}
		rc, err := f.Open()
		if err != nil {
			t.Fatalf("打开 %s: %v", f.Name, err)
		}
		data, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			t.Fatalf("读取 %s: %v", f.Name, err)
		}
		dec := xml.NewDecoder(bytes.NewReader(data))
		for {
			_, err := dec.Token()
			if err == io.EOF {
				break
			}
			if err != nil {
				t.Fatalf("XML 非良构 %s: %v", f.Name, err)
			}
		}
	}
	for _, f := range r.File {
		if !strings.HasSuffix(f.Name, ".rels") {
			continue
		}
		rc, err := f.Open()
		if err != nil {
			continue
		}
		data, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			continue
		}
		baseDir := relsBaseDir(f.Name)
		for _, rel := range parseRels(string(data)) {
			if rel.external {
				continue
			}
			resolved := resolveRelTarget(baseDir, rel.target)
			if resolved != "" && !exists[resolved] {
				t.Errorf("悬空关系：%s -> %s（解析为 %s）", f.Name, rel.target, resolved)
			}
		}
	}
}

func TestWPSCommentVML(t *testing.T) {
	p := filepath.Join(t.TempDir(), "comment_vml.xlsx")
	wpsNewBook(t, p)
	if err := AddComment(p, "Sheet1", "A1", "由 sheetcore 生成", "审核员"); err != nil {
		t.Fatal(err)
	}
	if err := AddComment(p, "Sheet1", "C3", "第二条 <批注> & 内容", "复核员"); err != nil {
		t.Fatal(err)
	}
	if err := AddComment(p, "Sheet1", "A1", "覆盖后的批注", "审核员"); err != nil {
		t.Fatal(err)
	}

	fm := wpsReadMap(t, p)
	if got, err := GetComment(p, "Sheet1", "A1"); err != nil || got != "覆盖后的批注" {
		t.Fatalf("GetComment(A1) = %q err=%v", got, err)
	}
	cs, err := GetComments(p, "Sheet1")
	if err != nil || len(cs) != 2 {
		t.Fatalf("GetComments = %+v err=%v", cs, err)
	}
	cxml := string(fm["xl/comments/comments1.xml"])
	if !strings.Contains(cxml, `shapeId="0"`) || !strings.Contains(cxml, `shapeId="1"`) {
		t.Errorf("comments.xml 缺少 shapeId: %s", cxml)
	}
	if strings.Contains(cxml, "覆盖后的批注") == false {
		t.Errorf("comments.xml 未包含覆盖后的批注")
	}
	if strings.Contains(cxml, "<批注>") {
		t.Errorf("批注文本未做 XML 转义")
	}

	vmlPath := ""
	rels := loadRels(fm, "xl/worksheets/_rels/sheet1.xml.rels")
	for _, r := range rels.Relationship {
		if r.Type == relTypeVMLDrawing {
			vmlPath = resolveTarget("xl/worksheets", r.Target)
		}
	}
	if vmlPath == "" {
		t.Fatal("sheet1 rels 缺少 vmlDrawing 关系")
	}
	vml := string(fm[vmlPath])
	for _, want := range []string{
		`<v:shape id="_x0000_s1026"`, `<v:shape id="_x0000_s1027"`,
		"width:144px;height:79px", `<x:Row>0</x:Row><x:Column>0</x:Column>`,
		`<x:Row>2</x:Row><x:Column>2</x:Column>`, `ObjectType="Note"`,
	} {
		if !strings.Contains(vml, want) {
			t.Errorf("VML 缺少 %q\n%s", want, vml)
		}
	}
	if strings.Contains(vml, "<v:group") {
		t.Errorf("VML 不应包含 <v:group>（WPS 对批注 VML 有兼容性问题）")
	}
	ws := string(fm["xl/worksheets/sheet1.xml"])
	if !strings.Contains(ws, "<legacyDrawing r:id=") {
		t.Errorf("worksheet 缺少 <legacyDrawing>")
	}
	if !strings.Contains(string(fm["[Content_Types].xml"]), "/"+vmlPath) {
		t.Errorf("Content_Types 缺少 VML Override")
	}
	assertWPSPackageWellFormed(t, p)
}

func TestWPSCellPictureDISPIMG(t *testing.T) {
	p := filepath.Join(t.TempDir(), "cellimage.xlsx")
	wpsNewBook(t, p)
	orig := tinyPNG()
	if err := AddCellPictureFromBytes(p, "Sheet1", "B2", orig); err != nil {
		t.Fatal(err)
	}

	fm := wpsReadMap(t, p)
	ws := string(fm["xl/worksheets/sheet1.xml"])
	ids := dispimgIDsInSheet(ws)
	if len(ids) != 1 || !strings.HasPrefix(ids[0], "ID_") {
		t.Fatalf("B2 应含 DISPIMG ID，实际 %v", ids)
	}
	if !strings.Contains(ws, `<c r="B2"`) || !strings.Contains(ws, `_xlfn.DISPIMG(&quot;`+ids[0]+`&quot;,1)`) {
		t.Errorf("worksheet 单元格公式错误: %s", ws)
	}
	ci := string(fm[cellImagesPart])
	entries := parseCellImageEntries(ci)
	if len(entries) != 1 || entries[0].ID != ids[0] {
		t.Fatalf("cellimages.xml 条目与 DISPIMG ID 不匹配: %+v", entries)
	}
	if entries[0].Width <= 0 || entries[0].Height <= 0 {
		t.Errorf("cellimages.xml 缺少有效 EMU 尺寸: %+v", entries[0])
	}
	ciRels := readRelsMap(fm, cellImagesRels)
	rel, ok := ciRels[entries[0].RID]
	if !ok {
		t.Fatalf("cellimages.xml.rels 缺少 %s", entries[0].RID)
	}
	media := resolveRel(cellImagesRels, rel.Target)
	if !bytes.Equal(fm[media], orig) {
		t.Errorf("media 字节与原图不一致: %s", media)
	}
	wbRels := loadRels(fm, "xl/_rels/workbook.xml.rels")
	hasCellImageRel := false
	for _, r := range wbRels.Relationship {
		if r.Type == nsCellImageRel && r.Target == "cellimages.xml" {
			hasCellImageRel = true
		}
	}
	if !hasCellImageRel {
		t.Errorf("workbook.xml.rels 缺少 cellImage 私有关系")
	}
	ct := string(fm["[Content_Types].xml"])
	for _, part := range []string{cellImagesPart, media} {
		if !strings.Contains(ct, `PartName="/`+part+`"`) {
			t.Errorf("Content_Types 缺少 %s", part)
		}
	}

	// 读取接口对称：CellRef 应定位到 B2，且可导出原始字节
	pics, err := GetPictures(p, "Sheet1")
	if err != nil || len(pics) != 1 {
		t.Fatalf("GetPictures = %+v err=%v", pics, err)
	}
	if pics[0].CellRef != "B2" || pics[0].FileInZip != media {
		t.Errorf("PictureInfo 不符: %+v（期望 CellRef=B2, FileInZip=%s）", pics[0], media)
	}
	got, err := ExtractPicture(p, "Sheet1", pics[0].FileInZip)
	if err != nil || !bytes.Equal(got, orig) {
		t.Fatalf("ExtractPicture 不一致: err=%v len=%d", err, len(got))
	}
	assertWPSPackageWellFormed(t, p)
}

func TestWPSCellPictureCopyAndMerge(t *testing.T) {
	dir := t.TempDir()
	orig := tinyPNG()

	// 1) 同簿复制（共享 + 独立）
	same := filepath.Join(dir, "same.xlsx")
	wpsNewBook(t, same)
	if err := AddCellPictureFromBytes(same, "Sheet1", "B2", orig); err != nil {
		t.Fatal(err)
	}
	b, err := Open(same)
	if err != nil {
		t.Fatal(err)
	}
	if _, err := b.CopySheet("Sheet1", "共享副本"); err != nil {
		t.Fatal(err)
	}
	if _, err := b.CopySheet("Sheet1", "独立副本", WithMedia(MediaIndependent)); err != nil {
		t.Fatal(err)
	}
	if err := b.Save(); err != nil {
		t.Fatal(err)
	}
	fm := wpsReadMap(t, same)
	for _, name := range []string{"Sheet1", "共享副本", "独立副本"} {
		sf := resolveWorksheetFileForTest(t, fm, name)
		ids := dispimgIDsInSheet(string(fm[sf]))
		if len(ids) != 1 {
			t.Errorf("%s 应含 1 个 DISPIMG，实际 %v", name, ids)
		}
	}
	sharedID := dispimgIDsInSheet(string(fm[resolveWorksheetFileForTest(t, fm, "Sheet1")]))[0]
	if dispimgIDsInSheet(string(fm[resolveWorksheetFileForTest(t, fm, "共享副本")]))[0] != sharedID {
		t.Errorf("共享副本应与源表复用同一 DISPIMG ID")
	}
	if dispimgIDsInSheet(string(fm[resolveWorksheetFileForTest(t, fm, "独立副本")]))[0] == sharedID {
		t.Errorf("独立副本应分配新的 DISPIMG ID")
	}
	if got := strings.Count(string(fm[cellImagesPart]), "<etc:cellImage>"); got != 2 {
		t.Errorf("cellimages 条目数 = %d，期望 2（源/共享共用 1 条 + 独立 1 条）", got)
	}
	assertWPSPackageWellFormed(t, same)

	// 2) 跨簿复制（CopySheetTo）
	src := filepath.Join(dir, "src.xlsx")
	dst := filepath.Join(dir, "dst.xlsx")
	wpsNewBook(t, src)
	wpsNewBook(t, dst)
	if err := AddCellPictureFromBytes(src, "Sheet1", "B2", orig); err != nil {
		t.Fatal(err)
	}
	if err := AddComment(src, "Sheet1", "A1", "跨簿批注", "作者"); err != nil {
		t.Fatal(err)
	}
	sb, err := Open(src)
	if err != nil {
		t.Fatal(err)
	}
	if err := sb.CopySheetTo(dst, "Sheet1", "搬过来的表"); err != nil {
		t.Fatal(err)
	}
	dfm := wpsReadMap(t, dst)
	dws := resolveWorksheetFileForTest(t, dfm, "搬过来的表")
	if len(dispimgIDsInSheet(string(dfm[dws]))) != 1 {
		t.Errorf("跨簿复制后 DISPIMG 丢失: %s", string(dfm[dws]))
	}
	if len(parseCellImageEntries(string(dfm[cellImagesPart]))) != 1 {
		t.Errorf("跨簿复制后 cellimages.xml 条目缺失")
	}
	if !strings.Contains(string(dfm[dws]), "<legacyDrawing") {
		t.Errorf("跨簿复制后批注 VML 引用丢失")
	}
	if got, err := GetComment(dst, "搬过来的表", "A1"); err != nil || got != "跨簿批注" {
		t.Errorf("跨簿批注读回 = %q err=%v", got, err)
	}
	assertWPSPackageWellFormed(t, dst)

	// 3) MergeWorkbook（两个源表各带一张内嵌图，合入同一目标）
	base := filepath.Join(dir, "base.xlsx")
	m1 := filepath.Join(dir, "m1.xlsx")
	m2 := filepath.Join(dir, "m2.xlsx")
	wpsNewBook(t, base)
	wpsNewBook(t, m1)
	wpsNewBook(t, m2)
	if err := AddCellPictureFromBytes(m1, "Sheet1", "A1", orig); err != nil {
		t.Fatal(err)
	}
	if err := AddCellPictureFromBytes(m2, "Sheet1", "A1", orig); err != nil {
		t.Fatal(err)
	}
	if err := MergeWorkbook(base, []SourceRef{
		{Workbook: m1, Sheet: "Sheet1"},
		{Workbook: m2, Sheet: "Sheet1"},
	}); err != nil {
		t.Fatal(err)
	}
	bfm := wpsReadMap(t, base)
	if got := strings.Count(string(bfm[cellImagesPart]), "<etc:cellImage>"); got != 2 {
		t.Errorf("合并后 cellimages 条目数 = %d，期望 2", got)
	}
	wb := &Workbook{}
	if err := getXMLFromMap(bfm, "xl/workbook.xml", wb); err != nil {
		t.Fatal(err)
	}
	merged := 0
	for _, s := range wb.Sheets.Sheet {
		if s.Name == "Sheet1" {
			continue
		}
		merged++
		sf, err := resolveWorksheetFile(bfm, s.RID)
		if err != nil {
			t.Fatal(err)
		}
		if len(dispimgIDsInSheet(string(bfm[sf]))) != 1 {
			t.Errorf("合并后 %s 的 DISPIMG 丢失", s.Name)
		}
	}
	if merged != 2 {
		t.Errorf("合并后新增工作表数 = %d，期望 2", merged)
	}
	assertWPSPackageWellFormed(t, base)
}

// resolveWorksheetFileForTest 按 workbook.xml 名称解析工作表文件路径。
func resolveWorksheetFileForTest(t *testing.T, fm map[string][]byte, name string) string {
	t.Helper()
	wb := &Workbook{}
	if err := getXMLFromMap(fm, "xl/workbook.xml", wb); err != nil {
		t.Fatal(err)
	}
	for _, s := range wb.Sheets.Sheet {
		if s.Name == name {
			sf, err := resolveWorksheetFile(fm, s.RID)
			if err != nil {
				t.Fatal(err)
			}
			return sf
		}
	}
	t.Fatalf("找不到工作表 %q", name)
	return ""
}
