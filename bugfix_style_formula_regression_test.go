package sheetcore

// 针对 4 个真实文件形态下暴露的缺陷的回归测试（纯 Go，不依赖 Python/openpyxl）：
//  1. SetOutlineSummary 在已有 sheetPr/outlinePr 的表上产生重复 sheetPr；
//  2. SetNamedStyle 假设 cellStyleXfs 与 cellXfs 下标一一对应，套用错误样式；
//  3. 跨簿复制时 remapCellStyleXfID 未重映射 cellStyle 的 xfId；
//  4. isR1C1Formula 把字符串字面量/标识符里的 "RC" 误判为 R1C1，整条公式停止平移。

import (
	"path/filepath"
	"regexp"
	"strconv"
	"strings"
	"testing"
)

func newStylesProbeXlsx(t *testing.T, dir, name string, mutate func(map[string][]byte)) string {
	t.Helper()
	b, err := Create()
	if err != nil {
		t.Fatal(err)
	}
	p := filepath.Join(dir, name)
	if err := b.SaveAs(p); err != nil {
		t.Fatal(err)
	}
	if mutate != nil {
		fm, err := readZipToMap(p)
		if err != nil {
			t.Fatal(err)
		}
		mutate(fm)
		if err := writeMapToZip(p, fm); err != nil {
			t.Fatal(err)
		}
	}
	return p
}

// TestSetOutlineSummaryPreservesExistingSheetPr 锁定：已有 sheetPr（含 outlinePr）
// 或自闭合 sheetPr 时只就地更新，不得插入第二个 sheetPr。
func TestSetOutlineSummaryPreservesExistingSheetPr(t *testing.T) {
	dir := t.TempDir()

	p1 := newStylesProbeXlsx(t, dir, "outline_existing.xlsx", func(fm map[string][]byte) {
		ws := string(fm["xl/worksheets/sheet1.xml"])
		ws = strings.Replace(ws, "<sheetData",
			`<sheetPr><outlinePr summaryBelow="1"/></sheetPr><sheetData`, 1)
		fm["xl/worksheets/sheet1.xml"] = []byte(ws)
	})
	if err := SetOutlineSummary(p1, "Sheet1", false); err != nil {
		t.Fatal(err)
	}
	got1 := readZipPart(t, p1, "xl/worksheets/sheet1.xml")
	if n := strings.Count(got1, "<sheetPr"); n != 1 {
		t.Fatalf("已有 sheetPr 时 sheetPr 数量 = %d，期望 1：%s", n, got1)
	}
	if n := strings.Count(got1, "<outlinePr"); n != 1 {
		t.Fatalf("已有 outlinePr 时 outlinePr 数量 = %d，期望 1：%s", n, got1)
	}
	if !strings.Contains(got1, `summaryBelow="0"`) {
		t.Fatalf("summaryBelow 未更新为 0：%s", got1)
	}

	p2 := newStylesProbeXlsx(t, dir, "outline_selfclose.xlsx", func(fm map[string][]byte) {
		ws := string(fm["xl/worksheets/sheet1.xml"])
		ws = strings.Replace(ws, "<sheetData", `<sheetPr/><sheetData`, 1)
		fm["xl/worksheets/sheet1.xml"] = []byte(ws)
	})
	if err := SetOutlineSummary(p2, "Sheet1", true); err != nil {
		t.Fatal(err)
	}
	got2 := readZipPart(t, p2, "xl/worksheets/sheet1.xml")
	if n := strings.Count(got2, "<sheetPr"); n != 1 {
		t.Fatalf("自闭合 sheetPr 时 sheetPr 数量 = %d，期望 1：%s", n, got2)
	}
	if !strings.Contains(got2, `<sheetPr><outlinePr summaryBelow="1"/></sheetPr>`) {
		t.Fatalf("自闭合 sheetPr 未展开并写入 outlinePr：%s", got2)
	}
}

// 构造 cellStyleXfs(2) / cellXfs(3) 不对齐的 styles.xml，模拟 Excel/openpyxl 常见形态。
func misalignedStylesXML() string {
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
		`<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/></font></fonts>` +
		`<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
		`<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
		`<cellStyleXfs count="2">` +
		`<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>` +
		`<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>` +
		`</cellStyleXfs>` +
		`<cellXfs count="3">` +
		`<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
		`<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
		`<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>` +
		`</cellXfs></styleSheet>`
}

// TestSetNamedStyleWithMisalignedStyleXfs 锁定：命名样式的 cellStyle xfId 指向
// cellStyleXfs，而单元格 s 需要 cellXfs 下标；两者不等时必须按链接求对应。
func TestSetNamedStyleWithMisalignedStyleXfs(t *testing.T) {
	p := newStylesProbeXlsx(t, t.TempDir(), "named_style.xlsx", func(fm map[string][]byte) {
		fm["xl/styles.xml"] = []byte(misalignedStylesXML())
	})
	b, err := Open(p)
	if err != nil {
		t.Fatal(err)
	}
	ws, err := b.Sheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	if err := ws.SetCellStr("A1", "hello"); err != nil {
		t.Fatal(err)
	}
	name, err := ws.NewNamedStyle("强调斜体", Style{Font: &FontStyle{Italic: true}})
	if err != nil {
		t.Fatal(err)
	}
	if err := b.Save(); err != nil {
		t.Fatal(err)
	}
	if err := SetNamedStyle(p, "Sheet1", "A1", name); err != nil {
		t.Fatal(err)
	}

	styles := readZipPart(t, p, "xl/styles.xml")
	cellXfs := extractBlockXFs(styles, tagName("cellXfs"))
	cellStyleXfs := extractBlockXFs(styles, tagName("cellStyleXfs"))
	if len(cellXfs) != 4 || len(cellStyleXfs) != 3 {
		t.Fatalf("styles.xml 结构异常: cellXfs=%d cellStyleXfs=%d", len(cellXfs), len(cellStyleXfs))
	}
	// 新增的斜体样式应在 cellXfs[3]（fontId=2），且回链 cellStyleXfs[2]
	if !strings.Contains(cellXfs[3], `fontId="2"`) || !strings.Contains(cellXfs[3], `xfId="2"`) {
		t.Fatalf("cellXfs[3] 未正确指向斜体字体与命名样式: %s", cellXfs[3])
	}
	sheet := readZipPart(t, p, "xl/worksheets/sheet1.xml")
	if !strings.Contains(sheet, `<c r="A1" s="3"`) {
		t.Fatalf("A1 应套用 cellXfs[3]（斜体命名样式），实际: %s", sheet)
	}
	b2, err := Open(p)
	if err != nil {
		t.Fatal(err)
	}
	ws2, _ := b2.Sheet("Sheet1")
	st, err := ws2.GetStyle("A1")
	if err != nil {
		t.Fatal(err)
	}
	if st.Font == nil || !st.Font.Italic {
		t.Fatalf("读回 A1 样式应为斜体，实际: %+v", st.Font)
	}
}

// TestCopySheetToRemapsNamedStyleXfID 锁定：跨簿复制时 cellStyle 的 xfId 必须重映射到
// 目标簿 cellStyleXfs 的新下标，不能沿用源下标。
func TestCopySheetToRemapsNamedStyleXfID(t *testing.T) {
	dir := t.TempDir()
	src := newStylesProbeXlsx(t, dir, "src.xlsx", func(fm map[string][]byte) {
		s := misalignedStylesXML()
		s = strings.Replace(s, `<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>`+
			`</cellStyleXfs>`,
			`<xf numFmtId="0" fontId="1" fillId="0" borderId="0"/></cellStyleXfs>`, 1)
		s = strings.Replace(s, `</styleSheet>`,
			`<cellStyles count="1"><cellStyle name="强调" xfId="1"/></cellStyles></styleSheet>`, 1)
		fm["xl/styles.xml"] = []byte(s)
	})
	dst := newStylesProbeXlsx(t, dir, "dst.xlsx", func(fm map[string][]byte) {
		s := misalignedStylesXML()
		s = strings.Replace(s, `<cellStyleXfs count="2">`+
			`<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>`+
			`<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`,
			`<cellStyleXfs count="3">`+
				`<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>`+
				`<xf numFmtId="1" fontId="0" fillId="0" borderId="0"/>`+
				`<xf numFmtId="2" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`, 1)
		s = strings.Replace(s, `</styleSheet>`,
			`<cellStyles count="1"><cellStyle name="Normal" xfId="0"/></cellStyles></styleSheet>`, 1)
		fm["xl/styles.xml"] = []byte(s)
	})

	b, err := Open(src)
	if err != nil {
		t.Fatal(err)
	}
	if err := b.CopySheetTo(dst, "Sheet1", "Copied"); err != nil {
		t.Fatal(err)
	}
	styles := readZipPart(t, dst, "xl/styles.xml")
	styleXfs := extractBlockXFs(styles, tagName("cellStyleXfs"))
	wantIdx := -1
	for i, xf := range styleXfs {
		if strings.Contains(xf, `fontId="1"`) {
			wantIdx = i
			break
		}
	}
	if wantIdx < 0 {
		t.Fatalf("目标 styles.xml 缺少源命名样式的 cellStyleXfs 条目：%s", styles)
	}
	var gotXfID = -1
	for _, e := range extractCellStyles(styles) {
		if cellStyleName(e) == "强调" {
			n, err := strconv.Atoi(attrOf(e, "xfId"))
			if err != nil {
				t.Fatalf("cellStyle xfId 非法: %s", e)
			}
			gotXfID = n
		}
	}
	if gotXfID != wantIdx {
		t.Fatalf("命名样式「强调」xfId = %d，期望 %d（目标 cellStyleXfs 中 fontId=1 的下标）：%s",
			gotXfID, wantIdx, styles)
	}
}

// TestInsertRowsShiftsFormulaWithRCLiteral 锁定：公式字符串字面量/表名里的 "RC"
// 不得触发 R1C1 误判而跳过整条公式的引用平移；字面量中的 "A1" 也不得被当作引用平移；
// 真正的 R1C1 引用仍须跳过。
func TestInsertRowsShiftsFormulaWithRCLiteral(t *testing.T) {
	p := newStylesProbeXlsx(t, t.TempDir(), "formula_rc.xlsx", nil)
	if err := SetCellFormula(p, "Sheet1", "A2", `SUM(A1)+LEN("RC")`, ""); err != nil {
		t.Fatal(err)
	}
	if err := SetCellFormula(p, "Sheet1", "A3", `SUM(A1)+LEN("OK")`, ""); err != nil {
		t.Fatal(err)
	}
	if err := SetCellFormula(p, "Sheet1", "A4", `SUM(A1)+LEN("A1")`, ""); err != nil {
		t.Fatal(err)
	}
	if err := InsertRows(p, "Sheet1", 1, 1); err != nil {
		t.Fatal(err)
	}
	sheet := readZipPart(t, p, "xl/worksheets/sheet1.xml")
	fRe := regexp.MustCompile(`<f[^>]*>(.*?)</f>`)
	fs := fRe.FindAllStringSubmatch(sheet, -1)
	if len(fs) != 3 {
		t.Fatalf("期望 3 条公式，实际 %d：%s", len(fs), sheet)
	}
	for i, f := range fs {
		if !strings.Contains(f[1], "SUM(A2)") {
			t.Errorf("第 %d 条公式引用未随插入行平移为 SUM(A2)：%s", i+1, f[1])
		}
	}
	if !strings.Contains(fs[2][1], `LEN(&quot;A1&quot;)`) {
		t.Errorf("字符串字面量 \"A1\" 不应被平移：%s", fs[2][1])
	}
	// 真正的 R1C1 仍须跳过平移
	if got := shiftFormulaText("R1C1+R[1]C[2]", 1, 1, 1, 0, nil, nil); got != "R1C1+R[1]C[2]" {
		t.Errorf("R1C1 公式不应平移，实际: %s", got)
	}
	// 表名含 R1C1 字样时也不得影响 A1 引用平移
	if got := shiftFormulaText(`SUM(A1)+'R1C1'!A1`, 1, 1, 1, 0, nil, nil); got != `SUM(A2)+'R1C1'!A2` {
		t.Errorf("含 R1C1 表名的 A1 公式平移结果错误: %s", got)
	}
}
