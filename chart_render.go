package sheetcore

// 静态图表可视化：把 chart 部件渲染成 SVG。
//
// 定位：xlsx 内核负责**编辑**图表 OOXML；渲染是显示层。这里提供零依赖的
// 静态预览（SVG），不引入图表引擎、不调用 Excel/LibreOffice。数据源直接从
// 工作表缓存值读取（复用 calcContext 的部件/引用解析），公式单元格取缓存值、
// 不触发重算，因此渲染绝不改动文件。
//
// 交互式图表另由前端承担；本模块只解决"不打开 Excel 也能看见图表"。

import (
	"fmt"
	"math"
	"regexp"
	"sort"
	"strconv"
	"strings"
)

// SVGRenderOptions 控制 SVG 输出尺寸。
type SVGRenderOptions struct {
	Width  int // 默认 640
	Height int // 默认 400
	Colors []string
}

// ExportChartSVG 把 filename 中第 index（1 基）个图表渲染为 SVG。
func ExportChartSVG(filename string, index int, opts SVGRenderOptions) (string, error) {
	fm, err := readZipToMap(filename)
	if err != nil {
		return "", err
	}
	return RenderChartSVG(fm, index, opts)
}

// ExportChartSVG 把已打开工作簿中第 index 个图表渲染为 SVG。
func (b *Book) ExportChartSVG(index int, opts SVGRenderOptions) (string, error) {
	return RenderChartSVG(b.fileMap, index, opts)
}

// ChartParts 返回工作簿内图表部件路径（按编号排序）。
func ChartParts(filename string) ([]string, error) {
	fm, err := readZipToMap(filename)
	if err != nil {
		return nil, err
	}
	return chartParts(fm), nil
}

func chartParts(fm map[string][]byte) []string {
	var out []string
	for k := range fm {
		if strings.HasPrefix(k, "xl/charts/chart") && strings.HasSuffix(k, ".xml") {
			out = append(out, k)
		}
	}
	sort.Strings(out)
	return out
}

var svgSerRe = regexp.MustCompile(`<c:ser>(.*?)</c:ser>`)
var svgRefRe = regexp.MustCompile(`<c:(?:val|cat|xVal|yVal|bubbleSize)>\s*<c:(?:numRef|strRef)>\s*<c:f>(.*?)</c:f>`)
var svgNameRe = regexp.MustCompile(`<c:tx><c:v>(.*?)</c:v>`)
var svgTypeRe = regexp.MustCompile(`<c:(barChart|lineChart|pieChart|areaChart|doughnutChart|radarChart|scatterChart|bubbleChart|bar3DChart|line3DChart|pie3DChart)>`)
var svgTitleRe = regexp.MustCompile(`<a:t>(.*?)</a:t>`)

type svgSeries struct {
	name   string
	xs, ys []float64
	labels []string
	sizes  []float64
}

// RenderChartSVG 是渲染入口；fm 为内存部件 map（只读）。
func RenderChartSVG(fm map[string][]byte, index int, opts SVGRenderOptions) (string, error) {
	parts := chartParts(fm)
	if len(parts) == 0 {
		return "", fmt.Errorf("工作簿中没有图表")
	}
	if index < 1 || index > len(parts) {
		return "", fmt.Errorf("图表序号 %d 超出范围 (1-%d)", index, len(parts))
	}
	if opts.Width <= 0 {
		opts.Width = 640
	}
	if opts.Height <= 0 {
		opts.Height = 400
	}
	chart := string(fm[parts[index-1]])
	typ := "barChart"
	if m := svgTypeRe.FindStringSubmatch(chart); m != nil {
		typ = m[1]
	}
	title := ""
	if m := svgTitleRe.FindStringSubmatch(chart); m != nil {
		title = unescapeXML(m[1])
	}

	ctx, err := newCalcContext(fm, &RecalcReport{Unsupported: map[string]int{}, Errors: map[string]string{}})
	if err != nil {
		return "", err
	}
	isXY := typ == "scatterChart" || typ == "bubbleChart"
	var series []svgSeries
	for _, m := range svgSerRe.FindAllStringSubmatch(chart, -1) {
		body := m[1]
		s := svgSeries{}
		if n := svgNameRe.FindStringSubmatch(body); n != nil {
			s.name = unescapeXML(n[1])
		}
		refs := svgRefRe.FindAllStringSubmatch(body, -1)
		for i, r := range refs {
			vals := resolveSVGRef(ctx, unescapeXML(r[1]))
			switch i {
			case 0: // 分类图是 <c:cat>（文本标签），散点/气泡图是 <c:xVal>（数值）
				if isXY {
					s.xs = vals.nums
				} else {
					s.labels, s.xs = vals.texts, vals.nums
				}
			case 1: // <c:val> 或 <c:yVal>
				s.ys = vals.nums
			case 2:
				s.sizes = vals.nums
			}
		}
		series = append(series, s)
	}
	if len(series) == 0 {
		return "", fmt.Errorf("图表没有可渲染的数据系列")
	}
	return renderSVG(typ, title, series, opts), nil
}

type svgVals struct {
	nums  []float64
	texts []string
}

// resolveSVGRef 解析形如 Sheet1!$A$2:$A$7 的引用，读取工作表**缓存值**。
func resolveSVGRef(ctx *calcContext, ref string) svgVals {
	expr, err := parseCalcExpr(ref)
	if err != nil {
		return svgVals{}
	}
	var rng calcRange
	switch e := expr.(type) {
	case calcRange:
		rng = e
	case calcRef:
		rng = calcRange{from: e, to: e}
	default:
		return svgVals{}
	}
	sheet := rng.from.sheet
	if sheet == "" {
		for _, p := range ctx.parts {
			sheet = p
			break
		}
	}
	part, ok := ctx.partOf(sheet)
	if !ok {
		return svgVals{}
	}
	c1, c2 := colNumber(rng.from.col), colNumber(rng.to.col)
	r1, r2 := rng.from.row, rng.to.row
	if c1 > c2 {
		c1, c2 = c2, c1
	}
	if r1 > r2 {
		r1, r2 = r2, r1
	}
	out := svgVals{}
	for row := r1; row <= r2 && len(out.nums) < 10000; row++ {
		for col := c1; col <= c2 && len(out.nums) < 10000; col++ {
			ref := colLetters(col) + strconv.Itoa(row)
			cell := ctx.cells[part][ref]
			v := ctx.literalValue(cell)
			n, e := v.asNumber()
			if e.isErr() {
				n = 0
			}
			out.nums = append(out.nums, n)
			out.texts = append(out.texts, v.asText())
		}
	}
	return out
}

var defaultSVGColors = []string{"#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47"}

func svgEsc(s string) string { return safeText(s) }

func renderSVG(typ, title string, ss []svgSeries, o SVGRenderOptions) string {
	colors := o.Colors
	if len(colors) == 0 {
		colors = defaultSVGColors
	}
	var b strings.Builder
	fmt.Fprintf(&b, `<svg xmlns="http://www.w3.org/2000/svg" width="%d" height="%d" viewBox="0 0 %d %d">`,
		o.Width, o.Height, o.Width, o.Height)
	b.WriteString(`<rect width="100%" height="100%" fill="#ffffff"/>`)
	top := 20
	if title != "" {
		fmt.Fprintf(&b, `<text x="%d" y="30" font-size="16" font-family="sans-serif" text-anchor="middle" fill="#333">%s</text>`,
			o.Width/2, svgEsc(title))
		top = 45
	}
	left, right, bottom := 60, o.Width-20, o.Height-45
	plotW, plotH := right-left, bottom-top
	if plotW < 10 || plotH < 10 {
		plotW, plotH = 100, 100
	}
	// 坐标轴
	fmt.Fprintf(&b, `<line x1="%d" y1="%d" x2="%d" y2="%d" stroke="#999"/>`,
		left, bottom, right, bottom)
	fmt.Fprintf(&b, `<line x1="%d" y1="%d" x2="%d" y2="%d" stroke="#999"/>`,
		left, top, left, bottom)

	maxV := 0.0
	for _, s := range ss {
		for _, v := range s.ys {
			if v > maxV {
				maxV = v
			}
		}
		for _, v := range s.xs {
			if v > maxV {
				maxV = v
			}
		}
	}
	if maxV <= 0 {
		maxV = 1
	}
	maxV *= 1.1
	yOf := func(v float64) float64 { return float64(bottom) - v/maxV*float64(plotH) }

	switch typ {
	case "pieChart", "pie3DChart", "doughnutChart":
		renderPie(&b, ss, o, left, top, plotW, plotH, colors)
	case "scatterChart", "bubbleChart":
		renderScatter(&b, ss, typ, o, left, top, bottom, plotW, plotH, maxV, yOf, colors)
	case "radarChart":
		renderRadar(&b, ss, o, left, top, plotW, plotH, maxV, colors)
	default:
		renderCartesian(&b, ss, typ, o, left, right, top, bottom, plotW, plotH, maxV, yOf, colors)
	}
	// 图例
	lx, ly := left+5, top+12
	for i, s := range ss {
		c := colors[i%len(colors)]
		fmt.Fprintf(&b, `<rect x="%d" y="%d" width="10" height="10" fill="%s"/>`, lx, ly-9, c)
		fmt.Fprintf(&b, `<text x="%d" y="%d" font-size="11" font-family="sans-serif" fill="#333">%s</text>`,
			lx+14, ly, svgEsc(s.name))
		ly += 15
	}
	b.WriteString(`</svg>`)
	return b.String()
}

func renderCartesian(b *strings.Builder, ss []svgSeries, typ string, o SVGRenderOptions,
	left, right, top, bottom, plotW, plotH int, maxV float64, yOf func(float64) float64, colors []string) {
	n := 0
	for _, s := range ss {
		if len(s.ys) > n {
			n = len(s.ys)
		}
	}
	if n == 0 {
		return
	}
	groupW := float64(plotW) / float64(n)
	barW := groupW / float64(len(ss)+1)
	for i, s := range ss {
		c := colors[i%len(colors)]
		if typ == "lineChart" || typ == "areaChart" || typ == "line3DChart" {
			var pts []string
			for j, v := range s.ys {
				x := float64(left) + (float64(j)+0.5)*groupW
				pts = append(pts, fmt.Sprintf("%.1f,%.1f", x, yOf(v)))
			}
			if typ == "areaChart" {
				fmt.Fprintf(b, `<polygon points="%.1f,%.1f %s %.1f,%.1f" fill="%s" opacity="0.35"/>`,
					float64(left)+groupW/2, float64(bottom), strings.Join(pts, " "),
					float64(left)+(float64(len(s.ys))-0.5)*groupW, float64(bottom), c)
			}
			fmt.Fprintf(b, `<polyline points="%s" fill="none" stroke="%s" stroke-width="2"/>`,
				strings.Join(pts, " "), c)
			continue
		}
		for j, v := range s.ys {
			x := float64(left) + float64(j)*groupW + float64(i)*barW + barW*0.1
			y := yOf(v)
			h := float64(bottom) - y
			if h < 0 {
				h, y = -h, float64(bottom)
			}
			fmt.Fprintf(b, `<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" fill="%s"/>`,
				x, y, barW*0.8, h, c)
		}
	}
	// 分类标签
	if len(ss) > 0 {
		for j := 0; j < n && j < len(ss[0].labels); j++ {
			x := float64(left) + (float64(j)+0.5)*groupW
			fmt.Fprintf(b, `<text x="%.1f" y="%d" font-size="10" font-family="sans-serif" text-anchor="middle" fill="#666">%s</text>`,
				x, bottom+15, svgEsc(truncateSVG(ss[0].labels[j], 8)))
		}
	}
	// Y 轴刻度
	for k := 0; k <= 4; k++ {
		v := maxV * float64(k) / 4
		y := yOf(v)
		fmt.Fprintf(b, `<line x1="%d" y1="%.1f" x2="%d" y2="%.1f" stroke="#eee"/>`,
			left, y, right, y)
		fmt.Fprintf(b, `<text x="%d" y="%.1f" font-size="10" font-family="sans-serif" text-anchor="end" fill="#666">%s</text>`,
			left-5, y+3, strconv.FormatFloat(v, 'f', 0, 64))
	}
}

func renderPie(b *strings.Builder, ss []svgSeries, o SVGRenderOptions,
	left, top, plotW, plotH int, colors []string) {
	if len(ss) == 0 {
		return
	}
	s := ss[0]
	total := 0.0
	for _, v := range s.ys {
		total += math.Abs(v)
	}
	if total == 0 {
		return
	}
	cx := float64(left + plotW/2)
	cy := float64(top + plotH/2)
	r := math.Min(float64(plotW), float64(plotH)) * 0.38
	start := -math.Pi / 2
	for i, v := range s.ys {
		sweep := math.Abs(v) / total * 2 * math.Pi
		end := start + sweep
		x1, y1 := cx+r*math.Cos(start), cy+r*math.Sin(start)
		x2, y2 := cx+r*math.Cos(end), cy+r*math.Sin(end)
		large := 0
		if sweep > math.Pi {
			large = 1
		}
		if sweep >= 2*math.Pi-1e-9 {
			fmt.Fprintf(b, `<circle cx="%.1f" cy="%.1f" r="%.1f" fill="%s"/>`,
				cx, cy, r, colors[i%len(colors)])
		} else {
			fmt.Fprintf(b, `<path d="M %.1f %.1f L %.1f %.1f A %.1f %.1f 0 %d 1 %.1f %.1f Z" fill="%s"/>`,
				cx, cy, x1, y1, r, r, large, x2, y2, colors[i%len(colors)])
		}
		start = end
	}
}

func renderScatter(b *strings.Builder, ss []svgSeries, typ string, o SVGRenderOptions,
	left, top, bottom, plotW, plotH int, maxV float64, yOf func(float64) float64, colors []string) {
	maxX := 1.0
	for _, s := range ss {
		for _, v := range s.xs {
			if v > maxX {
				maxX = v
			}
		}
	}
	xOf := func(v float64) float64 { return float64(left) + v/maxX*float64(plotW) }
	for i, s := range ss {
		c := colors[i%len(colors)]
		for j, y := range s.ys {
			x := 0.0
			if j < len(s.xs) {
				x = s.xs[j]
			}
			r := 4.0
			if typ == "bubbleChart" && j < len(s.sizes) {
				r = math.Max(2, math.Sqrt(math.Abs(s.sizes[j]))*3)
			}
			fmt.Fprintf(b, `<circle cx="%.1f" cy="%.1f" r="%.1f" fill="%s" opacity="0.8"/>`,
				xOf(x), yOf(y), r, c)
		}
	}
}

func renderRadar(b *strings.Builder, ss []svgSeries, o SVGRenderOptions,
	left, top, plotW, plotH int, maxV float64, colors []string) {
	cx := float64(left + plotW/2)
	cy := float64(top + plotH/2)
	r := math.Min(float64(plotW), float64(plotH)) * 0.4
	for i, s := range ss {
		var pts []string
		n := len(s.ys)
		if n == 0 {
			continue
		}
		for j, v := range s.ys {
			a := -math.Pi/2 + float64(j)/float64(n)*2*math.Pi
			rr := r * v / maxV
			pts = append(pts, fmt.Sprintf("%.1f,%.1f", cx+rr*math.Cos(a), cy+rr*math.Sin(a)))
		}
		fmt.Fprintf(b, `<polygon points="%s" fill="none" stroke="%s" stroke-width="2"/>`,
			strings.Join(pts, " "), colors[i%len(colors)])
	}
}

func truncateSVG(s string, n int) string {
	r := []rune(s)
	if len(r) > n {
		return string(r[:n]) + "…"
	}
	return s
}
