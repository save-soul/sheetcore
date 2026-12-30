package main

// 扩展能力的 CLI 入口：公式重算、SVG 图表导出、图表工作表、数据透视表、DEVMODE 合成。
// 与 Python 版 cli.py 的同名子命令对齐。

import (
	"flag"
	"fmt"
	"os"
	"strconv"
	"strings"

	"github.com/save-soul/sheetcore"
)

func runRecalculate(args []string) {
	fs := flag.NewFlagSet("recalculate", flag.ContinueOnError)
	sheet := fs.String("sheet", "", "仅重算指定工作表")
	flagArgs, pos := splitFlagsAnyPos(args)
	_ = fs.Parse(flagArgs)
	if len(pos) < 1 {
		fmt.Fprintln(os.Stderr, "用法: sheetcore recalculate <文件.xlsx> [--sheet 表]")
		os.Exit(1)
	}
	var rep *sheetcore.RecalcReport
	var err error
	if *sheet != "" {
		rep, err = sheetcore.RecalculateSheet(pos[0], *sheet)
	} else {
		rep, err = sheetcore.Recalculate(pos[0])
	}
	if err != nil {
		fmt.Fprintf(os.Stderr, "错误: %v\n", err)
		os.Exit(1)
	}
	fmt.Println(rep.String())
	if len(rep.Unsupported) > 0 {
		var names []string
		for n, c := range rep.Unsupported {
			names = append(names, fmt.Sprintf("%s(%d)", n, c))
		}
		fmt.Println("不支持的函数:", strings.Join(names, ", "))
	}
	if len(rep.Circular) > 0 {
		fmt.Println("循环引用:", strings.Join(rep.Circular, ", "))
	}
}

func runChartSVG(args []string) {
	flagArgs, pos := splitFlagsAnyPos(args)
	_ = flagArgs
	if len(pos) < 2 {
		fmt.Fprintln(os.Stderr, "用法: sheetcore chartsvg <文件.xlsx> <图表序号(1基)> [输出.svg]")
		os.Exit(1)
	}
	idx, err := strconv.Atoi(pos[1])
	if err != nil {
		fmt.Fprintf(os.Stderr, "错误: 图表序号无效: %v\n", err)
		os.Exit(1)
	}
	svg, err := sheetcore.ExportChartSVG(pos[0], idx, sheetcore.SVGRenderOptions{})
	if err != nil {
		fmt.Fprintf(os.Stderr, "错误: %v\n", err)
		os.Exit(1)
	}
	if len(pos) > 2 {
		if err := os.WriteFile(pos[2], []byte(svg), 0644); err != nil {
			fmt.Fprintf(os.Stderr, "错误: %v\n", err)
			os.Exit(1)
		}
		fmt.Println("已写出", pos[2])
		return
	}
	fmt.Print(svg)
}

func runChartsheet(args []string) {
	fs := flag.NewFlagSet("chartsheet", flag.ContinueOnError)
	typ := fs.String("type", "barChart", "图表类型")
	values := fs.String("values", "Sheet1!$B$2:$B$7", "数值引用")
	title := fs.String("title", "", "图表标题")
	flagArgs, pos := splitFlagsAnyPos(args)
	_ = fs.Parse(flagArgs)
	if len(pos) < 2 {
		fmt.Fprintln(os.Stderr, "用法: sheetcore chartsheet <文件.xlsx> <名称> [--type 类型 --values 引用 --title 标题]")
		os.Exit(1)
	}
	err := sheetcore.AddChartsheet(pos[0], pos[1], sheetcore.ChartOptions{
		Type: sheetcore.ChartType(*typ), Title: *title,
		Series: []sheetcore.ChartSeries{{Name: *title, Values: *values}},
	})
	if err != nil {
		fmt.Fprintf(os.Stderr, "错误: %v\n", err)
		os.Exit(1)
	}
	fmt.Println("已创建图表工作表:", pos[1])
}

func runPivot(args []string) {
	fs := flag.NewFlagSet("pivot", flag.ContinueOnError)
	src := fs.String("source-sheet", "", "源表名")
	ref := fs.String("source-ref", "", "源数据区域（含表头）")
	dest := fs.String("dest-sheet", "", "目标表名（默认同源表）")
	destRef := fs.String("dest-ref", "E1", "透视表放置位置")
	rows := fs.String("rows", "", "行字段，逗号分隔")
	cols := fs.String("cols", "", "列字段，逗号分隔")
	data := fs.String("data", "", "值字段，逗号分隔")
	name := fs.String("name", "", "透视表名称")
	sub := fs.String("subtotal", "sum", "聚合方式 sum|count|average|max|min")
	flagArgs, pos := splitFlagsAnyPos(args)
	_ = fs.Parse(flagArgs)
	if len(pos) < 1 || *src == "" || *ref == "" || *data == "" {
		fmt.Fprintln(os.Stderr, "用法: sheetcore pivot <文件.xlsx> --source-sheet 表 --source-ref A1:C10 --data 字段 [--rows 字段] [--cols 字段]")
		os.Exit(1)
	}
	split := func(s string) []string {
		if s == "" {
			return nil
		}
		var out []string
		for _, x := range strings.Split(s, ",") {
			if x = strings.TrimSpace(x); x != "" {
				out = append(out, x)
			}
		}
		return out
	}
	err := sheetcore.AddPivotTable(pos[0], sheetcore.PivotOptions{
		Name: *name, SourceSheet: *src, SourceRef: *ref,
		DestSheet: *dest, DestRef: *destRef, Subtotal: *sub,
		RowFields: split(*rows), ColFields: split(*cols), DataFields: split(*data),
	})
	if err != nil {
		fmt.Fprintf(os.Stderr, "错误: %v\n", err)
		os.Exit(1)
	}
	fmt.Println("已创建透视表")
}

func runDevMode(args []string) {
	fs := flag.NewFlagSet("devmode", flag.ContinueOnError)
	device := fs.String("device", "", "打印机/驱动名")
	orient := fs.Int("orientation", 1, "1=纵向 2=横向")
	copies := fs.Int("copies", 1, "份数")
	paper := fs.Int("paper", 9, "纸张 DMPAPER_*（9=A4, 1=Letter, 8=A3）")
	flagArgs, pos := splitFlagsAnyPos(args)
	_ = fs.Parse(flagArgs)
	if len(pos) < 2 {
		fmt.Fprintln(os.Stderr, "用法: sheetcore devmode <文件.xlsx> <表> [--device 名 --orientation 1|2 --copies N --paper N]")
		os.Exit(1)
	}
	err := sheetcore.CreatePrinterSettings(pos[0], pos[1], sheetcore.PrinterOptions{
		DeviceName: *device, Orientation: *orient, Copies: *copies, PaperSize: *paper,
	})
	if err != nil {
		fmt.Fprintf(os.Stderr, "错误: %v\n", err)
		os.Exit(1)
	}
	fmt.Println("已合成并挂载最小 DEVMODE")
}
