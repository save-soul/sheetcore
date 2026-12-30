package sheetcore

// 从零合成最小合法的 DEVMODE（打印机设置二进制）。
//
// 边界说明：DEVMODEW 的前 220 字节是公开结构，其后 dmDriverExtra 段是
// **具体打印机驱动的私有二进制**（字段与长度随厂商/型号/驱动版本变化）。
// 离线纯标准库无法凭空构造该私有段，因此这里合成的是 dmDriverExtra=0 的
// 「通用驱动级」DEVMODE：方向与纸张、份数、缩放、双面等公共字段可用，
// 高级驱动选项会由 Excel 回退到默认值。Excel 遇到无法完全识别的 DEVMODE
// 会退回默认打印机而不判文件损坏，所以这是安全的能力边界。
//
// 若需要针对某台打印机的完整 blob，应在 Windows 上由驱动生成后
// 用 GetPrinterSettings/SetPrinterSettings 搬运（本库原有的保真通道）。

import (
	"encoding/binary"
	"fmt"
	"unicode/utf16"
)

const devmodeWSize = 220 // sizeof(DEVMODEW)，UNICODE 版

// PrinterOptions 是合成最小 DEVMODE 的可配置项。
type PrinterOptions struct {
	DeviceName  string // 打印机/驱动名（UTF-16 写入 dmDeviceName）
	FormName    string // 纸张名称（如 "A4"，写入 dmFormName）
	PaperSize   int    // DMPAPER_*：9=A4, 1=Letter, 8=A3（默认 9）
	Orientation int    // 1=纵向 DMORIENT_PORTRAIT，2=横向 DMORIENT_LANDSCAPE
	Copies      int    // 份数，默认 1
	Scale       int    // 缩放百分比，默认 100
	Color       int    // 1=黑白 DMCOLOR_MONOCHROME，2=彩色 DMCOLOR_COLOR
	Duplex      int    // 1=单面，2=双面长边，3=双面短边
	Collate     bool   // 逐份打印
	PixelsPerIn int    // dmLogPixels，默认 600
}

// bit flags of DEVMODE dmFields
const (
	dmOrientation  = 0x00000001
	dmPaperSize    = 0x00000002
	dmPaperLength  = 0x00000004
	dmPaperWidth   = 0x00000008
	dmScale        = 0x00000010
	dmCopies       = 0x00000100
	dmPrintQuality = 0x00000400
	dmColor        = 0x00000800
	dmDuplex       = 0x00001000
	dmYResolution  = 0x00002000
	dmTTOption     = 0x00004000
	dmCollate      = 0x00008000
	dmFormName     = 0x00010000
	dmLogPixels    = 0x00020000
)

// NewPrinterSettings 合成一份最小 printerSettings 二进制块。
// 返回内容可直接传给 SetPrinterSettings。
func NewPrinterSettings(opts PrinterOptions) ([]byte, error) {
	if opts.DeviceName == "" {
		opts.DeviceName = "Microsoft Print to PDF"
	}
	if opts.FormName == "" {
		opts.FormName = "A4"
	}
	if opts.PaperSize == 0 {
		opts.PaperSize = 9
	}
	if opts.Orientation == 0 {
		opts.Orientation = 1
	}
	if opts.Copies == 0 {
		opts.Copies = 1
	}
	if opts.Scale == 0 {
		opts.Scale = 100
	}
	if opts.Color == 0 {
		opts.Color = 2
	}
	if opts.Duplex == 0 {
		opts.Duplex = 1
	}
	if opts.PixelsPerIn == 0 {
		opts.PixelsPerIn = 600
	}
	if opts.Orientation != 1 && opts.Orientation != 2 {
		return nil, fmt.Errorf("Orientation 须为 1（纵向）或 2（横向）")
	}
	if opts.Copies < 1 || opts.Copies > 32767 || opts.Scale < 1 || opts.Scale > 1000 {
		return nil, fmt.Errorf("Copies/Scale 超出合法范围")
	}
	if len([]rune(opts.DeviceName)) > 31 || len([]rune(opts.FormName)) > 31 {
		return nil, fmt.Errorf("DeviceName/FormName 不能超过 31 个字符")
	}

	buf := make([]byte, devmodeWSize)
	put16 := func(off int, v uint16) { binary.LittleEndian.PutUint16(buf[off:], v) }
	put32 := func(off int, v uint32) { binary.LittleEndian.PutUint32(buf[off:], v) }
	putWStr := func(off int, s string, maxChars int) {
		units := utf16.Encode([]rune(s))
		for i, u := range units {
			if i >= maxChars-1 {
				break
			}
			binary.LittleEndian.PutUint16(buf[off+i*2:], u)
		}
	}
	putWStr(0, opts.DeviceName, 32)
	putWStr(102, opts.FormName, 32)
	put16(64, 0x0401)       // dmSpecVersion = 0x0401 (Windows 2000+)
	put16(66, 0)            // dmDriverVersion：由驱动填写，0 表示通用
	put16(68, devmodeWSize) // dmSize
	put16(70, 0)            // dmDriverExtra = 0（无驱动私有段）
	fields := uint32(dmOrientation | dmPaperSize | dmScale | dmCopies |
		dmPrintQuality | dmColor | dmDuplex | dmYResolution |
		dmCollate | dmFormName | dmLogPixels)
	put32(72, fields) // dmFields
	put16(76, uint16(opts.Orientation))
	put16(78, uint16(opts.PaperSize))
	put16(84, uint16(opts.Scale))
	put16(86, uint16(opts.Copies))
	put16(90, uint16(-int16(opts.PixelsPerIn))) // dmPrintQuality 为负表示 dpi
	put16(92, uint16(opts.Color))
	put16(94, uint16(opts.Duplex))
	put16(96, uint16(opts.PixelsPerIn)) // dmYResolution
	put16(100, 0)                       // dmCollate 在 offset 100
	if opts.Collate {
		put16(100, 1)
	}
	put16(166, uint16(opts.PixelsPerIn)) // dmLogPixels

	// Excel 的 printerSettings 部件在 DEVMODE 前带一个 4 字节长度前缀（后续字节数）。
	out := make([]byte, 4+len(buf))
	binary.LittleEndian.PutUint32(out[:4], uint32(len(buf)))
	copy(out[4:], buf)
	return out, nil
}

// CreatePrinterSettings 合成最小 DEVMODE 并挂到指定工作表（等价于
// NewPrinterSettings + SetPrinterSettings）。
func CreatePrinterSettings(filename, sheetRef string, opts PrinterOptions) error {
	data, err := NewPrinterSettings(opts)
	if err != nil {
		return err
	}
	return SetPrinterSettings(filename, sheetRef, data)
}
