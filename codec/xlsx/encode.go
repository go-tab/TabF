// Package xlsx 把 tabf.Workbook 编码成 XLSX 文件（基于 Excelize）。
//
// 写出端只负责中性契约到 OOXML 的映射：像素换算、样式去重、工作表名清洗、
// 冻结窗格与公式重算标记。它不理解任何前端编辑引擎的私有字段。
package xlsx

import (
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"math"
	"sort"
	"strconv"
	"strings"
	"unicode"
	"unicode/utf16"

	"github.com/xuri/excelize/v2"

	"github.com/go-tab/tabf"
)

// Encode 返回完整 XLSX 文件的字节。
func Encode(workbook *tabf.Workbook) ([]byte, error) {
	file, err := EncodeFile(workbook)
	if err != nil {
		return nil, err
	}
	defer func() { _ = file.Close() }()
	buffer, err := file.WriteToBuffer()
	if err != nil {
		return nil, fmt.Errorf("生成 XLSX: %w", err)
	}
	return buffer.Bytes(), nil
}

// Write 把 XLSX 写到指定输出流。
func Write(w io.Writer, workbook *tabf.Workbook) error {
	file, err := EncodeFile(workbook)
	if err != nil {
		return err
	}
	defer func() { _ = file.Close() }()
	if _, err := file.WriteTo(w); err != nil {
		return fmt.Errorf("写出 XLSX: %w", err)
	}
	return nil
}

// EncodeFile 返回可以继续编辑的 *excelize.File；调用方负责 Close。
func EncodeFile(workbook *tabf.Workbook) (*excelize.File, error) {
	if err := workbook.Validate(); err != nil {
		return nil, err
	}
	names, err := sheetNames(workbook.Sheets)
	if err != nil {
		return nil, err
	}
	encoder := &encoder{file: excelize.NewFile(), styles: make(map[string]int)}
	success := false
	defer func() {
		if !success {
			_ = encoder.file.Close()
		}
	}()

	for i := range workbook.Sheets {
		if i == 0 {
			if err := encoder.file.SetSheetName("Sheet1", names[0]); err != nil {
				return nil, fmt.Errorf("命名工作表 %q: %w", names[0], err)
			}
		} else if _, err := encoder.file.NewSheet(names[i]); err != nil {
			return nil, fmt.Errorf("创建工作表 %q: %w", names[i], err)
		}
	}
	activeSet := false
	for i, sheet := range workbook.Sheets {
		switch sheet.Hidden {
		case tabf.SheetHidden:
			if err := encoder.file.SetSheetVisible(names[i], false); err != nil {
				return nil, fmt.Errorf("隐藏工作表 %q: %w", names[i], err)
			}
		case tabf.SheetVeryHidden:
			if err := encoder.file.SetSheetVisible(names[i], false, true); err != nil {
				return nil, fmt.Errorf("深度隐藏工作表 %q: %w", names[i], err)
			}
		default:
			if !activeSet {
				index, err := encoder.file.GetSheetIndex(names[i])
				if err != nil {
					return nil, err
				}
				encoder.file.SetActiveSheet(index)
				activeSet = true
			}
		}
	}
	if workbook.Name != "" {
		if err := encoder.file.SetDocProps(&excelize.DocProperties{Title: workbook.Name}); err != nil {
			return nil, fmt.Errorf("写入工作簿属性: %w", err)
		}
	}

	for i, sheet := range workbook.Sheets {
		if err := encoder.writeSheet(names[i], sheet); err != nil {
			return nil, fmt.Errorf("写入工作表 %q: %w", sheet.Name, err)
		}
	}
	if hasFormula(workbook) {
		if err := encoder.file.SetCalcProps(&excelize.CalcPropsOptions{
			FullCalcOnLoad: boolPtr(true),
			ForceFullCalc:  boolPtr(true),
			CalcOnSave:     boolPtr(true),
		}); err != nil {
			return nil, fmt.Errorf("设置公式重算属性: %w", err)
		}
	}
	success = true
	return encoder.file, nil
}

type encoder struct {
	file   *excelize.File
	styles map[string]int
}

func (e *encoder) writeSheet(name string, sheet *tabf.Sheet) error {
	for _, cell := range sheet.Cells {
		address, err := excelize.CoordinatesToCellName(cell.Column+1, cell.Row+1)
		if err != nil {
			return err
		}
		if cell.Formula != "" {
			formula := strings.TrimPrefix(cell.Formula, "=")
			if err := e.file.SetCellFormula(name, address, formula); err != nil {
				return fmt.Errorf("单元格 %s 公式: %w", address, err)
			}
		} else if cell.Kind != tabf.CellEmpty && cell.Value != nil {
			if err := e.file.SetCellValue(name, address, cell.Value); err != nil {
				return fmt.Errorf("单元格 %s 值: %w", address, err)
			}
		}
		if cell.Style != nil {
			styleID, err := e.styleID(cell.Style)
			if err != nil {
				return fmt.Errorf("单元格 %s 样式: %w", address, err)
			}
			if err := e.file.SetCellStyle(name, address, address, styleID); err != nil {
				return fmt.Errorf("单元格 %s 样式: %w", address, err)
			}
		}
	}

	for _, merge := range sheet.Merges {
		start, err := excelize.CoordinatesToCellName(merge.StartColumn+1, merge.StartRow+1)
		if err != nil {
			return err
		}
		end, err := excelize.CoordinatesToCellName(merge.EndColumn+1, merge.EndRow+1)
		if err != nil {
			return err
		}
		if err := e.file.MergeCell(name, start, end); err != nil {
			return fmt.Errorf("合并区域 %s:%s: %w", start, end, err)
		}
	}

	for _, row := range sortedKeys(sheet.Rows) {
		meta := sheet.Rows[row]
		number := row + 1
		if meta.Height > 0 {
			if err := e.file.SetRowHeight(name, number, pixelsToPoints(meta.Height)); err != nil {
				return fmt.Errorf("第 %d 行行高: %w", number, err)
			}
		}
		if meta.Hidden {
			if err := e.file.SetRowVisible(name, number, false); err != nil {
				return fmt.Errorf("第 %d 行隐藏: %w", number, err)
			}
		}
		if meta.Style != nil {
			styleID, err := e.styleID(meta.Style)
			if err != nil {
				return err
			}
			if err := e.file.SetRowStyle(name, number, number, styleID); err != nil {
				return fmt.Errorf("第 %d 行样式: %w", number, err)
			}
		}
	}
	for _, column := range sortedKeys(sheet.Columns) {
		meta := sheet.Columns[column]
		columnName, err := excelize.ColumnNumberToName(column + 1)
		if err != nil {
			return err
		}
		if meta.Width > 0 {
			if err := e.file.SetColWidth(name, columnName, columnName, pixelsToColWidth(meta.Width)); err != nil {
				return fmt.Errorf("列 %s 列宽: %w", columnName, err)
			}
		}
		if meta.Hidden {
			if err := e.file.SetColVisible(name, columnName, false); err != nil {
				return fmt.Errorf("列 %s 隐藏: %w", columnName, err)
			}
		}
		if meta.Style != nil {
			styleID, err := e.styleID(meta.Style)
			if err != nil {
				return err
			}
			if err := e.file.SetColStyle(name, columnName, styleID); err != nil {
				return fmt.Errorf("列 %s 样式: %w", columnName, err)
			}
		}
	}

	if sheet.Freeze != nil && (sheet.Freeze.XSplit > 0 || sheet.Freeze.YSplit > 0) {
		freeze := sheet.Freeze
		topLeft, err := excelize.CoordinatesToCellName(freeze.StartColumn+1, freeze.StartRow+1)
		if err != nil {
			return err
		}
		panes := &excelize.Panes{
			Freeze:      true,
			XSplit:      freeze.XSplit,
			YSplit:      freeze.YSplit,
			TopLeftCell: topLeft,
			ActivePane:  activePane(freeze.XSplit, freeze.YSplit),
		}
		if err := e.file.SetPanes(name, panes); err != nil {
			return fmt.Errorf("冻结窗格: %w", err)
		}
	}
	return nil
}

func (e *encoder) styleID(style *tabf.Style) (int, error) {
	key, err := json.Marshal(style)
	if err != nil {
		return 0, err
	}
	if id, exists := e.styles[string(key)]; exists {
		return id, nil
	}

	converted := &excelize.Style{}
	font := &excelize.Font{}
	fontChanged := false
	if style.FontFamily != "" {
		font.Family = style.FontFamily
		fontChanged = true
	}
	if style.FontSize > 0 {
		font.Size = math.Min(style.FontSize, tabf.MaxRowHeightPoints)
		fontChanged = true
	}
	if style.Bold {
		font.Bold = true
		fontChanged = true
	}
	if style.Italic {
		font.Italic = true
		fontChanged = true
	}
	if style.Underline {
		font.Underline = "single"
		fontChanged = true
	}
	if style.Strike {
		font.Strike = true
		fontChanged = true
	}
	if color := excelColor(style.FontColor); color != "" {
		font.Color = color
		fontChanged = true
	}
	if fontChanged {
		converted.Font = font
	}
	if color := excelColor(style.Background); color != "" {
		converted.Fill = excelize.Fill{
			Type:    "pattern",
			Pattern: 1,
			Color:   []string{color},
		}
	}
	alignment := &excelize.Alignment{}
	alignmentChanged := false
	if style.HorizontalAlign != "" {
		alignment.Horizontal = string(style.HorizontalAlign)
		alignmentChanged = true
	}
	if style.VerticalAlign != "" {
		alignment.Vertical = string(style.VerticalAlign)
		alignmentChanged = true
	}
	if style.WrapText {
		alignment.WrapText = true
		alignmentChanged = true
	}
	if style.TextRotation != 0 {
		alignment.TextRotation = style.TextRotation
		alignmentChanged = true
	}
	if alignmentChanged {
		converted.Alignment = alignment
	}
	if style.NumberFormat != "" {
		pattern := style.NumberFormat
		converted.CustomNumFmt = &pattern
	}
	sides := []struct {
		name   string
		border *tabf.Border
	}{
		{"left", style.Borders.Left},
		{"right", style.Borders.Right},
		{"top", style.Borders.Top},
		{"bottom", style.Borders.Bottom},
	}
	for _, side := range sides {
		if side.border == nil || side.border.Style == tabf.BorderNone {
			continue
		}
		index, exists := excelBorderStyles[side.border.Style]
		if !exists {
			return 0, fmt.Errorf("不支持的边框线型 %q", side.border.Style)
		}
		converted.Border = append(converted.Border, excelize.Border{
			Type:  side.name,
			Style: index,
			Color: excelColor(side.border.Color),
		})
	}

	id, err := e.file.NewStyle(converted)
	if err != nil {
		return 0, err
	}
	e.styles[string(key)] = id
	return id, nil
}

// excelBorderStyles 对应 Excelize NewStyle 文档中的 Border.Style 索引表。
var excelBorderStyles = map[tabf.BorderStyle]int{
	tabf.BorderNone:             0,
	tabf.BorderThin:             1,
	tabf.BorderMedium:           2,
	tabf.BorderDashed:           3,
	tabf.BorderDotted:           4,
	tabf.BorderThick:            5,
	tabf.BorderDouble:           6,
	tabf.BorderHair:             7,
	tabf.BorderMediumDashed:     8,
	tabf.BorderDashDot:          9,
	tabf.BorderMediumDashDot:    10,
	tabf.BorderDashDotDot:       11,
	tabf.BorderMediumDashDotDot: 12,
	tabf.BorderSlantDashDot:     13,
}

// sheetNames 把中性工作表名清洗成 Excel 允许且互不冲突的名称。
func sheetNames(sheets []*tabf.Sheet) ([]string, error) {
	used := make(map[string]struct{}, len(sheets))
	names := make([]string, len(sheets))
	for i, sheet := range sheets {
		base := sanitizeSheetName(sheet.Name)
		if base == "" {
			base = fmt.Sprintf("Sheet%d", i+1)
		}
		candidate := base
		for suffix := 2; ; suffix++ {
			key := strings.ToLower(candidate)
			if _, exists := used[key]; !exists {
				break
			}
			tail := "_" + strconv.Itoa(suffix)
			candidate = truncateUTF16(base, tabf.MaxSheetNameRunes-len(tail)) + tail
			if candidate == "" {
				return nil, errors.New("无法生成合法的工作表名")
			}
		}
		used[strings.ToLower(candidate)] = struct{}{}
		names[i] = candidate
	}
	return names, nil
}

func sanitizeSheetName(name string) string {
	var builder strings.Builder
	for _, r := range name {
		switch r {
		case '[', ']', ':', '\\', '/', '?', '*', '\'':
			builder.WriteByte('_')
		default:
			if unicode.IsControl(r) {
				builder.WriteByte('_')
				continue
			}
			builder.WriteRune(r)
		}
	}
	cleaned := strings.TrimSpace(builder.String())
	return truncateUTF16(cleaned, tabf.MaxSheetNameRunes)
}

// truncateUTF16 按 UTF-16 码元计数，与 Excelize 的 checkSheetName 一致。
func truncateUTF16(text string, max int) string {
	if max <= 0 {
		return ""
	}
	units := utf16.Encode([]rune(text))
	if len(units) <= max {
		return text
	}
	cut := units[:max]
	if utf16.IsSurrogate(rune(cut[len(cut)-1])) {
		cut = cut[:len(cut)-1]
	}
	return string(utf16.Decode(cut))
}

func sortedKeys[V any](values map[int]V) []int {
	keys := make([]int, 0, len(values))
	for key := range values {
		keys = append(keys, key)
	}
	sort.Ints(keys)
	return keys
}

// pixelsToPoints 按 96 DPI 把 CSS 像素换成磅（Excel 行高单位）。
func pixelsToPoints(pixels float64) float64 {
	if pixels <= 0 {
		return 0
	}
	points := math.Min(pixels*0.75, tabf.MaxRowHeightPoints)
	return math.Round(points*100) / 100
}

// pixelsToColWidth 用 Excel 默认字体（最大数字宽度 7px）近似换算列宽字符数。
func pixelsToColWidth(pixels float64) float64 {
	if pixels <= 5 {
		return 0
	}
	width := math.Min((pixels-5)/7, tabf.MaxColumnWidth)
	return math.Round(width*1000) / 1000
}

func activePane(xSplit, ySplit int) string {
	switch {
	case xSplit > 0 && ySplit > 0:
		return "bottomRight"
	case xSplit > 0:
		return "topRight"
	default:
		return "bottomLeft"
	}
}

func hasFormula(workbook *tabf.Workbook) bool {
	for _, sheet := range workbook.Sheets {
		for _, cell := range sheet.Cells {
			if cell.Formula != "" {
				return true
			}
		}
	}
	return false
}

// excelColor 容忍调用方写成 "#RRGGBB" / "#AARRGGBB" / "#RGB"，统一成 RRGGBB。
func excelColor(color string) string {
	text := strings.TrimPrefix(strings.TrimSpace(color), "#")
	if len(text) == 3 {
		text = string([]byte{text[0], text[0], text[1], text[1], text[2], text[2]})
	}
	if len(text) == 8 {
		text = text[2:]
	}
	return strings.ToUpper(text)
}

func boolPtr(value bool) *bool {
	return &value
}
