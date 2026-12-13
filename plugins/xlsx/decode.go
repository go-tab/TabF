package xlsx

import (
	"bytes"
	"context"
	"fmt"
	"math"
	"sort"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"

	"github.com/go-tab/tabf"
)

const (
	maxScanRows    = 100000
	maxScanColumns = 1000
)

// Decode 实现 plugin/v1.Decoder，把 XLSX 字节解码成中性 IR。
func (Plugin) Decode(ctx context.Context, src []byte, opts tabf.Options) (*tabf.Workbook, *tabf.ConvertReport, error) {
	report := tabf.NewReport()
	if err := ctx.Err(); err != nil {
		return nil, report, err
	}
	file, err := excelize.OpenReader(bytes.NewReader(src))
	if err != nil {
		return nil, report, fmt.Errorf("打开 XLSX: %w", err)
	}
	defer func() { _ = file.Close() }()

	decoder := &decoder{
		file:       file,
		report:     report,
		styleCache: map[int]*tabf.Style{},
	}
	workbook, err := decoder.decodeWorkbook()
	if err != nil {
		return nil, report, err
	}
	if err := workbook.Validate(); err != nil {
		return nil, report, fmt.Errorf("XLSX 解码结果不合法: %w", err)
	}
	return workbook, report, nil
}

type decoder struct {
	file       *excelize.File
	report     *tabf.ConvertReport
	styleCache map[int]*tabf.Style
}

func (d *decoder) decodeWorkbook() (*tabf.Workbook, error) {
	props, err := d.file.GetDocProps()
	if err != nil {
		return nil, fmt.Errorf("读取文档属性: %w", err)
	}
	workbook := &tabf.Workbook{
		ID:     props.Identifier,
		Name:   props.Title,
		Sheets: []*tabf.Sheet{},
	}
	sheetNames := d.file.GetSheetList()
	if len(sheetNames) == 0 {
		return nil, fmt.Errorf("XLSX 没有工作表")
	}
	d.report.Add("XLSX_DEFAULT_DIMENSIONS", "$.sheets", "默认行高/列宽由具体行列元数据近似还原")
	for _, name := range sheetNames {
		sheet, err := d.decodeSheet(name)
		if err != nil {
			return nil, fmt.Errorf("解码工作表 %q: %w", name, err)
		}
		workbook.Sheets = append(workbook.Sheets, sheet)
	}
	visible := false
	for _, sheet := range workbook.Sheets {
		if sheet.Hidden == tabf.SheetVisible {
			visible = true
			break
		}
	}
	if !visible {
		workbook.Sheets[0].Hidden = tabf.SheetVisible
		d.report.Add("XLSX_ALL_SHEETS_HIDDEN", "$.sheets.0.hidden", "所有表都不可见，首张表强制改为可见以满足 Excel 约束")
	}
	return workbook, nil
}

func (d *decoder) decodeSheet(name string) (*tabf.Sheet, error) {
	sheet := &tabf.Sheet{
		ID:      name,
		Name:    name,
		Rows:    map[int]tabf.RowMeta{},
		Columns: map[int]tabf.ColumnMeta{},
	}
	visible, err := d.file.GetSheetVisible(name)
	if err != nil {
		return nil, err
	}
	if !visible {
		sheet.Hidden = tabf.SheetHidden
		d.report.Add("XLSX_SHEET_STATE", "$.sheets."+name+".hidden", "Excelize 公开 API 不区分 hidden 与 veryHidden，统一按 hidden 处理")
	}
	endRow, endColumn, err := d.usedRange(name)
	if err != nil {
		return nil, err
	}
	ranges, err := d.decodeMerges(name)
	if err != nil {
		return nil, err
	}
	sheet.Merges = ranges
	if err := d.decodeCells(name, sheet, endRow, endColumn, mergedCoverage(ranges)); err != nil {
		return nil, err
	}
	if err := d.decodePanes(name, sheet); err != nil {
		return nil, err
	}
	if err := d.decodeDimensions(name, sheet, endRow); err != nil {
		return nil, err
	}
	formats, err := d.file.GetConditionalFormats(name)
	if err != nil {
		return nil, err
	}
	sheet.ConditionalFormats = d.decodeConditionalFormats(name, formats)
	sort.Slice(sheet.Cells, func(i, j int) bool {
		if sheet.Cells[i].Row != sheet.Cells[j].Row {
			return sheet.Cells[i].Row < sheet.Cells[j].Row
		}
		return sheet.Cells[i].Column < sheet.Cells[j].Column
	})
	return sheet, nil
}

// mergedCoverage 返回合并区域内除左上角以外的坐标。
// Excelize 的单元格读取 API 会把这些坐标重定向到左上角单元格，
// 若不跳过，合并区域的值、公式和样式会被重复解成多个 IR 单元格。
func mergedCoverage(ranges []tabf.Range) map[[2]int]struct{} {
	covered := map[[2]int]struct{}{}
	for _, item := range ranges {
		for row := item.StartRow; row <= item.EndRow; row++ {
			for column := item.StartColumn; column <= item.EndColumn; column++ {
				if row == item.StartRow && column == item.StartColumn {
					continue
				}
				covered[[2]int{row, column}] = struct{}{}
			}
		}
	}
	return covered
}

func (d *decoder) decodeCells(name string, sheet *tabf.Sheet, endRow, endColumn int, covered map[[2]int]struct{}) error {
	for row := 1; row <= endRow; row++ {
		for column := 1; column <= endColumn; column++ {
			if _, exists := covered[[2]int{row - 1, column - 1}]; exists {
				continue
			}
			address, err := excelize.CoordinatesToCellName(column, row)
			if err != nil {
				return err
			}
			cellType, err := d.file.GetCellType(name, address)
			if err != nil {
				return err
			}
			cell, err := d.decodeCell(name, address, row-1, column-1, cellType)
			if err != nil {
				return err
			}
			if cell != nil {
				sheet.Cells = append(sheet.Cells, cell)
			}
		}
	}
	return nil
}

func (d *decoder) decodeCell(sheet, address string, row, column int, cellType excelize.CellType) (*tabf.Cell, error) {
	raw, err := d.file.GetCellValue(sheet, address, excelize.Options{RawCellValue: true})
	if err != nil {
		return nil, err
	}
	display, err := d.file.GetCellValue(sheet, address, excelize.Options{RawCellValue: false})
	if err != nil {
		return nil, err
	}
	path := sheet + "!" + address
	runs, _ := d.file.GetCellRichText(sheet, address)
	if len(runs) > 0 {
		d.report.Add("XLSX_RICH_TEXT", path, "富文本分段样式不进入 IR v1")
	}

	cell := &tabf.Cell{Row: row, Column: column, Kind: tabf.CellEmpty}
	formula, err := d.file.GetCellFormula(sheet, address)
	if err != nil {
		return nil, err
	}
	if formula != "" {
		cell.Formula = strings.TrimPrefix(strings.TrimSpace(formula), "=")
		cached := parseCachedValue(raw, display)
		if cached == nil {
			d.report.Add("XLSX_FORMULA_CACHE_MISSING", path, "公式没有缓存结果值")
		} else {
			cell.Value = cached
			cell.FormulaValue = cached
			cell.Kind = kindFromValue(cached)
		}
	} else if strings.TrimSpace(raw) != "" {
		switch cellType {
		case excelize.CellTypeBool:
			flag, err := strconv.ParseBool(strings.TrimSpace(raw))
			if err != nil {
				return nil, fmt.Errorf("单元格 %s 布尔值 %q 无法解析", path, raw)
			}
			cell.Kind, cell.Value = tabf.CellBoolean, flag
		case excelize.CellTypeNumber, excelize.CellTypeDate:
			number, err := parseNumber(raw)
			if err != nil {
				return nil, fmt.Errorf("单元格 %s 数字 %q 无法解析: %w", path, raw, err)
			}
			cell.Kind, cell.Value = tabf.CellNumber, number
			if cellType == excelize.CellTypeDate && display != "" && display != raw {
				d.report.Add("XLSX_DATE_SERIAL", path, "日期以序列值 + 数字格式保存，显示文本不单独进入 IR")
			}
		case excelize.CellTypeError:
			cell.Kind, cell.Error, cell.Value = tabf.CellError, raw, raw
		case excelize.CellTypeSharedString, excelize.CellTypeInlineString:
			cell.Kind, cell.Value = tabf.CellString, raw
		case excelize.CellTypeUnset, excelize.CellTypeFormula:
			cached := parseCachedValue(raw, display)
			if cached == nil {
				return nil, nil
			}
			cell.Kind = kindFromValue(cached)
			cell.Value = cached
		default:
			d.report.Add("XLSX_UNKNOWN_CELL_TYPE", path, fmt.Sprintf("未知单元格类型 %v，按空单元格处理", cellType))
			return nil, nil
		}
	}

	style, err := d.styleAt(sheet, address, path)
	if err != nil {
		return nil, err
	}
	cell.Style = style
	if cell.Kind == tabf.CellEmpty && cell.Formula == "" && cell.Style == nil {
		return nil, nil
	}
	return cell, nil
}

func (d *decoder) decodeMerges(name string) ([]tabf.Range, error) {
	merges, err := d.file.GetMergeCells(name, true)
	if err != nil {
		return nil, err
	}
	ranges := make([]tabf.Range, 0, len(merges))
	for i := range merges {
		startColumn, startRow, err := excelize.CellNameToCoordinates(merges[i].GetStartAxis())
		if err != nil {
			return nil, err
		}
		endColumn, endRow, err := excelize.CellNameToCoordinates(merges[i].GetEndAxis())
		if err != nil {
			return nil, err
		}
		ranges = append(ranges, tabf.Range{
			StartRow:    startRow - 1,
			StartColumn: startColumn - 1,
			EndRow:      endRow - 1,
			EndColumn:   endColumn - 1,
		})
	}
	return ranges, nil
}

func (d *decoder) decodePanes(name string, sheet *tabf.Sheet) error {
	panes, err := d.file.GetPanes(name)
	if err != nil {
		return err
	}
	if !panes.Freeze || (panes.XSplit == 0 && panes.YSplit == 0) {
		return nil
	}
	freeze := &tabf.Freeze{XSplit: panes.XSplit, YSplit: panes.YSplit}
	if panes.TopLeftCell != "" {
		column, row, err := excelize.CellNameToCoordinates(panes.TopLeftCell)
		if err != nil {
			return err
		}
		freeze.StartColumn, freeze.StartRow = column-1, row-1
	} else {
		freeze.StartColumn, freeze.StartRow = panes.XSplit, panes.YSplit
	}
	sheet.Freeze = freeze
	return nil
}

func (d *decoder) decodeDimensions(name string, sheet *tabf.Sheet, endRow int) error {
	for row := 1; row <= endRow; row++ {
		height, err := d.file.GetRowHeight(name, row)
		if err != nil {
			return err
		}
		visible, err := d.file.GetRowVisible(name, row)
		if err != nil {
			return err
		}
		meta := tabf.RowMeta{}
		if height > 0 && math.Abs(height-15) > 0.01 {
			meta.Height = pointsToPixels(height)
		}
		meta.Hidden = !visible
		if meta.Height > 0 || meta.Hidden {
			sheet.Rows[row-1] = meta
		}
	}
	// 列元数据可能出现在没有任何单元格的列上（例如只设置了隐藏），
	// 因此不能按单元格使用范围扫描；列数受 maxScanColumns 约束。
	for column := 1; column <= maxScanColumns; column++ {
		columnName, err := excelize.ColumnNumberToName(column)
		if err != nil {
			return err
		}
		width, err := d.file.GetColWidth(name, columnName)
		if err != nil {
			return err
		}
		visible, err := d.file.GetColVisible(name, columnName)
		if err != nil {
			return err
		}
		meta := tabf.ColumnMeta{}
		if width > 0 && math.Abs(width-9.140625) > 0.01 {
			meta.Width = colWidthToPixels(width)
		}
		meta.Hidden = !visible
		if meta.Width > 0 || meta.Hidden {
			sheet.Columns[column-1] = meta
		}
	}
	return nil
}

func (d *decoder) styleAt(sheet, address, path string) (*tabf.Style, error) {
	index, err := d.file.GetCellStyle(sheet, address)
	if err != nil {
		return nil, err
	}
	if index <= 0 {
		return nil, nil
	}
	if cached, exists := d.styleCache[index]; exists {
		return cached, nil
	}
	raw, err := d.file.GetStyle(index)
	if err != nil {
		return nil, err
	}
	style := convertStyle(raw, path, d.report)
	d.styleCache[index] = style
	return style, nil
}

func (d *decoder) decodeConditionalFormats(sheet string, formats map[string][]excelize.ConditionalFormatOptions) []*tabf.ConditionalFormat {
	refs := make([]string, 0, len(formats))
	for ref := range formats {
		refs = append(refs, ref)
	}
	sort.Strings(refs)
	var result []*tabf.ConditionalFormat
	for i, ref := range refs {
		ranges, err := parseConditionalRanges(ref)
		if err != nil {
			d.report.Add("XLSX_CONDITIONAL_FORMATTING", "$.sheets."+sheet+".conditionalFormats."+ref, "区域无法解析: "+err.Error())
			continue
		}
		for j, option := range formats[ref] {
			path := fmt.Sprintf("$.sheets.%s.conditionalFormats.%s.%d", sheet, ref, j)
			cf := d.decodeConditionalOption(path, i, j, option)
			if cf == nil {
				continue
			}
			cf.Ranges = ranges
			result = append(result, cf)
		}
	}
	return result
}

func (d *decoder) decodeConditionalOption(path string, rangeIndex, ruleIndex int, option excelize.ConditionalFormatOptions) *tabf.ConditionalFormat {
	cf := &tabf.ConditionalFormat{
		ID:         fmt.Sprintf("cf-%d-%d", rangeIndex+1, ruleIndex+1),
		StopIfTrue: option.StopIfTrue,
	}
	if option.Format != nil {
		style, err := d.file.GetConditionalStyle(*option.Format)
		if err != nil {
			d.report.Add("XLSX_CONDITIONAL_FORMATTING", path, "条件格式样式无法读取: "+err.Error())
		} else {
			cf.Style = convertStyle(style, path, d.report)
		}
	}
	switch option.Type {
	case "cell":
		cf.Kind = tabf.ConditionalCell
		cf.Operator = reverseConditionalCriteria[option.Criteria]
		if cf.Operator == "" {
			cf.Operator = option.Criteria
		}
		if option.MinValue != "" || option.MaxValue != "" {
			cf.Values = []string{option.MinValue, option.MaxValue}
		} else if option.Value != "" {
			cf.Values = []string{option.Value}
		}
	case "text":
		cf.Kind = tabf.ConditionalText
		cf.Operator = reverseConditionalCriteria[option.Criteria]
		cf.Values = []string{option.Value}
	case "time_period":
		cf.Kind = tabf.ConditionalTimePeriod
		cf.Operator = reverseConditionalCriteria[option.Criteria]
	case "formula":
		cf.Kind = tabf.ConditionalFormula
		expression := option.Criteria
		if expression == "" {
			expression = option.Value
		}
		cf.Values = []string{strings.TrimPrefix(expression, "=")}
	case "average":
		cf.Kind = tabf.ConditionalAverage
		cf.Operator = "greaterThan"
		if !option.AboveAverage {
			cf.Operator = "lessThan"
		}
	case "unique":
		cf.Kind = tabf.ConditionalUnique
	case "duplicate":
		cf.Kind = tabf.ConditionalDuplicate
	case "top":
		cf.Kind = tabf.ConditionalTop
		cf.Percent = option.Percent
		cf.Values = []string{option.Value}
	case "bottom":
		cf.Kind = tabf.ConditionalBottom
		cf.Percent = option.Percent
		cf.Values = []string{option.Value}
	case "2_color_scale", "3_color_scale":
		cf.Kind = tabf.ConditionalColorScale
		cf.Min = xlsxConditionalValue(option.MinType, option.MinValue, option.MinColor)
		cf.Max = xlsxConditionalValue(option.MaxType, option.MaxValue, option.MaxColor)
		if option.Type == "3_color_scale" {
			cf.Mid = xlsxConditionalValue(option.MidType, option.MidValue, option.MidColor)
		}
	case "data_bar":
		cf.Kind = tabf.ConditionalDataBar
		cf.Min = xlsxConditionalValue(option.MinType, option.MinValue, "")
		cf.Max = xlsxConditionalValue(option.MaxType, option.MaxValue, "")
		cf.BarColor = excelColor(option.BarColor)
		cf.BarOnly = option.BarOnly
		cf.BarSolid = option.BarSolid
	case "icon_set", "iconSet":
		cf.Kind = tabf.ConditionalIconSet
		cf.IconStyle = option.IconStyle
		cf.IconsOnly = option.IconsOnly
		cf.ReverseIcons = option.ReverseIcons
	default:
		d.report.Add("XLSX_CONDITIONAL_FORMATTING", path, "v0.1 不支持读回条件格式类型 "+option.Type)
		return nil
	}
	if cf.Style != nil && cf.Style.IsEmpty() {
		cf.Style = nil
	}
	return cf
}

func xlsxConditionalValue(valueType, rawValue, color string) *tabf.ConditionalValue {
	return &tabf.ConditionalValue{
		Type:  valueType,
		Value: rawValue,
		Color: excelColor(color),
	}
}

func parseConditionalRanges(ref string) ([]tabf.Range, error) {
	ranges := make([]tabf.Range, 0, 1)
	for _, part := range strings.Fields(ref) {
		cells := strings.Split(part, ":")
		startColumn, startRow, err := excelize.CellNameToCoordinates(cells[0])
		if err != nil {
			return nil, err
		}
		endColumn, endRow := startColumn, startRow
		if len(cells) > 1 {
			endColumn, endRow, err = excelize.CellNameToCoordinates(cells[1])
			if err != nil {
				return nil, err
			}
		}
		ranges = append(ranges, tabf.Range{
			StartRow: startRow - 1, StartColumn: startColumn - 1,
			EndRow: endRow - 1, EndColumn: endColumn - 1,
		})
	}
	return ranges, nil
}

var reverseConditionalCriteria = map[string]string{
	">": "greaterThan", "greater than": "greaterThan",
	">=": "greaterThanOrEqual", "greater than or equal to": "greaterThanOrEqual",
	"<": "lessThan", "less than": "lessThan",
	"<=": "lessThanOrEqual", "less than or equal to": "lessThanOrEqual",
	"=": "equal", "==": "equal", "equal to": "equal",
	"!=": "notEqual", "<>": "notEqual", "not equal to": "notEqual",
	"between": "between", "not between": "notBetween",
	"begins with": "beginsWith", "ends with": "endsWith",
	"containing": "containsText", "not containing": "notContainsText",
	"today": "today", "yesterday": "yesterday", "tomorrow": "tomorrow",
	"last 7 days": "last7Days", "this month": "thisMonth", "last month": "lastMonth",
	"continue month": "nextMonth", "this week": "thisWeek", "last week": "lastWeek",
	"continue week": "nextWeek",
}

func convertStyle(raw *excelize.Style, path string, report *tabf.ConvertReport) *tabf.Style {
	if raw == nil {
		return nil
	}
	style := &tabf.Style{}
	if raw.Font != nil {
		font := raw.Font
		style.FontFamily = font.Family
		style.FontSize = font.Size
		style.Bold = font.Bold
		style.Italic = font.Italic
		style.Underline = font.Underline != ""
		style.Strike = font.Strike
		style.FontColor = excelColor(font.Color)
		if font.Color == "" && (font.ColorTheme != nil || font.ColorIndexed != 0) {
			report.Add("XLSX_THEME_COLOR", path, "主题色/索引色无法还原成 RRGGBB")
		}
	}
	if len(raw.Fill.Color) > 0 {
		if raw.Fill.Type == "pattern" || raw.Fill.Type == "" {
			style.Background = excelColor(raw.Fill.Color[0])
		} else {
			report.Add("XLSX_FILL_TYPE", path, fmt.Sprintf("填充类型 %q 不进入 IR v1", raw.Fill.Type))
		}
	}
	if raw.Alignment != nil {
		alignment := raw.Alignment
		if alignment.Horizontal != "" {
			if _, ok := knownHorizontalAligns[tabf.HorizontalAlign(alignment.Horizontal)]; ok {
				style.HorizontalAlign = tabf.HorizontalAlign(alignment.Horizontal)
			} else {
				report.Add("XLSX_ALIGNMENT", path, fmt.Sprintf("水平对齐 %q 不进入 IR v1", alignment.Horizontal))
			}
		}
		if alignment.Vertical != "" {
			if _, ok := knownVerticalAligns[tabf.VerticalAlign(alignment.Vertical)]; ok {
				style.VerticalAlign = tabf.VerticalAlign(alignment.Vertical)
			} else {
				report.Add("XLSX_ALIGNMENT", path, fmt.Sprintf("垂直对齐 %q 不进入 IR v1", alignment.Vertical))
			}
		}
		style.WrapText = alignment.WrapText
		style.TextRotation = alignment.TextRotation
	}
	if raw.CustomNumFmt != nil && *raw.CustomNumFmt != "" {
		style.NumberFormat = *raw.CustomNumFmt
	} else if raw.NumFmt != 0 {
		if pattern, exists := builtinNumFormats[raw.NumFmt]; exists {
			style.NumberFormat = pattern
		} else {
			report.Add("XLSX_BUILTIN_NUMFMT", path, fmt.Sprintf("内置数字格式 %d 未映射", raw.NumFmt))
		}
	}
	for _, border := range raw.Border {
		lineStyle, exists := excelBorderStyleNames[border.Style]
		if !exists {
			report.Add("XLSX_BORDER", path, fmt.Sprintf("边框样式索引 %d 未映射", border.Style))
			continue
		}
		line := &tabf.Border{Style: lineStyle, Color: excelColor(border.Color)}
		switch border.Type {
		case "left":
			style.Borders.Left = line
		case "right":
			style.Borders.Right = line
		case "top":
			style.Borders.Top = line
		case "bottom":
			style.Borders.Bottom = line
		}
	}
	if style.IsEmpty() {
		return nil
	}
	return style
}

var excelBorderStyleNames = func() map[int]tabf.BorderStyle {
	out := map[int]tabf.BorderStyle{}
	for name, code := range excelBorderStyles {
		if name != tabf.BorderNone {
			out[code] = name
		}
	}
	return out
}()

var knownHorizontalAligns = map[tabf.HorizontalAlign]struct{}{
	tabf.AlignLeft: {}, tabf.AlignCenter: {}, tabf.AlignRight: {},
	tabf.AlignJustify: {}, tabf.AlignDistributed: {},
}

var knownVerticalAligns = map[tabf.VerticalAlign]struct{}{
	tabf.VAlignTop: {}, tabf.VAlignMiddle: {}, tabf.VAlignBottom: {},
	tabf.VAlignJustify: {}, tabf.VAlignDistributed: {},
}

var builtinNumFormats = map[int]string{
	0: "", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00",
	9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
	14: "mm-dd-yy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy",
	18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss",
	22: "m/d/yy h:mm", 37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)",
	39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)",
	45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@",
}

// usedRange 通过 Rows / Cols 迭代器确定真实使用范围：
// 不依赖 XLSX 的 dimension 声明（它可能恒为 A1），也把「只有样式、没有值」的
// 空单元格计入列范围——Rows().Columns() 会跳过这类单元格。
func (d *decoder) usedRange(name string) (endRow, endColumn int, err error) {
	rows, err := d.file.Rows(name)
	if err != nil {
		return 0, 0, err
	}
	for rows.Next() {
		endRow++
		if _, err := rows.Columns(); err != nil {
			_ = rows.Close()
			return 0, 0, err
		}
	}
	if err := rows.Error(); err != nil {
		_ = rows.Close()
		return 0, 0, err
	}
	if err := rows.Close(); err != nil {
		return 0, 0, err
	}
	cols, err := d.file.Cols(name)
	if err != nil {
		return 0, 0, err
	}
	for cols.Next() {
		endColumn++
	}
	if err := cols.Error(); err != nil {
		return 0, 0, err
	}
	if endRow == 0 {
		endRow = 1
	}
	if endColumn == 0 {
		endColumn = 1
	}
	if endRow > maxScanRows {
		d.report.Add("XLSX_LARGE_RANGE", "$.sheets."+name, fmt.Sprintf("工作表超过 %d 行，仅扫描前 %d 行", maxScanRows, maxScanRows))
		endRow = maxScanRows
	}
	if endColumn > maxScanColumns {
		d.report.Add("XLSX_LARGE_RANGE", "$.sheets."+name, fmt.Sprintf("工作表超过 %d 列，仅扫描前 %d 列", maxScanColumns, maxScanColumns))
		endColumn = maxScanColumns
	}
	return endRow, endColumn, nil
}

func parseNumber(text string) (any, error) {
	cleaned := strings.ReplaceAll(strings.TrimSpace(text), ",", "")
	if integer, err := strconv.ParseInt(cleaned, 10, 64); err == nil {
		return integer, nil
	}
	number, err := strconv.ParseFloat(cleaned, 64)
	if err != nil {
		return nil, err
	}
	return number, nil
}

func parseCachedValue(raw, display string) any {
	text := strings.TrimSpace(raw)
	if text == "" {
		return nil
	}
	if strings.EqualFold(display, "TRUE") || strings.EqualFold(display, "FALSE") {
		if flag, err := strconv.ParseBool(text); err == nil {
			return flag
		}
		if flag, err := strconv.ParseBool(display); err == nil {
			return flag
		}
	}
	if number, err := parseNumber(text); err == nil {
		return number
	}
	return text
}

func kindFromValue(value any) tabf.CellKind {
	switch value.(type) {
	case bool:
		return tabf.CellBoolean
	case int64, float64:
		return tabf.CellNumber
	default:
		return tabf.CellString
	}
}

func pointsToPixels(points float64) float64 {
	return math.Round((points/0.75)*100) / 100
}

func colWidthToPixels(width float64) float64 {
	return math.Round((width*7+5)*100) / 100
}
