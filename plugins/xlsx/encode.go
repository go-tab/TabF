// Package xlsx 实现 XLSX/OOXML 插件（基于 Excelize）。
//
// 写出端只负责中性契约到 OOXML 的映射：像素换算、样式去重、工作表名清洗、
// 跨表公式引用重写与公式重算标记。它不理解任何前端编辑引擎的私有字段。
package xlsx

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"math"
	"sort"
	"strconv"
	"strings"
	"unicode"
	"unicode/utf16"

	"github.com/xuri/excelize/v2"

	"github.com/go-tab/tabf"
)

// Encode 实现 plugin/v1.Encoder，把中性 IR 编码成 XLSX 字节。
func (Plugin) Encode(ctx context.Context, wb *tabf.Workbook, opts tabf.Options) ([]byte, *tabf.ConvertReport, error) {
	report := tabf.NewReport()
	if err := ctx.Err(); err != nil {
		return nil, report, err
	}
	file, err := encodeFile(wb, report)
	if err != nil {
		return nil, report, err
	}
	defer func() { _ = file.Close() }()
	buffer, err := file.WriteToBuffer()
	if err != nil {
		return nil, report, fmt.Errorf("生成 XLSX: %w", err)
	}
	return buffer.Bytes(), report, nil
}

func encodeFile(wb *tabf.Workbook, report *tabf.ConvertReport) (*excelize.File, error) {
	if err := wb.Validate(); err != nil {
		return nil, err
	}
	names, nameMap, err := sheetNames(wb.Sheets)
	if err != nil {
		return nil, err
	}
	if wb.ID != "" {
		report.Add("XLSX_WORKBOOK_ID", "$.id", "XLSX 不保存工作簿 ID")
	}
	for key := range wb.Extensions {
		report.Add("XLSX_WORKBOOK_EXTENSIONS", "$.extensions."+key, "工作簿扩展不写入 XLSX")
	}

	encoder := &encoder{
		file:     excelize.NewFile(),
		styles:   make(map[string]int),
		cfStyles: make(map[string]int),
		report:   report,
		nameMap:  nameMap,
	}
	success := false
	defer func() {
		if !success {
			_ = encoder.file.Close()
		}
	}()

	for i := range wb.Sheets {
		if i == 0 {
			if err := encoder.file.SetSheetName("Sheet1", names[0]); err != nil {
				return nil, fmt.Errorf("命名工作表 %q: %w", names[0], err)
			}
		} else if _, err := encoder.file.NewSheet(names[i]); err != nil {
			return nil, fmt.Errorf("创建工作表 %q: %w", names[i], err)
		}
	}
	activeSet := false
	for i, sheet := range wb.Sheets {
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
	if wb.Name != "" {
		if err := encoder.file.SetDocProps(&excelize.DocProperties{Title: wb.Name}); err != nil {
			return nil, fmt.Errorf("写入工作簿属性: %w", err)
		}
	}

	for i, sheet := range wb.Sheets {
		if err := encoder.writeSheet(names[i], sheet); err != nil {
			return nil, fmt.Errorf("写入工作表 %q: %w", sheet.Name, err)
		}
	}
	if hasFormula(wb) {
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
	file     *excelize.File
	styles   map[string]int
	cfStyles map[string]int
	report   *tabf.ConvertReport
	nameMap  map[string]string
}

func (e *encoder) writeSheet(name string, sheet *tabf.Sheet) error {
	for key := range sheet.Extensions {
		e.report.Add("XLSX_SHEET_EXTENSIONS", "$.sheets."+name+".extensions."+key, "工作表扩展不写入 XLSX")
	}
	for _, cell := range sheet.Cells {
		address, err := excelize.CoordinatesToCellName(cell.Column+1, cell.Row+1)
		if err != nil {
			return err
		}
		if cell.Formula != "" {
			formula := strings.TrimPrefix(cell.Formula, "=")
			formula = rewriteFormula(formula, e.nameMap, e.report, address)
			if err := e.file.SetCellFormula(name, address, formula); err != nil {
				return fmt.Errorf("单元格 %s 公式: %w", address, err)
			}
			if cell.FormulaValue != nil {
				e.report.Add("XLSX_FORMULA_CACHE", name+"!"+address, "Excelize 写出公式时不写缓存结果值")
			}
		} else if cell.Kind == tabf.CellError && cell.Error != "" {
			if err := e.file.SetCellValue(name, address, cell.Error); err != nil {
				return fmt.Errorf("单元格 %s 错误码: %w", address, err)
			}
			e.report.Add("XLSX_ERROR_CELL", name+"!"+address, "Excel 错误码按普通字符串写出")
		} else if cell.Kind != tabf.CellEmpty && cell.Value != nil {
			if err := e.file.SetCellValue(name, address, cell.Value); err != nil {
				return fmt.Errorf("单元格 %s 值: %w", address, err)
			}
		}
		if cell.Display != "" {
			e.report.Add("XLSX_DISPLAY_VALUE", name+"!"+address, "格式化显示值由 Excel 依据数字格式重新生成")
		}
		if len(cell.RichText) > 0 {
			e.report.Add("XLSX_RICH_TEXT", name+"!"+address, "富文本分段样式不写入 XLSX v0.1")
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
	if err := e.writeConditionalFormats(name, sheet); err != nil {
		return err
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
	converted, err := excelStyle(style)
	if err != nil {
		return 0, err
	}
	id, err := e.file.NewStyle(converted)
	if err != nil {
		return 0, err
	}
	e.styles[string(key)] = id
	return id, nil
}

func (e *encoder) conditionalStyleID(style *tabf.Style) (int, error) {
	key, err := json.Marshal(style)
	if err != nil {
		return 0, err
	}
	if id, exists := e.cfStyles[string(key)]; exists {
		return id, nil
	}
	converted, err := excelStyle(style)
	if err != nil {
		return 0, err
	}
	id, err := e.file.NewConditionalStyle(converted)
	if err != nil {
		return 0, err
	}
	e.cfStyles[string(key)] = id
	return id, nil
}

func excelStyle(style *tabf.Style) (*excelize.Style, error) {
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
			return nil, fmt.Errorf("不支持的边框线型 %q", side.border.Style)
		}
		converted.Border = append(converted.Border, excelize.Border{
			Type:  side.name,
			Style: index,
			Color: excelColor(side.border.Color),
		})
	}
	return converted, nil
}

func (e *encoder) writeConditionalFormats(name string, sheet *tabf.Sheet) error {
	for _, cf := range sheet.ConditionalFormats {
		ref, err := conditionalRangeRef(cf.Ranges)
		if err != nil {
			return fmt.Errorf("条件格式 %q 区域: %w", cf.ID, err)
		}
		option, ok := e.conditionalOption(name, cf)
		if !ok {
			continue
		}
		if err := e.file.SetConditionalFormat(name, ref, []excelize.ConditionalFormatOptions{option}); err != nil {
			return fmt.Errorf("写入条件格式 %q: %w", cf.ID, err)
		}
	}
	return nil
}

func (e *encoder) conditionalOption(sheetName string, cf *tabf.ConditionalFormat) (excelize.ConditionalFormatOptions, bool) {
	option := excelize.ConditionalFormatOptions{StopIfTrue: cf.StopIfTrue}
	path := "$.sheets." + sheetName + ".conditionalFormats." + cf.ID
	if cf.Style != nil && !cf.Style.IsEmpty() {
		id, err := e.conditionalStyleID(cf.Style)
		if err != nil {
			e.report.Add("XLSX_CONDITIONAL_FORMATTING", path, "条件格式样式无法创建: "+err.Error())
			return option, false
		}
		option.Format = &id
	}
	firstCell, err := excelize.CoordinatesToCellName(cf.Ranges[0].StartColumn+1, cf.Ranges[0].StartRow+1)
	if err != nil {
		e.report.Add("XLSX_CONDITIONAL_FORMATTING", path, err.Error())
		return option, false
	}
	switch cf.Kind {
	case tabf.ConditionalCell:
		option.Type = "cell"
		option.Criteria = conditionalCriteria[cf.Operator]
		if cf.Operator == "between" || cf.Operator == "notBetween" {
			if len(cf.Values) > 0 {
				option.MinValue = cf.Values[0]
			}
			if len(cf.Values) > 1 {
				option.MaxValue = cf.Values[1]
			}
		} else if len(cf.Values) > 0 {
			option.Value = cf.Values[0]
		}
	case tabf.ConditionalText:
		option.Type = "text"
		option.Criteria = conditionalCriteria[cf.Operator]
		if len(cf.Values) > 0 {
			option.Value = cf.Values[0]
		}
	case tabf.ConditionalTimePeriod:
		option.Type = "time_period"
		option.Criteria = conditionalCriteria[cf.Operator]
	case tabf.ConditionalFormula:
		option.Type = "formula"
		if len(cf.Values) > 0 {
			formula := strings.TrimPrefix(cf.Values[0], "=")
			option.Criteria = rewriteFormula(formula, e.nameMap, e.report, firstCell)
		}
	case tabf.ConditionalAverage:
		if cf.Operator == "equal" || cf.Operator == "notEqual" {
			// Excelize 的 average 类型只能表达高于/低于平均；等值用公式条件精确表达。
			option.Type = "formula"
			operator := "="
			if cf.Operator == "notEqual" {
				operator = "<>"
			}
			option.Criteria = firstCell + operator + "AVERAGE(" + conditionalAbsoluteRangeRef(cf.Ranges) + ")"
			break
		}
		option.Type = "average"
		option.Criteria = "="
		switch cf.Operator {
		case "", "greaterThan", "greaterThanOrEqual":
			option.AboveAverage = true
		case "lessThan", "lessThanOrEqual":
			option.AboveAverage = false
		default:
			e.report.Add("XLSX_CONDITIONAL_FORMATTING", path, "v0.1 不支持平均值条件 "+cf.Operator)
			return option, false
		}
	case tabf.ConditionalIconSet:
		option.Format = nil
		option.Type = "icon_set"
		if _, exists := excelizeIconStyles[cf.IconStyle]; !exists {
			e.report.Add("XLSX_CONDITIONAL_FORMATTING", path, "Excelize 不支持图标集 "+cf.IconStyle)
			return option, false
		}
		option.IconStyle = cf.IconStyle
		option.IconsOnly = cf.IconsOnly
		option.ReverseIcons = cf.ReverseIcons
	case tabf.ConditionalUnique:
		option.Type, option.Criteria = "unique", "="
	case tabf.ConditionalDuplicate:
		option.Type, option.Criteria = "duplicate", "="
	case tabf.ConditionalTop, tabf.ConditionalBottom:
		option.Type, option.Criteria = string(cf.Kind), "="
		option.Percent = cf.Percent
		if len(cf.Values) > 0 {
			option.Value = cf.Values[0]
		}
	case tabf.ConditionalColorScale:
		option.Format = nil
		option.Criteria = "="
		switch {
		case cf.Min != nil && cf.Mid != nil && cf.Max != nil:
			option.Type = "3_color_scale"
			option.MidType, option.MidValue, option.MidColor = conditionalValueParts(cf.Mid)
		case cf.Min != nil && cf.Max != nil:
			option.Type = "2_color_scale"
		default:
			e.report.Add("XLSX_CONDITIONAL_FORMATTING", path, "色阶端点不是 2/3 个")
			return option, false
		}
		option.MinType, option.MinValue, option.MinColor = conditionalValueParts(cf.Min)
		option.MaxType, option.MaxValue, option.MaxColor = conditionalValueParts(cf.Max)
	case tabf.ConditionalDataBar:
		option.Format = nil
		option.Type, option.Criteria = "data_bar", "="
		if cf.Min != nil {
			option.MinType, option.MinValue, _ = conditionalValueParts(cf.Min)
		}
		if cf.Max != nil {
			option.MaxType, option.MaxValue, _ = conditionalValueParts(cf.Max)
		}
		option.BarColor = cf.BarColor
		option.BarOnly = cf.BarOnly
		option.BarSolid = cf.BarSolid
	default:
		e.report.Add("XLSX_CONDITIONAL_FORMATTING", path, "v0.1 不支持写出条件格式类型 "+string(cf.Kind))
		return option, false
	}
	if option.Type == "cell" || option.Type == "text" || option.Type == "time_period" {
		if option.Criteria == "" {
			e.report.Add("XLSX_CONDITIONAL_FORMATTING", path, "v0.1 不支持条件操作符 "+cf.Operator)
			return option, false
		}
	}
	return option, true
}

func conditionalRangeRef(ranges []tabf.Range) (string, error) {
	refs := make([]string, 0, len(ranges))
	for _, item := range ranges {
		start, err := excelize.CoordinatesToCellName(item.StartColumn+1, item.StartRow+1)
		if err != nil {
			return "", err
		}
		if item.StartRow == item.EndRow && item.StartColumn == item.EndColumn {
			refs = append(refs, start)
			continue
		}
		end, err := excelize.CoordinatesToCellName(item.EndColumn+1, item.EndRow+1)
		if err != nil {
			return "", err
		}
		refs = append(refs, start+":"+end)
	}
	return strings.Join(refs, " "), nil
}

func conditionalAbsoluteRangeRef(ranges []tabf.Range) string {
	refs := make([]string, 0, len(ranges))
	for _, item := range ranges {
		startColumn, _ := excelize.ColumnNumberToName(item.StartColumn + 1)
		endColumn, _ := excelize.ColumnNumberToName(item.EndColumn + 1)
		refs = append(refs, fmt.Sprintf("$%s$%d:$%s$%d", startColumn, item.StartRow+1, endColumn, item.EndRow+1))
	}
	return strings.Join(refs, ",")
}

func conditionalValueParts(value *tabf.ConditionalValue) (valueType, rawValue, color string) {
	if value == nil {
		return "", "", ""
	}
	return value.Type, value.Value, value.Color
}

var excelizeIconStyles = map[string]struct{}{
	"3Arrows": {}, "3ArrowsGray": {}, "3Flags": {}, "3Signs": {}, "3Stars": {},
	"3Symbols": {}, "3Symbols2": {}, "3TrafficLights1": {}, "3TrafficLights2": {},
	"3Triangles": {}, "4Arrows": {}, "4ArrowsGray": {}, "4Rating": {},
	"4RedToBlack": {}, "4TrafficLights": {}, "5Arrows": {}, "5ArrowsGray": {},
	"5Boxes": {}, "5Quarters": {}, "5Rating": {},
}

var conditionalCriteria = map[string]string{
	"greaterThan":        ">",
	"greaterThanOrEqual": ">=",
	"lessThan":           "<",
	"lessThanOrEqual":    "<=",
	"equal":              "=",
	"notEqual":           "!=",
	"between":            "between",
	"notBetween":         "not between",
	"beginsWith":         "begins with",
	"endsWith":           "ends with",
	"containsText":       "containing",
	"notContainsText":    "not containing",
	"today":              "today",
	"yesterday":          "yesterday",
	"tomorrow":           "tomorrow",
	"last7Days":          "last 7 days",
	"thisMonth":          "this month",
	"lastMonth":          "last month",
	"nextMonth":          "continue month",
	"thisWeek":           "this week",
	"lastWeek":           "last week",
	"nextWeek":           "continue week",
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

// sheetNames 把中性工作表名清洗成 Excel 允许且互不冲突的名称，
// 并返回「原始表名小写 → 清洗后名称」的映射，供跨表公式重写使用。
func sheetNames(sheets []*tabf.Sheet) ([]string, map[string]string, error) {
	used := make(map[string]struct{}, len(sheets))
	names := make([]string, len(sheets))
	nameMap := make(map[string]string, len(sheets))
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
				return nil, nil, errors.New("无法生成合法的工作表名")
			}
		}
		used[strings.ToLower(candidate)] = struct{}{}
		names[i] = candidate
		originalKey := strings.ToLower(sheet.Name)
		if _, exists := nameMap[originalKey]; !exists {
			nameMap[originalKey] = candidate
		}
	}
	return names, nameMap, nil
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
