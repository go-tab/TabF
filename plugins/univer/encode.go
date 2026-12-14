package univer

import (
	"context"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"fmt"
	"sort"
	"strconv"
	"strings"

	"github.com/go-tab/tabf"
)

type encodedWorkbook struct {
	ID         string                  `json:"id,omitempty"`
	Name       string                  `json:"name,omitempty"`
	AppVersion string                  `json:"appVersion,omitempty"`
	Locale     string                  `json:"locale,omitempty"`
	SheetOrder []string                `json:"sheetOrder,omitempty"`
	Styles     map[string]encodedStyle `json:"styles,omitempty"`
	Sheets     map[string]encodedSheet `json:"sheets,omitempty"`
	Resources  json.RawMessage         `json:"resources,omitempty"`
}

type encodedSheet struct {
	ID                 string                            `json:"id"`
	Name               string                            `json:"name"`
	Hidden             *int                              `json:"hidden,omitempty"`
	Freeze             *encodedFreeze                    `json:"freeze,omitempty"`
	DefaultRowHeight   *float64                          `json:"defaultRowHeight,omitempty"`
	DefaultColumnWidth *float64                          `json:"defaultColumnWidth,omitempty"`
	MergeData          []rangeSnapshot                   `json:"mergeData,omitempty"`
	CellData           map[string]map[string]encodedCell `json:"cellData,omitempty"`
	RowData            map[string]encodedDimension       `json:"rowData,omitempty"`
	ColumnData         map[string]encodedDimension       `json:"columnData,omitempty"`
}

type encodedFreeze struct {
	XSplit      int `json:"xSplit"`
	YSplit      int `json:"ySplit"`
	StartRow    int `json:"startRow"`
	StartColumn int `json:"startColumn"`
}

type encodedCell struct {
	V any     `json:"v,omitempty"`
	T *int    `json:"t,omitempty"`
	F *string `json:"f,omitempty"`
	S *string `json:"s,omitempty"`
}

type encodedDimension struct {
	H  *float64 `json:"h,omitempty"`
	W  *float64 `json:"w,omitempty"`
	HD *int     `json:"hd,omitempty"`
	S  *string  `json:"s,omitempty"`
}

type encodedStyle struct {
	FF *string              `json:"ff,omitempty"`
	FS *float64             `json:"fs,omitempty"`
	IT *int                 `json:"it,omitempty"`
	BL *int                 `json:"bl,omitempty"`
	UL *encodedDecoration   `json:"ul,omitempty"`
	ST *encodedDecoration   `json:"st,omitempty"`
	BG *encodedColor        `json:"bg,omitempty"`
	CL *encodedColor        `json:"cl,omitempty"`
	N  *encodedNumberFormat `json:"n,omitempty"`
	BD *encodedBorders      `json:"bd,omitempty"`
	HT *int                 `json:"ht,omitempty"`
	VT *int                 `json:"vt,omitempty"`
	TB *int                 `json:"tb,omitempty"`
	TR *encodedTextRotation `json:"tr,omitempty"`
}

type encodedDecoration struct {
	S *int `json:"s,omitempty"`
}

type encodedColor struct {
	RGB string `json:"rgb"`
}

type encodedNumberFormat struct {
	Pattern string `json:"pattern"`
}

type encodedTextRotation struct {
	A *float64 `json:"a,omitempty"`
	V *int     `json:"v,omitempty"`
}

type encodedBorders struct {
	T *encodedBorder `json:"t,omitempty"`
	R *encodedBorder `json:"r,omitempty"`
	B *encodedBorder `json:"b,omitempty"`
	L *encodedBorder `json:"l,omitempty"`
}

type encodedBorder struct {
	S  *int          `json:"s,omitempty"`
	CL *encodedColor `json:"cl,omitempty"`
}

type encodedConditionalRule struct {
	Ranges     []rangeSnapshot          `json:"ranges"`
	CfID       string                   `json:"cfId"`
	StopIfTrue bool                     `json:"stopIfTrue"`
	Rule       encodedConditionalConfig `json:"rule"`
}

type encodedConditionalConfig struct {
	Type        string        `json:"type"`
	SubType     string        `json:"subType,omitempty"`
	Operator    string        `json:"operator,omitempty"`
	Value       any           `json:"value,omitempty"`
	Style       *encodedStyle `json:"style,omitempty"`
	IsBottom    bool          `json:"isBottom,omitempty"`
	IsPercent   bool          `json:"isPercent,omitempty"`
	IsShowValue bool          `json:"isShowValue,omitempty"`
	Config      any           `json:"config,omitempty"`
}

type encodedConditionalValue struct {
	Type  string `json:"type"`
	Value any    `json:"value,omitempty"`
}

type encodedColorScaleEntry struct {
	Index int                     `json:"index"`
	Color string                  `json:"color"`
	Value encodedConditionalValue `json:"value"`
}

type encodedDataBarConfig struct {
	Min           encodedConditionalValue `json:"min"`
	Max           encodedConditionalValue `json:"max"`
	IsGradient    bool                    `json:"isGradient"`
	PositiveColor string                  `json:"positiveColor"`
	NativeColor   string                  `json:"nativeColor"`
}

type encodedIconConfig struct {
	Operator string                   `json:"operator,omitempty"`
	Value    *encodedConditionalValue `json:"value,omitempty"`
	IconType string                   `json:"iconType"`
	IconID   string                   `json:"iconId"`
}

// Encode 实现 plugin/v1.Encoder，把中性 IR 编码成 Univer IWorkbookData 快照。
func (Plugin) Encode(ctx context.Context, wb *tabf.Workbook, opts tabf.Options) ([]byte, *tabf.ConvertReport, error) {
	report := tabf.NewReport()
	if err := ctx.Err(); err != nil {
		return nil, report, err
	}
	if err := wb.Validate(); err != nil {
		return nil, report, fmt.Errorf("Univer 编码前校验失败: %w", err)
	}

	appVersion := extensionString(wb.Extensions, "univer.appVersion")
	if appVersion == "" {
		appVersion = "1.6.2"
	}
	if opts.SchemaVersion != "" {
		appVersion = opts.SchemaVersion
	}
	locale := extensionString(wb.Extensions, "univer.locale")
	if locale == "" {
		locale = "zhCN"
	}
	reportUnknownExtensions(wb.Extensions, map[string]struct{}{
		"univer.appVersion": {}, "univer.locale": {},
	}, "$.extensions", report)

	id := wb.ID
	if id == "" {
		id = "tabf-workbook"
	}
	encoded := encodedWorkbook{
		ID:         id,
		Name:       wb.Name,
		AppVersion: appVersion,
		Locale:     locale,
		Styles:     map[string]encodedStyle{},
		Sheets:     map[string]encodedSheet{},
	}
	table := &styleTable{
		styles: encoded.Styles,
		ids:    map[string]string{},
	}

	seen := map[string]struct{}{}
	for i, sheet := range wb.Sheets {
		sheetID := sheet.ID
		if sheetID == "" {
			sheetID = fmt.Sprintf("sheet-%d", i+1)
		}
		if _, exists := seen[sheetID]; exists {
			return nil, report, fmt.Errorf("工作表 ID %q 重复", sheetID)
		}
		seen[sheetID] = struct{}{}
		encoded.SheetOrder = append(encoded.SheetOrder, sheetID)
		encodedSheetData, err := encodeSheet(sheetID, sheet, table, report)
		if err != nil {
			return nil, report, err
		}
		encoded.Sheets[sheetID] = encodedSheetData
	}
	resources, err := encodeConditionalResources(wb, report)
	if err != nil {
		return nil, report, err
	}
	encoded.Resources = resources

	data, err := json.MarshalIndent(encoded, "", "  ")
	if err != nil {
		return nil, report, fmt.Errorf("序列化 Univer 快照: %w", err)
	}
	return data, report, nil
}

func encodeSheet(id string, sheet *tabf.Sheet, table *styleTable, report *tabf.ConvertReport) (encodedSheet, error) {
	out := encodedSheet{ID: id, Name: sheet.Name}
	if sheet.Hidden != tabf.SheetVisible {
		out.Hidden = intPtr(int(sheet.Hidden))
	}
	if sheet.DefaultRowHeight > 0 {
		out.DefaultRowHeight = floatPtr(sheet.DefaultRowHeight)
	}
	if sheet.DefaultColumnWidth > 0 {
		out.DefaultColumnWidth = floatPtr(sheet.DefaultColumnWidth)
	}
	if sheet.Freeze != nil && (sheet.Freeze.XSplit > 0 || sheet.Freeze.YSplit > 0) {
		out.Freeze = &encodedFreeze{
			XSplit:      sheet.Freeze.XSplit,
			YSplit:      sheet.Freeze.YSplit,
			StartRow:    sheet.Freeze.StartRow,
			StartColumn: sheet.Freeze.StartColumn,
		}
	}
	for _, merge := range sheet.Merges {
		out.MergeData = append(out.MergeData, rangeSnapshot{
			StartRow:    merge.StartRow,
			EndRow:      merge.EndRow,
			StartColumn: merge.StartColumn,
			EndColumn:   merge.EndColumn,
		})
	}
	for key := range sheet.Extensions {
		report.Add("UNIVER_SHEET_EXTENSIONS", "$.sheets."+id+".extensions."+key, "引擎私有扩展不写回 Univer 快照")
	}

	cells := append([]*tabf.Cell(nil), sheet.Cells...)
	sort.Slice(cells, func(i, j int) bool {
		if cells[i] == nil || cells[j] == nil {
			return cells[j] == nil
		}
		if cells[i].Row != cells[j].Row {
			return cells[i].Row < cells[j].Row
		}
		return cells[i].Column < cells[j].Column
	})
	for _, cell := range cells {
		if cell == nil {
			continue
		}
		rowKey := strconv.Itoa(cell.Row)
		columnKey := strconv.Itoa(cell.Column)
		if out.CellData == nil {
			out.CellData = map[string]map[string]encodedCell{}
		}
		if out.CellData[rowKey] == nil {
			out.CellData[rowKey] = map[string]encodedCell{}
		}
		path := fmt.Sprintf("$.sheets.%s.cellData.%s.%s", id, rowKey, columnKey)
		encodedCellData, err := encodeCell(cell, table, path, report)
		if err != nil {
			return out, err
		}
		out.CellData[rowKey][columnKey] = encodedCellData
	}

	for _, row := range sortedIntKeys(sheet.Rows) {
		path := fmt.Sprintf("$.sheets.%s.rowData.%d", id, row)
		dimension := encodeRowMeta(sheet.Rows[row], table, path, report)
		if dimensionHasContent(dimension) {
			if out.RowData == nil {
				out.RowData = map[string]encodedDimension{}
			}
			out.RowData[strconv.Itoa(row)] = dimension
		}
	}
	for _, column := range sortedIntKeys(sheet.Columns) {
		path := fmt.Sprintf("$.sheets.%s.columnData.%d", id, column)
		dimension := encodeColumnMeta(sheet.Columns[column], table, path, report)
		if dimensionHasContent(dimension) {
			if out.ColumnData == nil {
				out.ColumnData = map[string]encodedDimension{}
			}
			out.ColumnData[strconv.Itoa(column)] = dimension
		}
	}
	return out, nil
}

func encodeCell(cell *tabf.Cell, table *styleTable, path string, report *tabf.ConvertReport) (encodedCell, error) {
	out := encodedCell{}
	value := cell.Value
	kind := cell.Kind
	if cell.Formula != "" {
		out.F = stringPtr(strings.TrimPrefix(strings.TrimSpace(cell.Formula), "="))
		if cell.FormulaValue != nil {
			value = cell.FormulaValue
		} else {
			report.Add("UNIVER_FORMULA_CACHE", path+".f", "公式缺少缓存值，Excel/Univer 打开前可能显示为空")
			value = nil
			kind = tabf.CellEmpty
		}
	}
	if value != nil {
		encodedValue, cellType, err := encodeValue(value, kind)
		if err != nil {
			return out, fmt.Errorf("单元格 %s: %w", path, err)
		}
		if encodedValue != nil {
			out.V = encodedValue
			out.T = cellType
		}
	}
	if cell.Display != "" {
		report.Add("UNIVER_DISPLAY_VALUE", path+".display", "Univer 快照不单独保存格式化显示值")
	}
	if len(cell.RichText) > 0 {
		report.Add("UNIVER_RICH_TEXT", path+".richText", "富文本不进入 Univer 快照 v0.1")
	}
	if cell.Error != "" {
		report.Add("UNIVER_ERROR_CELL", path+".error", "Excel 错误码按普通字符串写出")
	}
	out.S = table.intern(cell.Style, path+".s", report)
	return out, nil
}

func encodeValue(value any, kind tabf.CellKind) (any, *int, error) {
	switch kind {
	case tabf.CellString:
		return scalarToString(value), intPtr(cellValueString), nil
	case tabf.CellBoolean:
		flag, err := scalarToBool(value)
		if err != nil {
			return nil, nil, err
		}
		return flag, intPtr(cellValueBoolean), nil
	case tabf.CellNumber:
		number, err := scalarToNumber(value)
		if err != nil {
			return nil, nil, err
		}
		return number, intPtr(cellValueNumber), nil
	case tabf.CellError:
		return scalarToString(value), intPtr(cellValueString), nil
	}
	switch typed := value.(type) {
	case string:
		return typed, intPtr(cellValueString), nil
	case bool:
		return typed, intPtr(cellValueBoolean), nil
	case int64:
		return typed, intPtr(cellValueNumber), nil
	case float64:
		return typed, intPtr(cellValueNumber), nil
	default:
		return nil, nil, fmt.Errorf("值类型 %T 不支持", value)
	}
}

func encodeConditionalResources(wb *tabf.Workbook, report *tabf.ConvertReport) (json.RawMessage, error) {
	bySheet := make(map[string][]encodedConditionalRule)
	for i, sheet := range wb.Sheets {
		if len(sheet.ConditionalFormats) == 0 {
			continue
		}
		sheetID := sheet.ID
		if sheetID == "" {
			sheetID = fmt.Sprintf("sheet-%d", i+1)
		}
		for j, cf := range sheet.ConditionalFormats {
			path := "$.sheets." + sheetID + ".conditionalFormats." + strconv.Itoa(j+1)
			rule, ok := encodeConditionalRule(sheetID, j, cf, path, report)
			if ok {
				bySheet[sheetID] = append(bySheet[sheetID], rule)
			}
		}
	}
	if len(bySheet) == 0 {
		return nil, nil
	}
	data, err := json.Marshal(bySheet)
	if err != nil {
		return nil, fmt.Errorf("序列化 Univer 条件格式: %w", err)
	}
	// Univer 标准 resources 形状：[{name, data:"<JSON 字符串>"}]，
	// 引擎的 resource loader 只认数组，map 形状会被忽略导致规则不渲染。
	payload, err := json.Marshal([]map[string]string{{
		"name": univerConditionalFormattingPlugin,
		"data": string(data),
	}})
	if err != nil {
		return nil, fmt.Errorf("序列化 Univer 条件格式资源: %w", err)
	}
	return payload, nil
}

func encodeConditionalRule(sheetID string, ruleIndex int, cf *tabf.ConditionalFormat, path string, report *tabf.ConvertReport) (encodedConditionalRule, bool) {
	out := encodedConditionalRule{CfID: cf.ID, StopIfTrue: cf.StopIfTrue}
	if out.CfID == "" {
		out.CfID = fmt.Sprintf("cf-%s-%d", sheetID, ruleIndex+1)
	}
	for _, item := range cf.Ranges {
		out.Ranges = append(out.Ranges, rangeSnapshot{
			StartRow: item.StartRow, StartColumn: item.StartColumn,
			EndRow: item.EndRow, EndColumn: item.EndColumn,
		})
	}
	config := encodedConditionalConfig{}
	switch cf.Kind {
	case tabf.ConditionalCell:
		config.Type, config.SubType, config.Operator = "highlightCell", "number", cf.Operator
		config.Value = univerCFValues(cf.Values)
	case tabf.ConditionalText:
		config.Type, config.SubType, config.Operator = "highlightCell", "text", cf.Operator
		if len(cf.Values) > 0 {
			config.Value = cf.Values[0]
		}
	case tabf.ConditionalTimePeriod:
		config.Type, config.SubType, config.Operator = "highlightCell", "timePeriod", cf.Operator
	case tabf.ConditionalFormula:
		config.Type, config.SubType = "highlightCell", "formula"
		if len(cf.Values) > 0 {
			config.Value = "=" + strings.TrimPrefix(cf.Values[0], "=")
		}
	case tabf.ConditionalAverage:
		config.Type, config.SubType, config.Operator = "highlightCell", "average", cf.Operator
	case tabf.ConditionalUnique:
		config.Type, config.SubType = "highlightCell", "uniqueValues"
	case tabf.ConditionalDuplicate:
		config.Type, config.SubType = "highlightCell", "duplicateValues"
	case tabf.ConditionalTop, tabf.ConditionalBottom:
		config.Type, config.SubType = "highlightCell", "rank"
		config.IsBottom = cf.Kind == tabf.ConditionalBottom
		config.IsPercent = cf.Percent
		config.Value = univerCFValues(cf.Values)
	case tabf.ConditionalColorScale:
		config.Type = "colorScale"
		config.Config = univerColorScaleConfig(cf)
	case tabf.ConditionalDataBar:
		config.Type = "dataBar"
		config.IsShowValue = !cf.BarOnly
		config.Config = encodedDataBarConfig{
			Min:           univerCFValueConfig(cf.Min),
			Max:           univerCFValueConfig(cf.Max),
			IsGradient:    !cf.BarSolid,
			PositiveColor: univerCFColor(cf.BarColor),
			NativeColor:   univerCFColor(cf.BarColor),
		}
	case tabf.ConditionalIconSet:
		config.Type = "iconSet"
		config.IsShowValue = !cf.IconsOnly
		config.Config = []encodedIconConfig{{
			IconType: cf.IconStyle,
			IconID:   cf.IconStyle,
		}}
	default:
		report.Add("UNIVER_CONDITIONAL_FORMATTING", path, "v0.1 不支持写回条件格式类型 "+string(cf.Kind))
		return out, false
	}
	if cf.Style != nil {
		style, changed := encodeStyle(cf.Style, path, report)
		if changed {
			config.Style = &style
		}
	}
	out.Rule = config
	return out, true
}

func univerColorScaleConfig(cf *tabf.ConditionalFormat) []encodedColorScaleEntry {
	entries := []encodedColorScaleEntry{{
		Index: 0,
		Color: univerCFColor(conditionalMinColor(cf.Min)),
		Value: univerCFValueConfig(cf.Min),
	}}
	if cf.Mid != nil {
		entries = append(entries, encodedColorScaleEntry{
			Index: 1, Color: univerCFColor(cf.Mid.Color), Value: univerCFValueConfig(cf.Mid),
		})
	}
	lastIndex := len(entries)
	entries = append(entries, encodedColorScaleEntry{
		Index: lastIndex,
		Color: univerCFColor(conditionalMinColor(cf.Max)),
		Value: univerCFValueConfig(cf.Max),
	})
	return entries
}

func conditionalMinColor(value *tabf.ConditionalValue) string {
	if value == nil {
		return ""
	}
	return value.Color
}

func univerCFValueConfig(value *tabf.ConditionalValue) encodedConditionalValue {
	if value == nil {
		return encodedConditionalValue{Type: "num"}
	}
	return encodedConditionalValue{Type: value.Type, Value: univerCFValue(value.Value)}
}

func univerCFValues(values []string) any {
	if len(values) == 0 {
		return nil
	}
	if len(values) == 1 {
		return univerCFValue(values[0])
	}
	items := make([]any, 0, len(values))
	for _, value := range values {
		items = append(items, univerCFValue(value))
	}
	return items
}

func univerCFValue(raw string) any {
	if raw == "" {
		return nil
	}
	if _, err := strconv.ParseFloat(raw, 64); err == nil {
		return json.Number(raw)
	}
	return raw
}

func univerCFColor(color string) string {
	if value := univerColor(color); value != nil {
		return value.RGB
	}
	if color == "" {
		return ""
	}
	return "#" + color
}

type styleTable struct {
	styles map[string]encodedStyle
	ids    map[string]string
}

func (t *styleTable) intern(style *tabf.Style, path string, report *tabf.ConvertReport) *string {
	if style == nil || style.IsEmpty() {
		return nil
	}
	key, err := json.Marshal(style)
	if err != nil {
		report.Add("UNIVER_STYLE", path, fmt.Sprintf("样式无法序列化: %v", err))
		return nil
	}
	if id, exists := t.ids[string(key)]; exists {
		return stringPtr(id)
	}
	encoded, changed := encodeStyle(style, path, report)
	if !changed {
		return nil
	}
	sum := sha256.Sum256(key)
	id := "s" + hex.EncodeToString(sum[:8])
	t.styles[id] = encoded
	t.ids[string(key)] = id
	return stringPtr(id)
}

func encodeStyle(style *tabf.Style, path string, report *tabf.ConvertReport) (encodedStyle, bool) {
	out := encodedStyle{}
	changed := false
	if style.FontFamily != "" {
		out.FF = stringPtr(truncateRunes(style.FontFamily, 31))
		changed = true
	}
	if style.FontSize > 0 {
		out.FS = floatPtr(style.FontSize)
		changed = true
	}
	if style.Bold {
		out.BL = intPtr(1)
		changed = true
	}
	if style.Italic {
		out.IT = intPtr(1)
		changed = true
	}
	if style.Underline {
		out.UL = &encodedDecoration{S: intPtr(1)}
		changed = true
	}
	if style.Strike {
		out.ST = &encodedDecoration{S: intPtr(1)}
		changed = true
	}
	if color := univerColor(style.FontColor); color != nil {
		out.CL = color
		changed = true
	}
	if color := univerColor(style.Background); color != nil {
		out.BG = color
		changed = true
	}
	if style.NumberFormat != "" {
		out.N = &encodedNumberFormat{Pattern: style.NumberFormat}
		changed = true
	}
	if style.HorizontalAlign != "" {
		if code, ok := horizontalAlignCode(style.HorizontalAlign); ok {
			out.HT = intPtr(code)
			changed = true
		} else {
			report.Add("UNIVER_ALIGNMENT", path+".ht", fmt.Sprintf("水平对齐 %q 无法映射", style.HorizontalAlign))
		}
	}
	if style.VerticalAlign != "" {
		if code, ok := verticalAlignCode(style.VerticalAlign); ok {
			out.VT = intPtr(code)
			changed = true
		} else {
			report.Add("UNIVER_ALIGNMENT", path+".vt", fmt.Sprintf("垂直对齐 %q 无法映射", style.VerticalAlign))
		}
	}
	if style.WrapText {
		out.TB = intPtr(3)
		changed = true
	}
	if rotation := encodeTextRotation(style.TextRotation); rotation != nil {
		out.TR = rotation
		changed = true
	}
	if borders := encodeBorders(style.Borders, path, report); borders != nil {
		out.BD = borders
		changed = true
	}
	return out, changed
}

func encodeBorders(borders tabf.Borders, path string, report *tabf.ConvertReport) *encodedBorders {
	out := &encodedBorders{}
	changed := false
	for _, side := range []struct {
		name   string
		border *tabf.Border
		target **encodedBorder
	}{
		{"top", borders.Top, &out.T},
		{"right", borders.Right, &out.R},
		{"bottom", borders.Bottom, &out.B},
		{"left", borders.Left, &out.L},
	} {
		if side.border == nil || side.border.Style == tabf.BorderNone {
			continue
		}
		code, exists := univerBorderCodes[side.border.Style]
		if !exists {
			report.Add("UNIVER_BORDER", path+".bd."+side.name, fmt.Sprintf("边框线型 %q 无法映射", side.border.Style))
			continue
		}
		encoded := &encodedBorder{S: intPtr(code)}
		if color := univerColor(side.border.Color); color != nil {
			encoded.CL = color
		}
		*side.target = encoded
		changed = true
	}
	if !changed {
		return nil
	}
	return out
}

func encodeTextRotation(rotation int) *encodedTextRotation {
	if rotation == 0 {
		return nil
	}
	if rotation == 255 {
		return &encodedTextRotation{V: intPtr(1)}
	}
	angle := float64(rotation)
	if rotation > 90 {
		angle = -float64(rotation - 90)
	}
	return &encodedTextRotation{A: floatPtr(angle)}
}

func encodeRowMeta(meta tabf.RowMeta, table *styleTable, path string, report *tabf.ConvertReport) encodedDimension {
	out := encodedDimension{}
	if meta.Height > 0 {
		out.H = floatPtr(meta.Height)
	}
	if meta.Hidden {
		out.HD = intPtr(1)
	}
	out.S = table.intern(meta.Style, path+".s", report)
	return out
}

func encodeColumnMeta(meta tabf.ColumnMeta, table *styleTable, path string, report *tabf.ConvertReport) encodedDimension {
	out := encodedDimension{}
	if meta.Width > 0 {
		out.W = floatPtr(meta.Width)
	}
	if meta.Hidden {
		out.HD = intPtr(1)
	}
	out.S = table.intern(meta.Style, path+".s", report)
	return out
}

func dimensionHasContent(dimension encodedDimension) bool {
	return dimension.H != nil || dimension.W != nil || dimension.HD != nil || dimension.S != nil
}

var univerBorderCodes = func() map[tabf.BorderStyle]int {
	out := map[tabf.BorderStyle]int{}
	for code, style := range univerBorderStyles {
		if style != tabf.BorderNone {
			out[style] = code
		}
	}
	return out
}()

func horizontalAlignCode(align tabf.HorizontalAlign) (int, bool) {
	switch align {
	case tabf.AlignLeft:
		return 1, true
	case tabf.AlignCenter:
		return 2, true
	case tabf.AlignRight:
		return 3, true
	case tabf.AlignJustify:
		return 4, true
	case tabf.AlignDistributed:
		return 6, true
	default:
		return 0, false
	}
}

func verticalAlignCode(align tabf.VerticalAlign) (int, bool) {
	switch align {
	case tabf.VAlignTop:
		return 1, true
	case tabf.VAlignMiddle:
		return 2, true
	case tabf.VAlignBottom:
		return 3, true
	default:
		return 0, false
	}
}

func univerColor(raw string) *encodedColor {
	normalized := normalizeColor(raw)
	if normalized == "" {
		return nil
	}
	return &encodedColor{RGB: "#" + normalized}
}

func extensionString(extensions map[string]json.RawMessage, key string) string {
	if extensions == nil {
		return ""
	}
	raw, exists := extensions[key]
	if !exists {
		return ""
	}
	var value string
	if err := json.Unmarshal(raw, &value); err != nil {
		return ""
	}
	return value
}

func reportUnknownExtensions(extensions map[string]json.RawMessage, known map[string]struct{}, path string, report *tabf.ConvertReport) {
	for key := range extensions {
		if _, exists := known[key]; !exists {
			report.Add("UNIVER_WORKBOOK_EXTENSIONS", path+"."+key, "未知工作簿扩展不写回 Univer 快照")
		}
	}
}

func scalarToString(value any) string {
	switch typed := value.(type) {
	case string:
		return typed
	case bool:
		return strconv.FormatBool(typed)
	case int64:
		return strconv.FormatInt(typed, 10)
	case float64:
		return strconv.FormatFloat(typed, 'g', -1, 64)
	default:
		return fmt.Sprintf("%v", value)
	}
}

func scalarToBool(value any) (bool, error) {
	switch typed := value.(type) {
	case bool:
		return typed, nil
	case string:
		return strconv.ParseBool(strings.TrimSpace(typed))
	case int64:
		return typed != 0, nil
	case float64:
		return typed != 0, nil
	default:
		return false, fmt.Errorf("值类型 %T 不能转成布尔", value)
	}
}

func scalarToNumber(value any) (any, error) {
	switch typed := value.(type) {
	case int64, float64:
		return typed, nil
	case string:
		text := strings.ReplaceAll(strings.TrimSpace(typed), ",", "")
		if number, err := strconv.ParseInt(text, 10, 64); err == nil {
			return number, nil
		}
		number, err := strconv.ParseFloat(text, 64)
		if err != nil {
			return nil, fmt.Errorf("字符串 %q 不能转成数字", typed)
		}
		return number, nil
	case bool:
		if typed {
			return int64(1), nil
		}
		return int64(0), nil
	default:
		return nil, fmt.Errorf("值类型 %T 不能转成数字", value)
	}
}

func sortedIntKeys[V any](values map[int]V) []int {
	keys := make([]int, 0, len(values))
	for key := range values {
		keys = append(keys, key)
	}
	sort.Ints(keys)
	return keys
}

func stringPtr(value string) *string { return &value }
func intPtr(value int) *int          { return &value }
func floatPtr(value float64) *float64 {
	return &value
}
