// Package univer 实现 Univer 1.6.x IWorkbookData 快照插件。
//
// 只读取与电子表格内容直接相关的字段；插件私有资源（resources）、富文本对象（p）、
// 图片图表、条件格式等不进入中性契约，但会写入 ConvertReport。字段语义参照
// @univerjs/core@1.6.2 的 sheets/typedef.d.ts 与 types/interfaces/i-style-data.d.ts。
package univer

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"math"
	"sort"
	"strconv"
	"strings"

	"github.com/go-tab/tabf"
)

// Univer CellValueType 枚举。
const (
	cellValueString      = 1
	cellValueNumber      = 2
	cellValueBoolean     = 3
	cellValueForceString = 4
)

type workbookSnapshot struct {
	ID         string                     `json:"id"`
	Name       string                     `json:"name"`
	AppVersion string                     `json:"appVersion"`
	Locale     string                     `json:"locale"`
	SheetOrder []string                   `json:"sheetOrder"`
	Sheets     map[string]sheetSnapshot   `json:"sheets"`
	Styles     map[string]json.RawMessage `json:"styles"`
	Resources  json.RawMessage            `json:"resources"`
}

type sheetSnapshot struct {
	ID                 string                        `json:"id"`
	Name               string                        `json:"name"`
	Hidden             *int                          `json:"hidden"`
	Freeze             *freezeSnapshot               `json:"freeze"`
	DefaultColumnWidth *float64                      `json:"defaultColumnWidth"`
	DefaultRowHeight   *float64                      `json:"defaultRowHeight"`
	DefaultStyle       json.RawMessage               `json:"defaultStyle"`
	TabColor           json.RawMessage               `json:"tabColor"`
	Filter             json.RawMessage               `json:"filter"`
	Print              json.RawMessage               `json:"print"`
	MergeData          []rangeSnapshot               `json:"mergeData"`
	CellData           map[string]map[string]cellRef `json:"cellData"`
	RowData            map[string]dimensionRef       `json:"rowData"`
	ColumnData         map[string]dimensionRef       `json:"columnData"`
}

type cellRef struct {
	V   json.RawMessage `json:"v"`
	T   *int            `json:"t"`
	F   *string         `json:"f"`
	S   json.RawMessage `json:"s"`
	P   json.RawMessage `json:"p"`
	SI  json.RawMessage `json:"si"`
	FT  json.RawMessage `json:"ft"`
	Ref json.RawMessage `json:"ref"`
}

type dimensionRef struct {
	H  *float64        `json:"h"`
	W  *float64        `json:"w"`
	HD *onOff          `json:"hd"`
	S  json.RawMessage `json:"s"`
}

type freezeSnapshot struct {
	XSplit      int `json:"xSplit"`
	YSplit      int `json:"ySplit"`
	StartRow    int `json:"startRow"`
	StartColumn int `json:"startColumn"`
}

// mergeData 在 Univer 快照里使用闭区间（与 IRange 的排他 endRow 注释不同），
// 例如 startColumn=1/endColumn=3 表示 B1:D1。
type rangeSnapshot struct {
	StartRow    int `json:"startRow"`
	EndRow      int `json:"endRow"`
	StartColumn int `json:"startColumn"`
	EndColumn   int `json:"endColumn"`
}

type styleSnapshot struct {
	FF *string         `json:"ff"`
	FS *float64        `json:"fs"`
	IT *onOff          `json:"it"`
	BL *onOff          `json:"bl"`
	UL *textDecoration `json:"ul"`
	ST *textDecoration `json:"st"`
	BG *colorStyle     `json:"bg"`
	CL *colorStyle     `json:"cl"`
	N  *numberFormat   `json:"n"`
	BD *borderData     `json:"bd"`
	HT *int            `json:"ht"`
	VT *int            `json:"vt"`
	TB *int            `json:"tb"`
	TR *textRotation   `json:"tr"`
}

type textDecoration struct {
	S *onOff `json:"s"`
}

type colorStyle struct {
	RGB string `json:"rgb"`
}

type numberFormat struct {
	Pattern string `json:"pattern"`
}

type borderData struct {
	T *borderStyle `json:"t"`
	R *borderStyle `json:"r"`
	B *borderStyle `json:"b"`
	L *borderStyle `json:"l"`
}

type borderStyle struct {
	S  *int        `json:"s"`
	CL *colorStyle `json:"cl"`
}

type textRotation struct {
	A *float64 `json:"a"`
	V *onOff   `json:"v"`
}

// onOff 兼容 Univer 的 BooleanNumber（0/1）、JSON 布尔与字符串三种写法。
type onOff bool

func (v *onOff) UnmarshalJSON(data []byte) error {
	raw := bytes.TrimSpace(data)
	if len(raw) == 0 || bytes.Equal(raw, []byte("null")) {
		*v = false
		return nil
	}
	if raw[0] == '"' {
		var text string
		if err := json.Unmarshal(raw, &text); err != nil {
			return err
		}
		switch strings.ToLower(strings.TrimSpace(text)) {
		case "1", "true", "yes":
			*v = true
		default:
			*v = false
		}
		return nil
	}
	switch string(raw) {
	case "true":
		*v = true
		return nil
	case "false":
		*v = false
		return nil
	}
	number, err := strconv.ParseFloat(string(raw), 64)
	if err != nil {
		return fmt.Errorf("无法解析布尔标志 %s", raw)
	}
	*v = number != 0
	return nil
}

// Decode 实现 plugin/v1.Decoder，把 Univer 快照解码成中性 IR。
func (Plugin) Decode(ctx context.Context, data []byte, opts tabf.Options) (*tabf.Workbook, *tabf.ConvertReport, error) {
	return decodeReader(ctx, bytes.NewReader(data), opts)
}

func decodeReader(ctx context.Context, r io.Reader, opts tabf.Options) (*tabf.Workbook, *tabf.ConvertReport, error) {
	report := tabf.NewReport()
	decoder := json.NewDecoder(r)
	decoder.UseNumber()
	var snapshot workbookSnapshot
	if err := decoder.Decode(&snapshot); err != nil {
		return nil, report, fmt.Errorf("解析 Univer 快照: %w", err)
	}
	if err := ctx.Err(); err != nil {
		return nil, report, err
	}
	if opts.SchemaVersion != "" && snapshot.AppVersion != "" && snapshot.AppVersion != opts.SchemaVersion {
		return nil, report, fmt.Errorf("Univer 快照 appVersion %q 与要求的 %q 不一致", snapshot.AppVersion, opts.SchemaVersion)
	}
	if len(snapshot.Sheets) == 0 {
		return nil, report, errors.New("Univer 快照缺少 sheets")
	}
	if rawPresent(snapshot.Resources) {
		report.Add("UNIVER_RESOURCES", "$.resources", "插件私有资源不进入 IR v1")
	}

	order := append([]string(nil), snapshot.SheetOrder...)
	if len(order) == 0 {
		for id := range snapshot.Sheets {
			order = append(order, id)
		}
		sort.Strings(order)
	}

	resolver := &styleResolver{raw: snapshot.Styles, cache: make(map[string]*tabf.Style)}
	workbook := &tabf.Workbook{
		ID:     snapshot.ID,
		Name:   snapshot.Name,
		Sheets: make([]*tabf.Sheet, 0, len(order)),
	}
	if snapshot.AppVersion != "" || snapshot.Locale != "" {
		workbook.Extensions = map[string]json.RawMessage{}
		if snapshot.AppVersion != "" {
			workbook.Extensions["univer.appVersion"] = mustJSON(snapshot.AppVersion)
		}
		if snapshot.Locale != "" {
			workbook.Extensions["univer.locale"] = mustJSON(snapshot.Locale)
		}
	}
	for _, id := range order {
		raw, exists := snapshot.Sheets[id]
		if !exists {
			return nil, report, fmt.Errorf("sheetOrder 中的 %q 不在 sheets 里", id)
		}
		sheet, err := decodeSheet(id, raw, resolver, report)
		if err != nil {
			return nil, report, fmt.Errorf("解码工作表 %q: %w", id, err)
		}
		workbook.Sheets = append(workbook.Sheets, sheet)
	}
	if err := workbook.Validate(); err != nil {
		return nil, report, fmt.Errorf("Univer 快照不合法: %w", err)
	}
	return workbook, report, nil
}

func decodeSheet(id string, raw sheetSnapshot, resolver *styleResolver, report *tabf.ConvertReport) (*tabf.Sheet, error) {
	name := raw.Name
	if name == "" {
		name = id
	}
	sheet := &tabf.Sheet{
		ID:      id,
		Name:    name,
		Rows:    make(map[int]tabf.RowMeta),
		Columns: make(map[int]tabf.ColumnMeta),
	}
	for _, item := range []struct {
		code string
		raw  json.RawMessage
		path string
	}{
		{"UNIVER_DEFAULT_STYLE", raw.DefaultStyle, "$.sheets." + id + ".defaultStyle"},
		{"UNIVER_TAB_COLOR", raw.TabColor, "$.sheets." + id + ".tabColor"},
		{"UNIVER_FILTER", raw.Filter, "$.sheets." + id + ".filter"},
		{"UNIVER_PRINT", raw.Print, "$.sheets." + id + ".print"},
	} {
		if rawPresent(item.raw) {
			report.Add(item.code, item.path, "v0.1 未覆盖")
		}
	}
	if raw.Hidden != nil {
		switch *raw.Hidden {
		case 1:
			sheet.Hidden = tabf.SheetHidden
		case 2:
			sheet.Hidden = tabf.SheetVeryHidden
		}
	}
	if raw.DefaultRowHeight != nil {
		sheet.DefaultRowHeight = *raw.DefaultRowHeight
	}
	if raw.DefaultColumnWidth != nil {
		sheet.DefaultColumnWidth = *raw.DefaultColumnWidth
	}
	if raw.Freeze != nil && (raw.Freeze.XSplit > 0 || raw.Freeze.YSplit > 0) {
		sheet.Freeze = &tabf.Freeze{
			XSplit:      raw.Freeze.XSplit,
			YSplit:      raw.Freeze.YSplit,
			StartRow:    maxInt(raw.Freeze.StartRow, raw.Freeze.YSplit),
			StartColumn: maxInt(raw.Freeze.StartColumn, raw.Freeze.XSplit),
		}
	}
	for _, merge := range raw.MergeData {
		sheet.Merges = append(sheet.Merges, tabf.Range{
			StartRow:    merge.StartRow,
			StartColumn: merge.StartColumn,
			EndRow:      merge.EndRow,
			EndColumn:   merge.EndColumn,
		})
	}
	if err := decodeDimensions(raw.RowData, raw.ColumnData, sheet, resolver); err != nil {
		return nil, err
	}

	for rowKey, columns := range raw.CellData {
		row, err := parseIndex(rowKey)
		if err != nil {
			return nil, fmt.Errorf("非法的行下标 %q: %w", rowKey, err)
		}
		for columnKey, cellRaw := range columns {
			column, err := parseIndex(columnKey)
			if err != nil {
				return nil, fmt.Errorf("非法的列下标 %q: %w", columnKey, err)
			}
			path := fmt.Sprintf("$.sheets.%s.cellData.%d.%d", id, row, column)
			cell, err := decodeCell(row, column, cellRaw, resolver, report, path)
			if err != nil {
				return nil, err
			}
			if cell != nil {
				sheet.Cells = append(sheet.Cells, cell)
			}
		}
	}
	sort.Slice(sheet.Cells, func(i, j int) bool {
		if sheet.Cells[i].Row != sheet.Cells[j].Row {
			return sheet.Cells[i].Row < sheet.Cells[j].Row
		}
		return sheet.Cells[i].Column < sheet.Cells[j].Column
	})
	return sheet, nil
}

func decodeDimensions(rows, columns map[string]dimensionRef, sheet *tabf.Sheet, resolver *styleResolver) error {
	for key, raw := range rows {
		index, err := parseIndex(key)
		if err != nil {
			return fmt.Errorf("非法的 rowData 下标 %q: %w", key, err)
		}
		meta := tabf.RowMeta{}
		if raw.H != nil {
			meta.Height = *raw.H
		}
		if raw.HD != nil {
			meta.Hidden = bool(*raw.HD)
		}
		meta.Style, err = resolver.resolve(raw.S)
		if err != nil {
			return fmt.Errorf("行 %d 样式: %w", index, err)
		}
		sheet.Rows[index] = meta
	}
	for key, raw := range columns {
		index, err := parseIndex(key)
		if err != nil {
			return fmt.Errorf("非法的 columnData 下标 %q: %w", key, err)
		}
		meta := tabf.ColumnMeta{}
		if raw.W != nil {
			meta.Width = *raw.W
		}
		if raw.HD != nil {
			meta.Hidden = bool(*raw.HD)
		}
		meta.Style, err = resolver.resolve(raw.S)
		if err != nil {
			return fmt.Errorf("列 %d 样式: %w", index, err)
		}
		sheet.Columns[index] = meta
	}
	return nil
}

func decodeCell(row, column int, raw cellRef, resolver *styleResolver, report *tabf.ConvertReport, path string) (*tabf.Cell, error) {
	kind, value, err := decodeValue(raw.V, raw.T)
	if err != nil {
		return nil, fmt.Errorf("单元格 (%d,%d): %w", row, column, err)
	}
	formula := ""
	if raw.F != nil {
		formula = strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(*raw.F), "="))
	}
	if rawPresent(raw.P) {
		report.Add("UNIVER_RICH_TEXT", path+".p", "富文本不进入 IR v1")
	}
	if rawPresent(raw.SI) {
		report.Add("UNIVER_SHARED_FORMULA", path+".si", "共享公式不进入 IR v1")
	}
	if rawPresent(raw.FT) || rawPresent(raw.Ref) {
		report.Add("UNIVER_ARRAY_FORMULA", path+".ft/ref", "数组公式不进入 IR v1")
	}
	style, err := resolver.resolve(raw.S)
	if err != nil {
		return nil, fmt.Errorf("单元格 (%d,%d) 样式: %w", row, column, err)
	}
	hasUnsupported := rawPresent(raw.P) || rawPresent(raw.SI) || rawPresent(raw.FT) || rawPresent(raw.Ref)
	if kind == tabf.CellEmpty && formula == "" && style == nil && !hasUnsupported {
		return nil, nil
	}
	cell := &tabf.Cell{
		Row:     row,
		Column:  column,
		Kind:    kind,
		Value:   value,
		Formula: formula,
		Style:   style,
	}
	if formula != "" && value != nil {
		cell.FormulaValue = value
	}
	return cell, nil
}

func decodeValue(raw json.RawMessage, cellType *int) (tabf.CellKind, any, error) {
	trimmed := bytes.TrimSpace(raw)
	if len(trimmed) == 0 || bytes.Equal(trimmed, []byte("null")) {
		return tabf.CellEmpty, nil, nil
	}
	kind := kindFromType(cellType)
	switch trimmed[0] {
	case '"':
		var text string
		if err := json.Unmarshal(trimmed, &text); err != nil {
			return tabf.CellEmpty, nil, err
		}
		return decodeString(text, kind)
	case '{', '[':
		// 富文本段落等复合值不在首个切片范围内，按空单元格处理。
		return tabf.CellEmpty, nil, nil
	case 't':
		if bytes.Equal(trimmed, []byte("true")) {
			return decodeBool(true, kind)
		}
	case 'f':
		if bytes.Equal(trimmed, []byte("false")) {
			return decodeBool(false, kind)
		}
	}
	var number json.Number
	if err := json.Unmarshal(trimmed, &number); err != nil {
		return tabf.CellEmpty, nil, fmt.Errorf("无法解析单元格值 %s", trimmed)
	}
	return decodeNumber(number.String(), kind)
}

func kindFromType(cellType *int) tabf.CellKind {
	if cellType == nil {
		return ""
	}
	switch *cellType {
	case cellValueString, cellValueForceString:
		return tabf.CellString
	case cellValueNumber:
		return tabf.CellNumber
	case cellValueBoolean:
		return tabf.CellBoolean
	default:
		return ""
	}
}

func decodeString(text string, kind tabf.CellKind) (tabf.CellKind, any, error) {
	switch kind {
	case tabf.CellNumber:
		cleaned := strings.ReplaceAll(strings.TrimSpace(text), ",", "")
		if number, err := strconv.ParseFloat(cleaned, 64); err == nil {
			return tabf.CellNumber, number, nil
		}
		return tabf.CellString, text, nil
	case tabf.CellBoolean:
		if flag, err := strconv.ParseBool(strings.TrimSpace(text)); err == nil {
			return tabf.CellBoolean, flag, nil
		}
		return tabf.CellString, text, nil
	default:
		return tabf.CellString, text, nil
	}
}

func decodeBool(value bool, kind tabf.CellKind) (tabf.CellKind, any, error) {
	switch kind {
	case tabf.CellString:
		return tabf.CellString, strconv.FormatBool(value), nil
	case tabf.CellNumber:
		if value {
			return tabf.CellNumber, int64(1), nil
		}
		return tabf.CellNumber, int64(0), nil
	default:
		return tabf.CellBoolean, value, nil
	}
}

func decodeNumber(text string, kind tabf.CellKind) (tabf.CellKind, any, error) {
	switch kind {
	case tabf.CellString:
		return tabf.CellString, text, nil
	case tabf.CellBoolean:
		number, err := strconv.ParseFloat(text, 64)
		if err != nil {
			return tabf.CellEmpty, nil, fmt.Errorf("数字 %q 无法解析: %w", text, err)
		}
		return tabf.CellBoolean, number != 0, nil
	}
	if !strings.ContainsAny(text, ".eE") {
		if integer, err := strconv.ParseInt(text, 10, 64); err == nil {
			return tabf.CellNumber, integer, nil
		}
	}
	number, err := strconv.ParseFloat(text, 64)
	if err != nil {
		return tabf.CellEmpty, nil, fmt.Errorf("数字 %q 无法解析: %w", text, err)
	}
	return tabf.CellNumber, number, nil
}

// styleResolver 解析 styles 表的引用，也支持单元格内联的 IStyleData。
type styleResolver struct {
	raw   map[string]json.RawMessage
	cache map[string]*tabf.Style
}

func (r *styleResolver) resolve(styleJSON json.RawMessage) (*tabf.Style, error) {
	trimmed := bytes.TrimSpace(styleJSON)
	if len(trimmed) == 0 || bytes.Equal(trimmed, []byte("null")) {
		return nil, nil
	}
	if trimmed[0] != '"' {
		if trimmed[0] == '{' {
			return parseStyle(trimmed)
		}
		return nil, nil
	}
	var key string
	if err := json.Unmarshal(trimmed, &key); err != nil {
		return nil, err
	}
	if key == "" {
		return nil, nil
	}
	if style, exists := r.cache[key]; exists {
		return style, nil
	}
	raw, exists := r.raw[key]
	if !exists {
		return nil, nil
	}
	style, err := parseStyle(raw)
	if err != nil {
		return nil, fmt.Errorf("样式 %q: %w", key, err)
	}
	r.cache[key] = style
	return style, nil
}

func parseStyle(raw json.RawMessage) (*tabf.Style, error) {
	trimmed := bytes.TrimSpace(raw)
	if len(trimmed) == 0 || bytes.Equal(trimmed, []byte("null")) {
		return nil, nil
	}
	var source styleSnapshot
	if err := json.Unmarshal(trimmed, &source); err != nil {
		return nil, fmt.Errorf("解析 IStyleData: %w", err)
	}
	style := &tabf.Style{}
	if source.FF != nil {
		style.FontFamily = truncateRunes(*source.FF, 31)
	}
	if source.FS != nil && *source.FS > 0 && *source.FS <= tabf.MaxRowHeightPoints {
		style.FontSize = *source.FS
	}
	if source.BL != nil {
		style.Bold = bool(*source.BL)
	}
	if source.IT != nil {
		style.Italic = bool(*source.IT)
	}
	if source.UL != nil && source.UL.S != nil {
		style.Underline = bool(*source.UL.S)
	}
	if source.ST != nil && source.ST.S != nil {
		style.Strike = bool(*source.ST.S)
	}
	if source.CL != nil {
		style.FontColor = normalizeColor(source.CL.RGB)
	}
	if source.BG != nil {
		style.Background = normalizeColor(source.BG.RGB)
	}
	if source.N != nil {
		style.NumberFormat = source.N.Pattern
	}
	if source.HT != nil {
		style.HorizontalAlign = mapHorizontalAlign(*source.HT)
	}
	if source.VT != nil {
		style.VerticalAlign = mapVerticalAlign(*source.VT)
	}
	if source.TB != nil && *source.TB == 3 {
		style.WrapText = true
	}
	style.TextRotation = mapTextRotation(source.TR)
	if source.BD != nil {
		style.Borders = tabf.Borders{
			Left:   mapBorder(source.BD.L),
			Right:  mapBorder(source.BD.R),
			Top:    mapBorder(source.BD.T),
			Bottom: mapBorder(source.BD.B),
		}
	}
	if style.IsEmpty() {
		return nil, nil
	}
	return style, nil
}

func mapHorizontalAlign(value int) tabf.HorizontalAlign {
	switch value {
	case 1:
		return tabf.AlignLeft
	case 2:
		return tabf.AlignCenter
	case 3:
		return tabf.AlignRight
	case 4, 5:
		return tabf.AlignJustify
	case 6:
		return tabf.AlignDistributed
	default:
		return ""
	}
}

func mapVerticalAlign(value int) tabf.VerticalAlign {
	switch value {
	case 1:
		return tabf.VAlignTop
	case 2:
		return tabf.VAlignMiddle
	case 3:
		return tabf.VAlignBottom
	default:
		return ""
	}
}

func mapTextRotation(source *textRotation) int {
	if source == nil {
		return 0
	}
	if source.V != nil && bool(*source.V) {
		return 255
	}
	if source.A == nil {
		return 0
	}
	angle := math.Round(*source.A)
	if angle >= 0 {
		return int(math.Min(angle, 90))
	}
	return int(90 + math.Min(-angle, 90))
}

var univerBorderStyles = map[int]tabf.BorderStyle{
	0:  tabf.BorderNone,
	1:  tabf.BorderThin,
	2:  tabf.BorderHair,
	3:  tabf.BorderDotted,
	4:  tabf.BorderDashed,
	5:  tabf.BorderDashDot,
	6:  tabf.BorderDashDotDot,
	7:  tabf.BorderDouble,
	8:  tabf.BorderMedium,
	9:  tabf.BorderMediumDashed,
	10: tabf.BorderMediumDashDot,
	11: tabf.BorderMediumDashDotDot,
	12: tabf.BorderSlantDashDot,
	13: tabf.BorderThick,
}

func mapBorder(source *borderStyle) *tabf.Border {
	if source == nil || source.S == nil {
		return nil
	}
	style, exists := univerBorderStyles[*source.S]
	if !exists || style == tabf.BorderNone {
		return nil
	}
	color := ""
	if source.CL != nil {
		color = normalizeColor(source.CL.RGB)
	}
	return &tabf.Border{Style: style, Color: color}
}

// normalizeColor 把 Univer 的 #RRGGBB / #AARRGGBB / rgb(r,g,b) 统一成 RRGGBB。
func normalizeColor(raw string) string {
	text := strings.TrimSpace(raw)
	if text == "" {
		return ""
	}
	if strings.HasPrefix(strings.ToLower(text), "rgb") {
		open := strings.IndexByte(text, '(')
		closeIndex := strings.LastIndexByte(text, ')')
		if open < 0 || closeIndex <= open {
			return ""
		}
		parts := strings.Split(text[open+1:closeIndex], ",")
		if len(parts) < 3 {
			return ""
		}
		channels := make([]int, 3)
		for i := 0; i < 3; i++ {
			channel, err := strconv.Atoi(strings.TrimSpace(parts[i]))
			if err != nil {
				return ""
			}
			channels[i] = clampInt(channel, 0, 255)
		}
		return fmt.Sprintf("%02X%02X%02X", channels[0], channels[1], channels[2])
	}
	text = strings.TrimPrefix(text, "#")
	if len(text) == 3 {
		text = string([]byte{text[0], text[0], text[1], text[1], text[2], text[2]})
	}
	if len(text) == 8 {
		text = text[2:]
	}
	if len(text) != 6 {
		return ""
	}
	for _, r := range text {
		if (r < '0' || r > '9') && (r < 'a' || r > 'f') && (r < 'A' || r > 'F') {
			return ""
		}
	}
	return strings.ToUpper(text)
}

func parseIndex(key string) (int, error) {
	index, err := strconv.Atoi(key)
	if err != nil || index < 0 {
		return 0, fmt.Errorf("下标必须是非负整数: %q", key)
	}
	return index, nil
}

func clampInt(value, low, high int) int {
	if value < low {
		return low
	}
	if value > high {
		return high
	}
	return value
}

func maxInt(a, b int) int {
	if a > b {
		return a
	}
	return b
}

func truncateRunes(text string, max int) string {
	runes := []rune(text)
	if len(runes) <= max {
		return text
	}
	return string(runes[:max])
}

func rawPresent(raw json.RawMessage) bool {
	trimmed := bytes.TrimSpace(raw)
	return len(trimmed) > 0 && !bytes.Equal(trimmed, []byte("null")) &&
		!bytes.Equal(trimmed, []byte("{}")) && !bytes.Equal(trimmed, []byte("[]"))
}

func mustJSON(value any) json.RawMessage {
	data, err := json.Marshal(value)
	if err != nil {
		panic(err)
	}
	return data
}
