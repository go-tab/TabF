// Package tabf 定义引擎无关的电子表格内存契约（IR v1）。
//
// 坐标统一使用 0 基整数，Range 的结束坐标是闭区间；尺寸用 CSS 像素，颜色用
// 不含 "#" 的 6 位 RRGGBB 十六进制字符串，公式保存不带前导 "=" 的表达式。
// 本包不依赖任何文件格式实现，具体格式由 plugins/ 下的插件实现。
package tabf

import (
	"encoding/json"
	"errors"
	"fmt"
)

// Excel 单文件的硬限制。中性契约也按此校验，避免写出 Excel 打不开的坐标。
const (
	MaxRows            = 1048576
	MaxColumns         = 16384
	MaxSheetNameRunes  = 31
	MaxRowHeightPoints = 409
	MaxColumnWidth     = 255
)

// CellKind 表示单元格的值类型，与具体编辑引擎的枚举无关。
type CellKind string

const (
	CellEmpty   CellKind = "empty"
	CellString  CellKind = "string"
	CellNumber  CellKind = "number"
	CellBoolean CellKind = "boolean"
	CellError   CellKind = "error"
)

var knownCellKinds = map[CellKind]struct{}{
	CellEmpty: {}, CellString: {}, CellNumber: {}, CellBoolean: {}, CellError: {},
}

// SheetVisibility 对应 OOXML 的 visible / hidden / veryHidden。
type SheetVisibility int

const (
	SheetVisible    SheetVisibility = 0
	SheetHidden     SheetVisibility = 1
	SheetVeryHidden SheetVisibility = 2
)

// HorizontalAlign / VerticalAlign 使用 OOXML 的对齐取值，空值表示未指定。
type HorizontalAlign string

const (
	AlignLeft        HorizontalAlign = "left"
	AlignCenter      HorizontalAlign = "center"
	AlignRight       HorizontalAlign = "right"
	AlignJustify     HorizontalAlign = "justify"
	AlignDistributed HorizontalAlign = "distributed"
)

type VerticalAlign string

const (
	VAlignTop         VerticalAlign = "top"
	VAlignMiddle      VerticalAlign = "center"
	VAlignBottom      VerticalAlign = "bottom"
	VAlignJustify     VerticalAlign = "justify"
	VAlignDistributed VerticalAlign = "distributed"
)

// BorderStyle 是 OOXML 边框线型名，Excelize 的边框索引由 xlsx 插件映射。
type BorderStyle string

const (
	BorderNone             BorderStyle = "none"
	BorderThin             BorderStyle = "thin"
	BorderMedium           BorderStyle = "medium"
	BorderDashed           BorderStyle = "dashed"
	BorderDotted           BorderStyle = "dotted"
	BorderThick            BorderStyle = "thick"
	BorderDouble           BorderStyle = "double"
	BorderHair             BorderStyle = "hair"
	BorderMediumDashed     BorderStyle = "mediumDashed"
	BorderDashDot          BorderStyle = "dashDot"
	BorderMediumDashDot    BorderStyle = "mediumDashDot"
	BorderDashDotDot       BorderStyle = "dashDotDot"
	BorderMediumDashDotDot BorderStyle = "mediumDashDotDot"
	BorderSlantDashDot     BorderStyle = "slantDashDot"
)

// Border 是一条边框线。Color 为 6 位 RRGGBB，不含 "#"。
type Border struct {
	Style BorderStyle
	Color string
}

// Borders 保存单元格四边的边框；未设置的边为 nil。
type Borders struct {
	Left   *Border
	Right  *Border
	Top    *Border
	Bottom *Border
}

// Style 是引擎无关的单元格样式子集。零值表示「不设置样式」。
type Style struct {
	FontFamily      string
	FontSize        float64
	Bold            bool
	Italic          bool
	Underline       bool
	Strike          bool
	FontColor       string
	Background      string
	HorizontalAlign HorizontalAlign
	VerticalAlign   VerticalAlign
	WrapText        bool
	TextRotation    int
	NumberFormat    string
	Borders         Borders
}

// IsEmpty 判断样式是否全为零值。
func (s *Style) IsEmpty() bool {
	if s == nil {
		return true
	}
	return s.FontFamily == "" && s.FontSize == 0 && !s.Bold && !s.Italic &&
		!s.Underline && !s.Strike && s.FontColor == "" && s.Background == "" &&
		s.HorizontalAlign == "" && s.VerticalAlign == "" && !s.WrapText &&
		s.TextRotation == 0 && s.NumberFormat == "" &&
		s.Borders.Left == nil && s.Borders.Right == nil &&
		s.Borders.Top == nil && s.Borders.Bottom == nil
}

// RichTextRun 是富文本的一段。v0.1 只保留文本，段内样式丢失时由插件报告。
type RichTextRun struct {
	Text  string
	Style *Style
}

// Cell 是稀疏单元格。Value / FormulaValue 允许 nil、string、int64、float64、bool；
// Formula 保存不带前导 "=" 的表达式，有公式时写出端优先写公式；
// Display 保存格式化后的显示文本，Error 保存 Excel 错误码文本。
type Cell struct {
	Row          int
	Column       int
	Kind         CellKind
	Value        any
	Formula      string
	FormulaValue any
	Display      string
	Error        string
	RichText     []RichTextRun
	Style        *Style
}

// Range 是 0 基、闭区间的矩形区域。
type Range struct {
	StartRow    int
	StartColumn int
	EndRow      int
	EndColumn   int
}

// ConditionalFormatKind 是引擎无关的条件格式类型。
type ConditionalFormatKind string

const (
	ConditionalCell       ConditionalFormatKind = "cell"
	ConditionalAverage    ConditionalFormatKind = "average"
	ConditionalUnique     ConditionalFormatKind = "unique"
	ConditionalDuplicate  ConditionalFormatKind = "duplicate"
	ConditionalTop        ConditionalFormatKind = "top"
	ConditionalBottom     ConditionalFormatKind = "bottom"
	ConditionalText       ConditionalFormatKind = "text"
	ConditionalTimePeriod ConditionalFormatKind = "time_period"
	ConditionalFormula    ConditionalFormatKind = "formula"
	ConditionalColorScale ConditionalFormatKind = "color_scale"
	ConditionalDataBar    ConditionalFormatKind = "data_bar"
	ConditionalIconSet    ConditionalFormatKind = "icon_set"
)

// ConditionalValue 是色阶/数据条的端点。Type 取 min/max/num/percent/percentile/formula；
// Value 是端点数值或公式（不含前导 "="），Color 为 6 位 RRGGBB。
type ConditionalValue struct {
	Type  string
	Value string
	Color string
}

// ConditionalFormat 是一条条件格式规则。Operator 使用通用名（如 greaterThan、
// containsText）；Values 保存规则参数，色阶/数据条用 Min/Mid/Max 描述端点。
// 无法映射的条件格式由解码或编码插件写进 ConvertReport，不静默丢失。
type ConditionalFormat struct {
	ID           string
	Ranges       []Range
	StopIfTrue   bool
	Kind         ConditionalFormatKind
	Operator     string
	Values       []string
	Percent      bool
	AboveAverage bool
	Style        *Style
	Min          *ConditionalValue
	Mid          *ConditionalValue
	Max          *ConditionalValue
	BarColor     string
	BarOnly      bool
	BarSolid     bool
	IconStyle    string
	IconsOnly    bool
	ReverseIcons bool
}

// Freeze 描述冻结窗格。XSplit / YSplit 是冻结的列数 / 行数，
// StartRow / StartColumn 是可滚动区域左上角的 0 基坐标。
type Freeze struct {
	XSplit      int
	YSplit      int
	StartRow    int
	StartColumn int
}

// RowMeta / ColumnMeta 的行高列宽单位为 CSS 像素。
type RowMeta struct {
	Height float64
	Hidden bool
	Style  *Style
}

type ColumnMeta struct {
	Width  float64
	Hidden bool
	Style  *Style
}

// Sheet 是一张工作表。Sheets 的切片顺序即标签顺序。
// Extensions 保存引擎私有数据，插件自行约定键名，核心不解释。
type Sheet struct {
	ID                 string
	Name               string
	Hidden             SheetVisibility
	DefaultRowHeight   float64
	DefaultColumnWidth float64
	Cells              []*Cell
	Merges             []Range
	Rows               map[int]RowMeta
	Columns            map[int]ColumnMeta
	Freeze             *Freeze
	ConditionalFormats []*ConditionalFormat
	Extensions         map[string]json.RawMessage
}

// Workbook 是一个工作簿。Extensions 保存工作簿级引擎私有数据。
type Workbook struct {
	ID         string
	Name       string
	Sheets     []*Sheet
	Extensions map[string]json.RawMessage
}

// Validate 校验中性工作簿能否安全写成 Excel；所有编码器在写出前都应调用。
func (w *Workbook) Validate() error {
	if w == nil {
		return errors.New("工作簿为空")
	}
	if len(w.Sheets) == 0 {
		return errors.New("工作簿至少要有一张工作表")
	}
	seenIDs := make(map[string]struct{}, len(w.Sheets))
	visible := false
	for i, sheet := range w.Sheets {
		if sheet == nil {
			return fmt.Errorf("第 %d 张工作表为空", i)
		}
		if sheet.ID != "" {
			if _, exists := seenIDs[sheet.ID]; exists {
				return fmt.Errorf("工作表 ID %q 重复", sheet.ID)
			}
			seenIDs[sheet.ID] = struct{}{}
		}
		if sheet.Hidden < SheetVisible || sheet.Hidden > SheetVeryHidden {
			return fmt.Errorf("工作表 %q 的隐藏状态 %d 不合法", sheet.Name, sheet.Hidden)
		}
		if sheet.Hidden == SheetVisible {
			visible = true
		}
		if err := validateSheet(sheet); err != nil {
			return fmt.Errorf("工作表 %q: %w", sheet.Name, err)
		}
	}
	if !visible {
		return errors.New("至少要有一张可见工作表")
	}
	return nil
}

func validateSheet(sheet *Sheet) error {
	for _, cell := range sheet.Cells {
		if cell == nil {
			return errors.New("存在空单元格指针")
		}
		if cell.Row < 0 || cell.Row >= MaxRows || cell.Column < 0 || cell.Column >= MaxColumns {
			return fmt.Errorf("单元格坐标 (%d,%d) 超出 Excel 范围", cell.Row, cell.Column)
		}
		if _, ok := knownCellKinds[cell.Kind]; !ok {
			return fmt.Errorf("单元格 (%d,%d) 的类型 %q 不支持", cell.Row, cell.Column, cell.Kind)
		}
		if err := validateScalar(cell.Value); err != nil {
			return fmt.Errorf("单元格 (%d,%d) 的值: %w", cell.Row, cell.Column, err)
		}
		if err := validateScalar(cell.FormulaValue); err != nil {
			return fmt.Errorf("单元格 (%d,%d) 的公式缓存值: %w", cell.Row, cell.Column, err)
		}
		if cell.Style != nil {
			if err := validateStyle(cell.Style); err != nil {
				return fmt.Errorf("单元格 (%d,%d): %w", cell.Row, cell.Column, err)
			}
		}
		for _, run := range cell.RichText {
			if run.Style != nil {
				if err := validateStyle(run.Style); err != nil {
					return fmt.Errorf("单元格 (%d,%d) 富文本样式: %w", cell.Row, cell.Column, err)
				}
			}
		}
	}
	for _, merge := range sheet.Merges {
		if err := validateRange(merge); err != nil {
			return fmt.Errorf("合并区域: %w", err)
		}
	}
	for row := range sheet.Rows {
		if row < 0 || row >= MaxRows {
			return fmt.Errorf("行下标 %d 超出 Excel 范围", row)
		}
	}
	for column := range sheet.Columns {
		if column < 0 || column >= MaxColumns {
			return fmt.Errorf("列下标 %d 超出 Excel 范围", column)
		}
	}
	if sheet.Freeze != nil {
		fz := sheet.Freeze
		if fz.XSplit < 0 || fz.XSplit >= MaxColumns || fz.YSplit < 0 || fz.YSplit >= MaxRows ||
			fz.StartRow < 0 || fz.StartRow >= MaxRows || fz.StartColumn < 0 || fz.StartColumn >= MaxColumns {
			return fmt.Errorf("冻结窗格坐标不合法: %+v", *fz)
		}
	}
	for _, cf := range sheet.ConditionalFormats {
		if cf == nil {
			return errors.New("存在空条件格式规则")
		}
		if len(cf.Ranges) == 0 {
			return fmt.Errorf("条件格式 %q 缺少区域", cf.ID)
		}
		for _, item := range cf.Ranges {
			if err := validateRange(item); err != nil {
				return fmt.Errorf("条件格式 %q 区域: %w", cf.ID, err)
			}
		}
		if cf.Style != nil {
			if err := validateStyle(cf.Style); err != nil {
				return fmt.Errorf("条件格式 %q 样式: %w", cf.ID, err)
			}
		}
	}
	return nil
}

func validateScalar(value any) error {
	if value == nil {
		return nil
	}
	switch value.(type) {
	case string, int64, float64, bool:
		return nil
	default:
		return fmt.Errorf("类型 %T 不支持", value)
	}
}

func validateStyle(style *Style) error {
	if style.FontSize < 0 || style.FontSize > MaxRowHeightPoints {
		return fmt.Errorf("字号 %g 超出范围", style.FontSize)
	}
	if style.TextRotation < 0 || style.TextRotation > 255 {
		return fmt.Errorf("文本旋转 %d 超出范围", style.TextRotation)
	}
	sides := []struct {
		name   string
		border *Border
	}{
		{"left", style.Borders.Left},
		{"right", style.Borders.Right},
		{"top", style.Borders.Top},
		{"bottom", style.Borders.Bottom},
	}
	for _, side := range sides {
		if side.border == nil {
			continue
		}
		if _, ok := KnownBorderStyles[side.border.Style]; !ok {
			return fmt.Errorf("%s 边框线型 %q 不支持", side.name, side.border.Style)
		}
	}
	return nil
}

func validateRange(r Range) error {
	if r.StartRow < 0 || r.EndRow < r.StartRow || r.EndRow >= MaxRows ||
		r.StartColumn < 0 || r.EndColumn < r.StartColumn || r.EndColumn >= MaxColumns {
		return fmt.Errorf("区域 %+v 不合法", r)
	}
	return nil
}

// KnownBorderStyles 是中性契约支持的边框线型集合，供各插件校验。
var KnownBorderStyles = map[BorderStyle]struct{}{
	BorderNone: {}, BorderThin: {}, BorderMedium: {}, BorderDashed: {},
	BorderDotted: {}, BorderThick: {}, BorderDouble: {}, BorderHair: {},
	BorderMediumDashed: {}, BorderDashDot: {}, BorderMediumDashDot: {},
	BorderDashDotDot: {}, BorderMediumDashDotDot: {}, BorderSlantDashDot: {},
}
