package univer

import (
	"context"
	"encoding/json"
	"reflect"
	"testing"

	"github.com/go-tab/tabf"
)

type canonicalBook struct {
	Name   string
	Sheets []canonicalSheet
}

type canonicalSheet struct {
	Name    string
	Cells   []canonicalCell
	Merges  []tabf.Range
	Freeze  *tabf.Freeze
	Rows    map[int]canonicalDimension
	Columns map[int]canonicalDimension
}

type canonicalCell struct {
	Row          int
	Column       int
	Kind         string
	Value        any
	Formula      string
	FormulaValue any
	Style        map[string]any
}

type canonicalDimension struct {
	Height float64
	Width  float64
	Hidden bool
}

func TestEncodeUniverRoundTrip(t *testing.T) {
	wb, _, err := (Plugin{}).Decode(context.Background(), readSnapshot(t), tabf.Options{})
	if err != nil {
		t.Fatalf("Decode: %v", err)
	}
	data, report, err := (Plugin{}).Encode(context.Background(), wb, tabf.Options{})
	if err != nil {
		t.Fatalf("Encode: %v", err)
	}
	if report.Len() != 0 {
		t.Fatalf("示例快照编码不应产生丢失项，得到 %+v", report.Items)
	}
	decoded, _, err := (Plugin{}).Decode(context.Background(), data, tabf.Options{})
	if err != nil {
		t.Fatalf("重新 Decode: %v", err)
	}
	if want, got := canonicalWorkbook(wb), canonicalWorkbook(decoded); !reflect.DeepEqual(want, got) {
		t.Fatalf("往返后 IR 不一致\nwant=%+v\ngot=%+v", want, got)
	}
}

func TestEncodeReportsUnsupported(t *testing.T) {
	wb := &tabf.Workbook{
		Name: "W",
		Extensions: map[string]json.RawMessage{
			"unknown": json.RawMessage(`"value"`),
		},
		Sheets: []*tabf.Sheet{{
			ID:   "s",
			Name: "S",
			Cells: []*tabf.Cell{{
				Row:          0,
				Column:       0,
				Kind:         tabf.CellString,
				Value:        "x",
				Formula:      "SUM(A1)",
				Display:      "X!",
				Error:        "#N/A",
				RichText:     []tabf.RichTextRun{{Text: "x"}},
				FormulaValue: nil,
			}},
		}},
	}
	data, report, err := (Plugin{}).Encode(context.Background(), wb, tabf.Options{})
	if err != nil {
		t.Fatalf("Encode: %v", err)
	}
	for _, code := range []string{
		"UNIVER_FORMULA_CACHE", "UNIVER_DISPLAY_VALUE", "UNIVER_RICH_TEXT",
		"UNIVER_ERROR_CELL", "UNIVER_WORKBOOK_EXTENSIONS",
	} {
		if !report.HasCode(code) {
			t.Errorf("报告缺少 %s，得到 %+v", code, report.Items)
		}
	}
	var parsed map[string]any
	if err := json.Unmarshal(data, &parsed); err != nil {
		t.Fatalf("编码结果不是合法 JSON: %v", err)
	}
	if _, exists := parsed["sheets"]; !exists {
		t.Fatal("编码结果缺少 sheets")
	}
}

func TestEncodeSchemaVersionOverride(t *testing.T) {
	wb, _, err := (Plugin{}).Decode(context.Background(), readSnapshot(t), tabf.Options{})
	if err != nil {
		t.Fatalf("Decode: %v", err)
	}
	data, _, err := (Plugin{}).Encode(context.Background(), wb, tabf.Options{SchemaVersion: "9.9.9"})
	if err != nil {
		t.Fatalf("Encode: %v", err)
	}
	var parsed struct {
		AppVersion string `json:"appVersion"`
	}
	if err := json.Unmarshal(data, &parsed); err != nil {
		t.Fatalf("解析编码结果: %v", err)
	}
	if parsed.AppVersion != "9.9.9" {
		t.Fatalf("appVersion = %q，期望 9.9.9", parsed.AppVersion)
	}
}

func canonicalWorkbook(wb *tabf.Workbook) canonicalBook {
	book := canonicalBook{Name: wb.Name, Sheets: make([]canonicalSheet, 0, len(wb.Sheets))}
	for _, sheet := range wb.Sheets {
		canonical := canonicalSheet{
			Name:    sheet.Name,
			Merges:  append([]tabf.Range(nil), sheet.Merges...),
			Freeze:  sheet.Freeze,
			Rows:    map[int]canonicalDimension{},
			Columns: map[int]canonicalDimension{},
		}
		for _, cell := range sheet.Cells {
			canonical.Cells = append(canonical.Cells, canonicalCell{
				Row:          cell.Row,
				Column:       cell.Column,
				Kind:         string(cell.Kind),
				Value:        normalizeValue(cell.Value),
				Formula:      cell.Formula,
				FormulaValue: normalizeValue(cell.FormulaValue),
				Style:        styleSummary(cell.Style),
			})
		}
		for row, meta := range sheet.Rows {
			canonical.Rows[row] = canonicalDimension{Height: meta.Height, Hidden: meta.Hidden}
		}
		for column, meta := range sheet.Columns {
			canonical.Columns[column] = canonicalDimension{Width: meta.Width, Hidden: meta.Hidden}
		}
		book.Sheets = append(book.Sheets, canonical)
	}
	return book
}

func normalizeValue(value any) any {
	switch typed := value.(type) {
	case int64:
		return float64(typed)
	case float64:
		return typed
	case bool, string, nil:
		return value
	default:
		return value
	}
}

func styleSummary(style *tabf.Style) map[string]any {
	if style == nil {
		return nil
	}
	return map[string]any{
		"FontFamily":      style.FontFamily,
		"FontSize":        style.FontSize,
		"Bold":            style.Bold,
		"Italic":          style.Italic,
		"Underline":       style.Underline,
		"Strike":          style.Strike,
		"FontColor":       style.FontColor,
		"Background":      style.Background,
		"HorizontalAlign": string(style.HorizontalAlign),
		"VerticalAlign":   string(style.VerticalAlign),
		"WrapText":        style.WrapText,
		"TextRotation":    style.TextRotation,
		"NumberFormat":    style.NumberFormat,
		"Left":            borderSummary(style.Borders.Left),
		"Right":           borderSummary(style.Borders.Right),
		"Top":             borderSummary(style.Borders.Top),
		"Bottom":          borderSummary(style.Borders.Bottom),
	}
}

func borderSummary(border *tabf.Border) map[string]any {
	if border == nil {
		return nil
	}
	return map[string]any{"Style": string(border.Style), "Color": border.Color}
}
