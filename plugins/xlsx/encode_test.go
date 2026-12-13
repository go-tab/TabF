package xlsx

import (
	"bytes"
	"context"
	"encoding/json"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"

	"github.com/go-tab/tabf"
)

func TestSheetNameMappingAndFormulaRewrite(t *testing.T) {
	sheets := []*tabf.Sheet{
		{Name: "主表"},
		{Name: "数据表[1]"},
		{Name: "主表"},
	}
	names, nameMap, err := sheetNames(sheets)
	if err != nil {
		t.Fatalf("sheetNames: %v", err)
	}
	if names[0] != "主表" || names[1] != "数据表_1_" || names[2] != "主表_2" {
		t.Fatalf("清洗后的名称 = %v", names)
	}
	if nameMap["主表"] != "主表" || nameMap["数据表[1]"] != "数据表_1_" {
		t.Fatalf("名称映射 = %v", nameMap)
	}
	report := tabf.NewReport()
	rewritten := rewriteFormula(`='数据表[1]'!A1+主表!B2`, nameMap, report, "A1")
	if rewritten != "数据表_1_!A1+主表!B2" {
		t.Fatalf("公式重写 = %q", rewritten)
	}
	if report.Len() != 0 {
		t.Fatalf("已知引用不应产生报告，得到 %+v", report.Items)
	}
	external := rewriteFormula("外部!A1", nameMap, report, "B1")
	if external != "外部!A1" || !report.HasCode("XLSX_EXTERNAL_SHEET_REF") {
		t.Fatalf("外部引用处理 = %q, report=%+v", external, report.Items)
	}
}

func TestEncodeBasicAndReport(t *testing.T) {
	wb := &tabf.Workbook{
		ID:         "wb-id",
		Name:       "示例",
		Extensions: map[string]json.RawMessage{"unknown": json.RawMessage(`"x"`)},
		Sheets: []*tabf.Sheet{{
			ID:   "s",
			Name: "主表",
			Cells: []*tabf.Cell{{
				Row: 0, Column: 0, Kind: tabf.CellNumber, Value: int64(3),
				Formula: "SUM(A1)", FormulaValue: int64(3),
			}},
		}},
	}
	data, report, err := (Plugin{}).Encode(context.Background(), wb, tabf.Options{})
	if err != nil {
		t.Fatalf("Encode: %v", err)
	}
	for _, code := range []string{"XLSX_WORKBOOK_ID", "XLSX_WORKBOOK_EXTENSIONS", "XLSX_FORMULA_CACHE"} {
		if !report.HasCode(code) {
			t.Errorf("报告缺少 %s，得到 %+v", code, report.Items)
		}
	}
	file, err := excelize.OpenReader(bytes.NewReader(data))
	if err != nil {
		t.Fatalf("打开生成的 XLSX: %v", err)
	}
	defer func() { _ = file.Close() }()
	if got := file.GetSheetList(); len(got) != 1 || got[0] != "主表" {
		t.Fatalf("工作表列表 = %v", got)
	}
	formula, err := file.GetCellFormula("主表", "A1")
	if err != nil {
		t.Fatalf("GetCellFormula: %v", err)
	}
	if strings.TrimPrefix(formula, "=") != "SUM(A1)" {
		t.Fatalf("公式 = %q", formula)
	}
}

func TestEncodeConditionalFormats(t *testing.T) {
	wb := &tabf.Workbook{
		Sheets: []*tabf.Sheet{{
			Name: "S",
			ConditionalFormats: []*tabf.ConditionalFormat{
				{
					ID: "cf1", StopIfTrue: true,
					Ranges: []tabf.Range{{StartRow: 0, EndRow: 9, StartColumn: 0, EndColumn: 0}},
					Kind:   tabf.ConditionalCell, Operator: "greaterThan", Values: []string{"10"},
					Style: &tabf.Style{Background: "FF0000", Bold: true},
				},
				{
					ID:     "cf2",
					Ranges: []tabf.Range{{StartRow: 0, EndRow: 9, StartColumn: 1, EndColumn: 1}},
					Kind:   tabf.ConditionalColorScale,
					Min:    &tabf.ConditionalValue{Type: "min", Color: "FF0000"},
					Max:    &tabf.ConditionalValue{Type: "max", Color: "00FF00"},
				},
				{
					ID:        "cf3",
					Ranges:    []tabf.Range{{StartRow: 0, EndRow: 9, StartColumn: 2, EndColumn: 2}},
					Kind:      tabf.ConditionalIconSet,
					IconStyle: "3TrafficLights1",
					IconsOnly: true,
				},
			},
		}},
	}
	data, report, err := (Plugin{}).Encode(context.Background(), wb, tabf.Options{})
	if err != nil {
		t.Fatalf("Encode: %v", err)
	}
	if report.HasCode("XLSX_CONDITIONAL_FORMATTING") {
		t.Fatalf("有效图标集不应写入丢失报告，得到 %+v", report.Items)
	}
	file, err := excelize.OpenReader(bytes.NewReader(data))
	if err != nil {
		t.Fatalf("打开 XLSX: %v", err)
	}
	defer func() { _ = file.Close() }()
	formats, err := file.GetConditionalFormats("S")
	if err != nil {
		t.Fatalf("GetConditionalFormats: %v", err)
	}
	foundCell, foundScale, foundIcon := false, false, false
	for _, options := range formats {
		for _, option := range options {
			if (option.Type == "cell" || option.Type == "cellIs") && option.Value == "10" {
				foundCell = true
			}
			if option.Type == "2_color_scale" {
				foundScale = true
			}
			if option.Type == "icon_set" && option.IconStyle == "3TrafficLights1" && option.IconsOnly {
				foundIcon = true
			}
		}
	}
	if !foundCell || !foundScale || !foundIcon {
		t.Fatalf("条件格式未完整写出: foundCell=%v foundScale=%v foundIcon=%v formats=%+v", foundCell, foundScale, foundIcon, formats)
	}
}

func TestEncodeAverageEqualityAsFormula(t *testing.T) {
	wb := &tabf.Workbook{
		Sheets: []*tabf.Sheet{{
			Name: "S",
			ConditionalFormats: []*tabf.ConditionalFormat{
				{
					ID: "cf1", Kind: tabf.ConditionalAverage, Operator: "equal",
					Ranges: []tabf.Range{{StartRow: 0, EndRow: 9, StartColumn: 0, EndColumn: 0}},
				},
				{
					ID: "cf2", Kind: tabf.ConditionalAverage, Operator: "notEqual",
					Ranges: []tabf.Range{{StartRow: 0, EndRow: 9, StartColumn: 1, EndColumn: 1}},
				},
			},
		}},
	}
	data, report, err := (Plugin{}).Encode(context.Background(), wb, tabf.Options{})
	if err != nil {
		t.Fatalf("Encode: %v", err)
	}
	if report.HasCode("XLSX_CONDITIONAL_FORMATTING") {
		t.Fatalf("平均值等值条件不应写入丢失报告，得到 %+v", report.Items)
	}
	file, err := excelize.OpenReader(bytes.NewReader(data))
	if err != nil {
		t.Fatalf("打开 XLSX: %v", err)
	}
	defer func() { _ = file.Close() }()
	want := map[string]bool{
		"A1=AVERAGE($A$1:$A$10)":  true,
		"B1<>AVERAGE($B$1:$B$10)": true,
	}
	formats, err := file.GetConditionalFormats("S")
	if err != nil {
		t.Fatalf("GetConditionalFormats: %v", err)
	}
	for _, options := range formats {
		for _, option := range options {
			if option.Type != "formula" {
				continue
			}
			if delete(want, strings.TrimPrefix(option.Criteria, "=")); len(want) == 0 {
				break
			}
		}
	}
	if len(want) != 0 {
		t.Fatalf("缺少平均值等值公式条件 %v，formats=%+v", want, formats)
	}
}

func TestEncodeValidationErrors(t *testing.T) {
	cases := []*tabf.Workbook{
		{Sheets: nil},
		{Sheets: []*tabf.Sheet{{Name: "隐藏", Hidden: tabf.SheetHidden}}},
	}
	for i, wb := range cases {
		if _, _, err := (Plugin{}).Encode(context.Background(), wb, tabf.Options{}); err == nil {
			t.Errorf("case %d 期望报错", i)
		}
	}
}
