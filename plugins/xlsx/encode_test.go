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
