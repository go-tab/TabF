package xlsx_test

import (
	"bytes"
	"math"
	"os"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"

	"github.com/go-tab/tabf"
	"github.com/go-tab/tabf/codec/univer"
	"github.com/go-tab/tabf/codec/xlsx"
)

func fixtureWorkbook(t *testing.T) *tabf.Workbook {
	t.Helper()
	data, err := os.ReadFile("../../testdata/snapshot.json")
	if err != nil {
		t.Fatalf("读取夹具: %v", err)
	}
	workbook, err := univer.Decode(data)
	if err != nil {
		t.Fatalf("解码夹具: %v", err)
	}
	return workbook
}

func openEncoded(t *testing.T, workbook *tabf.Workbook) *excelize.File {
	t.Helper()
	data, err := xlsx.Encode(workbook)
	if err != nil {
		t.Fatalf("编码失败: %v", err)
	}
	if len(data) < 4 || !bytes.Equal(data[:2], []byte("PK")) {
		t.Fatalf("产物不是 zip/xlsx: %x", data[:min(len(data), 8)])
	}
	file, err := excelize.OpenReader(bytes.NewReader(data))
	if err != nil {
		t.Fatalf("用 Excelize 重新打开失败: %v", err)
	}
	t.Cleanup(func() { _ = file.Close() })
	return file
}

func rawValue(t *testing.T, file *excelize.File, sheet, cell string) string {
	t.Helper()
	value, err := file.GetCellValue(sheet, cell, excelize.Options{RawCellValue: true})
	if err != nil {
		t.Fatalf("读取 %s!%s: %v", sheet, cell, err)
	}
	return value
}

func TestEncodeRoundTrip(t *testing.T) {
	file := openEncoded(t, fixtureWorkbook(t))

	sheets := file.GetSheetList()
	if len(sheets) != 2 || sheets[0] != "主表" || sheets[1] != "隐藏表" {
		t.Fatalf("工作表顺序不符: %v", sheets)
	}
	if visible, err := file.GetSheetVisible("隐藏表"); err != nil || visible {
		t.Fatalf("隐藏表应不可见: visible=%v err=%v", visible, err)
	}

	checks := []struct {
		cell string
		want string
	}{
		{"A1", "季度汇总"},
		{"A2", "区域"},
		{"B3", "12"},
		{"C3", "1"},
		{"C4", "0"},
		{"C6", "12345"},
		{"D6", "3.14159"},
	}
	for _, check := range checks {
		if got := rawValue(t, file, "主表", check.cell); got != check.want {
			t.Errorf("主表!%s = %q, 期望 %q", check.cell, got, check.want)
		}
	}
	if formula, err := file.GetCellFormula("主表", "D3"); err != nil || formula != "SUM(B3:B4)" {
		t.Fatalf("D3 公式 = %q, err=%v", formula, err)
	}
	if got := rawValue(t, file, "隐藏表", "A1"); got != "1234567890123" {
		t.Fatalf("大整数丢失精度: %q", got)
	}

	props, err := file.GetCalcProps()
	if err != nil {
		t.Fatal(err)
	}
	if props.FullCalcOnLoad == nil || !*props.FullCalcOnLoad {
		t.Fatal("公式单元格应标记为打开时全量重算")
	}
}

func TestEncodeLayout(t *testing.T) {
	file := openEncoded(t, fixtureWorkbook(t))

	merges, err := file.GetMergeCells("主表")
	if err != nil {
		t.Fatal(err)
	}
	if len(merges) != 1 || merges[0].GetStartAxis() != "A1" || merges[0].GetEndAxis() != "D1" {
		t.Fatalf("合并区域不符: %+v", merges)
	}
	if height, err := file.GetRowHeight("主表", 1); err != nil || math.Abs(height-24) > 0.01 {
		t.Fatalf("第 1 行行高 = %v, err=%v；期望 32px → 24pt", height, err)
	}
	wantWidth := float64(160-5) / 7
	if width, err := file.GetColWidth("主表", "A"); err != nil || math.Abs(width-wantWidth) > 0.01 {
		t.Fatalf("A 列列宽 = %v, err=%v；期望约 %v", width, err, wantWidth)
	}
	if visible, err := file.GetRowVisible("主表", 5); err != nil || visible {
		t.Fatalf("第 5 行应隐藏: visible=%v err=%v", visible, err)
	}
	if visible, err := file.GetColVisible("主表", "C"); err != nil || visible {
		t.Fatalf("C 列应隐藏: visible=%v err=%v", visible, err)
	}
	panes, err := file.GetPanes("主表")
	if err != nil {
		t.Fatal(err)
	}
	if !panes.Freeze || panes.XSplit != 1 || panes.YSplit != 2 || panes.TopLeftCell != "B3" || panes.ActivePane != "bottomRight" {
		t.Fatalf("冻结窗格不符: %+v", panes)
	}
}

func TestEncodeStyle(t *testing.T) {
	file := openEncoded(t, fixtureWorkbook(t))
	styleID, err := file.GetCellStyle("主表", "A1")
	if err != nil {
		t.Fatal(err)
	}
	style, err := file.GetStyle(styleID)
	if err != nil {
		t.Fatal(err)
	}
	if style.Font == nil || !style.Font.Bold || style.Font.Size != 16 || style.Font.Family != "Calibri" {
		t.Fatalf("字体不符: %+v", style.Font)
	}
	if !strings.EqualFold(strings.TrimPrefix(style.Font.Color, "#"), "1F4E79") {
		t.Fatalf("字色不符: %q", style.Font.Color)
	}
	if len(style.Fill.Color) != 1 || !strings.EqualFold(strings.TrimPrefix(style.Fill.Color[0], "#"), "DDEBF7") {
		t.Fatalf("底色不符: %+v", style.Fill)
	}
	if style.Alignment == nil || style.Alignment.Horizontal != "center" ||
		style.Alignment.Vertical != "center" || !style.Alignment.WrapText {
		t.Fatalf("对齐不符: %+v", style.Alignment)
	}
	if style.CustomNumFmt == nil || *style.CustomNumFmt != "#,##0.00" {
		t.Fatalf("数字格式不符: %+v", style.CustomNumFmt)
	}
	borders := make(map[string]excelize.Border)
	for _, border := range style.Border {
		borders[border.Type] = border
	}
	if borders["bottom"].Style != 2 || borders["top"].Style != 1 {
		t.Fatalf("边框线型不符: %+v", style.Border)
	}
	if !strings.EqualFold(strings.TrimPrefix(borders["bottom"].Color, "#"), "FF0000") {
		t.Fatalf("下边框颜色不符: %q", borders["bottom"].Color)
	}

	inlineID, err := file.GetCellStyle("主表", "D6")
	if err != nil {
		t.Fatal(err)
	}
	inline, err := file.GetStyle(inlineID)
	if err != nil {
		t.Fatal(err)
	}
	if inline.Alignment == nil || inline.Alignment.TextRotation != 135 {
		t.Fatalf("文本旋转不符: %+v", inline.Alignment)
	}
}

func TestWrite(t *testing.T) {
	var buffer bytes.Buffer
	if err := xlsx.Write(&buffer, fixtureWorkbook(t)); err != nil {
		t.Fatalf("Write 失败: %v", err)
	}
	file, err := excelize.OpenReader(bytes.NewReader(buffer.Bytes()))
	if err != nil {
		t.Fatalf("Write 产物无法打开: %v", err)
	}
	defer func() { _ = file.Close() }()
	if value, err := file.GetCellValue("主表", "A1"); err != nil || value != "季度汇总" {
		t.Fatalf("A1 = %q, err=%v", value, err)
	}
}

func TestEncodeSheetNameSanitizing(t *testing.T) {
	workbook := &tabf.Workbook{Sheets: []*tabf.Sheet{
		{Name: "bad:name"},
		{Name: "bad:name"},
		{Name: "'边缘'"},
		{Name: strings.Repeat("超长", 40)},
		{Name: ""},
	}}
	file := openEncoded(t, workbook)
	sheets := file.GetSheetList()
	if len(sheets) != 5 {
		t.Fatalf("工作表数量 = %d: %v", len(sheets), sheets)
	}
	if sheets[0] != "bad_name" || sheets[1] != "bad_name_2" || sheets[2] != "_边缘_" {
		t.Fatalf("名称清洗不符: %v", sheets)
	}
	for _, name := range sheets {
		if len([]rune(name)) > tabf.MaxSheetNameRunes || strings.ContainsAny(name, `[]:\/?*`) {
			t.Fatalf("名称 %q 仍不合法", name)
		}
	}
	if sheets[4] == "" || sheets[4] == sheets[0] {
		t.Fatalf("空名称未生成唯一名称: %v", sheets)
	}
}

func TestEncodeValidationErrors(t *testing.T) {
	cases := []struct {
		name     string
		workbook *tabf.Workbook
		contains string
	}{
		{"空指针", nil, "工作簿为空"},
		{"无工作表", &tabf.Workbook{}, "至少要有一张工作表"},
		{"全部隐藏", &tabf.Workbook{Sheets: []*tabf.Sheet{{Name: "A", Hidden: tabf.SheetHidden}}}, "可见工作表"},
		{"越界单元格", &tabf.Workbook{Sheets: []*tabf.Sheet{{Name: "A", Cells: []*tabf.Cell{{Row: 0, Column: tabf.MaxColumns, Kind: tabf.CellString, Value: "x"}}}}}, "超出 Excel 范围"},
		{"非法合并区域", &tabf.Workbook{Sheets: []*tabf.Sheet{{Name: "A", Merges: []tabf.Range{{StartRow: 2, EndRow: 1}}}}}, "区域"},
		{"不支持的值类型", &tabf.Workbook{Sheets: []*tabf.Sheet{{Name: "A", Cells: []*tabf.Cell{{Row: 0, Column: 0, Kind: tabf.CellString, Value: []string{"x"}}}}}}, "值类型"},
		{"不支持的边框", &tabf.Workbook{Sheets: []*tabf.Sheet{{Name: "A", Cells: []*tabf.Cell{{Row: 0, Column: 0, Kind: tabf.CellString, Value: "x", Style: &tabf.Style{Borders: tabf.Borders{Left: &tabf.Border{Style: "wave"}}}}}}}}, "边框线型"},
	}
	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			_, err := xlsx.Encode(tc.workbook)
			if err == nil {
				t.Fatal("期望返回错误")
			}
			if !strings.Contains(err.Error(), tc.contains) {
				t.Fatalf("错误信息 %q 不含 %q", err.Error(), tc.contains)
			}
		})
	}
}

func TestEncodeFromNeutralWorkbook(t *testing.T) {
	workbook := &tabf.Workbook{
		Name: "中性契约直写",
		Sheets: []*tabf.Sheet{{
			ID:   "s1",
			Name: "数据表",
			Cells: []*tabf.Cell{
				{Row: 0, Column: 0, Kind: tabf.CellString, Value: "品名"},
				{Row: 1, Column: 0, Kind: tabf.CellString, Value: "笔记本"},
				{Row: 1, Column: 1, Kind: tabf.CellNumber, Value: float64(3)},
				{Row: 2, Column: 1, Kind: tabf.CellBoolean, Value: true},
			},
		}},
	}
	file := openEncoded(t, workbook)
	if got := rawValue(t, file, "数据表", "B2"); got != "3" {
		t.Fatalf("B2 = %q", got)
	}
	if got := rawValue(t, file, "数据表", "B3"); got != "1" {
		t.Fatalf("B3 = %q", got)
	}
}
