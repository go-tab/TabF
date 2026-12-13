package xlsx

import (
	"context"
	"testing"

	"github.com/go-tab/tabf"
)

func TestDecodeEncodeRoundTrip(t *testing.T) {
	style := &tabf.Style{
		FontFamily: "Calibri", FontSize: 14, Bold: true,
		FontColor: "1F4E79", Background: "DDEBF7",
		HorizontalAlign: tabf.AlignCenter, VerticalAlign: tabf.VAlignMiddle,
		WrapText: true, NumberFormat: "0.00",
		Borders: tabf.Borders{Top: &tabf.Border{Style: tabf.BorderThin, Color: "FF0000"}},
	}
	wb := &tabf.Workbook{
		Name: "往返测试",
		Sheets: []*tabf.Sheet{{
			ID: "s", Name: "主表",
			Cells: []*tabf.Cell{
				{Row: 0, Column: 0, Kind: tabf.CellString, Value: "标题", Style: style},
				{Row: 1, Column: 0, Kind: tabf.CellNumber, Value: int64(12)},
				{Row: 1, Column: 1, Kind: tabf.CellBoolean, Value: true},
				{Row: 2, Column: 0, Kind: tabf.CellNumber, Value: 3.5},
			},
			Merges:  []tabf.Range{{StartRow: 0, EndRow: 0, StartColumn: 0, EndColumn: 1}},
			Rows:    map[int]tabf.RowMeta{0: {Height: 32}, 4: {Hidden: true}},
			Columns: map[int]tabf.ColumnMeta{0: {Width: 160}, 2: {Hidden: true}},
			Freeze:  &tabf.Freeze{XSplit: 1, YSplit: 2, StartRow: 2, StartColumn: 1},
		}},
	}
	data, _, err := (Plugin{}).Encode(context.Background(), wb, tabf.Options{})
	if err != nil {
		t.Fatalf("Encode: %v", err)
	}
	decoded, report, err := (Plugin{}).Decode(context.Background(), data, tabf.Options{})
	if err != nil {
		t.Fatalf("Decode: %v", err)
	}
	if len(decoded.Sheets) != 1 || decoded.Sheets[0].Name != "主表" {
		t.Fatalf("工作表 = %+v", decoded.Sheets)
	}
	sheet := decoded.Sheets[0]
	if len(sheet.Cells) != 4 {
		for _, cell := range sheet.Cells {
			t.Logf("cell (%d,%d) kind=%s value=%#v formula=%q", cell.Row, cell.Column, cell.Kind, cell.Value, cell.Formula)
		}
		t.Fatalf("单元格数量 = %d，期望 4", len(sheet.Cells))
	}
	if sheet.Cells[0].Value != "标题" || sheet.Cells[0].Style == nil {
		t.Fatalf("标题单元格 = %+v", sheet.Cells[0])
	}
	gotStyle := sheet.Cells[0].Style
	if gotStyle.FontFamily != "Calibri" || gotStyle.FontSize != 14 || !gotStyle.Bold ||
		gotStyle.FontColor != "1F4E79" || gotStyle.Background != "DDEBF7" ||
		gotStyle.NumberFormat != "0.00" || !gotStyle.WrapText {
		t.Fatalf("样式 = %+v", gotStyle)
	}
	if gotStyle.Borders.Top == nil || gotStyle.Borders.Top.Style != tabf.BorderThin {
		t.Fatalf("边框 = %+v", gotStyle.Borders)
	}
	if sheet.Cells[1].Value != int64(12) || sheet.Cells[2].Value != true || sheet.Cells[3].Value != 3.5 {
		t.Fatalf("值解码 = %#v, %#v, %#v", sheet.Cells[1].Value, sheet.Cells[2].Value, sheet.Cells[3].Value)
	}
	if len(sheet.Merges) != 1 || sheet.Merges[0] != (tabf.Range{EndColumn: 1}) {
		t.Fatalf("合并区域 = %+v", sheet.Merges)
	}
	if sheet.Freeze == nil || sheet.Freeze.XSplit != 1 || sheet.Freeze.YSplit != 2 ||
		sheet.Freeze.StartRow != 2 || sheet.Freeze.StartColumn != 1 {
		t.Fatalf("冻结窗格 = %+v", sheet.Freeze)
	}
	if sheet.Rows[0].Height != 32 || !sheet.Rows[4].Hidden {
		t.Fatalf("行元数据 = %+v", sheet.Rows)
	}
	if sheet.Columns[0].Width != 160 || !sheet.Columns[2].Hidden {
		t.Fatalf("列元数据 = %+v", sheet.Columns)
	}
	if report.HasCode("XLSX_LARGE_RANGE") {
		t.Fatalf("小文件不应触发大范围裁剪: %+v", report.Items)
	}
}

func TestDecodeSparseAndStyleOnlyCells(t *testing.T) {
	wb := &tabf.Workbook{
		Sheets: []*tabf.Sheet{{
			ID: "s", Name: "稀疏表",
			Cells: []*tabf.Cell{
				{Row: 0, Column: 4, Kind: tabf.CellString, Value: "远端"},
				{Row: 2, Column: 0, Kind: tabf.CellEmpty, Style: &tabf.Style{Bold: true}},
			},
			Columns: map[int]tabf.ColumnMeta{9: {Hidden: true}},
		}},
	}
	data, _, err := (Plugin{}).Encode(context.Background(), wb, tabf.Options{})
	if err != nil {
		t.Fatalf("Encode: %v", err)
	}
	decoded, _, err := (Plugin{}).Decode(context.Background(), data, tabf.Options{})
	if err != nil {
		t.Fatalf("Decode: %v", err)
	}
	sheet := decoded.Sheets[0]
	if len(sheet.Cells) != 2 {
		for _, cell := range sheet.Cells {
			t.Logf("cell (%d,%d) kind=%s value=%#v", cell.Row, cell.Column, cell.Kind, cell.Value)
		}
		t.Fatalf("单元格数量 = %d，期望 2", len(sheet.Cells))
	}
	if sheet.Cells[0].Row != 0 || sheet.Cells[0].Column != 4 || sheet.Cells[0].Value != "远端" {
		t.Fatalf("稀疏单元格 = %+v", sheet.Cells[0])
	}
	if sheet.Cells[1].Row != 2 || sheet.Cells[1].Column != 0 || sheet.Cells[1].Style == nil || !sheet.Cells[1].Style.Bold {
		t.Fatalf("仅样式单元格 = %+v", sheet.Cells[1])
	}
	if !sheet.Columns[9].Hidden {
		t.Fatalf("无单元格列的隐藏状态未还原: %+v", sheet.Columns)
	}
}

func TestDecodeReportsHiddenSheet(t *testing.T) {
	wb := &tabf.Workbook{
		Sheets: []*tabf.Sheet{
			{ID: "s1", Name: "可见", Cells: []*tabf.Cell{{Row: 0, Column: 0, Kind: tabf.CellString, Value: "x"}}},
			{ID: "s2", Name: "隐藏", Hidden: tabf.SheetVeryHidden, Cells: []*tabf.Cell{{Row: 0, Column: 0, Kind: tabf.CellString, Value: "y"}}},
		},
	}
	data, _, err := (Plugin{}).Encode(context.Background(), wb, tabf.Options{})
	if err != nil {
		t.Fatalf("Encode: %v", err)
	}
	decoded, report, err := (Plugin{}).Decode(context.Background(), data, tabf.Options{})
	if err != nil {
		t.Fatalf("Decode: %v", err)
	}
	if decoded.Sheets[1].Hidden != tabf.SheetHidden {
		t.Fatalf("隐藏状态 = %d，期望 SheetHidden", decoded.Sheets[1].Hidden)
	}
	if !report.HasCode("XLSX_SHEET_STATE") {
		t.Fatalf("缺少 XLSX_SHEET_STATE 报告，得到 %+v", report.Items)
	}
}

func TestDecodeErrors(t *testing.T) {
	if _, _, err := (Plugin{}).Decode(context.Background(), []byte("not xlsx"), tabf.Options{}); err == nil {
		t.Fatal("非法 XLSX 应报错")
	}
}

func TestDecodeConditionalFormats(t *testing.T) {
	wb := &tabf.Workbook{
		Sheets: []*tabf.Sheet{{
			ID: "s", Name: "S",
			ConditionalFormats: []*tabf.ConditionalFormat{
				{
					ID: "cf1", Kind: tabf.ConditionalCell, Operator: "greaterThan", Values: []string{"10"},
					Ranges: []tabf.Range{{StartRow: 0, EndRow: 9, StartColumn: 0, EndColumn: 0}},
				},
				{
					ID: "cf2", Kind: tabf.ConditionalColorScale,
					Ranges: []tabf.Range{{StartRow: 0, EndRow: 9, StartColumn: 1, EndColumn: 1}},
					Min:    &tabf.ConditionalValue{Type: "min", Color: "FF0000"},
					Max:    &tabf.ConditionalValue{Type: "max", Color: "00FF00"},
				},
				{
					ID: "cf3", Kind: tabf.ConditionalIconSet, IconStyle: "3TrafficLights1", IconsOnly: true,
					Ranges: []tabf.Range{{StartRow: 0, EndRow: 9, StartColumn: 2, EndColumn: 2}},
				},
				{
					ID: "cf4", Kind: tabf.ConditionalFormula, Values: []string{"E1>0"},
					Ranges: []tabf.Range{{StartRow: 0, EndRow: 9, StartColumn: 3, EndColumn: 3}},
				},
				{
					ID: "cf5", Kind: tabf.ConditionalAverage, Operator: "greaterThan",
					Ranges: []tabf.Range{{StartRow: 0, EndRow: 9, StartColumn: 4, EndColumn: 4}},
				},
			},
		}},
	}
	data, _, err := (Plugin{}).Encode(context.Background(), wb, tabf.Options{})
	if err != nil {
		t.Fatalf("Encode: %v", err)
	}
	decoded, report, err := (Plugin{}).Decode(context.Background(), data, tabf.Options{})
	if err != nil {
		t.Fatalf("Decode: %v", err)
	}
	if report.HasCode("XLSX_CONDITIONAL_FORMATTING") {
		t.Fatalf("已知条件格式不应写入丢失报告，得到 %+v", report.Items)
	}
	formats := decoded.Sheets[0].ConditionalFormats
	if len(formats) != 5 {
		t.Fatalf("条件格式数量 = %d，期望 5: %+v report=%+v", len(formats), formats, report.Items)
	}
	cell, scale, icons, formula, average := formats[0], formats[1], formats[2], formats[3], formats[4]
	if cell.Kind != tabf.ConditionalCell || cell.Operator != "greaterThan" || len(cell.Values) != 1 || cell.Values[0] != "10" {
		t.Fatalf("数值条件格式 = %+v", cell)
	}
	if scale.Kind != tabf.ConditionalColorScale || scale.Min == nil || scale.Max == nil ||
		scale.Min.Type != "min" || scale.Max.Type != "max" || scale.Max.Color != "00FF00" {
		t.Fatalf("色阶条件格式 = %+v", scale)
	}
	if icons.Kind != tabf.ConditionalIconSet || icons.IconStyle != "3TrafficLights1" || !icons.IconsOnly {
		t.Fatalf("图标集条件格式 = %+v", icons)
	}
	if formula.Kind != tabf.ConditionalFormula || len(formula.Values) != 1 || formula.Values[0] != "E1>0" {
		t.Fatalf("公式条件格式 = %+v", formula)
	}
	if average.Kind != tabf.ConditionalAverage || average.Operator != "greaterThan" {
		t.Fatalf("平均值条件格式 = %+v", average)
	}
	for i, item := range formats {
		if len(item.Ranges) != 1 || item.Ranges[0].StartColumn != i || item.Ranges[0].EndColumn != i {
			t.Fatalf("条件格式 %d 区域 = %+v", i, item.Ranges)
		}
	}
}
