package univer

import (
	"os"
	"strings"
	"testing"

	"github.com/go-tab/tabf"
)

func decodeFixture(t *testing.T) *tabf.Workbook {
	t.Helper()
	data, err := os.ReadFile("../../testdata/snapshot.json")
	if err != nil {
		t.Fatalf("读取夹具: %v", err)
	}
	workbook, err := Decode(data)
	if err != nil {
		t.Fatalf("解码夹具: %v", err)
	}
	return workbook
}

func cellAt(t *testing.T, sheet *tabf.Sheet, row, column int) *tabf.Cell {
	t.Helper()
	for _, cell := range sheet.Cells {
		if cell.Row == row && cell.Column == column {
			return cell
		}
	}
	t.Fatalf("找不到单元格 (%d,%d)", row, column)
	return nil
}

func TestDecodeWorkbook(t *testing.T) {
	workbook := decodeFixture(t)
	if workbook.ID != "tabf-demo-workbook" || workbook.Name != "TabF 转换示例" {
		t.Fatalf("工作簿标识不符: %+v", workbook)
	}
	if len(workbook.Sheets) != 2 {
		t.Fatalf("工作表数量 = %d, 期望 2", len(workbook.Sheets))
	}
	main, hidden := workbook.Sheets[0], workbook.Sheets[1]
	if main.ID != "sheet-main" || main.Name != "主表" || main.Hidden != tabf.SheetVisible {
		t.Fatalf("第一张工作表不符: %+v", main)
	}
	if hidden.ID != "sheet-hidden" || hidden.Name != "隐藏表" || hidden.Hidden != tabf.SheetVeryHidden {
		t.Fatalf("第二张工作表不符: %+v", hidden)
	}
	if main.DefaultRowHeight != 20 || main.DefaultColumnWidth != 73 {
		t.Fatalf("默认尺寸不符: %+v", main)
	}
	if main.Freeze == nil || *main.Freeze != (tabf.Freeze{XSplit: 1, YSplit: 2, StartRow: 2, StartColumn: 1}) {
		t.Fatalf("冻结窗格不符: %+v", main.Freeze)
	}
	if len(main.Merges) != 1 || main.Merges[0] != (tabf.Range{StartRow: 0, StartColumn: 0, EndRow: 0, EndColumn: 3}) {
		t.Fatalf("合并区域不符: %+v", main.Merges)
	}
}

func TestDecodeCells(t *testing.T) {
	workbook := decodeFixture(t)
	main := workbook.Sheets[0]

	title := cellAt(t, main, 0, 0)
	if title.Kind != tabf.CellString || title.Value != "季度汇总" {
		t.Fatalf("A1 = %#v", title)
	}
	if number := cellAt(t, main, 2, 1); number.Kind != tabf.CellNumber || number.Value != int64(12) {
		t.Fatalf("B3 = %#v", number)
	}
	if flag := cellAt(t, main, 2, 2); flag.Kind != tabf.CellBoolean || flag.Value != true {
		t.Fatalf("C3 = %#v", flag)
	}
	if formula := cellAt(t, main, 2, 3); formula.Formula != "SUM(B3:B4)" || formula.Value != int64(20) {
		t.Fatalf("D3 = %#v", formula)
	}
	if flag := cellAt(t, main, 3, 2); flag.Kind != tabf.CellBoolean || flag.Value != false {
		t.Fatalf("C4 = %#v", flag)
	}
	if forced := cellAt(t, main, 5, 2); forced.Kind != tabf.CellString || forced.Value != "12345" {
		t.Fatalf("C6 强制文本 = %#v", forced)
	}
	if decimal := cellAt(t, main, 5, 3); decimal.Kind != tabf.CellNumber || decimal.Value != 3.14159 {
		t.Fatalf("D6 = %#v", decimal)
	}
	if big := cellAt(t, workbook.Sheets[1], 0, 0); big.Value != int64(1234567890123) {
		t.Fatalf("大整数丢失精度: %#v", big)
	}
	for _, cell := range main.Cells {
		if cell.Row == 4 && cell.Column == 0 {
			t.Fatal("稀疏空行不应产生单元格")
		}
	}
}

func TestDecodeStyles(t *testing.T) {
	workbook := decodeFixture(t)
	main := workbook.Sheets[0]

	title := cellAt(t, main, 0, 0).Style
	if title == nil {
		t.Fatal("A1 缺少样式")
	}
	if title.FontFamily != "Calibri" || title.FontSize != 16 || !title.Bold || title.Italic {
		t.Fatalf("字体不符: %+v", title)
	}
	if title.FontColor != "1F4E79" || title.Background != "DDEBF7" {
		t.Fatalf("颜色不符: %+v", title)
	}
	if title.HorizontalAlign != tabf.AlignCenter || title.VerticalAlign != tabf.VAlignMiddle || !title.WrapText {
		t.Fatalf("对齐不符: %+v", title)
	}
	if title.NumberFormat != "#,##0.00" {
		t.Fatalf("数字格式不符: %q", title.NumberFormat)
	}
	if title.Borders.Bottom == nil || title.Borders.Bottom.Style != tabf.BorderMedium || title.Borders.Bottom.Color != "FF0000" {
		t.Fatalf("下边框不符: %+v", title.Borders.Bottom)
	}
	if title.Borders.Top == nil || title.Borders.Top.Style != tabf.BorderThin || title.Borders.Top.Color != "000000" {
		t.Fatalf("上边框不符: %+v", title.Borders.Top)
	}
	if title.Borders.Left != nil || title.Borders.Right != nil {
		t.Fatalf("未设置的边框应为 nil: %+v", title.Borders)
	}

	muted := cellAt(t, main, 3, 0).Style
	if muted == nil || !muted.Italic || muted.FontColor != "808080" {
		t.Fatalf("样式引用 muted 不符: %+v", muted)
	}
	inline := cellAt(t, main, 5, 3).Style
	if inline == nil || !inline.Bold || inline.FontColor != "FF0000" || inline.TextRotation != 135 {
		t.Fatalf("内联样式不符: %+v", inline)
	}
}

func TestDecodeDimensions(t *testing.T) {
	main := decodeFixture(t).Sheets[0]
	if row := main.Rows[0]; row.Height != 32 || row.Hidden {
		t.Fatalf("第 1 行元数据不符: %+v", row)
	}
	if row := main.Rows[4]; !row.Hidden {
		t.Fatalf("第 5 行应隐藏: %+v", row)
	}
	if column := main.Columns[0]; column.Width != 160 {
		t.Fatalf("A 列列宽不符: %+v", column)
	}
	if column := main.Columns[2]; !column.Hidden {
		t.Fatalf("C 列应隐藏: %+v", column)
	}
}

func TestDecodeCellValues(t *testing.T) {
	cases := []struct {
		name     string
		cellJSON string
		kind     tabf.CellKind
		value    any
	}{
		{"无 t 的字符串", `{"v":"文本"}`, tabf.CellString, "文本"},
		{"t=1 数字转字符串", `{"v":5,"t":1}`, tabf.CellString, "5"},
		{"t=2 数字字符串", `{"v":"12.5","t":2}`, tabf.CellNumber, 12.5},
		{"t=3 数字 0", `{"v":0,"t":3}`, tabf.CellBoolean, false},
		{"t=3 字符串", `{"v":"true","t":3}`, tabf.CellBoolean, true},
		{"t=4 强制文本", `{"v":12345,"t":4}`, tabf.CellString, "12345"},
		{"无 t 的布尔", `{"v":false}`, tabf.CellBoolean, false},
		{"空字符串", `{"v":"","t":1}`, tabf.CellString, ""},
	}
	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			snapshot := `{"sheetOrder":["a"],"sheets":{"a":{"name":"A","cellData":{"0":{"0":` + tc.cellJSON + `}}}}}`
			workbook, err := Decode([]byte(snapshot))
			if err != nil {
				t.Fatalf("解码失败: %v", err)
			}
			if len(workbook.Sheets[0].Cells) != 1 {
				t.Fatalf("单元格数量 = %d", len(workbook.Sheets[0].Cells))
			}
			cell := workbook.Sheets[0].Cells[0]
			if cell.Kind != tc.kind || cell.Value != tc.value {
				t.Fatalf("得到 %#v, 期望 kind=%s value=%#v", cell, tc.kind, tc.value)
			}
		})
	}
}

func TestDecodeMissingSheetOrder(t *testing.T) {
	snapshot := `{"sheets":{"b":{"name":"B"},"a":{"name":"A"}}}`
	workbook, err := Decode([]byte(snapshot))
	if err != nil {
		t.Fatalf("解码失败: %v", err)
	}
	if len(workbook.Sheets) != 2 || workbook.Sheets[0].ID != "a" || workbook.Sheets[1].ID != "b" {
		t.Fatalf("sheetOrder 回退顺序不符: %+v", workbook.Sheets)
	}
	if workbook.Sheets[0].Name != "A" {
		t.Fatalf("工作表名称不符: %q", workbook.Sheets[0].Name)
	}
}

func TestDecodeErrors(t *testing.T) {
	cases := []struct {
		name     string
		snapshot string
		contains string
	}{
		{"非法 JSON", `{`, "解析 Univer 快照"},
		{"缺少 sheets", `{"sheets":{}}`, "缺少 sheets"},
		{"sheetOrder 悬空", `{"sheetOrder":["missing"],"sheets":{"a":{}}}`, "不在 sheets 里"},
		{"非法行下标", `{"sheetOrder":["a"],"sheets":{"a":{"cellData":{"x":{"0":{"v":1}}}}}}`, "非法的行下标"},
		{"负列下标", `{"sheetOrder":["a"],"sheets":{"a":{"cellData":{"0":{"-1":{"v":1}}}}}}`, "非法的列下标"},
		{"越界行坐标", `{"sheetOrder":["a"],"sheets":{"a":{"cellData":{"1048576":{"0":{"v":1}}}}}}`, "超出 Excel 范围"},
		{"样式解析失败", `{"sheetOrder":["a"],"sheets":{"a":{"cellData":{"0":{"0":{"v":1,"s":{"fs":"oops"}}}}}}}`, "样式"},
		{"全部工作表隐藏", `{"sheetOrder":["a"],"sheets":{"a":{"hidden":2}}}`, "可见工作表"},
	}
	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			_, err := Decode([]byte(tc.snapshot))
			if err == nil {
				t.Fatal("期望返回错误")
			}
			if !strings.Contains(err.Error(), tc.contains) {
				t.Fatalf("错误信息 %q 不含 %q", err.Error(), tc.contains)
			}
		})
	}
}

func TestDecodeReader(t *testing.T) {
	data, err := os.ReadFile("../../testdata/snapshot.json")
	if err != nil {
		t.Fatal(err)
	}
	workbook, err := DecodeReader(strings.NewReader(string(data)))
	if err != nil {
		t.Fatalf("DecodeReader 失败: %v", err)
	}
	if len(workbook.Sheets) != 2 {
		t.Fatalf("工作表数量 = %d", len(workbook.Sheets))
	}
}
