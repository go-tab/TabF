package univer

import (
	"context"
	"os"
	"strings"
	"testing"

	"github.com/go-tab/tabf"
)

func readSnapshot(t *testing.T) []byte {
	t.Helper()
	data, err := os.ReadFile("../../testdata/snapshot.json")
	if err != nil {
		t.Fatalf("读取测试快照: %v", err)
	}
	return data
}

func TestDecodeSnapshot(t *testing.T) {
	wb, report, err := (Plugin{}).Decode(context.Background(), readSnapshot(t), tabf.Options{})
	if err != nil {
		t.Fatalf("Decode: %v", err)
	}
	if report.Len() != 0 {
		t.Fatalf("示例快照不应产生丢失项，得到 %+v", report.Items)
	}
	if err := wb.Validate(); err != nil {
		t.Fatalf("Validate: %v", err)
	}
	if len(wb.Sheets) != 2 {
		t.Fatalf("工作表数量 = %d，期望 2", len(wb.Sheets))
	}
	if wb.Sheets[0].Name != "主表" || wb.Sheets[1].Name != "隐藏表" {
		t.Fatalf("工作表名 = %q, %q", wb.Sheets[0].Name, wb.Sheets[1].Name)
	}
	if wb.Sheets[0].Hidden != tabf.SheetVisible || wb.Sheets[1].Hidden != tabf.SheetVeryHidden {
		t.Fatalf("隐藏状态 = %d, %d", wb.Sheets[0].Hidden, wb.Sheets[1].Hidden)
	}
	if len(wb.Sheets[0].Cells) != 15 {
		t.Fatalf("主表单元格数量 = %d，期望 15", len(wb.Sheets[0].Cells))
	}
	formulaCell := cellAt(wb.Sheets[0], 2, 3)
	if formulaCell == nil || formulaCell.Formula != "SUM(B3:B4)" {
		t.Fatalf("公式单元格 = %+v", formulaCell)
	}
	if formulaCell.FormulaValue != int64(20) {
		t.Fatalf("公式缓存值 = %#v，期望 int64(20)", formulaCell.FormulaValue)
	}
	title := cellAt(wb.Sheets[0], 0, 0)
	if title == nil || title.Style == nil {
		t.Fatal("标题单元格缺少样式")
	}
	style := title.Style
	if style.FontFamily != "Calibri" || style.FontSize != 16 || !style.Bold ||
		style.FontColor != "1F4E79" || style.Background != "DDEBF7" ||
		style.HorizontalAlign != tabf.AlignCenter || style.VerticalAlign != tabf.VAlignMiddle ||
		!style.WrapText || style.NumberFormat != "#,##0.00" {
		t.Fatalf("标题样式 = %+v", style)
	}
	if style.Borders.Bottom == nil || style.Borders.Bottom.Style != tabf.BorderMedium ||
		style.Borders.Top == nil || style.Borders.Top.Style != tabf.BorderThin {
		t.Fatalf("标题边框 = %+v", style.Borders)
	}
	if len(wb.Sheets[0].Merges) != 1 || wb.Sheets[0].Merges[0] != (tabf.Range{EndColumn: 3}) {
		t.Fatalf("合并区域 = %+v", wb.Sheets[0].Merges)
	}
	freeze := wb.Sheets[0].Freeze
	if freeze == nil || freeze.XSplit != 1 || freeze.YSplit != 2 || freeze.StartRow != 2 || freeze.StartColumn != 1 {
		t.Fatalf("冻结窗格 = %+v", freeze)
	}
	if wb.Sheets[0].Rows[0].Height != 32 || !wb.Sheets[0].Rows[4].Hidden {
		t.Fatalf("行元数据 = %+v", wb.Sheets[0].Rows)
	}
	if wb.Sheets[0].Columns[0].Width != 160 || !wb.Sheets[0].Columns[2].Hidden {
		t.Fatalf("列元数据 = %+v", wb.Sheets[0].Columns)
	}
	if _, exists := wb.Extensions["univer.appVersion"]; !exists {
		t.Fatal("缺少 univer.appVersion 扩展")
	}
	hiddenCell := cellAt(wb.Sheets[1], 0, 0)
	if hiddenCell == nil || hiddenCell.Value != int64(1234567890123) {
		t.Fatalf("隐藏表单元格 = %+v", hiddenCell)
	}
}

func TestDecodeSchemaVersion(t *testing.T) {
	if _, _, err := (Plugin{}).Decode(context.Background(), readSnapshot(t), tabf.Options{SchemaVersion: "1.6.2"}); err != nil {
		t.Fatalf("匹配版本应通过: %v", err)
	}
	_, _, err := (Plugin{}).Decode(context.Background(), readSnapshot(t), tabf.Options{SchemaVersion: "9.9.9"})
	if err == nil || !strings.Contains(err.Error(), "appVersion") {
		t.Fatalf("不匹配版本应报错，得到 %v", err)
	}
}

func TestDecodeReportsUnsupported(t *testing.T) {
	snapshot := `{
		"id":"w","name":"W","appVersion":"1.6.2","sheetOrder":["s"],
		"resources":{"plugin":{"x":1}},
		"styles":{},
		"sheets":{"s":{
			"id":"s","name":"S",
			"defaultStyle":{"bl":1},"tabColor":{"rgb":"#FF0000"},
			"filter":{"range":"A1:B2"},"print":{"scale":1},
			"cellData":{"0":{"0":{"v":"x","t":1,"p":[{"t":"x"}],"si":1,"ft":1,"ref":"A1"}}}
		}}
	}`
	_, report, err := (Plugin{}).Decode(context.Background(), []byte(snapshot), tabf.Options{})
	if err != nil {
		t.Fatalf("Decode: %v", err)
	}
	for _, code := range []string{
		"UNIVER_RESOURCES", "UNIVER_DEFAULT_STYLE", "UNIVER_TAB_COLOR",
		"UNIVER_FILTER", "UNIVER_PRINT", "UNIVER_RICH_TEXT",
		"UNIVER_SHARED_FORMULA", "UNIVER_ARRAY_FORMULA",
	} {
		if !report.HasCode(code) {
			t.Errorf("报告缺少 %s，得到 %+v", code, report.Items)
		}
	}
}

func TestDecodeErrors(t *testing.T) {
	cases := map[string]string{
		"非法 JSON":       `{`,
		"缺少 sheets":     `{"id":"w","sheetOrder":[],"styles":{}}`,
		"sheetOrder 缺失": `{"sheetOrder":["missing"],"sheets":{"s":{"id":"s","name":"S"}}}`,
		"非法下标":          `{"sheetOrder":["s"],"sheets":{"s":{"id":"s","name":"S","cellData":{"x":{"0":{"v":"a"}}}}}}`,
	}
	for name, snapshot := range cases {
		t.Run(name, func(t *testing.T) {
			if _, _, err := (Plugin{}).Decode(context.Background(), []byte(snapshot), tabf.Options{}); err == nil {
				t.Fatal("期望报错")
			}
		})
	}
}

func cellAt(sheet *tabf.Sheet, row, column int) *tabf.Cell {
	for _, cell := range sheet.Cells {
		if cell.Row == row && cell.Column == column {
			return cell
		}
	}
	return nil
}
