package convert_test

import (
	"bytes"
	"context"
	"os"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"

	"github.com/go-tab/tabf"
	"github.com/go-tab/tabf/convert"
	pluginv1 "github.com/go-tab/tabf/plugin/v1"
	_ "github.com/go-tab/tabf/plugins/univer"
	_ "github.com/go-tab/tabf/plugins/xlsx"
)

func TestPluginsRegistered(t *testing.T) {
	list := pluginv1.List()
	if len(list) != 2 {
		t.Fatalf("已注册插件数量 = %d，期望 2: %+v", len(list), list)
	}
	if list[0].Key() != "univer@0.1.0" || list[1].Key() != "xlsx@0.1.0" {
		t.Fatalf("插件列表 = %+v", list)
	}
}

func TestConvertUniverToXLSX(t *testing.T) {
	src, err := os.ReadFile("../testdata/snapshot.json")
	if err != nil {
		t.Fatalf("读取快照: %v", err)
	}
	result, err := convert.Convert(context.Background(), tabf.FormatUniver, tabf.FormatXLSX, src, tabf.Options{})
	if err != nil {
		t.Fatalf("Convert: %v", err)
	}
	if len(result.Data) == 0 || result.Report == nil {
		t.Fatal("结果缺少数据或报告")
	}
	if !result.Report.HasCode("XLSX_WORKBOOK_ID") {
		t.Fatalf("缺少写侧丢失项，得到 %+v", result.Report.Items)
	}
	for _, item := range result.Report.Items {
		if item.Plugin == "" {
			t.Fatalf("报告项未标记插件: %+v", item)
		}
	}
	file, err := excelize.OpenReader(bytes.NewReader(result.Data))
	if err != nil {
		t.Fatalf("打开生成的 XLSX: %v", err)
	}
	defer func() { _ = file.Close() }()
	if got := file.GetSheetList(); len(got) != 2 || got[0] != "主表" || got[1] != "隐藏表" {
		t.Fatalf("工作表列表 = %v", got)
	}
}

func TestConvertXLSXToUniver(t *testing.T) {
	src, err := os.ReadFile("../testdata/snapshot.json")
	if err != nil {
		t.Fatalf("读取快照: %v", err)
	}
	first, err := convert.Convert(context.Background(), tabf.FormatUniver, tabf.FormatXLSX, src, tabf.Options{})
	if err != nil {
		t.Fatalf("Univer→XLSX: %v", err)
	}
	second, err := convert.Convert(context.Background(), tabf.FormatXLSX, tabf.FormatUniver, first.Data, tabf.Options{})
	if err != nil {
		t.Fatalf("XLSX→Univer: %v", err)
	}
	text := string(second.Data)
	for _, fragment := range []string{"appVersion", "sheetOrder", "主表", "隐藏表"} {
		if !strings.Contains(text, fragment) {
			t.Errorf("编码结果缺少 %q", fragment)
		}
	}
	if !second.Report.HasCode("XLSX_SHEET_STATE") {
		t.Fatalf("缺少读侧丢失项，得到 %+v", second.Report.Items)
	}
}

func TestConvertStrictReports(t *testing.T) {
	src, err := os.ReadFile("../testdata/snapshot.json")
	if err != nil {
		t.Fatalf("读取快照: %v", err)
	}
	result, err := convert.Convert(context.Background(), tabf.FormatUniver, tabf.FormatXLSX, src, tabf.Options{Strict: true})
	if err == nil {
		t.Fatal("存在丢失项时 strict 模式应报错")
	}
	if result == nil || result.Report == nil || result.Report.Len() == 0 {
		t.Fatalf("strict 模式仍应返回结果与报告，得到 %+v", result)
	}
}
