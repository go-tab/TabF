package convert_test

import (
	"bytes"
	"context"
	"encoding/json"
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

func TestConvertUniverConditionalFormattingToXLSX(t *testing.T) {
	src := []byte(`{
		"id":"w","name":"W","appVersion":"1.6.2","sheetOrder":["s"],"styles":{},
		"sheets":{"s":{"id":"s","name":"S","cellData":{"0":{"0":{"v":20,"t":2}}}}},
		"resources":{"SHEET_CONDITIONAL_FORMATTING_PLUGIN":{"s":[{
			"cfId":"cf1","stopIfTrue":false,
			"ranges":[{"startRow":0,"endRow":9,"startColumn":0,"endColumn":0}],
			"rule":{"type":"highlightCell","subType":"number","operator":"greaterThan","value":10,
			        "style":{"bg":{"rgb":"#FF0000"},"bl":1}}
		}]}}
	}`)
	result, err := convert.Convert(context.Background(), tabf.FormatUniver, tabf.FormatXLSX, src, tabf.Options{})
	if err != nil {
		t.Fatalf("Convert: %v", err)
	}
	file, err := excelize.OpenReader(bytes.NewReader(result.Data))
	if err != nil {
		t.Fatalf("打开 XLSX: %v", err)
	}
	defer func() { _ = file.Close() }()
	formats, err := file.GetConditionalFormats("S")
	if err != nil {
		t.Fatalf("GetConditionalFormats: %v", err)
	}
	found := false
	for _, options := range formats {
		for _, option := range options {
			if option.Value == "10" && (option.Type == "cell" || option.Type == "cellIs") {
				found = true
			}
		}
	}
	if !found {
		t.Fatalf("XLSX 中缺少数值条件格式: %+v", formats)
	}
}

func TestConvertUniverArrayResourcesToXLSX(t *testing.T) {
	// 真实 Univer 快照的 resources 是数组 [{name, data:"<JSON 字符串>"}]，
	// 条件格式必须能从中解出并写进 XLSX，不得报 UNIVER_RESOURCES 丢失。
	src := []byte(`{
		"id":"w","name":"W","appVersion":"1.6.3","sheetOrder":["s"],"styles":{},
		"sheets":{"s":{"id":"s","name":"S","cellData":{"0":{"0":{"v":20,"t":2}}}}},
		"resources":[{"name":"SHEET_CONDITIONAL_FORMATTING_PLUGIN","data":"{\"s\":[{\"cfId\":\"cf1\",\"stopIfTrue\":false,\"ranges\":[{\"startRow\":0,\"endRow\":9,\"startColumn\":0,\"endColumn\":0}],\"rule\":{\"type\":\"highlightCell\",\"subType\":\"number\",\"operator\":\"greaterThan\",\"value\":10,\"style\":{\"bg\":{\"rgb\":\"#FF0000\"}}}}]}"}]
	}`)
	result, err := convert.Convert(context.Background(), tabf.FormatUniver, tabf.FormatXLSX, src, tabf.Options{})
	if err != nil {
		t.Fatalf("Convert: %v", err)
	}
	if result.Report.HasCode("UNIVER_RESOURCES") || result.Report.HasCode("UNIVER_CONDITIONAL_FORMATTING") {
		t.Fatalf("数组形 resources 不应丢失条件格式: %+v", result.Report.Items)
	}
	file, err := excelize.OpenReader(bytes.NewReader(result.Data))
	if err != nil {
		t.Fatalf("打开 XLSX: %v", err)
	}
	defer func() { _ = file.Close() }()
	formats, err := file.GetConditionalFormats("S")
	if err != nil {
		t.Fatalf("GetConditionalFormats: %v", err)
	}
	found := false
	for _, options := range formats {
		for _, option := range options {
			if option.Value == "10" && (option.Type == "cell" || option.Type == "cellIs") {
				found = true
			}
		}
	}
	if !found {
		t.Fatalf("XLSX 中缺少数值条件格式: %+v", formats)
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

func TestConvertXLSXConditionalFormatsToUniver(t *testing.T) {
	src := []byte(`{
		"id":"w","name":"W","appVersion":"1.6.2","sheetOrder":["s"],"styles":{},
		"sheets":{"s":{"id":"s","name":"S","cellData":{}}},
		"resources":{"SHEET_CONDITIONAL_FORMATTING_PLUGIN":{"s":[
			{"cfId":"cf1","ranges":[{"startRow":0,"endRow":9,"startColumn":0,"endColumn":0}],
			 "rule":{"type":"highlightCell","subType":"number","operator":"greaterThan","value":10}},
			{"cfId":"cf2","ranges":[{"startRow":0,"endRow":9,"startColumn":1,"endColumn":1}],
			 "rule":{"type":"colorScale","config":[
			   {"index":0,"color":"#FF0000","value":{"type":"min"}},
			   {"index":1,"color":"#00FF00","value":{"type":"max"}}
			 ]}},
			{"cfId":"cf3","ranges":[{"startRow":0,"endRow":9,"startColumn":2,"endColumn":2}],
			 "rule":{"type":"iconSet","isShowValue":false,"config":[
			   {"iconType":"3TrafficLights1","iconId":"3TrafficLights1"}
			 ]}}
		]}}
	}`)
	first, err := convert.Convert(context.Background(), tabf.FormatUniver, tabf.FormatXLSX, src, tabf.Options{})
	if err != nil {
		t.Fatalf("Univer→XLSX: %v", err)
	}
	second, err := convert.Convert(context.Background(), tabf.FormatXLSX, tabf.FormatUniver, first.Data, tabf.Options{})
	if err != nil {
		t.Fatalf("XLSX→Univer: %v", err)
	}
	var decoded struct {
		Resources []struct {
			Name string `json:"name"`
			Data string `json:"data"`
		} `json:"resources"`
	}
	if err := json.Unmarshal(second.Data, &decoded); err != nil {
		t.Fatalf("解析 Univer 输出: %v", err)
	}
	var raw json.RawMessage
	for _, entry := range decoded.Resources {
		if entry.Name == "SHEET_CONDITIONAL_FORMATTING_PLUGIN" {
			raw = json.RawMessage(entry.Data)
		}
	}
	if raw == nil {
		t.Fatalf("输出缺少条件格式资源（应为 Univer 数组形状 [{name,data}]）: %s", string(second.Data))
	}
	var bySheet map[string][]struct {
		Rule struct {
			Type string `json:"type"`
		} `json:"rule"`
	}
	if err := json.Unmarshal(raw, &bySheet); err != nil {
		t.Fatalf("解析条件格式资源: %v", err)
	}
	var rules []struct {
		Rule struct {
			Type string `json:"type"`
		} `json:"rule"`
	}
	for _, sheetRules := range bySheet {
		rules = append(rules, sheetRules...)
	}
	if len(rules) != 3 {
		t.Fatalf("条件格式数量 = %d，期望 3: %s", len(rules), string(raw))
	}
	types := make(map[string]bool, len(rules))
	for _, rule := range rules {
		types[rule.Rule.Type] = true
	}
	for _, kind := range []string{"highlightCell", "colorScale", "iconSet"} {
		if !types[kind] {
			t.Fatalf("缺少 %s 条件格式: %s", kind, string(raw))
		}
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
