package main

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"

	"github.com/go-tab/tabf"
	pluginv1 "github.com/go-tab/tabf/plugin/v1"
)

func snapshot(t *testing.T) string {
	t.Helper()
	path, err := filepath.Abs("../../testdata/snapshot.json")
	if err != nil {
		t.Fatal(err)
	}
	return path
}

func runCLI(t *testing.T, args []string, stdin []byte) (bytes.Buffer, bytes.Buffer, error) {
	t.Helper()
	var stdout, stderr bytes.Buffer
	err := run(args, bytes.NewReader(stdin), &stdout, &stderr)
	return stdout, stderr, err
}

func TestRunPlugins(t *testing.T) {
	stdout, _, err := runCLI(t, []string{"plugins", "--json"}, nil)
	if err != nil {
		t.Fatalf("plugins: %v", err)
	}
	var list []pluginv1.Descriptor
	if err := json.Unmarshal(stdout.Bytes(), &list); err != nil {
		t.Fatalf("解析插件清单: %v", err)
	}
	if len(list) != 2 || list[0].Key() != "univer@0.1.0" || list[1].Key() != "xlsx@0.1.0" {
		t.Fatalf("插件清单 = %+v", list)
	}
	table, _, err := runCLI(t, []string{"plugins"}, nil)
	if err != nil {
		t.Fatalf("plugins: %v", err)
	}
	if !strings.Contains(table.String(), "NAME@VERSION") || !strings.Contains(table.String(), "univer@0.1.0") {
		t.Fatalf("表格输出 = %q", table.String())
	}
}

func TestRunConvertInferredFormats(t *testing.T) {
	dir := t.TempDir()
	output := filepath.Join(dir, "out.xlsx")
	report := filepath.Join(dir, "report.json")
	_, stderr, err := runCLI(t, []string{"convert", "-i", snapshot(t), "-o", output, "--report", report}, nil)
	if err != nil {
		t.Fatalf("convert: %v, stderr=%s", err, stderr.String())
	}
	data, err := os.ReadFile(output)
	if err != nil {
		t.Fatalf("读取输出: %v", err)
	}
	file, err := excelize.OpenReader(bytes.NewReader(data))
	if err != nil {
		t.Fatalf("输出不是合法 XLSX: %v", err)
	}
	defer func() { _ = file.Close() }()
	if sheets := file.GetSheetList(); len(sheets) != 2 {
		t.Fatalf("工作表 = %v", sheets)
	}
	reportData, err := os.ReadFile(report)
	if err != nil {
		t.Fatalf("读取报告: %v", err)
	}
	var parsed tabf.ConvertReport
	if err := json.Unmarshal(reportData, &parsed); err != nil {
		t.Fatalf("解析报告: %v", err)
	}
	if parsed.Len() == 0 {
		t.Fatal("报告不应为空")
	}
	for _, item := range parsed.Items {
		if item.Plugin == "" {
			t.Fatalf("报告项缺少插件标记: %+v", item)
		}
	}
	if !strings.Contains(stderr.String(), "univer → xlsx") {
		t.Fatalf("摘要 = %q", stderr.String())
	}
}

func TestRunConvertStrictStillWrites(t *testing.T) {
	dir := t.TempDir()
	output := filepath.Join(dir, "out.xlsx")
	report := filepath.Join(dir, "report.json")
	_, _, err := runCLI(t, []string{"convert", "-i", snapshot(t), "-o", output, "--report", report, "--strict"}, nil)
	if err == nil {
		t.Fatal("strict 模式存在丢失项时应报错")
	}
	for _, path := range []string{output, report} {
		if info, err := os.Stat(path); err != nil || info.Size() == 0 {
			t.Errorf("%s 仍应写出: %v", path, err)
		}
	}
}

func TestRunConvertRoundTrip(t *testing.T) {
	dir := t.TempDir()
	xlsx := filepath.Join(dir, "out.xlsx")
	univer := filepath.Join(dir, "roundtrip.json")
	if _, _, err := runCLI(t, []string{"convert", "-i", snapshot(t), "-o", xlsx}, nil); err != nil {
		t.Fatalf("Univer→XLSX: %v", err)
	}
	if _, _, err := runCLI(t, []string{"convert", "-i", xlsx, "-o", univer}, nil); err != nil {
		t.Fatalf("XLSX→Univer: %v", err)
	}
	data, err := os.ReadFile(univer)
	if err != nil {
		t.Fatal(err)
	}
	for _, fragment := range []string{"appVersion", "sheetOrder", "主表"} {
		if !strings.Contains(string(data), fragment) {
			t.Errorf("往返结果缺少 %q", fragment)
		}
	}
}

func TestRunConvertStdioAndPluginPins(t *testing.T) {
	src, err := os.ReadFile(snapshot(t))
	if err != nil {
		t.Fatal(err)
	}
	stdout, _, err := runCLI(t, []string{
		"convert", "-i", "-", "-o", "-", "--from", "univer", "--to", "xlsx",
		"--decoder-plugin", "univer@0.1.0", "--encoder-plugin", "xlsx@0.1.0",
	}, src)
	if err != nil {
		t.Fatalf("标准流转换: %v", err)
	}
	if !bytes.HasPrefix(stdout.Bytes(), []byte("PK")) {
		t.Fatalf("标准输出不是 XLSX，前 8 字节 = %q", stdout.Bytes()[:min(8, len(stdout.Bytes()))])
	}
}

func TestRunErrorsAndHelp(t *testing.T) {
	if _, _, err := runCLI(t, nil, nil); err == nil {
		t.Error("缺少子命令应报错")
	}
	if _, _, err := runCLI(t, []string{"unknown"}, nil); err == nil {
		t.Error("未知子命令应报错")
	}
	if _, _, err := runCLI(t, []string{"convert", "-i", snapshot(t), "-o", "-", "--from", "csv"}, nil); err == nil {
		t.Error("不支持的输入格式应报错")
	}
	if _, _, err := runCLI(t, []string{"convert", "-i", "-", "-o", "-", "--to", "xlsx"}, []byte("{}")); err == nil {
		t.Error("标准输入缺少 --from 应报错")
	}
	if _, _, err := runCLI(t, []string{"convert", "-i", snapshot(t), "-o", "-", "--plugin", "missing@1"}, nil); err == nil {
		t.Error("未注册插件应报错")
	}
	stdout, _, err := runCLI(t, []string{"help"}, nil)
	if err != nil || !strings.Contains(stdout.String(), "tabf convert") {
		t.Fatalf("help = %q, %v", stdout.String(), err)
	}
	if _, _, err := runCLI(t, []string{"convert", "-h"}, nil); err != nil {
		t.Fatalf("子命令 -h 不应报错: %v", err)
	}
	versionOut, _, err := runCLI(t, []string{"version"}, nil)
	if err != nil || !strings.HasPrefix(versionOut.String(), "tabf ") {
		t.Fatalf("version = %q, %v", versionOut.String(), err)
	}
}

func TestWriteReportToStderr(t *testing.T) {
	_, stderr, err := runCLI(t, []string{"convert", "-i", snapshot(t), "-o", "-", "--to", "xlsx", "--report", "-"}, nil)
	if err != nil {
		t.Fatalf("convert: %v", err)
	}
	if !strings.Contains(stderr.String(), `"items"`) {
		t.Fatalf("标准错误未收到报告: %q", stderr.String())
	}
}
