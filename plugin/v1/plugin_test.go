package v1

import (
	"context"
	"strings"
	"testing"

	"github.com/go-tab/tabf"
)

type fakePlugin struct{}

func (fakePlugin) Decode(context.Context, []byte, tabf.Options) (*tabf.Workbook, *tabf.ConvertReport, error) {
	return &tabf.Workbook{Sheets: []*tabf.Sheet{{Name: "S"}}}, tabf.NewReport(), nil
}

func (fakePlugin) Encode(context.Context, *tabf.Workbook, tabf.Options) ([]byte, *tabf.ConvertReport, error) {
	return []byte("encoded"), tabf.NewReport(), nil
}

func testDescriptor(name string, formats ...tabf.Format) Descriptor {
	return Descriptor{
		Name:         name,
		Version:      "1",
		Contract:     ContractVersion,
		Formats:      formats,
		Directions:   []tabf.Direction{tabf.DirectionDecode, tabf.DirectionEncode},
		Capabilities: tabf.Capabilities{tabf.CapValues},
		ImportPath:   "github.com/go-tab/tabf/plugins/" + name,
	}
}

func TestRegisterAndResolve(t *testing.T) {
	descriptor := testDescriptor("basic", "basic-format")
	if err := Register(descriptor, fakePlugin{}); err != nil {
		t.Fatalf("Register: %v", err)
	}
	decoder, encoder, from, to, err := Resolve("basic-format", "basic-format", tabf.Options{})
	if err != nil {
		t.Fatalf("Resolve: %v", err)
	}
	if decoder == nil || encoder == nil || from.Key() != "basic@1" || to.Key() != "basic@1" {
		t.Fatalf("解析结果 = %v %v %+v %+v", decoder, encoder, from, to)
	}
	found := false
	for _, item := range List() {
		if item.Key() == "basic@1" {
			found = true
		}
	}
	if !found {
		t.Fatal("List 未返回已注册插件")
	}
}

func TestRejectWrongContract(t *testing.T) {
	descriptor := testDescriptor("wrong-contract", "wrong-format")
	descriptor.Contract = "tabf-plugin/v0"
	if err := Register(descriptor, fakePlugin{}); err == nil || !strings.Contains(err.Error(), "契约版本") {
		t.Fatalf("期望契约版本错误，得到 %v", err)
	}
}

func TestDuplicateAndAmbiguous(t *testing.T) {
	duplicate := testDescriptor("dup", "dup-format")
	if err := Register(duplicate, fakePlugin{}); err != nil {
		t.Fatalf("首次 Register: %v", err)
	}
	if err := Register(duplicate, fakePlugin{}); err == nil || !strings.Contains(err.Error(), "重复注册") {
		t.Fatalf("期望重复注册错误，得到 %v", err)
	}
	first := testDescriptor("amb1", "amb-format")
	second := testDescriptor("amb2", "amb-format")
	if err := Register(first, fakePlugin{}); err != nil {
		t.Fatalf("Register amb1: %v", err)
	}
	if err := Register(second, fakePlugin{}); err != nil {
		t.Fatalf("Register amb2: %v", err)
	}
	if _, _, _, _, err := Resolve("amb-format", "amb-format", tabf.Options{}); err == nil || !strings.Contains(err.Error(), "Options.Plugin") {
		t.Fatalf("期望歧义错误，得到 %v", err)
	}
	if _, _, from, _, err := Resolve("amb-format", "amb-format", tabf.Options{Plugin: "amb1@1"}); err != nil || from.Key() != "amb1@1" {
		t.Fatalf("指定插件后应成功，得到 %v, %+v", err, from)
	}
	from, to, err := func() (Descriptor, Descriptor, error) {
		_, _, d, e, err := Resolve("amb-format", "amb-format", tabf.Options{
			DecoderPlugin: "amb1@1", EncoderPlugin: "amb2@1",
		})
		return d, e, err
	}()
	if err != nil || from.Key() != "amb1@1" || to.Key() != "amb2@1" {
		t.Fatalf("单侧指定插件 = %q, %q, %v", from.Key(), to.Key(), err)
	}
	if _, _, _, _, err := Resolve("amb-format", "amb-format", tabf.Options{Plugin: "missing@1"}); err == nil {
		t.Fatal("未注册的插件应报错")
	}
}

func TestValidateDescriptor(t *testing.T) {
	base := testDescriptor("validate", "validate-format")
	cases := map[string]func(*Descriptor){
		"未知方向":   func(d *Descriptor) { d.Directions = []tabf.Direction{"parse"} },
		"未知能力":   func(d *Descriptor) { d.Capabilities = tabf.Capabilities{"L9-magic"} },
		"缺少能力":   func(d *Descriptor) { d.Capabilities = nil },
		"重复格式":   func(d *Descriptor) { d.Formats = []tabf.Format{"dup", "dup"} },
		"非法名称":   func(d *Descriptor) { d.Name = "Bad Name" },
		"缺少导入路径": func(d *Descriptor) { d.ImportPath = "" },
	}
	for name, mutate := range cases {
		descriptor := base
		mutate(&descriptor)
		if err := descriptor.Validate(); err == nil {
			t.Errorf("%s 应校验失败", name)
		}
	}
}
