package main

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
)

const demoManifest = `{
  "name": "demo",
  "version": "0.1.0",
  "contract": "tabf-plugin/v1",
  "formats": ["demo"],
  "directions": ["decode", "encode"],
  "capabilities": ["L0-values"],
  "importPath": "example.com/tabf/plugins/demo"
}`

func writeManifest(t *testing.T, root, dir, body string) {
	t.Helper()
	path := filepath.Join(root, "plugins", dir)
	if err := os.MkdirAll(path, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(path, "plugin.json"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
}

func TestCollectAndRender(t *testing.T) {
	root := t.TempDir()
	if err := os.WriteFile(filepath.Join(root, "go.mod"), []byte("module example.com/tabf\n\ngo 1.27.4\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	writeManifest(t, root, "demo", demoManifest)
	writeManifest(t, root, "zeta", strings.ReplaceAll(demoManifest, "demo", "zeta"))
	imports, err := collect(root, "example.com/tabf")
	if err != nil {
		t.Fatalf("collect: %v", err)
	}
	if len(imports) != 2 || imports[0] != "example.com/tabf/plugins/demo" || imports[1] != "example.com/tabf/plugins/zeta" {
		t.Fatalf("导入路径 = %v", imports)
	}
	source, err := render(imports)
	if err != nil {
		t.Fatalf("render: %v", err)
	}
	for _, fragment := range []string{"DO NOT EDIT", "package main", `_ "example.com/tabf/plugins/demo"`, `_ "example.com/tabf/plugins/zeta"`} {
		if !strings.Contains(string(source), fragment) {
			t.Errorf("生成代码缺少 %q:\n%s", fragment, source)
		}
	}
}

func TestCollectRejectsBadManifest(t *testing.T) {
	cases := map[string]string{
		"名称与目录不一致": strings.Replace(demoManifest, `"name": "demo"`, `"name": "other"`, 1),
		"导入路径不匹配":  strings.Replace(demoManifest, "example.com/tabf/plugins/demo", "example.com/tabf/plugins/wrong", 1),
		"缺少能力":     strings.Replace(demoManifest, `"capabilities": ["L0-values"],`, "", 1),
	}
	for name, body := range cases {
		root := t.TempDir()
		writeManifest(t, root, "demo", body)
		if _, err := collect(root, "example.com/tabf"); err == nil {
			t.Errorf("%s 应被拒绝", name)
		}
	}
}
