package v1

import (
	"encoding/json"
	"os"
	"strings"
	"testing"

	"github.com/go-tab/tabf"
)

const validManifest = `{
  "name": "demo",
  "version": "0.1.0",
  "contract": "tabf-plugin/v1",
  "formats": ["demo"],
  "directions": ["decode", "encode"],
  "capabilities": ["L0-values", "L2-style"],
  "importPath": "github.com/go-tab/tabf/plugins/demo"
}`

func TestParseManifest(t *testing.T) {
	descriptor, err := ParseManifest([]byte(validManifest))
	if err != nil {
		t.Fatalf("ParseManifest: %v", err)
	}
	if descriptor.Key() != "demo@0.1.0" || len(descriptor.Capabilities) != 2 {
		t.Fatalf("manifest = %+v", descriptor)
	}
	cases := map[string]string{
		"未知字段":    strings.Replace(validManifest, `"name": "demo",`, `"name": "demo", "owner": "someone",`, 1),
		"契约版本":    strings.Replace(validManifest, "tabf-plugin/v1", "tabf-plugin/v0", 1),
		"未知能力":    strings.Replace(validManifest, "L0-values", "L9-magic", 1),
		"缺少能力":    strings.Replace(validManifest, `"capabilities": ["L0-values", "L2-style"],`, "", 1),
		"多余内容":    validManifest + " {}",
		"非法 JSON": `{"name":`,
	}
	for name, data := range cases {
		if _, err := ParseManifest([]byte(data)); err == nil {
			t.Errorf("%s 应解析失败", name)
		}
	}
}

func TestSchemaMatchesContract(t *testing.T) {
	data, err := os.ReadFile("plugin.schema.json")
	if err != nil {
		t.Fatalf("读取 schema: %v", err)
	}
	var schema struct {
		Properties struct {
			Contract struct {
				Const string `json:"const"`
			} `json:"contract"`
			Directions struct {
				Items struct {
					Enum []string `json:"enum"`
				} `json:"items"`
			} `json:"directions"`
			Capabilities struct {
				Items struct {
					Enum []string `json:"enum"`
				} `json:"items"`
			} `json:"capabilities"`
		} `json:"properties"`
	}
	if err := json.Unmarshal(data, &schema); err != nil {
		t.Fatalf("schema 不是合法 JSON: %v", err)
	}
	if schema.Properties.Contract.Const != ContractVersion {
		t.Fatalf("schema 契约版本 = %q", schema.Properties.Contract.Const)
	}
	if !sameStrings(schema.Properties.Directions.Items.Enum, []string{string(tabf.DirectionDecode), string(tabf.DirectionEncode)}) {
		t.Fatalf("schema directions = %v", schema.Properties.Directions.Items.Enum)
	}
	capabilities := make([]string, 0, len(knownCapabilities))
	for capability := range knownCapabilities {
		capabilities = append(capabilities, string(capability))
	}
	if !sameStrings(schema.Properties.Capabilities.Items.Enum, capabilities) {
		t.Fatalf("schema capabilities = %v，代码 = %v", schema.Properties.Capabilities.Items.Enum, capabilities)
	}
}

func sameStrings(left, right []string) bool {
	if len(left) != len(right) {
		return false
	}
	counts := map[string]int{}
	for _, item := range left {
		counts[item]++
	}
	for _, item := range right {
		counts[item]--
	}
	for _, count := range counts {
		if count != 0 {
			return false
		}
	}
	return true
}
