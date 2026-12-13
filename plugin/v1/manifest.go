package v1

import (
	"bytes"
	"encoding/json"
	"fmt"
	"io"
	"regexp"
	"strings"

	"github.com/go-tab/tabf"
)

var pluginNamePattern = regexp.MustCompile(`^[a-z0-9][a-z0-9_-]*$`)

var knownDirections = map[tabf.Direction]struct{}{
	tabf.DirectionDecode: {},
	tabf.DirectionEncode: {},
}

var knownCapabilities = map[tabf.Capability]struct{}{
	tabf.CapValues:            {},
	tabf.CapLayout:            {},
	tabf.CapStyle:             {},
	tabf.CapConditionalFormat: {},
	tabf.CapNumberFormat:      {},
	tabf.CapRichContent:       {},
	tabf.CapStructure:         {},
	tabf.CapHeavyObjects:      {},
}

// Validate 校验插件描述。Register 与 manifest 解析共用同一套规则，
// 保证「代码里声明的能力」与「plugin.json 里声明的能力」始终一致。
func (d Descriptor) Validate() error {
	if d.Contract != ContractVersion {
		return fmt.Errorf("插件 %q 的契约版本 %q 与 %s 不匹配", d.Name, d.Contract, ContractVersion)
	}
	if !pluginNamePattern.MatchString(d.Name) {
		return fmt.Errorf("插件 name %q 非法，只允许小写字母、数字、- 和 _", d.Name)
	}
	if strings.TrimSpace(d.Version) == "" {
		return fmt.Errorf("插件 %s 的 version 不能为空", d.Key())
	}
	if strings.TrimSpace(d.ImportPath) == "" {
		return fmt.Errorf("插件 %s 缺少 importPath", d.Key())
	}
	if len(d.Formats) == 0 {
		return fmt.Errorf("插件 %s 必须声明 formats", d.Key())
	}
	for _, format := range d.Formats {
		if strings.TrimSpace(string(format)) == "" || strings.ContainsAny(string(format), " \t\n") {
			return fmt.Errorf("插件 %s 声明了非法 format %q", d.Key(), format)
		}
	}
	if len(d.Directions) == 0 {
		return fmt.Errorf("插件 %s 必须声明 directions", d.Key())
	}
	for _, direction := range d.Directions {
		if _, exists := knownDirections[direction]; !exists {
			return fmt.Errorf("插件 %s 声明了未知方向 %q", d.Key(), direction)
		}
	}
	if len(d.Capabilities) == 0 {
		return fmt.Errorf("插件 %s 必须声明 capabilities", d.Key())
	}
	for _, capability := range d.Capabilities {
		if _, exists := knownCapabilities[capability]; !exists {
			return fmt.Errorf("插件 %s 声明了未知能力 %q", d.Key(), capability)
		}
	}
	if hasDuplicate(d.Formats) || hasDuplicate(d.Directions) || hasDuplicate(d.Capabilities) {
		return fmt.Errorf("插件 %s 声明了重复的 format / direction / capability", d.Key())
	}
	return nil
}

// ParseManifest 解析 plugins/<name>/plugin.json，拒绝未知字段与多余内容。
func ParseManifest(data []byte) (Descriptor, error) {
	var descriptor Descriptor
	decoder := json.NewDecoder(bytes.NewReader(data))
	decoder.DisallowUnknownFields()
	if err := decoder.Decode(&descriptor); err != nil {
		return Descriptor{}, fmt.Errorf("解析 plugin.json: %w", err)
	}
	var extra any
	if err := decoder.Decode(&extra); err != io.EOF {
		return Descriptor{}, fmt.Errorf("plugin.json 只能包含一个 JSON 对象")
	}
	if err := descriptor.Validate(); err != nil {
		return Descriptor{}, err
	}
	return descriptor, nil
}

func hasDuplicate[T comparable](values []T) bool {
	seen := make(map[T]struct{}, len(values))
	for _, value := range values {
		if _, exists := seen[value]; exists {
			return true
		}
		seen[value] = struct{}{}
	}
	return false
}
