package univer

import (
	"github.com/go-tab/tabf"
	pluginv1 "github.com/go-tab/tabf/plugin/v1"
)

const (
	pluginName       = "univer"
	pluginVersion    = "0.1.0"
	pluginImportPath = "github.com/go-tab/tabf/plugins/univer"
)

// Plugin 是 Univer 快照插件，同时支持解码与编码。
type Plugin struct{}

// Descriptor 返回插件能力声明。
func (Plugin) Descriptor() pluginv1.Descriptor {
	return pluginv1.Descriptor{
		Name:       pluginName,
		Version:    pluginVersion,
		Contract:   pluginv1.ContractVersion,
		Formats:    []tabf.Format{tabf.FormatUniver},
		Directions: []tabf.Direction{tabf.DirectionDecode, tabf.DirectionEncode},
		Capabilities: tabf.Capabilities{
			tabf.CapValues, tabf.CapLayout, tabf.CapStyle, tabf.CapConditionalFormat, tabf.CapNumberFormat,
		},
		ImportPath: pluginImportPath,
	}
}

func init() {
	if err := pluginv1.Register(Plugin{}.Descriptor(), Plugin{}); err != nil {
		panic(err)
	}
}
