package plugins_test

import (
	"reflect"
	"testing"

	pluginv1 "github.com/go-tab/tabf/plugin/v1"
	"github.com/go-tab/tabf/plugins"
	_ "github.com/go-tab/tabf/plugins/univer"
	_ "github.com/go-tab/tabf/plugins/xlsx"
)

func TestManifestsMatchRegisteredPlugins(t *testing.T) {
	manifests, err := plugins.Manifests()
	if err != nil {
		t.Fatalf("读取 manifest: %v", err)
	}
	registered := pluginv1.List()
	if len(manifests) != len(registered) {
		t.Fatalf("manifest 数量 = %d，已注册插件数量 = %d", len(manifests), len(registered))
	}
	for i := range registered {
		if !reflect.DeepEqual(manifests[i], registered[i]) {
			t.Errorf("manifest 与注册描述不一致:\nmanifest  = %+v\nregistered = %+v", manifests[i], registered[i])
		}
	}
}
