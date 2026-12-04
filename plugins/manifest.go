// Package plugins 提供内置插件 manifest 的只读目录，供工具链发现插件。
//
// 这里只读取 plugins/<name>/plugin.json，不导入具体插件包；真正把插件编译进
// 二进制的是生成器产出的 blank import 清单。
package plugins

import (
	"embed"
	"errors"
	"fmt"
	"io/fs"
	"sort"

	pluginv1 "github.com/go-tab/tabf/plugin/v1"
)

//go:embed */plugin.json
var manifestFS embed.FS

//go:generate go run github.com/go-tab/tabf/internal/genplugins

// Manifests 读取并校验所有内置插件的 plugin.json，按 name@version 排序。
func Manifests() ([]pluginv1.Descriptor, error) {
	dirs, err := manifestFS.ReadDir(".")
	if err != nil {
		return nil, err
	}
	list := make([]pluginv1.Descriptor, 0, len(dirs))
	for _, dir := range dirs {
		if !dir.IsDir() {
			continue
		}
		file := dir.Name() + "/plugin.json"
		data, err := manifestFS.ReadFile(file)
		if errors.Is(err, fs.ErrNotExist) {
			continue
		}
		if err != nil {
			return nil, fmt.Errorf("读取 %s: %w", file, err)
		}
		descriptor, err := pluginv1.ParseManifest(data)
		if err != nil {
			return nil, fmt.Errorf("校验 %s: %w", file, err)
		}
		list = append(list, descriptor)
	}
	sort.Slice(list, func(i, j int) bool { return list[i].Key() < list[j].Key() })
	return list, nil
}
