// Package v1 定义 TabF v0.1 的插件契约与进程内注册表。
//
// 插件通过 init() 调用 Register 自注册；消费者通过 blank import 把插件编译进二进制。
// 注册表按 format/version/direction 解析，重复或歧义注册都会显式报错。
package v1

import (
	"context"
	"fmt"
	"sort"
	"sync"

	"github.com/go-tab/tabf"
)

// ContractVersion 是插件 manifest 与 Descriptor 必须声明的契约版本。
const ContractVersion = "tabf-plugin/v1"

// Descriptor 描述一个插件的能力。它与 plugins/<name>/plugin.json 同构。
type Descriptor struct {
	Name         string            `json:"name"`
	Version      string            `json:"version"`
	Contract     string            `json:"contract"`
	Formats      []tabf.Format     `json:"formats"`
	Directions   []tabf.Direction  `json:"directions"`
	Capabilities tabf.Capabilities `json:"capabilities"`
	ImportPath   string            `json:"importPath"`
}

// Key 返回插件的唯一键 name@version。
func (d Descriptor) Key() string {
	return d.Name + "@" + d.Version
}

// Decoder 把一种格式解码成中性 IR。
type Decoder interface {
	Decode(ctx context.Context, src []byte, opts tabf.Options) (*tabf.Workbook, *tabf.ConvertReport, error)
}

// Encoder 把中性 IR 编码成一种格式。
type Encoder interface {
	Encode(ctx context.Context, wb *tabf.Workbook, opts tabf.Options) ([]byte, *tabf.ConvertReport, error)
}

type entry struct {
	descriptor Descriptor
	decoder    Decoder
	encoder    Encoder
}

var (
	mu      sync.RWMutex
	entries = make(map[string]entry)
)

// Register 注册插件。重复 name@version 视为错误；init() 中应 panic 该错误。
func Register(d Descriptor, p any) error {
	if err := d.Validate(); err != nil {
		return err
	}
	decoder, hasDecoder := p.(Decoder)
	encoder, hasEncoder := p.(Encoder)
	for _, direction := range d.Directions {
		switch direction {
		case tabf.DirectionDecode:
			if !hasDecoder {
				return fmt.Errorf("插件 %s 声明 decode 但未实现 Decoder", d.Key())
			}
		case tabf.DirectionEncode:
			if !hasEncoder {
				return fmt.Errorf("插件 %s 声明 encode 但未实现 Encoder", d.Key())
			}
		default:
			return fmt.Errorf("插件 %s 声明了未知方向 %q", d.Key(), direction)
		}
	}
	if hasDecoder && !containsDirection(d.Directions, tabf.DirectionDecode) {
		return fmt.Errorf("插件 %s 实现 Decoder 但未声明 decode", d.Key())
	}
	if hasEncoder && !containsDirection(d.Directions, tabf.DirectionEncode) {
		return fmt.Errorf("插件 %s 实现 Encoder 但未声明 encode", d.Key())
	}

	key := d.Key()
	mu.Lock()
	defer mu.Unlock()
	if _, exists := entries[key]; exists {
		return fmt.Errorf("插件 %s 重复注册", key)
	}
	entries[key] = entry{descriptor: d, decoder: decoder, encoder: encoder}
	return nil
}

// Resolve 根据输入/输出格式选出唯一解码器与编码器。
func Resolve(from, to tabf.Format, opts tabf.Options) (Decoder, Encoder, Descriptor, Descriptor, error) {
	decoderKey, encoderKey := opts.Plugin, opts.Plugin
	if opts.DecoderPlugin != "" {
		decoderKey = opts.DecoderPlugin
	}
	if opts.EncoderPlugin != "" {
		encoderKey = opts.EncoderPlugin
	}

	mu.RLock()
	defer mu.RUnlock()

	var decoderCandidates, encoderCandidates []entry
	for _, item := range entries {
		if item.decoder != nil && supports(item.descriptor, from, tabf.DirectionDecode) {
			decoderCandidates = append(decoderCandidates, item)
		}
		if item.encoder != nil && supports(item.descriptor, to, tabf.DirectionEncode) {
			encoderCandidates = append(encoderCandidates, item)
		}
	}
	decoderCandidates, err := filterByKey(decoderCandidates, decoderKey, "输入 "+string(from))
	if err != nil {
		return nil, nil, Descriptor{}, Descriptor{}, err
	}
	encoderCandidates, err = filterByKey(encoderCandidates, encoderKey, "输出 "+string(to))
	if err != nil {
		return nil, nil, Descriptor{}, Descriptor{}, err
	}
	if len(decoderCandidates) == 0 {
		return nil, nil, Descriptor{}, Descriptor{}, fmt.Errorf("没有支持 %q 输入的解码插件", from)
	}
	if len(encoderCandidates) == 0 {
		return nil, nil, Descriptor{}, Descriptor{}, fmt.Errorf("没有支持 %q 输出的编码插件", to)
	}
	if len(decoderCandidates) > 1 {
		return nil, nil, Descriptor{}, Descriptor{}, fmt.Errorf("%q 输入存在 %d 个解码插件，请用 Options.Plugin（或 DecoderPlugin / EncoderPlugin）指定", from, len(decoderCandidates))
	}
	if len(encoderCandidates) > 1 {
		return nil, nil, Descriptor{}, Descriptor{}, fmt.Errorf("%q 输出存在 %d 个编码插件，请用 Options.Plugin（或 DecoderPlugin / EncoderPlugin）指定", to, len(encoderCandidates))
	}
	d := decoderCandidates[0]
	e := encoderCandidates[0]
	return d.decoder, e.encoder, d.descriptor, e.descriptor, nil
}

func filterByKey(candidates []entry, key, side string) ([]entry, error) {
	if key == "" {
		return candidates, nil
	}
	matched := make([]entry, 0, 1)
	for _, item := range candidates {
		if item.descriptor.Key() == key {
			matched = append(matched, item)
		}
	}
	if len(matched) == 0 {
		return nil, fmt.Errorf("插件 %q 未注册或不支持%s；已注册插件: %v", key, side, keysOf(candidates))
	}
	return matched, nil
}

func keysOf(candidates []entry) []string {
	keys := make([]string, 0, len(candidates))
	for _, item := range candidates {
		keys = append(keys, item.descriptor.Key())
	}
	sort.Strings(keys)
	return keys
}

// List 返回已注册插件描述，按 name@version 排序。
func List() []Descriptor {
	mu.RLock()
	defer mu.RUnlock()
	list := make([]Descriptor, 0, len(entries))
	for _, item := range entries {
		list = append(list, item.descriptor)
	}
	sort.Slice(list, func(i, j int) bool { return list[i].Key() < list[j].Key() })
	return list
}

func supports(d Descriptor, format tabf.Format, direction tabf.Direction) bool {
	formatOK := false
	for _, item := range d.Formats {
		if item == format {
			formatOK = true
			break
		}
	}
	if !formatOK {
		return false
	}
	return containsDirection(d.Directions, direction)
}

func containsDirection(directions []tabf.Direction, direction tabf.Direction) bool {
	for _, item := range directions {
		if item == direction {
			return true
		}
	}
	return false
}
