// Package convert 提供基于插件注册表的高级转换入口。
//
// 它不直接依赖任何具体格式插件；调用方需通过 blank import 把插件编译进二进制。
package convert

import (
	"context"
	"fmt"

	"github.com/go-tab/tabf"
	pluginv1 "github.com/go-tab/tabf/plugin/v1"
)

// Result 是转换结果与合并后的丢失报告。
type Result struct {
	Data   []byte
	Report *tabf.ConvertReport
}

// Convert 执行 from → IR → to，并合并解码器/编码器的报告。
// Strict 模式下只要存在丢失项就返回错误，但仍返回 Data 与 Report 便于诊断。
func Convert(ctx context.Context, from, to tabf.Format, src []byte, opts tabf.Options) (*Result, error) {
	decoder, encoder, decoderDesc, encoderDesc, err := pluginv1.Resolve(from, to, opts)
	if err != nil {
		return nil, err
	}
	result := &Result{Report: tabf.NewReport()}

	wb, decodeReport, err := decoder.Decode(ctx, src, opts)
	tagReport(decodeReport, decoderDesc.Key())
	result.Report.Merge(decodeReport)
	if err != nil {
		return result, fmt.Errorf("解码 %s: %w", decoderDesc.Key(), err)
	}
	if err := wb.Validate(); err != nil {
		return result, fmt.Errorf("解码结果不合法: %w", err)
	}

	data, encodeReport, err := encoder.Encode(ctx, wb, opts)
	tagReport(encodeReport, encoderDesc.Key())
	result.Report.Merge(encodeReport)
	result.Data = data
	if err != nil {
		return result, fmt.Errorf("编码 %s: %w", encoderDesc.Key(), err)
	}
	if opts.Strict && result.Report.Len() > 0 {
		return result, fmt.Errorf("strict 模式下存在 %d 项丢失", result.Report.Len())
	}
	return result, nil
}

func tagReport(report *tabf.ConvertReport, plugin string) {
	if report == nil {
		return
	}
	for i := range report.Items {
		if report.Items[i].Plugin == "" {
			report.Items[i].Plugin = plugin
		}
	}
}
