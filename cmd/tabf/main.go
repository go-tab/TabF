// Command tabf 是 TabF 的命令行入口：列出已编译插件、执行格式转换。
//
// 二进制里有哪些插件，取决于生成期从 plugins/*/plugin.json 产出的 blank import
// 清单；运行期不加载 .so，也不需要任何配置文件。
package main

import (
	"context"
	"encoding/json"
	"errors"
	"flag"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"text/tabwriter"

	"github.com/go-tab/tabf"
	"github.com/go-tab/tabf/convert"
	pluginv1 "github.com/go-tab/tabf/plugin/v1"
)

// version 由构建期 -ldflags "-X main.version=..." 注入。
var version = "dev"

const usage = `TabF —— 纯 Go / 零 CGO 的电子表格格式适配库

用法:
  tabf convert [选项]      在已编译插件之间转换格式
  tabf plugins [--json]    列出本二进制已编译的插件
  tabf version             输出版本信息
  tabf help                显示本帮助

示例:
  tabf convert -i snapshot.json -o out.xlsx --report report.json
  tabf convert --from xlsx --to univer -i out.xlsx -o roundtrip.json
  tabf plugins --json

运行 "tabf <子命令> -h" 查看选项。
`

func main() {
	if err := run(os.Args[1:], os.Stdin, os.Stdout, os.Stderr); err != nil {
		fmt.Fprintf(os.Stderr, "tabf: %v\n", err)
		os.Exit(1)
	}
}

func run(args []string, stdin io.Reader, stdout, stderr io.Writer) error {
	if len(args) == 0 {
		fmt.Fprint(stderr, usage)
		return errors.New("缺少子命令")
	}
	switch args[0] {
	case "convert":
		return runConvert(args[1:], stdin, stdout, stderr)
	case "plugins":
		return runPlugins(args[1:], stdout, stderr)
	case "version":
		return runVersion(args[1:], stdout, stderr)
	case "help", "-h", "--help":
		fmt.Fprint(stdout, usage)
		return nil
	default:
		fmt.Fprint(stderr, usage)
		return fmt.Errorf("未知子命令 %q", args[0])
	}
}

func runConvert(args []string, stdin io.Reader, stdout, stderr io.Writer) error {
	flags := newFlagSet("convert", stderr)
	from := flags.String("from", "", "输入格式，默认按 -i 扩展名推断（.json=univer，.xlsx=xlsx）")
	to := flags.String("to", "", "输出格式，默认按 -o 扩展名推断")
	input := flags.String("i", "-", "输入文件，- 表示标准输入")
	output := flags.String("o", "-", "输出文件，- 表示标准输出")
	report := flags.String("report", "", "把丢失报告写成 JSON 文件，- 表示标准错误")
	strict := flags.Bool("strict", false, "存在语义丢失时以非零状态退出，结果与报告仍会写出")
	plugin := flags.String("plugin", "", "同时限定解码/编码插件，格式 name@version")
	decoderPlugin := flags.String("decoder-plugin", "", "仅限定解码插件，格式 name@version")
	encoderPlugin := flags.String("encoder-plugin", "", "仅限定编码插件，格式 name@version")
	schemaVersion := flags.String("schema-version", "", "要求输入快照声明的 appVersion（Univer 插件）")
	if done, err := parseFlags(flags, args); done || err != nil {
		return err
	}
	if flags.NArg() > 0 {
		return fmt.Errorf("convert 不接受位置参数: %v", flags.Args())
	}

	fromFormat, err := inferFormat(*input, *from, "输入")
	if err != nil {
		return err
	}
	toFormat, err := inferFormat(*output, *to, "输出")
	if err != nil {
		return err
	}
	src, err := readInput(*input, stdin)
	if err != nil {
		return err
	}

	opts := tabf.Options{
		Strict:        *strict,
		Plugin:        *plugin,
		DecoderPlugin: *decoderPlugin,
		EncoderPlugin: *encoderPlugin,
		SchemaVersion: *schemaVersion,
	}
	result, convertErr := convert.Convert(context.Background(), fromFormat, toFormat, src, opts)
	if result == nil {
		return convertErr
	}

	written := 0
	if len(result.Data) > 0 {
		if err := writeOutput(*output, result.Data, stdout); err != nil {
			return err
		}
		written = len(result.Data)
	}
	if *report != "" {
		if err := writeReport(*report, result.Report, stderr); err != nil {
			return err
		}
	}
	fmt.Fprintf(stderr, "%s → %s：写出 %d 字节，%d 项语义丢失\n", fromFormat, toFormat, written, result.Report.Len())
	return convertErr
}

func runPlugins(args []string, stdout, stderr io.Writer) error {
	flags := newFlagSet("plugins", stderr)
	jsonOutput := flags.Bool("json", false, "以 JSON 输出插件清单")
	if done, err := parseFlags(flags, args); done || err != nil {
		return err
	}
	if flags.NArg() > 0 {
		return fmt.Errorf("plugins 不接受位置参数: %v", flags.Args())
	}
	list := pluginv1.List()
	if *jsonOutput {
		encoder := json.NewEncoder(stdout)
		encoder.SetIndent("", "  ")
		return encoder.Encode(list)
	}
	writer := tabwriter.NewWriter(stdout, 0, 4, 2, ' ', 0)
	fmt.Fprintln(writer, "NAME@VERSION\tCONTRACT\tFORMATS\tDIRECTIONS\tCAPABILITIES\tIMPORT PATH")
	for _, descriptor := range list {
		fmt.Fprintf(writer, "%s\t%s\t%s\t%s\t%s\t%s\n",
			descriptor.Key(), descriptor.Contract, join(descriptor.Formats), join(descriptor.Directions),
			join(descriptor.Capabilities), descriptor.ImportPath)
	}
	return writer.Flush()
}

func runVersion(args []string, stdout, stderr io.Writer) error {
	flags := newFlagSet("version", stderr)
	if done, err := parseFlags(flags, args); done || err != nil {
		return err
	}
	if flags.NArg() > 0 {
		return fmt.Errorf("version 不接受位置参数: %v", flags.Args())
	}
	fmt.Fprintf(stdout, "tabf %s (%s)\n", version, runtime.Version())
	return nil
}

func newFlagSet(name string, stderr io.Writer) *flag.FlagSet {
	flags := flag.NewFlagSet(name, flag.ContinueOnError)
	flags.SetOutput(stderr)
	flags.Usage = func() {
		fmt.Fprintf(stderr, "用法: tabf %s [选项]\n\n", name)
		flags.PrintDefaults()
	}
	return flags
}

// parseFlags 解析参数；done 为 true 表示已打印帮助，调用方应直接返回。
func parseFlags(flags *flag.FlagSet, args []string) (bool, error) {
	err := flags.Parse(args)
	if errors.Is(err, flag.ErrHelp) {
		return true, nil
	}
	return false, err
}

func inferFormat(path, explicit, role string) (tabf.Format, error) {
	if explicit != "" {
		format := tabf.Format(strings.ToLower(strings.TrimSpace(explicit)))
		if format == "" {
			return "", fmt.Errorf("%s格式不能为空", role)
		}
		return format, nil
	}
	if path == "" || path == "-" {
		return "", fmt.Errorf("标准流无法推断%s格式，请用 --from / --to 指定", role)
	}
	switch strings.ToLower(filepath.Ext(path)) {
	case ".json":
		return tabf.FormatUniver, nil
	case ".xlsx":
		return tabf.FormatXLSX, nil
	default:
		return "", fmt.Errorf("无法从 %q 推断%s格式，请用 --from / --to 指定", path, role)
	}
}

func readInput(path string, stdin io.Reader) ([]byte, error) {
	if path == "" || path == "-" {
		data, err := io.ReadAll(stdin)
		if err != nil {
			return nil, fmt.Errorf("读取标准输入: %w", err)
		}
		return data, nil
	}
	data, err := os.ReadFile(path)
	if err != nil {
		return nil, fmt.Errorf("读取 %s: %w", path, err)
	}
	return data, nil
}

func writeOutput(path string, data []byte, stdout io.Writer) error {
	if path == "" || path == "-" {
		if _, err := stdout.Write(data); err != nil {
			return fmt.Errorf("写出标准输出: %w", err)
		}
		return nil
	}
	if err := os.WriteFile(path, data, 0o644); err != nil {
		return fmt.Errorf("写出 %s: %w", path, err)
	}
	return nil
}

func writeReport(path string, report *tabf.ConvertReport, stderr io.Writer) error {
	if report == nil {
		report = tabf.NewReport()
	}
	data, err := json.MarshalIndent(report, "", "  ")
	if err != nil {
		return fmt.Errorf("序列化报告: %w", err)
	}
	data = append(data, '\n')
	if path == "-" {
		if _, err := stderr.Write(data); err != nil {
			return fmt.Errorf("写出报告: %w", err)
		}
		return nil
	}
	if err := os.WriteFile(path, data, 0o644); err != nil {
		return fmt.Errorf("写出报告 %s: %w", path, err)
	}
	return nil
}

func join[T ~string](values []T) string {
	parts := make([]string, len(values))
	for i, value := range values {
		parts[i] = string(value)
	}
	return strings.Join(parts, ",")
}
