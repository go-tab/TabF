# TabF

> 纯 Go、零 CGO 的电子表格格式适配库。一个 Go 库 + 一个 CLI，用插件把任意电子表格格式接到同一份 IR 上。

```
任意格式  ──Decoder──▶  tabf.Workbook (IR v1)  ──Encoder──▶  任意格式
                              │
                              └── ConvertReport（明确的语义丢失清单）
```

模块路径：`github.com/go-tab/tabf` · 仓库：`github.com/go-tab/TabF` · 许可证：GPL-3.0（与 go-tab 一致）

**v0.1 范围**：Univer ↔ XLSX 双向转换 + 丢失报告。Univer 与 XLSX 都是注册进来的插件，不是写死在核心里的 codec；后续格式一律以「插件注册 + 插件消费」扩展，社区各自提交目录、合并时冲突更少。

## 安装：用 `go get` 下载使用

TabF 是标准 Go module，不提供下载包、不需要拷贝源码、也不需要把仓库放进同一工作区。仓库公开后，在**你自己的项目**里执行：

```bash
cd your-project
go get github.com/go-tab/tabf@latest
```

仓库尚未公开、还没打 tag 时同样能用 `go get`，做法见下方「仓库尚未公开时怎么 `go get`」。

生产代码建议锁定版本，而不是跟随 `latest`：

```bash
go get github.com/go-tab/tabf@v0.1.0       # 已发布 tag 后可用
go get github.com/go-tab/tabf@<commit>     # 未打 tag 时锁定某个提交（Go 会写成伪版本）
```

`go get` 会自动把依赖写进 `go.mod` / `go.sum`：

```go
module your-project

go 1.27.4

require github.com/go-tab/tabf v0.1.0
```

命令行工具同样在仓库公开后可以直接安装（不需要克隆仓库）：

```bash
go install github.com/go-tab/tabf/cmd/tabf@latest
$(go env GOPATH)/bin/tabf plugins
```

公开前把 `@latest` 换成 `@<commit>`，并套用下方的 SSH 配置即可。

> 要求 Go 1.27.4（`go.mod` 中的版本，`GOTOOLCHAIN=auto` 会自动选用）。
> 全链路纯 Go：`CGO_ENABLED=0 go build ./...` 可产出静态单二进制；不使用 Go `plugin` 包、不加载 `.so`、不需要运行期配置。

下游项目只需要 `go get` + blank import 就能把需要的格式插件编进自己的二进制：**不需要复制 TabF 源码、
不需要本地 `replace`、不需要把两个仓库放进同一工作区**。下游电子表格发布链路正是这样消费本库的。

### 仓库尚未公开时怎么 `go get`

公开前只有具备仓库访问权限的机器能解析模块。此时同样走 `go get`，只需让 Git 用已配置的 SSH 凭据：

```bash
export GOPRIVATE=github.com/go-tab/tabf
git config --global url."git@github.com:".insteadOf "https://github.com/"
go get github.com/go-tab/tabf@<commit>
```

仓库转为公开后，删掉 `GOPRIVATE` 与 `insteadOf`，`go get github.com/go-tab/tabf@latest` 即可直接工作。维护者发布步骤见文末「发布」。

## Go 库用法

调用方用 blank import 决定哪些插件被编译进二进制；核心 `convert` 包不依赖任何具体格式。

```go
package main

import (
	"context"
	"encoding/json"
	"log"
	"os"

	"github.com/go-tab/tabf"
	"github.com/go-tab/tabf/convert"
	_ "github.com/go-tab/tabf/plugins/univer"
	_ "github.com/go-tab/tabf/plugins/xlsx"
)

func main() {
	if err := run(); err != nil {
		log.Fatal(err)
	}
}

func run() error {
	src, err := os.ReadFile("snapshot.json")
	if err != nil {
		return err
	}
	result, err := convert.Convert(context.Background(), tabf.FormatUniver, tabf.FormatXLSX, src, tabf.Options{})
	if result == nil {
		return err
	}
	if result.Report != nil {
		report, _ := json.MarshalIndent(result.Report, "", "  ")
		_ = os.WriteFile("report.json", report, 0o644)
	}
	if err != nil {
		return err
	}
	return os.WriteFile("out.xlsx", result.Data, 0o644)
}
```

反向转换把格式对调即可：`tabf.FormatXLSX → tabf.FormatUniver`。

`tabf.Options`：

| 字段 | 作用 |
| --- | --- |
| `Strict` | 存在任何丢失项就返回错误，但仍返回 `Data` 与 `Report` 便于诊断 |
| `Plugin` | 用 `name@version` 同时限定解码与编码插件 |
| `DecoderPlugin` / `EncoderPlugin` | 跨格式转换时只指定一侧，优先于 `Plugin` |
| `SchemaVersion` | 要求输入快照声明的 `appVersion`（Univer 插件读取） |

`ConvertReport.Items` 每条含 `code` / `path` / `reason` / `plugin`，插件标记由 `convert` 统一补齐。

## CLI

```bash
tabf convert -i snapshot.json -o out.xlsx --report report.json
tabf convert --from xlsx --to univer -i out.xlsx -o roundtrip.json
tabf convert -i snapshot.json -o - --to xlsx --report - > out.xlsx
tabf plugins --json
tabf version
```

`convert` 选项：

| 选项 | 说明 |
| --- | --- |
| `-i` / `-o` | 输入 / 输出文件，`-` 表示标准输入 / 标准输出（默认 `-`） |
| `--from` / `--to` | 格式；缺省时按文件扩展名推断（`.json` → `univer`，`.xlsx` → `xlsx`） |
| `--report` | 把 `ConvertReport` 写成 JSON 文件，`-` 表示写到标准错误 |
| `--strict` | 有语义丢失时以非零状态退出，结果与报告仍会写出 |
| `--plugin` / `--decoder-plugin` / `--encoder-plugin` | 指定 `name@version` 插件 |
| `--schema-version` | 要求输入快照的 `appVersion` |

`tabf plugins` 列出的是**本二进制实际编译进来**的插件（`plugin/v1.List()`），默认输出表格，加 `--json` 输出机器可读清单。

## 插件契约与发现

- `plugin/v1` 定义 `ContractVersion = "tabf-plugin/v1"`、`Descriptor`、`Decoder` / `Encoder` 接口，以及 `Register` / `Resolve` / `List` 进程内注册表。
- 每个插件在 `plugins/<name>/plugin.json` 声明 `name`、`version`、`contract`、`formats`、`directions`、`capabilities`、`importPath`；结构约束见 [`plugin/v1/plugin.schema.json`](plugin/v1/plugin.schema.json)，Go 侧由 `pluginv1.ParseManifest` / `Descriptor.Validate` 作为权威校验。
- 能力分层：`L0-values` / `L1-layout` / `L2-style` / `L2-conditional-format` / `L3-number-format` / `L4-rich-content` / `L5-structure` / `L6-heavy-objects`。
- **生成期发现**：`go generate ./...` 调用 `internal/genplugins` 扫描所有 manifest，校验目录名、导入路径与 `name@version` 唯一性，并生成 `cmd/tabf/plugins_gen.go` 的 blank import 清单。生成文件随仓库提交，因此 `go build ./...` 不需要先跑生成器。
- `plugins.Manifests()` 通过 `go:embed` 提供只读 manifest 目录，测试会校验它与运行期注册表完全一致。

注册与解析显式拒绝歧义：重复 `name@version` 直接报错；同一 format / direction 存在多个插件时 `Resolve` 报错并要求 `Options.Plugin` 指定（`DecoderPlugin` / `EncoderPlugin` 可只锁定一侧）。

### 新增一个格式插件

1. 新建 `plugins/<name>/` 与 `plugin.json`（参考 `plugins/xlsx/plugin.json`）。
2. 实现 `Descriptor()`、`Decode` / `Encode`，在 `init()` 中 `pluginv1.Register(...)`。
3. 补齐该插件目录内的测试与必要的丢失项报告码。
4. 运行 `go generate ./...` 更新 `cmd/tabf/plugins_gen.go`，再跑 `make check`。

核心库、`convert` 包与其他插件都不需要改动；新增格式的改动集中在一个目录和一行生成出来的导入，因此多个贡献者并行提交时几乎不会冲突。第三方插件也可以做成独立 Go module，由下游自行 `go get` + blank import。

## IR v1 与已知丢失

`tabf.Workbook` / `Sheet` / `Cell` 定义在根目录 `workbook.go`：

- 坐标 0 基，`Range` 结束坐标为**闭区间**；
- 行高、列宽用 CSS 像素，由 XLSX 插件换算成磅与字符宽度；
- 颜色用不含 `#` 的 `RRGGBB`；`Cell.Formula` 保存不带前导 `=` 的表达式；
- `Cell` 支持 `FormulaValue`、`Display`、`Error`、`RichText`、`Extensions`，`Workbook.Validate()` 在写出前校验坐标、区域、可见性等 Excel 硬限制。

v0.1 覆盖工作表顺序 / 名称 / 隐藏状态、稀疏单元格、字符串 / 数字 / 布尔 / 错误码、公式、合并区域、行高列宽、行列隐藏、冻结窗格，以及常用样式（字体、字号、粗斜体、下划线、删除线、字色、底色、对齐、自动换行、旋转、数字格式、四边边框）。条件格式在 Univer 与 XLSX 双向编解码，支持数值 / 文本 / 公式 / 平均 / 排名 / 唯一值 / 重复值 / 时间规则、2/3 色阶、数据条与 Excel 预设图标集；规则优先级按 Univer 数组顺序保留，XLSX 读回时按区域与规则顺序还原。平均值 `equal` / `notEqual` 在 XLSX 中用公式表达。Univer 快照的 `resources` 按引擎标准数组形状 `[{name, data:"<JSON 字符串>"}]` 编解码（条件格式资源的 `data` 是 `{sheetId: [规则]}` 的 JSON 字符串）；解码同时兼容早期 TabF 输出的 map 形状 `{插件名: {...}}`。

不进入 IR v1 的内容会在 `ConvertReport` 中明确记录，而不是静默丢失：富文本分段样式、图片 / 图表 / 批注、Univer 其他 `resources` 私有资源、共享公式与数组公式、公式缓存值、跨表公式中的外部引用、XLSX 主题色与未映射的边框 / 数字格式等。条件格式中缺少配置或非 Excelize 预设的图标集、不可映射的平均值操作符会记 `UNIVER_CONDITIONAL_FORMATTING`；图标集自定义阈值按预设图标集降级，超过 3 段的色阶取首 / 中 / 末降级为 3 段并报告。XLSX → Univer 会读回已知条件格式，未识别类型记 `XLSX_CONDITIONAL_FORMATTING`。XLSX 侧不合法的工作表名会被清洗成唯一合法名称并相应重写跨表引用。

## 设计边界

- 形态只有「Go 库 + CLI」；产品不含 HTTP 服务，也不做前端编辑器。
- 不经过 Parquet / DuckDB 或任何分析型中间格式；办公场景数据量小，IR 直接驻留内存。
- 纯 Go、`CGO_ENABLED=0`、静态单二进制；不使用动态 `.so` 插件。
- 跨仓协作只靠发布版本与公开契约，不复制源码、不跨仓 import。

## 开发

```bash
make generate   # 扫描 manifest，重新生成插件导入清单
make check      # 生成清单一致性 + gofmt + vet + test + 零 CGO 构建
make test
make build VERSION=0.1.0
```

`.github/workflows/ci.yml` 在 push / PR 上执行同一套检查并做一次 CLI 冒烟转换。

## 发布（维护者）

`go get` 依赖 GitHub 上的公开仓库与版本 tag：

```bash
# 1. 在 GitHub 仓库设置页把 go-tab/TabF 设为 Public
# 2. 打标签并推送
git tag -a v0.1.0 -m "TabF v0.1.0"
git push origin main --tags
# 3. 验证模块代理
GOPROXY=https://proxy.golang.org go list -m -versions github.com/go-tab/tabf
```

发布前确认 `LICENSE`（GPL-3.0）已补齐、README 许可段与实际一致。`v0.1.0` 已发布，下游用 `go get github.com/go-tab/tabf@v0.1.0` 升级。

## 许可证

GPL-3.0，与 go-tab 一致，全文见仓库根 `LICENSE`。

## TODO（不在 v0.1 范围）

- **配套验证工具**：本地 HTTP 服务 + 前端编辑器体验 Web 界面，仅用于开发 / 测试阶段查看转换效果；不作为产品形态，不进入核心库，也不改变「纯 Go、CGO_ENABLED=0、静态单二进制」的形态。
