# TabF

TabF 是一个纯 Go、零 CGO 的电子表格格式适配库。它把「引擎无关的 Workbook」作为内存契约，
用互相独立的 codec 连接前端编辑引擎快照与 Excel 文件：

```
Univer / FortuneSheet / … 快照  →  tabf.Workbook  →  XLSX (Excelize)
```

当前已实现的第一个垂直切片是 **Univer JSON 快照 → XLSX**。办公场景数据量很小，
这条链路不经过 Parquet、DuckDB 或任何分析型中间格式；核心只依赖 `encoding/json` 与
`github.com/xuri/excelize/v2`，可静态编译进 `CGO_ENABLED=0` 的单二进制。

Go 模块路径按惯例全小写为 `github.com/go-tab/tabf`，对应 GitHub 仓库 `go-tab/TabF`。

## 用法

```go
import (
	"os"

	"github.com/go-tab/tabf/codec/univer"
	"github.com/go-tab/tabf/codec/xlsx"
)

snapshot, _ := os.ReadFile("published.json")
workbook, err := univer.Decode(snapshot)
if err != nil {
	return err
}
data, err := xlsx.Encode(workbook)
if err != nil {
	return err
}
return os.WriteFile("published.xlsx", data, 0o644)
```

也可以 `xlsx.Write(w, workbook)` 流式写出，或 `xlsx.EncodeFile(workbook)` 拿到
`*excelize.File` 后继续添加内容（调用方负责 `Close`）。

## 中性契约

`tabf.Workbook` / `Sheet` / `Cell` 定义在根目录 `workbook.go`：

- 坐标 0 基，`Range` 结束坐标为**闭区间**；
- 行高、列宽用 CSS 像素，由 XLSX 编码器换算成磅与字符宽度；
- 颜色用不含 `#` 的 `RRGGBB`；
- `Cell.Formula` 保存不带前导 `=` 的表达式；
- `Workbook.Validate()` 在写出前校验坐标、区域、可见性等 Excel 硬限制。

## 当前覆盖范围

Univer 1.6.x `IWorkbookData` 快照的：工作表顺序 / 名称 / 隐藏状态、稀疏单元格、
字符串 / 数字 / 布尔 / 强制文本、公式表达式、合并区域、行高列宽、行列隐藏、
冻结窗格，以及常用样式（字体、字号、粗斜体、下划线、删除线、字色、底色、
水平垂直对齐、自动换行、文本旋转、数字格式、四边边框）。

已知不覆盖（会静默忽略，不写入 XLSX）：

- 富文本 `p`、图片、图表、条件格式、数据验证、批注、`resources` 插件私有资源；
- 共享公式 `si`、数组公式 `ft` / `ref`、公式缓存值；公式单元格由 Excel 打开时重算；
- 工作表 `defaultStyle`、默认行高列宽、标签颜色、筛选与打印设置；
- 跨表公式中的工作表名不会因为 XLSX 名称清洗而重写。

XLSX 侧不合法的工作表名（非法字符、超长、重名）会被清洗成合法唯一名称。

## 开发

```bash
go mod tidy
go test ./...
go vet ./...
```

要求 Go 1.27.4（本地 `GOTOOLCHAIN=auto` 会自动选用缓存的 1.27.4 工具链）。
