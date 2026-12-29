# xlsx

[English](README.md) | 简体中文

纯 Lin 实现的 OOXML `.xlsx` 读写库：支持样式（`xl/styles.xml`）、列宽、合并单元格、OWASP 公式注入防护、`StreamWriter` 流式写出、稀疏单元格存储、sharedStrings 去重、有界 ZIP 解压与防 XXE XML 解析，面向 [Lin](https://github.com/linlang-dev/lin)（`>= 0.22.0`）编程语言。

---

## 简体中文

### 环境要求

- **Lin**：`>= 0.22.0`
- **依赖**：`"lin-community/gzip" = ">=0.3.3"`、`"lin-community/xml" = ">=0.1.5"`

### 特性

- **样式、列宽与合并单元格（`src/styles.lin`）**：生成 `xl/styles.xml`，支持 `CellStyle`、`BorderStyle`、`HorizontalAlign`、`VerticalAlign`、`NormalizeStyleArgb`、`ColWidthSpec` 与 `MergeRange`。
- **流式写出（`src/stream_writer.lin`）**：提供 `StreamWriter`（`New`、`NewWithLimits`、`AddStyle`、`BeginSheet`、`WriteRow`、`WriteStyledRow`、`EndSheet`、`Finish`），适合低开销顺序导出。
- **OWASP 公式注入防护**：`SanitizeFormulaInjection` 可在启用时转义不可信的公式触发前缀字符（`=`、`+`、`-`、`@`）。

- **标准 OOXML 读写**：写出/读取 `[Content_Types].xml`、`_rels/.rels`、`xl/workbook.xml`、`xl/_rels/workbook.xml.rels`、`xl/sharedStrings.xml` 与 `xl/worksheets/sheet*.xml`；通过关系文件解析多工作表、表名与工作表路径。
- **单元格值**：`CellValue { Empty, Str(String), Num(F64), Bool(Bool), Formula(String) }`；写出 sharedStrings、数值、布尔与 `<f>` 公式文本；读取 sharedStrings、`inlineStr`（含富文本 run，跳过 `<rPh>` 注音 run）、数值、布尔、字符串公式结果（`t="str"`）、公式与空单元格。
- **稀疏工作表存储**：`Sheet` 使用 `rows: Map[I64, Map[I64, CellValue]]`，坐标从 1 开始。单格 `XFD1048576` 只会分配一个行/列映射条目，绝不分配 16M×1M 稠密矩阵。
- **Excel A1 坐标**：`CellRef { row, col }` 采用 1-based；`ParseCellRef` / `FormatCellRef` 支持 `A1`、`Z1`、`AA1`、`XFD1048576`，并拒绝 `1048577` / `XFE1`、小写字母、前导零行号与越界坐标。
- **有界解压与 XXE 绝对拦截**：内置 `src/zip_io.lin` 校验 EOCD/CD/LFH 一致性、CRC-32 与安全条目名，拒绝加密与符号链接条目，并通过 `gzip.DeflateDecompressWithLimit` 同时强制 `maxEntryBytes`（32 MiB）与累计 `maxTotalBytes`（64 MiB）预算；`xml` 彻底禁用 DTD/`<!ENTITY>`，恶意 `sharedStrings.xml` 返回 `.UnsupportedEntity`。
- **结构化错误**：`XlsxError { kind: XlsxErrorKind; message: String }`，`ToString()` 固定以 `"xlsx: "` 开头，不返回裸 `! String`。
- **纯 Lin、零 `unsafe`**：无全局可变缓存、无 FFI；内置 `src/zip_io.lin` 复用已入索引的纯 Lin 包 `lin-community/gzip`（`>=0.3.3`）与 `lin-community/xml`（`>=0.1.5`）。

### 安装

```toml
[dependencies]
"lin-community/xlsx" = "0.1.5"
```

```bash
lin fetch
```

本包在 `lin.toml` 中声明的纯 Lin 直接依赖为 `"lin-community/gzip" = ">=0.3.3"` 与 `"lin-community/xml" = ">=0.1.5"`（已在 `lin.lock` 中锁定官方索引版本）。

### 快速开始

```lin
import xlsx

pub fun Demo() {
	var wb = xlsx.Workbook.New()
	let s = match wb.AddSheet("Summary") {
		.Ok(idx) => idx
		.Err(e) => {
			Println(e.ToString())
			return
		}
	}
	_ = wb.SetCell(s, 1, 1, .Str("Revenue"))
	_ = wb.SetCell(s, 1, 2, .Num(123.45))
	_ = wb.SetCell(s, 1, 3, .Bool(true))
	_ = wb.SetCell(s, 1, 4, .Formula("B1*2"))

	let bytes = match xlsx.Write(wb) {
		.Ok(b) => b
		.Err(e) => {
			Println(e.ToString())
			return
		}
	}
	let rb = match xlsx.Read(bytes) {
		.Ok(v) => v
		.Err(e) => {
			Println(e.ToString())
			return
		}
	}
	Println(match xlsx.FormatCellRef(1, 4) { .Ok(v) => v; .Err(e) => e.ToString() }) // D1
	Println(match xlsx.ParseCellRef("AA10") { .Ok(r) => r.row.ToString() + "," + r.col.ToString(); .Err(e) => e.ToString() }) // 10,27
	Println(rb.sheets[0].Get(1, 2).ToString())
}
```

### 公开 API

- `errors.lin`：`XlsxErrorKind`、`XlsxError`（`New`、`Kind`、带 `"xlsx: "` 前缀的 `ToString`）。
- `types.lin`：`MAX_ROW = 1048576`、`MAX_COL = 16384`；`XlsxLimits { maxEntryBytes = 33554432, maxTotalBytes = 67108864, maxCells = 1000000, maxSheets = 256 }`（`Default`、`New`、`IsValid`）；`CellValue { Empty, Str, Num, Bool, Formula }`（`Eq`、`ToString`）；`CellRef`；`Sheet`（`New`、`Get`、`Has`、`Set`、`Delete`、`CellCount`、`RowCount`）；`Workbook`（`New`、`AddSheet`、`SheetIndex`、`SetCell`、`GetCell`、`CellCount`）。
- `coord.lin`：`ParseCellRef`、`FormatCellRef`、`FormatCellRefInto(row, col, dst)`。
- `reader.lin`：顶层 `Read(data)`、`ReadWithLimits(data, limits)`、`ReadSlice(data)`、`ReadSliceWithLimits(data, limits)`。
- `writer.lin`：顶层 `Write(wb)`、`WriteWithLimits(wb, limits)`、`WriteInto(wb, dst)`、`WriteWithLimitsInto(wb, limits, dst)`。
- 内部辅助模块：`zip_io.lin`（内置有界 Store/Deflate ZIP 读写器，复用 `gzip.DeflateDecompressWithLimit`、`gzip.DeflateCompress` 与 `gzip.Crc32Bytes`）、`xlxml.lin`（流式/DOM XML 辅助与零分配精确十进制解析）、`sheet_reader.lin`（基于 `xml.XmlSliceReader` 的零 DOM 流式 `sheet*.xml` 与 `sharedStrings.xml` 解析，以及 workbook/relationships 解析）。

### 安全说明

- **ZIP 炸弹 / 超预算归档**：内置 `src/zip_io.lin` 校验 EOCD/中央目录/本地文件头一致性，拒绝加密与符号链接条目，验证 CRC-32 与解压长度，将声明单条大小限制在 `maxEntryBytes` 内、声明与实际累计大小限制在 `maxTotalBytes` 内，并按剩余总预算调用 `gzip.DeflateDecompressWithLimit` 解压。超限统一返回 `.LimitExceeded`。
- **XXE / 实体展开**：XML 部分由 `lin-community/xml` 解析，遇到 `<!DOCTYPE`/`<!ENTITY` 及任何非预定义命名实体立即返回 `.UnsupportedEntity`；绝不读取外部 DTD、文件或网络资源，本包不存在任何实体展开路径。
- **路径穿越**：ZIP 条目名与关系 Target 均经 `ValidateZipEntryName` 校验；空名、`..`、绝对路径、Windows 盘符冒号、反斜杠、NUL/控制字符以及 Unix 符号链接模式位均以 `.UnsafePath` 拒绝。
- **稀疏坐标安全**：单元格坐标严格限制在 `1..1048576` × `1..16384`；单元格按嵌套稀疏映射存储，极端坐标不会触发稠密分配；`maxCells` 为整本工作簿预算（读取端计入每个解析到的 `<c>` 元素，包括空单元格；写出端计入每个已存储的非空单元格），`maxSheets` 在读写两端均强制执行。
- **公式安全**：公式文本原样保存在 `<f>` 中，本库**绝不执行公式**。请勿用不可信输入直接构造 `Formula` 单元格。将普通字符串单元格导出为 CSV 或其他表格格式时，应对开头的 `=`、`+`、`-`、`@` 做消毒，防范电子表格公式注入。

### 性能基线（Performance Baselines）

在 `aarch64-macos` 使用 **Lin `0.22.0-rc.1`**（`lin bench --opt speed --samples 5 --time 200ms`，100% 纯 Lin、零 `unsafe`、保留全部 ZIP/XML/XXE/预算校验）实测对比：

| 基准 | `0.1.4` 基线 | `0.1.5` 优化后 | 加速比 | B/op（`0.1.4` -> `0.1.5`） | allocs/op（`0.1.4` -> `0.1.5`） |
|---|---:|---:|---:|---:|---:|
| `BenchRead1000Rows10Cols`（1,000×10 混合单元格） | 29.5 ms | **16.1 ms** | **1.83×** | 9.8 MB -> **2.7 MB**（-72%） | 57,075 -> **6,384**（-88.8%） |
| `BenchReadSlice1000Rows10Cols`（零拷贝切片读取） | — | **16.1 ms** | — | **2.7 MB** | **6,384** |
| `BenchWrite1000Rows10Cols`（1,000×10 混合单元格） | 14.9 ms | **11.8 ms** | **1.26×** | 4.0 MB -> **1.7 MB**（-57%） | 8,662 -> **316**（-96.4%） |
| `BenchWriteInto1000Rows10Cols`（复用缓冲写出） | — | **12.6 ms** | — | **1.7 MB** | **313** |
| `BenchStreamWriter1000Rows6Cols`（1,000×6 带样式行） | 6.9 ms | **5.1 ms** | **1.35×** | 2.5 MB -> **1.5 MB**（-40%） | 10,380 -> **4,318**（-58.4%） |
| `BenchSharedStringsDedup`（500×10 单元格，16 词表项） | 6.5 ms | **5.4 ms** | **1.20×** | 2.1 MB -> **872.3 KB**（-59%） | 2,387 -> **305**（-87.2%） |
| `BenchParseCellRef`（1,024 轮转坐标） | 32.5 ns | **31.2 ns** | **1.04×** | 0 B -> **0 B** | 0 -> **0** |
| `BenchFormatCellRefInto`（零分配 A1 格式化） | — | **85.9 ns** | — | **0 B** | **0** |

如实的瓶颈说明（无基准特判、无绕过校验、零 `unsafe`）：

- `0.1.5` 将工作表与 `sharedStrings.xml` 的 DOM 解析替换为基于 `xml.XmlSliceReader`（`lin-community/xml >=0.1.5`）的零 DOM 流式解析，结合零分配 A1 坐标与 `<=15` 位精确十进制数字解析、零拷贝 `ZipArchive.OpenSlice` / `ZipWriter.Finish`、稠密列 `1..N` 快速序列化以及 `lin-community/gzip >=0.3.3`，将 `BenchRead1000Rows10Cols` 分配次数降低 **88.8%**（内存 `-72%`），`BenchWrite1000Rows10Cols` 分配次数降低 **96.4%**（仅 `316 allocs/op`）。
- 剩余读取耗时（约 16.1 ms）主要分布在 `xml.XmlSliceReader` 完整 XML 1.0 词法分析（约 8.9 ms）与 1,000 个稀疏行 Map 写入；写出耗时（约 11.8 ms）主要由纯 Lin RFC 1951 DEFLATE 压缩（约 5.6 ms）与 XML 组装构成。10,000×10（10 万格）压测写入→重读→全量校验往返约 0.40 s 完成。
- `BenchParseCellRef` 与 `BenchFormatCellRefInto` 均为零分配（`0 B/op`、`0 allocs/op`）。

### 验证覆盖

- **Layer 1 功能**：多工作表往返（英文/中文/XML 特殊字符 `< > & " '`）、负数/浮点/零、布尔、公式文本、空单元格、保留空白的 sharedStrings、CR/LF/Tab 保留、公式/布尔/字符串单元格类型、sharedStrings 去重（`count`/`uniqueCount` 与重复串仅一份）、inlineStr/富文本/跳过 `rPh`、公式/数值/布尔解析、A1/AA10/XFD1048576 坐标与极端稀疏单元格往返、空工作簿/空工作表行为。
- **Layer 2 对抗**：真实高压缩比 DEFLATE 炸弹（64 KiB 零字节压缩后极小）分别触发 `maxEntryBytes` 与 `maxTotalBytes` 的 `.LimitExceeded`；默认 32 MiB 声明大小炸弹被拒；XXE `SYSTEM "file:///etc/passwd"`、Billion Laughs DOCTYPE 与直接 `<!ENTITY>` 载荷均返回 `.UnsupportedEntity`；逐个缺失必需条目（`.MissingEntry`）；越界/负数/缺失 sharedString 下标（`.InvalidSharedStringIndex`）；非法单元格坐标与行号（`.InvalidCellRef`）；非法数字/NaN、非法布尔、未知单元格类型、畸形 XML；精确边界（`maxSheets`、`maxCells`、`maxEntryBytes`、`maxTotalBytes` 边界值通过、低 1 失败）；ZIP 条目与关系 Target 路径穿越（`.UnsafePath`）；截断/非 ZIP 输入（`.ZipError`）；负值限制（`.InvalidFormat`）。
- **Layer 3 压测与并发**：10,000×10 混合工作簿写入→重读并 100,000 格全量精确比对；10,000 个字符串单元格 sharedStrings 去重压测（16 个唯一串 / 10,000 引用）；4 协程并发读取同一 `.xlsx` 字节（各 4 轮），通过 `lin test --no-cache --race .`。
- **Layer 4 基准**：上述 4 个真实 `@Bench`，均轮转 4 份确定性输入并使用 `b.Keep`/sink 消费结果。

### 已知限制（Known Limitations）

- **内置 ZIP 范围（`src/zip_io.lin`）**：支持 OOXML 所需的 Store（method 0）与 Deflate（method 8）无加密 ZIP32 条目，复用已入索引的纯 Lin `gzip >= 0.3.3` 与 `xml >= 0.1.5`（已提交 `lin.lock`）；加密条目、多卷归档与 ZIP64 扩展会被拒绝。
- **不支持图表、VBA/宏、条件格式、公式求值、旧版二进制 `.xls`**：已通过 `src/styles.lin` 与 `StreamWriter` 支持样式（`xl/styles.xml`）、列宽与合并单元格；不建模图表部件与公式缓存结果，仅原样保留公式文本。
- **读写范围**：写出端始终使用 sharedStrings（不生成 `inlineStr`）；读取端两者都支持。富文本格式被扁平化为拼接纯文本，跳过注音 `<rPh>`。不支持 XLSB 或加密 OOXML。
- **数值精度**：数值通过 Lin `0.20.2` 的 `AppendF64` 格式化，仅输出 15 位有效数字；超过 15 位有效数字的值可能无法逐位精确往返。15 位有效数字内的十进制值（测试矩阵使用精确的四分之一/分位值）可精确往返。NaN/Infinity 以 `.InvalidNumber` 拒绝。
- **坐标/格式严格性**：仅接受 1-based 大写 A1 引用（拒绝 `a1`、`$A$1`、前导零行号）；行号 > `1048576`、列号 > `16384`（`XFD`）均拒绝。
- **XML 限制**：XML 部分采用 `xml` 默认 `maxDepth = 128`、`maxAttributes = 256`、`maxBytes = maxEntryBytes`；sharedStrings 额外限制 1,000,000 项、工作簿关系限制 4,096 项（内部安全上限）。
- **性能参考目标**：`BenchRead1000Rows10Cols < 15 ms` 与 10k×10 写入→重读 `< 1.5 s` 参考目标在当前隔离 `0.20.2` 环境未达成；实际中位数与瓶颈分析已如实记录。未为了跑分使用 `unsafe` 或绕过任何校验。

## 许可证

Apache-2.0
