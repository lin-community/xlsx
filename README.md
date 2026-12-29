# xlsx

English | [简体中文](README.zh-CN.md)

Pure-Lin OOXML `.xlsx` reader and writer with styles (`xl/styles.xml`), column widths, merged cells, OWASP formula-injection guard, `StreamWriter`, sparse cell storage, sharedStrings deduplication, bounded ZIP decompression, and XXE-safe XML parsing for [Lin](https://github.com/linlang-dev/lin) (`>= 0.22.0`).

---

## English

### Requirements

- **Lin**: `>= 0.22.0`
- **Dependencies**: `"lin-community/gzip" = ">=0.3.3"`, `"lin-community/xml" = ">=0.1.5"`

### Features

- **Styles, Column Widths & Merged Cells (`src/styles.lin`)**: generates `xl/styles.xml` with `CellStyle`, `BorderStyle`, `HorizontalAlign`, `VerticalAlign`, `NormalizeStyleArgb`, `ColWidthSpec`, and `MergeRange`.
- **Streaming Export (`src/stream_writer.lin`)**: `StreamWriter` (`New`, `NewWithLimits`, `AddStyle`, `BeginSheet`, `WriteRow`, `WriteStyledRow`, `EndSheet`, `Finish`) for low-overhead sequential worksheet generation.
- **OWASP Formula Guard**: `SanitizeFormulaInjection` neutralizes untrusted leading formula trigger characters (`=`, `+`, `-`, `@`) when enabled.

- **Standard OOXML read/write**: emits/reads `[Content_Types].xml`, `_rels/.rels`, `xl/workbook.xml`, `xl/_rels/workbook.xml.rels`, `xl/sharedStrings.xml`, and `xl/worksheets/sheet*.xml`; multiple worksheets, `sheet` names, and workbook relationships are resolved through the relationship files.
- **Cell values**: `CellValue { Empty, Str(String), Num(F64), Bool(Bool), Formula(String) }`; writes shared strings, numeric values, booleans, and `<f>` formula text; reads shared strings, `inlineStr` (including rich-text runs, skipping `<rPh>` phonetic runs), numeric, boolean, string-formula (`t="str"`), formula, and empty cells.
- **Sparse worksheet storage**: each `Sheet` stores `rows: Map[I64, Map[I64, CellValue]]` with 1-based coordinates. A single cell at `XFD1048576` allocates one row/col map entry, never a dense 16M×1M matrix.
- **Excel A1 coordinates**: `CellRef { row, col }` is 1-based; `ParseCellRef` / `FormatCellRef` support `A1`, `Z1`, `AA1`, `XFD1048576` and reject `1048577` / `XFE1`, lowercase, leading-zero rows, and out-of-range coordinates.
- **Bounded decompression & XXE hard stop**: built-in `src/zip_io.lin` validates EOCD/CD/LFH consistency, CRC-32, safe entry paths, and rejects encrypted/symlink entries while inflating through `gzip.DeflateDecompressWithLimit` with both `maxEntryBytes` (32 MiB) and a cumulative `maxTotalBytes` (64 MiB) budget; `xml` DTD/`<!ENTITY>` support is disabled, so malicious `sharedStrings.xml` returns `.UnsupportedEntity`.
- **Structured errors**: `XlsxError { kind: XlsxErrorKind; message: String }`; `ToString()` always starts with `"xlsx: "`. No raw `! String` errors.
- **Pure Lin, zero `unsafe`**, no global mutable caches, no FFI; uses built-in `src/zip_io.lin` backed by indexed pure-Lin `lin-community/gzip` (`>=0.3.3`) and `lin-community/xml` (`>=0.1.5`).

### Installation

```toml
[dependencies]
"lin-community/xlsx" = "0.1.5"
```

```bash
lin fetch
```

Direct pure-Lin package dependencies declared in `lin.toml`: `"lin-community/gzip" = ">=0.3.3"` and `"lin-community/xml" = ">=0.1.5"` (locked in `lin.lock` from the official registry).

### Quick Start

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

### Public API

- `errors.lin`: `XlsxErrorKind`, `XlsxError` (`New`, `Kind`, `ToString` with `"xlsx: "` prefix).
- `types.lin`: `MAX_ROW = 1048576`, `MAX_COL = 16384`; `XlsxLimits { maxEntryBytes = 33554432, maxTotalBytes = 67108864, maxCells = 1000000, maxSheets = 256 }` (`Default`, `New`, `IsValid`); `CellValue { Empty, Str, Num, Bool, Formula }` (`Eq`, `ToString`); `CellRef`; `Sheet` (`New`, `Get`, `Has`, `Set`, `Delete`, `CellCount`, `RowCount`); `Workbook` (`New`, `AddSheet`, `SheetIndex`, `SetCell`, `GetCell`, `CellCount`).
- `coord.lin`: `ParseCellRef`, `FormatCellRef`, `FormatCellRefInto(row, col, dst)`.
- `reader.lin`: top-level `Read(data)`, `ReadWithLimits(data, limits)`, `ReadSlice(data)`, `ReadSliceWithLimits(data, limits)`.
- `writer.lin`: top-level `Write(wb)`, `WriteWithLimits(wb, limits)`, `WriteInto(wb, dst)`, `WriteWithLimitsInto(wb, limits, dst)`.
- Internal helper modules: `zip_io.lin` (built-in bounded Store/Deflate ZIP reader/writer reusing `gzip.DeflateDecompressWithLimit`, `gzip.DeflateCompress`, and `gzip.Crc32Bytes`), `xlxml.lin` (streaming/DOM XML helpers and zero-alloc exact decimal parser), `sheet_reader.lin` (zero-DOM streaming `xml.XmlSliceReader` parsers for `sheet*.xml` and `sharedStrings.xml`, plus workbook/relationships parsing).

### Security Notes

- **ZIP bombs / over-budget archives**: built-in `src/zip_io.lin` checks EOCD/Central Directory/Local File Header consistency, rejects encrypted and symlink entries, verifies CRC-32 and uncompressed sizes, caps declared entry sizes against `maxEntryBytes` and declared/actual cumulative sizes against `maxTotalBytes`, and inflates every entry through `gzip.DeflateDecompressWithLimit` with the remaining total budget. Over-limit archives fail with `.LimitExceeded`.
- **XXE / entity expansion**: XML parts are parsed by `lin-community/xml`, which rejects `<!DOCTYPE`/`<!ENTITY` and all non-predefined named entities with `.UnsupportedEntity`; no external DTD, file, or network resource is ever read. No entity expansion exists in this package.
- **Path traversal**: ZIP entry names and relationship targets are validated by `ValidateZipEntryName`; empty names, `..`, absolute paths, Windows drive colons, backslashes, NUL/control bytes, and Unix symlink mode bits are rejected with `.UnsafePath`.
- **Sparse coordinate safety**: cell references are validated to `1..1048576` × `1..16384`; cells are stored sparsely in nested maps, so hostile extreme references cannot cause dense allocation. `maxCells` is a workbook-wide budget (read counts every parsed `<c>` element including empty ones; write counts every stored non-empty cell) and `maxSheets` is enforced on both read and write.
- **Formulas**: formula text is preserved verbatim inside `<f>` and is **never evaluated** by this library. Never construct `Formula` cells from untrusted input. When exporting plain string cells to CSV/other spreadsheet formats, sanitize leading `=`, `+`, `-`, and `@` characters to avoid spreadsheet formula injection.

### Performance Baselines

Measured on `aarch64-macos` with **Lin `0.22.0-rc.1`** (`lin bench --opt speed --samples 5 --time 200ms`, 100% pure Lin, zero `unsafe`, all ZIP/XML/XXE/budget checks active):

| Benchmark | `0.1.4` Baseline | `0.1.5` Optimized | Speedup | B/op (`0.1.4` -> `0.1.5`) | allocs/op (`0.1.4` -> `0.1.5`) |
|---|---:|---:|---:|---:|---:|
| `BenchRead1000Rows10Cols` (1,000×10 mixed cells) | 29.5 ms | **16.1 ms** | **1.83×** | 9.8 MB -> **2.7 MB** (-72%) | 57,075 -> **6,384** (-88.8%) |
| `BenchReadSlice1000Rows10Cols` (zero-copy slice read) | — | **16.1 ms** | — | **2.7 MB** | **6,384** |
| `BenchWrite1000Rows10Cols` (1,000×10 mixed cells) | 14.9 ms | **11.8 ms** | **1.26×** | 4.0 MB -> **1.7 MB** (-57%) | 8,662 -> **316** (-96.4%) |
| `BenchWriteInto1000Rows10Cols` (reusable buffer) | — | **12.6 ms** | — | **1.7 MB** | **313** |
| `BenchStreamWriter1000Rows6Cols` (1,000×6 styled rows) | 6.9 ms | **5.1 ms** | **1.35×** | 2.5 MB -> **1.5 MB** (-40%) | 10,380 -> **4,318** (-58.4%) |
| `BenchSharedStringsDedup` (500×10 cells, 16 palette) | 6.5 ms | **5.4 ms** | **1.20×** | 2.1 MB -> **872.3 KB** (-59%) | 2,387 -> **305** (-87.2%) |
| `BenchParseCellRef` (1,024 rotating refs) | 32.5 ns | **31.2 ns** | **1.04×** | 0 B -> **0 B** | 0 -> **0** |
| `BenchFormatCellRefInto` (zero-alloc A1 formatting) | — | **85.9 ns** | — | **0 B** | **0** |

Honest bottleneck notes (no benchmark shortcuts, no validation bypass, zero `unsafe`):

- `0.1.5` replaces worksheet and `sharedStrings.xml` DOM parsing with zero-DOM streaming `xml.XmlSliceReader` (`lin-community/xml >=0.1.5`), zero-alloc A1 coordinate & exact `<=15`-digit decimal slice parsers, zero-copy `ZipArchive.OpenSlice` / `ZipWriter.Finish`, dense-column `1..N` fast-path serialization, and `lin-community/gzip >=0.3.3` — cutting `BenchRead1000Rows10Cols` allocations by **88.8%** (`-72%` memory) and `BenchWrite1000Rows10Cols` allocations by **96.4%** (`316 allocs/op`).
- The remaining read time (~16.1 ms) is split between `xml.XmlSliceReader` full XML 1.0 tokenization (~8.9 ms) and populating 1,000 sparse row maps; write time (~11.8 ms) is dominated by pure-Lin RFC 1951 DEFLATE compression (~5.6 ms) plus XML assembly. The 10,000×10 (100,000-cell) stress write→read→verify roundtrip completes in ~0.40 s.
- `BenchParseCellRef` and `BenchFormatCellRefInto` are allocation-free (`0 B/op`, `0 allocs/op`).

### Validation Coverage

- **Layer 1 functional**: multi-sheet roundtrip with English/Chinese and XML metacharacters (`< > & " '`), negatives/floats/zero, booleans, formula text, empty cells, whitespace-preserving shared strings, CR/LF/tab preservation, formula/boolean/string cell types, sharedStrings dedup (`count`/`uniqueCount` and single copy of duplicate), inlineStr/rich-text/`rPh` skipping, formulas, numeric/boolean parsing, A1/AA10/XFD1048576 coordinate and sparse extreme-cell roundtrip, empty workbook/sheet behavior.
- **Layer 2 adversarial**: real high-ratio DEFLATE bomb (64 KiB zeros compressed tiny) rejected by `maxEntryBytes` and by `maxTotalBytes` with `.LimitExceeded`; default 32 MiB declared-size bomb rejected; XXE `SYSTEM "file:///etc/passwd"` payload, Billion Laughs DOCTYPE payload, and direct `<!ENTITY>` payload all rejected as `.UnsupportedEntity`; missing each required entry (`.MissingEntry`); out-of-range/negative/missing sharedString index (`.InvalidSharedStringIndex`); invalid cell coordinates and row indices (`.InvalidCellRef`); invalid numbers/NaN, invalid booleans, unsupported cell types, malformed XML; exact limit boundaries (`maxSheets`, `maxCells`, `maxEntryBytes`, `maxTotalBytes` pass at exact boundary and fail one below); path traversal ZIP entries and relationship targets (`.UnsafePath`); truncated/non-ZIP input (`.ZipError`); negative limits (`.InvalidFormat`).
- **Layer 3 stress & concurrency**: 10,000×10 mixed workbook write→read with 100,000-cell exact comparison; 10,000 string-cell sharedStrings dedup stress (16 unique / 10,000 refs); 4-coroutine concurrent `Read` of the same `.xlsx` bytes (each 4 iterations) verified under `lin test --no-cache --race .`.
- **Layer 4 benchmarks**: the four real `@Bench` cases above, each rotating 4 deterministic inputs with `b.Keep`/sink consumption.

### Known Limitations

- **Built-in ZIP scope (`src/zip_io.lin`)**: supports standard OOXML Store (method 0) and Deflate (method 8) unencrypted ZIP32 entries backed by indexed pure-Lin `gzip >= 0.3.3` and `xml >= 0.1.5` (`lin.lock` committed); encrypted entries, multi-disk archives, and ZIP64 extensions are rejected.
- **No charts, VBA/macros, conditional formats, formula evaluation, or legacy binary `.xls`**: styles (`xl/styles.xml`), column widths, and merged cells are supported via `src/styles.lin` and `StreamWriter`; chart parts and calculation results are not modeled, and formula text is preserved verbatim without evaluation.
- **Writer/reader surface**: writer always emits sharedStrings (never `inlineStr`); reader supports both. Rich text formatting is flattened to plain concatenated text, and phonetic `<rPh>` runs are skipped. No XLSB or encrypted OOXML.
- **Numeric precision**: numeric cells are formatted through Lin `0.20.2` `AppendF64`, which emits 15 significant digits; values requiring more than 15 significant digits may not round-trip bit-exactly. Decimal values within 15 significant digits (the test matrix uses exact quarter/cent values) round-trip exactly. NaN/Infinity are rejected with `.InvalidNumber`.
- **Coordinate/format strictness**: references are 1-based uppercase A1 only (`a1`, `$A$1`, leading-zero rows are rejected); rows > `1048576` and columns > `16384` (`XFD`) are rejected.
- **XML limits**: XML parts use `xml` defaults `maxDepth = 128`, `maxAttributes = 256`, and `maxBytes = maxEntryBytes`; sharedStrings are additionally capped at 1,000,000 entries and workbook relationships at 4,096 entries (internal safety caps).
- **Performance soft targets**: `BenchRead1000Rows10Cols < 15 ms` and the 10k×10 write→re-read `< 1.5 s` reference are not reached on the current isolated `0.20.2` environment; actual medians and bottleneck analysis are reported honestly above. No `unsafe` or validation bypass is used to chase numbers.

## License

Apache-2.0
