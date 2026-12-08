# JSonFast & JSonWrite for Visual Basic 6

A high-performance, zero-dependency JSON parser, query engine, and serializer written in pure Visual Basic 6.

Built on flat `Byte()` and `Long()` arrays and direct memory buffers via `CopyMemory`, **JSonFast** and **JSonWrite** avoid heavy `Collection`/`Dictionary` object trees, `Variant` overhead, and slow string concatenation -- achieving **275-322 MB/s** sustained parsing speed on multi-megabyte payloads (and **450-638 MB/s** on small payloads) alongside **60.55 MB/s** typed serialization speed in native compiled mode.

## Features

### `JSonFast.cls` (Parser & Query Engine)
* **Lazy Evaluation & Fast Key Lookup:** Tokenizes raw UTF-8 byte data into flat arrays (`Parse`, `ParseBytes`, `ParseFile`), matches object keys directly against UTF-8 bytes without creating temporary VB strings, and decodes string values on demand only when queried.
* **Path & Typed Lookups:** Default `Item` property (`parser("user/name")`) with automatic unescaping (including escaped keys), plus `ItemAsLong`, `ItemAsDouble`, `ItemAsBoolean`, `ItemAsDate` (direct ISO 8601 parsing with UTC/local timezone conversion), `GetRaw` (for nested objects and arrays), and `Exists`.
* **Configurable Comparison & Diagnostics:** `CompareMode` (`vbTextCompare` default or `vbBinaryCompare`), `LastErrorContext`, `MAX_DEPTH = 512` nesting protection, `Clear`, and `TrimExcess`.
* **Low-Level Token Walkers:** `EnumerateArray`, `EnumerateObject`, `GetArrayItem`, `GetObjectValue`, `GetFirstChild`, and `GetNextSibling` for fast sibling traversal without path-splitting overhead.
* **Strict Validation Mode:** Optional `Strict = True` flag to validate literals (`true`, `false`, `null`), reject trailing commas, and reject trailing data after the root container.
* **Formatting Utilities:** Fast `Integer()` array implementations of `PrettyPrint(sInput, [indentSpaces])`, `Minify`, `Escape`, and `UnEscape`.

### `JSonWrite.cls` (Serializer)
* **Streaming Builder API:** `BeginObject`, `BeginArray`, `Add`, `AddValue`, `WriteKey`, `AddRaw`, `WriteRawJson`, `EndObject`, and `EndArray` (with scope mismatch validation) write directly into a pre-allocated `Integer()` character buffer with no intermediate string concatenation or object allocations.
* **Typed Streaming Fast-Paths:** `AddString`, `AddLong`, `AddBoolean`, and `AddNull` skip `Variant` overhead for maximum speed in tight loops.
* **Flexible `Serialize(vData)`:** Reads VB6 arrays and objects directly in memory to serialize 2D key-value `Variant` arrays (`{object}`), 1D `Variant` arrays (`[array]`), `VBA.Collection` objects, late-bound `Scripting.Dictionary` trees (no `scrrun.dll` reference required), and standard VB6 values (`String`, numbers with safe `NaN`/`Infinity` -> `null` handling, `Boolean`, `Date`, `Null`), guarded by `MAX_DEPTH = 512`.
* **Clean URLs & Cached Time Zone:** Forward slashes (`/`) are left unescaped by default (`EscapeForwardSlash = False`, toggleable to `True`), and OS time zone bias (`RefreshTimeZone`) handles both DST and non-DST zones for ISO 8601 UTC formatting.
* **Direct UTF-8 Output & File Export:** `ToString()`, `ToUtf8Bytes()`, `TrimExcess()`, and `SaveToFile(path, [writeBom])` for direct Unicode-safe UTF-8 disk writes via Windows API `CreateFileW`.

### `frmExamples.frm` (Interactive Showcase)
* Includes 10 runnable examples covering basic/typed lookups, array iteration, low-level token walkers, ISO dates, raw sub-tree slicing, strict mode error handling, streaming writes (including typed fast-paths), array/dictionary serialization, direct UTF-8 `Byte()` round-trip pipelines, and direct UTF-8 file export.

## Performance Benchmarks

Measured in native compiled mode (with Advanced Optimizations enabled: *Remove Array Bounds Checks*, *Assume No Aliasing*, *Remove Integer Overflow Checks*):

### `JSonFast` Multi-File Parse Throughput

| File Name | Size (MB) | Runs | Total Time | Avg / Parse | Throughput |
| :--- | :---: | :---: | :---: | :---: | :---: |
| `small.json` | 0.0109 | 500 | 0.012 s | 0.02 ms | **450.06 MB/s** |
| `json.txt` | 0.0109 | 500 | 0.009 s | 0.02 ms | **638.47 MB/s** |
| `1mb.json` | 1.0969 | 25 | 0.108 s | 4.32 ms | **253.76 MB/s** |
| `large.json` | 24.9303 | 5 | 0.406 s | 81.11 ms | **307.37 MB/s** |
| `large-unescaped.json` | 24.9303 | 5 | 0.387 s | 77.41 ms | **322.06 MB/s** |
| `15mb.json` | 14.6867 | 5 | 0.250 s | 50.04 ms | **293.50 MB/s** |
| `40mb.json` | 39.3201 | 2 | 0.270 s | 134.80 ms | **291.69 MB/s** |
| `100mb.json` | 102.9777 | 2 | 0.747 s | 373.30 ms | **275.86 MB/s** |

### `JSonWrite` Serialization Throughput (10,000 Records / 0.9468 MB)

| Write Mode | Runs | Elapsed | Throughput |
| :--- | :---: | :---: | :---: |
| Streaming Builder - Typed (`AddString` / `AddLong` / `AddBoolean`) | 25 | 0.391 s | **60.55 MB/s** |
| Streaming Builder - Variant (`BeginObject` / `Add`) | 25 | 0.461 s | **51.36 MB/s** |
| 2D Key-Value `Variant` Array (`Serialize`) | 25 | 0.490 s | **48.34 MB/s** |
| Late-Bound `Scripting.Dictionary` (`Serialize`) | 10 | 0.286 s | **33.14 MB/s** |

*(Strict round-trip check passed: 120,002 tokens verified.)*

## Quick Start

### Reading JSON (`JSonFast`)
```vb
Dim parser As New JSonFast
parser.Parse "{""user"":""Jane Doe"",""active"":true,""created"":""2026-11-11T14:30:00Z""}"

Debug.Print parser("user")                        ' "Jane Doe" (Item is default property)
Debug.Print parser.ItemAsBoolean("active")        ' True
Debug.Print parser.ItemAsDate("created", True)    ' Local VB6 Date
```

### Walking Large Arrays Without Path Overhead
```vb
Dim itemIdx As Long
Dim nameIdx As Long

itemIdx = parser.EnumerateArray("records")
Do While itemIdx <> -1
    nameIdx = parser.GetObjectValue(itemIdx, "domain")
    If nameIdx <> -1 Then Debug.Print parser.GetValueString(nameIdx)
    itemIdx = parser.GetNextSibling(itemIdx)
Loop
```

### Writing JSON (`JSonWrite`)
```vb
Dim writer As New JSonWrite

writer.BeginObject
    writer.AddString "service", "DomainRegistry"
    writer.Add "version", 2.5
    writer.AddBoolean "active", True
    writer.WriteKey "hosts"
    writer.BeginArray
        writer.AddValue "https://example.com"
        writer.AddValue "https://example.org"
    writer.EndArray
writer.EndObject

Debug.Print writer.ToString()
writer.SaveToFile App.Path & "\output.json"   ' Direct UTF-8 file export (no BOM)
```

## Installation

1. Copy `JSonFast.cls` and `JSonWrite.cls` into your VB6 project directory and add them via **Project -> Add File...**
2. *(Optional)* Add `frmExamples.frm` to explore all 10 interactive usage scenarios.
3. No external DLLs, OCXs, or project references are required -- only standard Windows APIs (`kernel32`, `oleaut32`, `msvbvm60`).