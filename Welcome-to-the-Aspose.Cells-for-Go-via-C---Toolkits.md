# Welcome to the Aspose.Cells for Go via C++ Toolkits

If you have ever driven the Aspose.Cells for Go via C++ binding, the power is obvious — and so is the friction. Every operation is a walk down the C++ object tree, one handle at a time, with an error to check at each step. **Aspose.Cells for Go via C++ Toolkits** keeps the engine and replaces the walk. This post is the place to start.

## What it is

Aspose.Cells for Go via C++ Toolkits is a Go library that reads, creates, edits, converts, merges and splits Excel workbooks. It runs on the same Aspose.Cells engine as the official binding — what differs is the API you write against. Instead of transcribing the C++ object model into Go, it offers a small set of composite functions, a `DataSource`/`DataSink` abstraction that covers files, bytes and streams with a single signature, and functional options in place of method overloads.

| | |
| --- | --- |
| **Module** | `github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26` |
| **Version** | v26.8.0, wrapping Aspose.Cells for Go via C++ v26.7.0 |
| **Requirements** | Go 1.21+, cgo enabled, a C/C++ toolchain |
| **Platforms** | Windows x64, Linux x64 (glibc) |
| **Output formats** | 32 registered: PDF, CSV, JSON, XML, Markdown, HTML, images, DOCX, PPTX, … |
| **Entry points** | `converter` `editor` `query` `manipulator` `transfer` `datasource` `formats` `core` |
| **Licensing** | Toolkit source is MIT; the engine is licensed separately for production |

## Why it exists

The official binding is a faithful port, and the faithfulness is the problem. Writing a single cell in Go looks like this:

```go
wb, _ := asposecells.NewWorkbook_String("book.xlsx")
sheets, _ := wb.GetWorksheets()
ws, _ := sheets.Get_Int(0)
cells, _ := ws.GetCells()
cell, _ := cells.Get_Int_Int(0, 0)
cell.PutValue_String("Hello")
```

Five calls and five error returns to write one value — each one a chance to drop an error, and every line shaped like C++ rather than Go. The same job through the toolkits:

```go
out, err := editor.EditSpreadsheet(
	datasource.FilePathSource("book.xlsx"),
	editor.InWorksheet(0, editor.SetCellValue(0, 0, "Hello")),
)
```

One value in, one result out, one error to check. That is the whole idea: the engine keeps all of its power, and the code around it reads like Go.

## Your first five minutes

Create a module and pull the dependency:

```console
$ go mod init excel-welcome
$ go get github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26@latest
```

Toolkits reach the engine through a C++ shared library, so the binding's `lib` directory has to be findable when you run:

```bash
# Windows (Git Bash)
export PATH="$HOME/go/pkg/mod/github.com/aspose-cells/aspose-cells-go-cpp/v26@v26.7.0/lib/win_x86_64:$PATH"
# Linux
export LD_LIBRARY_PATH="$HOME/go/pkg/mod/github.com/aspose-cells/aspose-cells-go-cpp/v26@v26.7.0/lib/linux_x86_64:$LD_LIBRARY_PATH"
```

Now save this as `main.go` and run `go run .`. It needs **no sample file** — it builds a workbook in memory, fills two cells, and saves it:

```go
package main

import (
	"fmt"
	"log"

	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/converter"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/datasource"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/editor"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/saveoptions/ooxml"
)

func main() {
	// 1. Start from a blank workbook: in memory, no disk, no sample data.
	seed, err := datasource.NewEmptyWorkbook()
	if err != nil {
		log.Fatal(err)
	}

	// 2. Fill cells with the declarative DSL.
	book, err := editor.EditSpreadsheet(
		seed,
		editor.InWorksheet(0,
			editor.SetCellValue(0, 0, "Hello"),
			editor.SetCellValue(0, 1, "Toolkits"),
		),
	)
	if err != nil {
		log.Fatal(err)
	}

	// 3. Save it. Swap ooxml.New() for pdf.New() — and the file name — for a PDF.
	if err := converter.Convert(
		datasource.BytesSource(book),
		ooxml.New(),
		datasource.FilePathSink("hello.xlsx"),
	); err != nil {
		log.Fatal(err)
	}

	fmt.Println("wrote hello.xlsx")
}
```

That is the whole shape of the library in twenty lines: a **source** (`NewEmptyWorkbook`, a file path, bytes, or any `io.Reader`), an **operation** (the editing DSL), and a **sink** (`FilePathSink`, bytes, or any `io.Writer`). Every entry point in every package is built from those three pieces, so learning them once carries across the API.

## What you can do with it

- **Convert** — `converter.Convert(src, pdf.New(...), sink)` turns a workbook into any of 32 registered formats, with options instead of overloads (`pdf.WithOnePagePerSheet(true)`).
- **Read** — `query.ReadRows[T]` reflects a table into a `[]struct` via `excel:"column"` tags; `query.ReadCell` reads one cell by reference, and comments, merged areas, named ranges and dimensions are all available.
- **Edit** — `editor.EditSpreadsheet` with `editor.InWorksheet(0, …)` covers values, formulas, styles, merges, rows and columns, worksheets, comments, named ranges, charts and workbook encryption.
- **Write tables** — `editor.WriteRows` is the inverse of `ReadRows`: a `[]struct` becomes a sheet.
- **Merge and split** — `manipulator.Merge` combines workbooks; `manipulator.Split` breaks one into per-worksheet files, a ZIP archive, or bytes.
- **Exchange data** — `transfer` exports ranges to JSON and XML, and imports CSV, JSON and XML into a sheet.
- **Handle errors precisely** — sentinel values such as `ErrUnsupportedFormat` and `ErrWorksheetNotFound` work with `errors.Is`, so failures are classified rather than string-matched.

## Where to go next

- **[Toolkits: Excel, the Go way](toolkit-overview.md)** — the full walkthrough, with one runnable program that exercises editing, typed reads, conversion, merge/split and data exchange, plus a 15-question FAQ.
- **[Converter: one line at its simplest](using-converter.md)** — everything about format conversion, from a file-to-file one-liner to streams and batches.
- **[docs/](../docs/)** — per-package reference for `converter`, `editor`, `query`, `datasource`, `manipulator`, `transfer`, `formats`, `saveoptions` and `errors`.
- **Eight runnable examples** — `chart`, `chart-export`, `convert`, `edit`, `merge-split`, `query`, `transfer`, `validation-cf`. Run them all with `./examples/run.sh`, or one with `./examples/run.sh query`.

## Before you put it in production

Three things are worth knowing on day one rather than on deploy day.

**Evaluation mode.** Without a license the engine is fully functional, but saved files carry a watermark, a process may load at most 100 files, and some outputs gain a worksheet named `Evaluation Warning…`. Configure `core.SetLicense` at startup to lift those limits; a 30-day temporary license is available for testing.

**Platforms.** Only Windows x64 and Linux x64 native libraries ship, and the Linux library is linked against glibc — so macOS, ARM64 (including Apple Silicon) and musl images such as Alpine are not supported targets. Because the library reaches the engine through cgo, a C/C++ toolchain is required to build, and the shared libraries must ship alongside any binary you deploy.

**Licensing.** The toolkit's Go source in this repository is MIT. The Aspose.Cells engine underneath is commercial, and running it in production requires a license key.

Welcome aboard. If something here is unclear, or an example does not run on your machine, that is worth an issue — the goal of this toolkit is that Excel work in Go should read like Go.
