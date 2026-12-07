# docx-cpp

A **C++14** re-implementation of the Rust crate [`docx-rs`](https://github.com/bokuweb/docx-rs)
— *"a .docx file writer"* — with an interface that follows the Rust one closely
and an output that is meant to be **byte-identical** for the XML parts it emits.

```cpp
#include "docx/docx.h"

int main() {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("Hello, World!")));
  builder.pack("hello.docx");
}
```

The Rust original is vendored as a submodule under `third_party/docx-rs`, so the
port is always reviewable against the source it was derived from.

---

## Why

`docx-rs` is a small, dependency-light, fast `.docx` writer. Porting it to C++14
gives C++ projects the same ergonomics — a builder API with value semantics and
copy-on-write-free composition — without pulling in an office suite or a
multi-megabyte XML stack.

Goals, in order:

1. **API parity.** Types and methods mirror the Rust ones (`Docx`, `Document`,
   `Paragraph`, `Run`, `Table`, `TableRow`, `TableCell`, `Style`, `Styles`,
   `Numbering`, `Numberings`, `Section`, `Header`, `Footer`, …).
2. **Output parity.** Escaping happens at construction time and serialization
   follows the Rust element order exactly, so generated XML matches.
3. **Speed.** No virtual dispatch in the hot path beyond one `build_to` call per
   node, no intermediate strings, deflate via miniz. See [Performance](#performance).
4. **Portability.** C++14, no exceptions in the write path, no RTTI, builds with
   MSVC / GCC / Clang on Windows, Linux and macOS.

## Dependencies

All third-party code is vendored as a **git submodule**:

| Submodule | Why | License |
| --- | --- | --- |
| [`richgel999/miniz`](https://github.com/richgel999/miniz) | DEFLATE + ZIP container. Single package, C, faster than zlib on the write path, no transitive deps. | MIT |
| [`zeux/pugixml`](https://github.com/zeux/pugixml) | XML parsing for the reader. Fastest DOM parser of its size, extremely stable API. | MIT |
| [`doctest/doctest`](https://github.com/doctest/doctest) | Unit tests. Fastest-compiling test framework. | MIT |
| [`bokuweb/docx-rs`](https://github.com/bokuweb/docx-rs) | The reference implementation: source of truth for output and the baseline for the benchmark. | MIT |

```bash
git clone --recurse-submodules git@github.com:leoxiaofei/docx-cpp.git
```

## Building

```bash
cmake -S . -B build -DCMAKE_BUILD_TYPE=Release
cmake --build build --parallel
ctest --test-dir build --output-on-failure
```

Options:

| Option | Default | Meaning |
| --- | --- | --- |
| `DOCX_BUILD_TESTS` | `ON` | build `docx_tests` (doctest) |
| `DOCX_BUILD_BENCH` | `ON` | build `docx_bench` |
| `DOCX_BUILD_EXAMPLES` | `ON` | build the example programs |
| `DOCX_WARN_AS_ERROR` | `OFF` | `-Werror` / `/WX` for the library |

Consume it from another CMake project:

```cmake
add_subdirectory(third_party/docx-cpp)
target_link_libraries(your_app PRIVATE docx::docx)
```

## Usage

### Text and formatting

```cpp
docx::Paragraph p;
p.add_run(docx::Run().add_text("plain / "));
p.add_run(docx::Run().add_text("bold").bold());
p.add_run(docx::Run().add_text("italic").italic());
p.add_run(docx::Run().add_text("underline").underline("single"));
p.add_run(docx::Run().add_text("red").color("FF0000"));
p.add_run(docx::Run().add_text("16pt").size(32));       // half-points, like OOXML
builder.add_paragraph(p);
```

### Paragraph layout

```cpp
docx::Paragraph p;
p.align(docx::AlignmentType::Center);
p.line_spacing(docx::LineSpacing().before(120).after(120).line(276));
p.indent(docx::Indent(720, docx::SpecialIndentType{docx::SpecialIndentType::Kind::FirstLine, 360}));
p.style("Heading1");
```

### Tables

```cpp
docx::Table table;
table.property().width(docx::TableWidth{5000, docx::WidthType::Pct});
table.property().alignment(docx::TableAlignmentType::Center);

docx::TableRow row;
docx::TableCell cell;
cell.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("cell")));
row.add_cell(cell);
table.add_row(row);
builder.add_table(table);
```

### Headers, footers, sections

```cpp
docx::Header header;
header.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("title")));
builder.header(header);

builder.page_size(11906, 16838)          // A4, twips
       .page_margin(docx::PageMargin(1985, 1701, 1701, 1701, 851, 992, 0));
```

### Reading

```cpp
#include "docx/reader.h"

docx::Docx doc = docx::read_docx("in.docx");
doc.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("appended")));
doc.pack("out.docx");
```

## API mapping

The port keeps the Rust names; only the calling convention changes, because C++
has no `self`-consuming methods.

| Rust | C++ |
| --- | --- |
| `Docx::new()` | `docx::Docx{}` |
| `docx.add_paragraph(p)` (takes `mut self`, returns `Docx`) | `docx.add_paragraph(p)` (returns `Docx&`, mutates in place) |
| `Run::new().add_text("x")` | `docx::Run{}.add_text("x")` |
| `Option<T>` | `docx::Maybe<T>` (`.has()`, `.get()`, `.value_or()`) |
| `Text::new(s)` (escapes eagerly) | `docx::Text(s)` (escapes eagerly) |
| `Result<T, E>` | exceptions: `docx::ZipError`, `docx::ReadDocxError` |
| `BuildXML::build()` | `BuildXML::build()` (non-virtual, same bytes) |
| `xml::writer::EventWriter` | `docx::xml::EventWriter` |

Two deliberate differences:

* **Chaining mutates in place.** Rust's `fn add_paragraph(mut self) -> Docx`
  returns a new value; the C++ method returns `*this`. Chaining still reads the
  same (`Docx{}.add_paragraph(p).pack("a.docx")`), but an lvalue is not moved
  from, which is idiomatic and avoids surprise copies.
* **`pack()` takes a path**, not a `Write + Seek`. `pack_to_string()` returns
  the archive bytes for in-memory use, and `XMLDocx::pack_to(ZipWriter&)` is the
  lower-level hook.

## Output parity

Escaping and element order were taken from the Rust source rather than from the
OOXML specification, because the goal is to match `docx-rs`, and in a few places
the crate intentionally deviates from the schema. Notable ones the port keeps:

* `<w:numPr>` emits `w:numId` **before** `w:ilvl` (the schema has the opposite order).
* `w:rFonts` spells the complex-script theme slot `w:cstheme`, not `w:csTheme`.
* `word/styles.xml` has **no** `<?xml …?>` declaration, while `word/numbering.xml` does.
* `Styles::build_to` injects a `Normal` paragraph style when the user added none.
* `Run::add_text` strips `\n`; `Text` escapes `\n` to `&#xA;` and drops `\r`.
* Paragraphs carry `w14:paraId` (default `12345678`).

The unit tests assert the same literal XML strings as the upstream Rust tests,
so a regression in any of the above shows up as a failing assertion.

## Performance

`bench/write_bench.cpp` runs the same workload as the upstream criterion
benchmark (`docx-core/benches/write_docx.rs`): a template of
**200 paragraphs × 5 runs**, measured over N iterations, median reported.
`bench/rust` is the identical harness built against the Rust crate.

Run both and compare:

```powershell
pwsh tools/run_benchmarks.ps1
```

Measured on an Intel Core Ultra 7 265K (Windows, MSVC `/O2` vs `cargo --release`),
100 iterations, medians — full methodology in [`bench/RESULTS.md`](bench/RESULTS.md):

| benchmark | C++ | Rust | C++ / Rust |
| --- | ---: | ---: | ---: |
| construct the model | 0.984 ms | 0.743 ms | 1.32× |
| `build` (serialize) | 0.203 ms | 0.836 ms | **0.24×** |
| `pack` (deflate) | 0.414 ms | 0.403 ms | 1.03× |
| `build` + `pack` | 0.666 ms | 1.319 ms | **0.50×** |

Serializing is ~4× faster and the end-to-end write path is ~2× faster, because
the writer appends into a single reserved buffer and never allocates per element.
Pure model construction is ~1.3× slower: the C++ value types are somewhat wider
than the Rust enums they mirror, which costs memory traffic on `add_run`. The path
that matters — construct once, serialize, write — is faster than the original.

## Testing

```bash
ctest --test-dir build -V
```

`tests/` is doctest-based. Each module has its own file (`run_test.cpp`,
`paragraph_test.cpp`, `table_test.cpp`, `styles_test.cpp`, `numbering_test.cpp`,
`package_parts_test.cpp`, `docx_test.cpp`, `reader_test.cpp`).

## Known limitations

The port covers the parts of `docx-rs` listed below; everything else raises a
compile-time gap rather than silently producing wrong XML.

Supported: text/runs and run formatting, paragraph layout (alignment, indent,
line spacing, tabs, styles, numbering references), section properties (page
size/margin/orientation, title page, columns, doc grid), tables (rows, cells,
widths, borders, margins, merges, shading), styles and doc defaults, numbering
(abstract numbering, levels, overrides), headers and footers, bookmarks,
hyperlinks, core/app/custom document properties, and reading a package back.

Not ported yet: images/drawings, comments and their extensions, footnotes,
table-of-contents fields, structured data tags (content controls), and custom
XML items. Table *styles* therefore omit `<w:tblPr>`/`<w:tcPr>`.

## License

MIT, the same license as `docx-rs`. See [LICENSE](LICENSE); the original crate's
copyright notice is retained there.

## Acknowledgements

This is a derived work of [`bokuweb/docx-rs`](https://github.com/bokuweb/docx-rs).
The document model, the serialization order and the test expectations come from
that project.
