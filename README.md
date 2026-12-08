# docx-cpp

[![ci](https://github.com/leoxiaofei/docx-cpp/actions/workflows/ci.yml/badge.svg)](https://github.com/leoxiaofei/docx-cpp/actions/workflows/ci.yml)

**English** | [简体中文](README.zh-CN.md)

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

### Images

```cpp
docx::Pic pic("rIdImage1", png_bytes);   // the id becomes the a:blip r:embed target
pic.size(9525, 9525).name("logo");       // size in EMU (9525 = 1 px at 96 dpi)

docx::Paragraph p;
p.add_run(docx::Run().add_text("see: "));
p.add_run(docx::Run().add_image(pic));
builder.add_paragraph(p);
```

`Docx::build()` walks the model, registers each picture as a
`word/media/imageN.png` part and emits the matching `document.xml.rels`
relationship, so the reference never dangles. PNG is the format docx-rs supports;
the bytes are stored as given.

### Hyperlinks

```cpp
docx::Hyperlink link("https://example.com");   // HyperlinkType::External by default
link.add_run(docx::Run().add_text("example"));
docx::Paragraph p;
p.add_hyperlink(link);
```

External links get a `relationships/hyperlink` entry with `TargetMode="External"`
in the package, and the same applies to links inside a header or footer.

### Comments and footnotes

```cpp
// anchor a comment around some text
docx::Paragraph p;
p.add_run(docx::Run().add_comment_range_start(0));
p.add_run(docx::Run().add_text("reviewed text"));
p.add_run(docx::Run().add_comment_range_end(0));
builder.add_paragraph(p);

docx::Comments comments;
comments.add_comment(docx::Comment(0, "author", "2026-01-01T00:00:00Z", "a note"));
builder.comments(comments);

// footnote
docx::Paragraph fp;
fp.add_run(docx::Run().add_text("text"));
fp.add_run(docx::Run().add_footnote_reference(2));
builder.add_paragraph(fp);
builder.add_footnote(docx::Footnote(
    2, std::vector<docx::Paragraph>(1, docx::Paragraph().add_run(docx::Run().add_text("the note")))));
```

### Reading

```cpp
#include "docx/reader.h"

docx::Docx doc = docx::read_docx("in.docx");
doc.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("appended")));
doc.pack("out.docx");
```

The reader reconstructs the same builder type the writer produces, so a document
can be opened, modified and written back. It parses the package
(`[Content_Types]`, `_rels`, `word/document.xml`, `styles.xml`, `numbering.xml`,
`comments.xml`, `footnotes.xml`, every header/footer part and their rels) and
maps paragraphs, runs and formatting, styles and doc defaults, numbering,
tables, hyperlinks (resolving `r:id` through the rels), inline images (the bytes
come back out of `word/media/`), comment ranges and footnote references.

Round-tripping the 71 `.docx` fixtures shipped with docx-rs rebuilds 68 of them
**byte-stably** — a fixture is read, rebuilt, read again and rebuilt again, and
the two rebuilds must be identical. The three that are rejected carry their main
part under `word/document2.xml`, which is not a layout this reader accepts.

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
* Paragraphs carry `w14:paraId`: a standalone `Paragraph` uses `12345678`, and
  `Document`/`Docx` give each paragraph a fresh id per part so they stay unique.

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
200 iterations, medians of three alternating runs — full methodology in
[`bench/RESULTS.md`](bench/RESULTS.md):

| benchmark | C++ | Rust | C++ / Rust |
| --- | ---: | ---: | ---: |
| construct the model | 0.557 ms | 0.717 ms | **0.78×** |
| `build` (serialize) | 0.214 ms | 0.432 ms | **0.50×** |
| `pack` (deflate) | 0.405 ms | 0.351 ms | 1.15× |
| `build` + `pack` | 0.687 ms | 0.824 ms | **0.83×** |

Serializing is ~2× faster and model construction is ~22% faster, because the
writer appends into a single reserved buffer, `Maybe<T>` only constructs its
value when set, and document children are reference counted so vector growth
stays cheap. Compressing is ~15% slower: both sides use a miniz derivative and
the Rust backend is quicker per byte, a gap that shrank to this after picking
miniz's deflate level 4 over the `zip` crate's default. The path that matters —
construct once, serialize, write — is faster than the original.

## Testing

```bash
ctest --test-dir build -V
```

`tests/` is doctest-based, one file per module (`run_test.cpp`,
`paragraph_test.cpp`, `table_test.cpp`, `styles_test.cpp`, `numbering_test.cpp`,
`package_parts_test.cpp`, `drawing_test.cpp`, `docx_test.cpp`,
`reader_test.cpp`, plus `kitchen_sink_test.cpp`, which builds one document using
every supported feature and checks it reads back unchanged). The suite covers
~270 cases / ~640 assertions; the writer tests assert the same literal XML
strings as the upstream Rust tests, and the reader tests are round trips through
the package.

CI runs the build and the suite on Linux (gcc and clang), macOS (clang) and Windows (MSVC), generates the example documents and validates them with python-docx, and builds the Rust reference benchmark — see [`.github/workflows/ci.yml`](.github/workflows/ci.yml).

### Content fidelity

Byte-stability (read, write, read again) proves the reader is idempotent; it does
not prove that a save keeps what was in the document. `tools/fixture_audit.py`
measures the other thing: it runs `docx_roundtrip` over every fixture and checks
that each feature marker (tables, images, fields, revisions, …) is still present
in the rebuilt package.

```bash
cmake --build build --target docx_roundtrip
python3 tools/fixture_audit.py --fixtures third_party/docx-rs/fixtures \
    --roundtrip build/tools/docx_roundtrip
```

Losses are compared against [`tools/fixture_baseline.json`](tools/fixture_baseline.json),
which records the ones the roadmap has not fixed yet together with the reason for
each; a new loss fails CI. Lowering a number there is how a fidelity fix is
demonstrated.

The reader was additionally exercised against the 71 `.docx` fixtures that ship
with docx-rs: 68 rebuild byte-stably across two round trips, and the 3 that are
rejected carry their main part under `word/document2.xml`.

## Known limitations

The port covers the parts of `docx-rs` listed below; everything else is a gap
you will see rather than silently wrong XML.

**Writing** — text/runs and run formatting, paragraph layout (alignment, indent,
line spacing, tabs, styles, numbering references), section properties (page
size/margin/orientation, title page, columns, doc grid), tables (rows, cells,
widths, borders, margins, merges, shading), style definitions including table
styles, numbering (abstract numbering, levels, overrides), headers and footers,
bookmarks, hyperlinks, inline and floating images (anywhere in the body, including
inside table cells and content controls), comments, footnotes, tracked changes
(`w:ins`/`w:del` with their id, author and date), block content controls
(`w:sdt` with alias, tag, id and lock), fields (complex `fldChar`
sequences and `fldSimple`, with their instruction and cached result), and
core/app/custom document properties.

**Reading** — the same set, plus the package relationships needed to reconnect
hyperlinks and images.

Not ported yet: custom XML items, charts (the *part* is carried through unchanged - see
below - but the chart model itself is not read), content
controls inside a header or footer (the `Header`/`Footer` model holds paragraphs
and tables, so the control shell has no slot there even though its content is
kept), and revision markers that sit on paragraph properties rather than on
content (`<w:numPr><w:ins/></w:numPr>` marks an inserted paragraph mark; that has
no model counterpart).

Text boxes, shapes and legacy VML use a preserve-what-you-cannot-model rule: a
DrawingML text box or shape is captured verbatim and re-emitted unchanged, a VML
`v:imagedata` becomes a normal picture so the image and its media part survive,
and `mc:AlternateContent` is read from its `mc:Choice` branch - the `mc:Fallback`
is the same content in legacy form, so reading both would draw everything twice.
Parts this library does not model - `word/charts/`, `word/embeddings/`,
`word/diagrams/` - are carried through byte for byte together with the
relationship that points at them, so a chart or an embedded object still opens
(only its geometry is unreadable to this model).

On the reading side specifically, tables are reconstructed from `tblPr` /
`trPr` / `tcPr` (style, width, alignment, layout, borders, margins, indent,
position, `gridSpan`, `vMerge`, `vAlign`, `textDirection`, shading, row height,
`cantSplit`, `tblHeader`) with their paragraphs parsed like body content, and
**nested tables** are kept as ordered cell children. Block wrappers
(`w:sdt`/`w:sdtContent`, `w:ins`, `w:moveTo`, `w:customXml`) are descended into;
`w:del`/`w:moveFrom` are descended into only where the model can represent them:
inside a paragraph a `<w:ins>`/`<w:del>` becomes a tracked change (keeping id,
author and date, with `w:delText` for deleted text), while a block-level
`<w:del>` wrapping whole paragraphs is still skipped, because re-emitting removed
content as live text would be worse than dropping it. A `sectPr` inside `w:pPr` (a section break)
is read onto the paragraph, `word/settings.xml`, `docProps/core.xml` and
`docProps/custom.xml` are read back, and values that the writer emits into
attributes are re-escaped so a round trip cannot produce malformed XML.

What is still dropped or canonicalised: tables inside `comments.xml` /
`footnotes.xml`, and properties whose model has no field (`tblCaption`,
`tblDescription`, `tblOverlap`, `hideMark`, and similar). Child and attribute
order is re-emitted canonically, and a false toggle such as
`<w:cantSplit w:val="0"/>` is dropped rather than preserved. Tables written by
this library round-trip byte-identically, including `tblLook`, `gridBefore`/
`gridAfter` and cell `noWrap`/`tcFitText`, which are carried as pass-through
fields.

Pictures keep the format they were created from: the media part is named and
declared from the image's magic bytes (PNG, JPEG, GIF, BMP, TIFF) rather than
always `.png`, and a `Pic` built from bytes without calling `size()` takes its
natural size out of the PNG/JPEG header instead of being written with a zero
extent.

Two model differences worth knowing, both a consequence of the frozen header
shapes rather than of the XML: `Pic::name()`/`description()` are carried but not
serialized (docx-rs hardcodes `pic:cNvPr id="0" name=""`), and `Pic::rotation()`
takes the already-multiplied value in 1/60000 degree rather than whole degrees.

## License

MIT, the same license as `docx-rs`. See [LICENSE](LICENSE); the original crate's
copyright notice is retained there.

## Acknowledgements

This is a derived work of [`bokuweb/docx-rs`](https://github.com/bokuweb/docx-rs).
The document model, the serialization order and the test expectations come from
that project.
