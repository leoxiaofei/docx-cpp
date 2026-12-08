# docx-cpp

[![ci](https://github.com/leoxiaofei/docx-cpp/actions/workflows/ci.yml/badge.svg)](https://github.com/leoxiaofei/docx-cpp/actions/workflows/ci.yml)

[English](README.md) | **简体中文**

对 Rust crate [`docx-rs`](https://github.com/bokuweb/docx-rs)（*“一个 .docx 文件写入器”*）的
**C++14** 重新实现：接口紧密遵循 Rust 版本，输出则力求对它发出的 XML 部分做到
**逐字节一致**。

```cpp
#include "docx/docx.h"

int main() {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("Hello, World!")));
  builder.pack("hello.docx");
}
```

Rust 原版作为子模块内置在 `third_party/docx-rs` 下，因此这份移植始终可以对照它所源自的源码
进行审阅。

---

## 动机

`docx-rs` 是一个小巧、依赖轻量、速度快的 `.docx` 写入器。把它移植到 C++14，可以让 C++ 项目
获得同样顺手的开发体验——一个具备值语义、无需写时复制即可组合的 builder API——而不必引入
一整套办公套件或体积达数 MB 的 XML 栈。

按优先级排列的目标：

1. **API 一致性。** 类型与方法镜像 Rust 版本（`Docx`、`Document`、
   `Paragraph`、`Run`、`Table`、`TableRow`、`TableCell`、`Style`、`Styles`、
   `Numbering`、`Numberings`、`Section`、`Header`、`Footer`……）。
2. **输出一致性。** 转义在构造时完成，序列化严格遵循 Rust 的元素顺序，因此生成的 XML
   与之一致。
3. **速度。** 热路径中除了每个节点一次 `build_to` 调用之外没有任何虚函数分派，没有中间
   字符串，压缩通过 miniz 完成。参见[性能](#performance)。
4. **可移植性。** C++14，写入路径中不使用异常，不使用 RTTI，可在 Windows、Linux 和
   macOS 上用 MSVC / GCC / Clang 构建。

## 依赖

所有第三方代码都以 **git 子模块** 的形式内置：

| 子模块 | 用途 | 许可证 |
| --- | --- | --- |
| [`richgel999/miniz`](https://github.com/richgel999/miniz) | DEFLATE 与 ZIP 容器。单一包，用 C 编写，在写入路径上比 zlib 更快，没有传递依赖。 | MIT |
| [`zeux/pugixml`](https://github.com/zeux/pugixml) | 供读取器使用的 XML 解析。同体量下最快的 DOM 解析器，API 极其稳定。 | MIT |
| [`doctest/doctest`](https://github.com/doctest/doctest) | 单元测试。编译速度最快的测试框架。 | MIT |
| [`bokuweb/docx-rs`](https://github.com/bokuweb/docx-rs) | 参考实现：输出结果的权威来源，也是基准测试的基线。 | MIT |

```bash
git clone --recurse-submodules git@github.com:leoxiaofei/docx-cpp.git
```

## 构建

```bash
cmake -S . -B build -DCMAKE_BUILD_TYPE=Release
cmake --build build --parallel
ctest --test-dir build --output-on-failure
```

选项：

| 选项 | 默认值 | 含义 |
| --- | --- | --- |
| `DOCX_BUILD_TESTS` | `ON` | 构建 `docx_tests`（doctest） |
| `DOCX_BUILD_BENCH` | `ON` | 构建 `docx_bench` |
| `DOCX_BUILD_EXAMPLES` | `ON` | 构建示例程序 |
| `DOCX_WARN_AS_ERROR` | `OFF` | 为库启用 `-Werror` / `/WX` |

在另一个 CMake 项目中引入它：

```cmake
add_subdirectory(third_party/docx-cpp)
target_link_libraries(your_app PRIVATE docx::docx)
```

## 用法

### 文本与格式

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

### 段落布局

```cpp
docx::Paragraph p;
p.align(docx::AlignmentType::Center);
p.line_spacing(docx::LineSpacing().before(120).after(120).line(276));
p.indent(docx::Indent(720, docx::SpecialIndentType{docx::SpecialIndentType::Kind::FirstLine, 360}));
p.style("Heading1");
```

### 表格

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

### 页眉、页脚与节

```cpp
docx::Header header;
header.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("title")));
builder.header(header);

builder.page_size(11906, 16838)          // A4, twips
       .page_margin(docx::PageMargin(1985, 1701, 1701, 1701, 851, 992, 0));
```

### 图片

```cpp
docx::Pic pic("rIdImage1", png_bytes);   // the id becomes the a:blip r:embed target
pic.size(9525, 9525).name("logo");       // size in EMU (9525 = 1 px at 96 dpi)

docx::Paragraph p;
p.add_run(docx::Run().add_text("see: "));
p.add_run(docx::Run().add_image(pic));
builder.add_paragraph(p);
```

`Docx::build()` 会遍历模型，把每张图片注册为 `word/media/imageN.png` 部件，并发出与之匹配的
`document.xml.rels` 关系，因此该引用永远不会悬空。PNG 是 docx-rs 支持的格式；字节按给定内容
原样存储。

### 超链接

```cpp
docx::Hyperlink link("https://example.com");   // HyperlinkType::External by default
link.add_run(docx::Run().add_text("example"));
docx::Paragraph p;
p.add_hyperlink(link);
```

外部链接在包中会得到一条 `relationships/hyperlink` 条目，并带有 `TargetMode="External"`，
页眉或页脚内部的链接同样如此。

### 批注与脚注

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

### 读取

```cpp
#include "docx/reader.h"

docx::Docx doc = docx::read_docx("in.docx");
doc.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("appended")));
doc.pack("out.docx");
```

读取器重建出来的正是写入器所产生的同一种 builder 类型，因此文档可以被打开、修改并写回。它会
解析整个包（`[Content_Types]`、`_rels`、`word/document.xml`、`styles.xml`、`numbering.xml`、
`comments.xml`、`footnotes.xml`、每一个页眉/页脚部件及其 rels），并映射段落、run 与格式、
样式与文档默认值、编号、表格、超链接（通过 rels 解析 `r:id`）、内联图片（字节从
`word/media/` 中取回）、批注区间以及脚注引用。

对 docx-rs 随附的 71 个 `.docx` 测试样本做往返处理，其中 68 个可以**逐字节稳定**地重建——
一个样本被读取、重建、再次读取、再次重建，两次重建的结果必须完全相同。被拒绝的 3 个样本把
其主部件放在 `word/document2.xml` 下，而这并非该读取器所接受的布局。

## API 对照

这份移植保留了 Rust 的命名；只有调用约定发生变化，因为 C++ 没有会消耗 `self` 的方法。

| Rust | C++ |
| --- | --- |
| `Docx::new()` | `docx::Docx{}` |
| `docx.add_paragraph(p)`（接收 `mut self`，返回 `Docx`） | `docx.add_paragraph(p)`（返回 `Docx&`，原地修改） |
| `Run::new().add_text("x")` | `docx::Run{}.add_text("x")` |
| `Option<T>` | `docx::Maybe<T>`（`.has()`、`.get()`、`.value_or()`） |
| `Text::new(s)`（立即转义） | `docx::Text(s)`（立即转义） |
| `Result<T, E>` | 异常：`docx::ZipError`、`docx::ReadDocxError` |
| `BuildXML::build()` | `BuildXML::build()`（非虚函数，字节相同） |
| `xml::writer::EventWriter` | `docx::xml::EventWriter` |

两处有意为之的差异：

* **链式调用是原地修改。** Rust 的 `fn add_paragraph(mut self) -> Docx` 返回一个新值；C++
  方法返回 `*this`。链式写法读起来仍然一样（`Docx{}.add_paragraph(p).pack("a.docx")`），
  但左值不会被移出，这既符合惯用法，也避免了意外的拷贝。
* **`pack()` 接收的是路径**，而不是 `Write + Seek`。`pack_to_string()` 返回归档字节，供
  内存内使用，而 `XMLDocx::pack_to(ZipWriter&)` 是更底层的挂钩。

## 输出一致性

转义规则与元素顺序取自 Rust 源码，而不是取自 OOXML 规范，因为目标是匹配 `docx-rs`，而
该 crate 在少数几处有意偏离了 schema。移植版本保留了其中值得注意的几处：

* `<w:numPr>` 在 `w:ilvl` **之前**发出 `w:numId`（schema 中的顺序相反）。
* `w:rFonts` 把复杂文本主题槽拼作 `w:cstheme`，而不是 `w:csTheme`。
* `word/styles.xml` **没有** `<?xml …?>` 声明，而 `word/numbering.xml` 有。
* 当用户未添加任何样式时，`Styles::build_to` 会注入一个 `Normal` 段落样式。
* `Run::add_text` 剥离 `\n`；`Text` 把 `\n` 转义为 `&#xA;` 并丢弃 `\r`。
* 段落带有 `w14:paraId`：单独构建的 `Paragraph` 使用 `12345678`，
  `Document`/`Docx` 会为每个部件内的段落分配新的 id，保证其唯一。

单元测试断言的字面 XML 字符串与上游 Rust 测试相同，因此上述任何一项出现回归都会表现为
断言失败。

## 性能

`bench/write_bench.cpp` 运行与上游 criterion 基准（`docx-core/benches/write_docx.rs`）相同的
工作负载：一个 **200 个段落 × 5 个 run** 的模板，在 N 次迭代上测量，报告中位数。
`bench/rust` 是针对 Rust crate 构建的同一套测试装置。

运行两者并比较：

```powershell
pwsh tools/run_benchmarks.ps1
```

在 Intel Core Ultra 7 265K 上测量（Windows，MSVC `/O2` 对比 `cargo --release`），200 次迭代，
取三次交替运行的中位数——完整方法学见 [`bench/RESULTS.md`](bench/RESULTS.md)：

| 基准项 | C++ | Rust | C++ / Rust |
| --- | ---: | ---: | ---: |
| 构造模型 | 0.557 ms | 0.717 ms | **0.78×** |
| `build`（序列化） | 0.214 ms | 0.432 ms | **0.50×** |
| `pack`（deflate 压缩） | 0.405 ms | 0.351 ms | 1.15× |
| `build` + `pack` | 0.687 ms | 0.824 ms | **0.83×** |

序列化大约快 2 倍，模型构造大约快 22%，因为写入器把内容追加进单个预留缓冲区，`Maybe<T>`
只在被设置时才构造其值，文档子节点采用引用计数，使 vector 增长保持低开销。压缩则大约慢
15%：双方使用的都是 miniz 的派生实现，而 Rust 后端每字节更快——在选用 miniz 的 deflate
level 4 取代 `zip` crate 的默认值之后，这一差距才缩小到当前水平。真正关键的路径——构造一次、
序列化、写出——比原版更快。

## 测试

```bash
ctest --test-dir build -V
```

`tests/` 基于 doctest，每个模块一个文件（`run_test.cpp`、`paragraph_test.cpp`、
`table_test.cpp`、`styles_test.cpp`、`numbering_test.cpp`、`package_parts_test.cpp`、
`drawing_test.cpp`、`docx_test.cpp`、`reader_test.cpp`，外加 `kitchen_sink_test.cpp`，后者用
所有受支持的特性构建一个文档，并检查它读回后保持不变）。该测试套件覆盖约 270 个用例 /
约 640 条断言；写入器测试断言的字面 XML 字符串与上游 Rust 测试相同，读取器测试则是经由包
完成的往返处理。

CI 在 Linux（gcc 和 clang）、macOS（clang）和 Windows（MSVC）上运行构建与测试套件，生成示例
文档并用 python-docx 校验它们，还会构建 Rust 参考基准——参见 [`.github/workflows/ci.yml`](.github/workflows/ci.yml)。

### 内容保真度

字节稳定性（读取、写出、再次读取）证明读取器是幂等的；它并不能证明一次保存保留了文档中原有
的内容。`tools/fixture_audit.py` 衡量的是另一件事：它对每个样本运行 `docx_roundtrip`，检查
每个特性标记（表格、图片、域、修订……）是否仍存在于重建后的包中。

```bash
cmake --build build --target docx_roundtrip
python3 tools/fixture_audit.py --fixtures third_party/docx-rs/fixtures \
    --roundtrip build/tools/docx_roundtrip
```

丢失项会与 [`tools/fixture_baseline.json`](tools/fixture_baseline.json) 比对，该文件记录了
路线图中尚未修复的丢失项以及每一项的原因；出现新的丢失就会导致 CI 失败。降低其中的数字，
正是展示一项保真度修复的方式。

读取器还额外针对 docx-rs 随附的 71 个 `.docx` 测试样本进行了演练：68 个在两次往返中逐字节
稳定地重建，被拒绝的 3 个把其主部件放在 `word/document2.xml` 下。

## 已知限制

这份移植覆盖下面列出的 `docx-rs` 部分；其余部分是你能够看得见的缺口，而不是静默产生的
错误 XML。

**写入**——文本/run 与 run 格式，段落布局（对齐、缩进、行距、制表位、样式、编号引用），
节属性（页面尺寸/页边距/方向、首页、分栏、文档网格），表格（行、单元格、宽度、边框、边距、
合并、底纹），样式定义（包括表格样式），编号（抽象编号、级别、覆盖），页眉和页脚，书签，
超链接，内联图片和浮动图片（可在正文任意位置，包括表格单元格和内容控件内部），批注，脚注，修订（`w:ins`/`w:del` 及其 id、作者和日期），
块级内容控件（`w:sdt` 及其 alias、tag、id 和 lock），域（复杂的 `fldChar` 序列与 `fldSimple`，
及其指令和缓存结果），以及核心/应用/自定义文档属性。

**读取**——同一集合，外加重新连接超链接和图片所需的包关系。

尚未移植：自定义 XML 项，图表（其*部件*会原样带过——见下文——但图表模型本身不会被读取），
页眉或页脚中的内容控件（`Header`/`Footer` 模型只承载段落和表格，因此控件外壳在那里没有位置，
尽管其内容会被保留），以及位于段落属性而非内容之上的修订标记（`<w:numPr><w:ins/></w:numPr>`
标记的是一个被插入的段落标记；它在模型中没有对应物）。

文本框、形状和旧式 VML 遵循一条“无法建模就原样保留”的规则：DrawingML 文本框或形状会被逐字
捕获并原样重新发出，VML 的 `v:imagedata` 会变成普通图片，从而让图片及其媒体部件得以保留，
而 `mc:AlternateContent` 从其 `mc:Choice` 分支读取——`mc:Fallback` 是同一内容的旧式形式，
两者都读会让所有内容被绘制两次。本库未建模的部件——`word/charts/`、`word/embeddings/`、
`word/diagrams/`——会连同指向它们的关系一起逐字节带过，因此图表或嵌入对象仍能打开（只是其
几何信息对该模型而言不可读）。

具体到读取侧，表格由 `tblPr` / `trPr` / `tcPr` 重建（样式、宽度、对齐、布局、边框、边距、
缩进、位置、`gridSpan`、`vMerge`、`vAlign`、`textDirection`、底纹、行高、`cantSplit`、
`tblHeader`），其中的段落按正文内容解析，**嵌套表格**则作为有序的单元格子节点保留。块包装器
（`w:sdt`/`w:sdtContent`、`w:ins`、`w:moveTo`、`w:customXml`）会被深入遍历；`w:del`/`w:moveFrom`
只在模型能够表示它们的地方才会被深入遍历：在段落内部，`<w:ins>`/`<w:del>` 会变成一条修订
（保留 id、作者和日期，删除的文本使用 `w:delText`），而包裹整个段落的块级 `<w:del>` 仍然会被
跳过，因为把被移除的内容当作活动文本重新发出，比直接丢弃更糟。`w:pPr` 内部的 `sectPr`
（一个分节符）会被读取到该段落上，`word/settings.xml`、`docProps/core.xml` 和
`docProps/custom.xml` 会被读回，写入器输出到属性中的值会被重新转义，因此一次往返不会产生
格式错误的 XML。

仍会被丢弃或规范化的内容：`comments.xml` / `footnotes.xml` 中的表格，以及模型中没有对应字段的
属性（`tblCaption`、`tblDescription`、`tblOverlap`、`hideMark` 及类似者）。子节点与属性的顺序
会按规范顺序重新发出，而诸如 `<w:cantSplit w:val="0"/>` 这样的假开关会被丢弃而不是保留。本库
写出的表格可以逐字节一致地往返，包括 `tblLook`、`gridBefore`/`gridAfter` 以及单元格的
`noWrap`/`tcFitText`，它们都作为直通字段携带。

图片会保留它被创建时的格式：媒体部件的命名与声明取自图片的魔数字节（PNG、JPEG、GIF、BMP、TIFF），
而不是一律写成 `.png`；由字节构造、未调用 `size()` 的 `Pic` 会从 PNG/JPEG 头部取出自然尺寸，
而不会以零尺寸输出。

有两处值得了解的模型差异，二者都源于被冻结的头文件接口形态，而不是 XML 本身：
`Pic::name()`/`description()` 会被携带但不参与序列化（docx-rs 硬编码为 `pic:cNvPr id="0" name=""`），
`Pic::rotation()` 接收的是以 1/60000 度为单位、已经乘好的值，而不是整度数。

## 许可证

MIT，与 `docx-rs` 相同的许可证。参见 [LICENSE](LICENSE)；原始 crate 的版权声明保留在那里。

## 致谢

本项目是 [`bokuweb/docx-rs`](https://github.com/bokuweb/docx-rs) 的衍生作品。文档模型、
序列化顺序以及测试预期都来自那个项目。
