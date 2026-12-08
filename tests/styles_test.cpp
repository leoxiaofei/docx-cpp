// Tests for the styles part, ported from docx-rs.
//
// Every expected string below is copied verbatim from the Rust `#[cfg(test)]`
// blocks of:
//   docx-core/src/documents/elements/style.rs                  (test_build, ...)
//   docx-core/src/documents/elements/doc_defaults.rs           (test_build)
//   docx-core/src/documents/elements/run_property_default.rs   (test_build)
//   docx-core/src/documents/elements/paragraph_property_default.rs (test_build)
//   docx-core/src/documents/elements/based_on.rs / next.rs / q_format.rs
//   docx-core/src/documents/styles.rs                          (test_style, ...)
//
// `BasedOn`, `Next`, `Link`, `QFormat` and `Name` are private children of
// `Style` in this port (they are not part of the public header contract), so
// their Rust tests are asserted through the enclosing `<w:style>` element.
//
// The doctest main() lives in run_test.cpp; this file only registers cases.
#include "doctest.h"

#include <string>

#include "docx/styles.h"

using docx::DocDefaults;
using docx::ParagraphPropertyDefault;
using docx::RunPropertyDefault;
using docx::Style;
using docx::Styles;
using docx::StyleType;

namespace {

// `BuildXML::build()` for the child nodes: in this port only the top-level
// parts derive from BuildXML (`Style`, `DocDefaults`, ... just expose
// `build_to`), while docx-rs implements the trait for every element.
template <class Node>
std::string build_of(const Node& node) {
  docx::xml::EventWriter writer;
  node.build_to(writer);
  return writer.into_inner();
}

// The five namespace attributes of `<w:styles>`, identical to docx-rs
// `XMLBuilder::open_styles`.
const char kStylesOpen[] =
    R"XML(<w:styles xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15">)XML";

}  // namespace

// docx-rs `style.rs::test_build`.
TEST_CASE("styles: style build") {
  Style c(std::string("Heading"), StyleType::Paragraph);
  c.name("Heading1");
  CHECK_EQ(build_of(c),
           R"XML(<w:style w:type="paragraph" w:styleId="Heading"><w:name w:val="Heading1" /><w:rPr /><w:pPr><w:rPr /></w:pPr><w:qFormat /></w:style>)XML");
}

// docx-rs `style.rs::test_build_default_style` (the Rust test only checks the
// start tag).
TEST_CASE("styles: default style carries w:default=1") {
  Style c(std::string("TableNormal"), StyleType::Table);
  c.default_style().name("Normal Table");
  const std::string xml = build_of(c);
  const std::string prefix =
      R"XML(<w:style w:type="table" w:styleId="TableNormal" w:default="1">)XML";
  CHECK_EQ(xml.compare(0, prefix.size(), prefix), 0);
}

// docx-rs `style.rs::test_build_with_visibility_flags`.
TEST_CASE("styles: visibility flags") {
  Style c(std::string("MyStyle"), StyleType::Paragraph);
  c.name("My Style").q_format(false).ui_priority(99).semi_hidden().unhide_when_used();
  CHECK_EQ(build_of(c),
           R"XML(<w:style w:type="paragraph" w:styleId="MyStyle"><w:name w:val="My Style" /><w:rPr /><w:pPr><w:rPr /></w:pPr><w:uiPriority w:val="99" /><w:semiHidden /><w:unhideWhenUsed /></w:style>)XML");
}

// docx-rs `doc_defaults.rs::test_build`.
TEST_CASE("styles: doc defaults build") {
  DocDefaults c;
  CHECK_EQ(build_of(c),
           R"XML(<w:docDefaults><w:rPrDefault><w:rPr /></w:rPrDefault><w:pPrDefault><w:pPr><w:rPr /></w:pPr></w:pPrDefault></w:docDefaults>)XML");
}

// docx-rs `run_property_default.rs::test_build`.
TEST_CASE("styles: run property default build") {
  RunPropertyDefault c;
  CHECK_EQ(build_of(c), R"XML(<w:rPrDefault><w:rPr /></w:rPrDefault>)XML");
}

// docx-rs `paragraph_property_default.rs::test_build`.
TEST_CASE("styles: paragraph property default build") {
  ParagraphPropertyDefault c;
  CHECK_EQ(build_of(c), R"XML(<w:pPrDefault><w:pPr><w:rPr /></w:pPr></w:pPrDefault>)XML");
}

// docx-rs `based_on.rs::test_build` (`<w:basedOn w:val="Normal" />`), plus the
// fact that docx-rs writes w:basedOn *last* inside `<w:style>`.
TEST_CASE("styles: based_on is written last") {
  Style c(std::string("Base"), StyleType::Paragraph);
  c.based_on("Normal");
  CHECK_EQ(build_of(c),
           R"XML(<w:style w:type="paragraph" w:styleId="Base"><w:name w:val="" /><w:rPr /><w:pPr><w:rPr /></w:pPr><w:qFormat /><w:basedOn w:val="Normal" /></w:style>)XML");
}

// docx-rs `next.rs::test_next` (`<w:next w:val="Normal" />`). `w:next` is
// written before `w:qFormat`, unlike `w:basedOn`.
TEST_CASE("styles: next is written before qFormat") {
  Style c(std::string("Next"), StyleType::Paragraph);
  c.next("Normal");
  CHECK_EQ(build_of(c),
           R"XML(<w:style w:type="paragraph" w:styleId="Next"><w:name w:val="" /><w:rPr /><w:pPr><w:rPr /></w:pPr><w:next w:val="Normal" /><w:qFormat /></w:style>)XML");
}

// docx-rs `link.rs` has no test of its own; this pins the same position rule as
// `w:next` and the escape-on-construction of `Link::new`.
TEST_CASE("styles: link is written before qFormat") {
  Style c(std::string("Linked"), StyleType::Paragraph);
  c.link("LinkedChar");
  CHECK_EQ(build_of(c),
           R"XML(<w:style w:type="paragraph" w:styleId="Linked"><w:name w:val="" /><w:rPr /><w:pPr><w:rPr /></w:pPr><w:link w:val="LinkedChar" /><w:qFormat /></w:style>)XML");
}

// docx-rs `q_format.rs::test_q_format` (`<w:qFormat />`): qFormat is on by
// default and disappears with `q_format(false)` (covered above).
TEST_CASE("styles: qFormat is emitted by default") {
  Style c(std::string("Q"), StyleType::Paragraph);
  CHECK_EQ(build_of(c),
           R"XML(<w:style w:type="paragraph" w:styleId="Q"><w:name w:val="" /><w:rPr /><w:pPr><w:rPr /></w:pPr><w:qFormat /></w:style>)XML");
}

// Not a ported Rust test: documents the escape-on-construction contract
// (`Style::new` escapes the id, `Name::new` escapes the name).
TEST_CASE("styles: values are escaped at construction time") {
  Style c(std::string("a&b"), StyleType::Paragraph);
  c.name("A & B");
  CHECK_EQ(build_of(c),
           R"XML(<w:style w:type="paragraph" w:styleId="a&amp;b"><w:name w:val="A &amp; B" /><w:rPr /><w:pPr><w:rPr /></w:pPr><w:qFormat /></w:style>)XML");
}

// docx-rs `styles.rs::test_style`: `<w:docDefaults>` first, then the injected
// `Normal` style, then the user styles.
TEST_CASE("styles: styles part") {
  Styles c;
  Style title(std::string("Title"), StyleType::Paragraph);
  title.name("TitleName");
  c.add_style(title);
  CHECK_EQ(build_of(c),
           R"XML(<w:styles xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15"><w:docDefaults><w:rPrDefault><w:rPr /></w:rPrDefault><w:pPrDefault><w:pPr><w:rPr /></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal" /><w:rPr /><w:pPr><w:rPr /></w:pPr><w:qFormat /></w:style><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="TitleName" /><w:rPr /><w:pPr><w:rPr /></w:pPr><w:qFormat /></w:style></w:styles>)XML");
}

// docx-rs `styles.rs::test_styles_custom_normal_style_replaces_default`: a user
// supplied `Normal` style suppresses the injected one.
TEST_CASE("styles: custom normal style replaces the default") {
  Styles c;
  Style custom_normal(std::string("Normal"), StyleType::Paragraph);
  custom_normal.name("Custom Normal");
  c.add_style(custom_normal);
  CHECK_EQ(build_of(c),
           R"XML(<w:styles xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15"><w:docDefaults><w:rPrDefault><w:rPr /></w:rPrDefault><w:pPrDefault><w:pPr><w:rPr /></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Custom Normal" /><w:rPr /><w:pPr><w:rPr /></w:pPr><w:qFormat /></w:style></w:styles>)XML");
}

// Not a ported Rust test: `Styles::default_style` (a C++-only hook) replaces
// the injected `Normal` style.
TEST_CASE("styles: default_style overrides the injected normal style") {
  Styles c;
  Style normal(std::string("Normal"), StyleType::Paragraph);
  normal.name("Custom Normal");
  c.default_style(normal);
  CHECK_EQ(build_of(c),
           R"XML(<w:styles xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15"><w:docDefaults><w:rPrDefault><w:rPr /></w:rPrDefault><w:pPrDefault><w:pPr><w:rPr /></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Custom Normal" /><w:rPr /><w:pPr><w:rPr /></w:pPr><w:qFormat /></w:style></w:styles>)XML");
}

// The styles part has no XML declaration: docx-rs `styles.rs` calls
// `open_styles()` directly, so word/styles.xml starts with `<w:styles`.
// (word/numbering.xml, by contrast, does carry one.) Pinned here so nobody
// "fixes" it later.
TEST_CASE("styles: styles part has no xml declaration") {
  Styles c;
  const std::string xml = build_of(c);
  CHECK_EQ(xml.compare(0, sizeof(kStylesOpen) - 1, kStylesOpen), 0);
  CHECK(xml.find("<?xml") == std::string::npos);
}

// `BuildXML::build()` (the convenience wrapper used by the Rust tests) must
// agree with `build_to`.
TEST_CASE("styles: BuildXML::build matches build_to") {
  Styles c;
  CHECK_EQ(c.build(), build_of(c));
}

TEST_CASE("styles: next style id is escaped") {
  Style style("A", StyleType::Paragraph);
  style.next("B&\"C");
  const std::string xml = build_of(style);
  CHECK(xml.find("<w:next w:val=\"B&amp;&quot;C\" />") != std::string::npos);
  CHECK(xml.find("&amp;amp;") == std::string::npos);
}