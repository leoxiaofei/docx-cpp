// Tests for the numbering part, ported from docx-rs.
//
// Every expected string below is copied verbatim from the Rust `#[cfg(test)]`
// blocks of:
//   docx-core/src/documents/elements/level.rs              (test_level, ...)
//   docx-core/src/documents/elements/level_override.rs     (test_level_override,
//                                                           test_override_with_lvl)
//   docx-core/src/documents/elements/numbering.rs          (test_numbering,
//                                                           test_numbering_override)
//   docx-core/src/documents/elements/abstract_numbering.rs (test_numbering)
//   docx-core/src/documents/numberings.rs                  (test_numberings_default,
//                                                           custom_*_replaces_default)
//
// The Rust level-indent-with-chars test cannot be ported yet: the C++ `Level`
// contract has no `hanging_chars()`, so `<w:hangingChars>` cannot be produced.
//
// The doctest main() lives in run_test.cpp; this file only registers cases.
#include "doctest.h"

#include <string>

#include "docx/numbering.h"

using docx::AbstractNumbering;
using docx::AlignmentType;
using docx::Level;
using docx::LevelOverride;
using docx::LevelSuffixType;
using docx::Numbering;
using docx::Numberings;

namespace {

// `BuildXML::build()` for the child nodes: in this port only the top-level
// parts derive from BuildXML (`Level`, `Numbering`, ... just expose
// `build_to`), while docx-rs implements the trait for every element.
template <class Node>
std::string build_of(const Node& node) {
  docx::xml::EventWriter writer;
  node.build_to(writer);
  return writer.into_inner();
}

// `Level::new(ilvl, Start::new(1), NumberFormat::new("decimal"),
//            LevelText::new("%4."), LevelJc::new("left"))` in docx-rs; the C++
// port builds the same level through the fluent setters.
Level make_level(std::size_t ilvl) {
  Level level(ilvl);
  level.start(1).format("decimal").text("%4.").justification(AlignmentType::Left);
  return level;
}

}  // namespace

// docx-rs `level.rs::test_level`.
TEST_CASE("numbering: level") {
  const Level level = make_level(1);
  CHECK_EQ(build_of(level),
           R"XML(<w:lvl w:ilvl="1"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%4." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /></w:pPr><w:rPr /></w:lvl>)XML");
}

// docx-rs `level.rs::test_level_indent`:
// `.indent(Some(320), Some(SpecialIndentType::Hanging(200)), None, None)`.
TEST_CASE("numbering: level with indent") {
  Level level = make_level(1);
  level.indent(320, docx::SpecialIndentType{docx::SpecialIndentType::Kind::Hanging, 200});
  CHECK_EQ(build_of(level),
           R"XML(<w:lvl w:ilvl="1"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%4." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="320" w:right="0" w:hanging="200" /></w:pPr><w:rPr /></w:lvl>)XML");
}

// docx-rs `level.rs::test_level_with_suff` (only non-`tab` suffixes serialize).
TEST_CASE("numbering: level with suffix") {
  Level level = make_level(1);
  level.suffix(LevelSuffixType::Space);
  CHECK_EQ(build_of(level),
           R"XML(<w:lvl w:ilvl="1"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%4." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /></w:pPr><w:rPr /><w:suff w:val="space" /></w:lvl>)XML");
}

// docx-rs `level.rs::test_level_with_pstyle`.
TEST_CASE("numbering: level with paragraph style") {
  Level level = make_level(1);
  level.paragraph_style("a-style");
  CHECK_EQ(build_of(level),
           R"XML(<w:lvl w:ilvl="1"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%4." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /></w:pPr><w:rPr /><w:pStyle w:val="a-style" /></w:lvl>)XML");
}

// docx-rs `level.rs` has no test for `level_restart`; position and format are
// pinned here (`<w:lvlRestart>` sits right after `<w:pStyle>`).
TEST_CASE("numbering: level restart") {
  Level level = make_level(1);
  level.level_restart(2);
  CHECK_EQ(build_of(level),
           R"XML(<w:lvl w:ilvl="1"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%4." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /></w:pPr><w:rPr /><w:lvlRestart w:val="2" /></w:lvl>)XML");
}

// docx-rs `level_override.rs::test_level_override`.
TEST_CASE("numbering: level override") {
  LevelOverride c(1);
  c.start_override(2);
  CHECK_EQ(build_of(c),
           R"XML(<w:lvlOverride w:ilvl="1"><w:startOverride w:val="2" /></w:lvlOverride>)XML");
}

// docx-rs `level_override.rs::test_override_with_lvl`: the replacement `<w:lvl>`
// comes before `<w:startOverride>` (which is absent here).
TEST_CASE("numbering: level override with level") {
  LevelOverride c(1);
  c.level(make_level(1));
  CHECK_EQ(build_of(c),
           R"XML(<w:lvlOverride w:ilvl="1"><w:lvl w:ilvl="1"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%4." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /></w:pPr><w:rPr /></w:lvl></w:lvlOverride>)XML");
}

// docx-rs `numbering.rs::test_numbering`.
TEST_CASE("numbering: numbering") {
  Numbering c(0, 2);
  CHECK_EQ(build_of(c),
           R"XML(<w:num w:numId="0"><w:abstractNumId w:val="2" /></w:num>)XML");
}

// docx-rs `numbering.rs::test_numbering_override`.
TEST_CASE("numbering: numbering with overrides") {
  Numbering c(0, 2);
  LevelOverride o0(0);
  o0.start_override(1);
  LevelOverride o1(1);
  o1.start_override(1);
  c.add_level_override(o0).add_level_override(o1);
  CHECK_EQ(build_of(c),
           R"XML(<w:num w:numId="0"><w:abstractNumId w:val="2" /><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1" /></w:lvlOverride><w:lvlOverride w:ilvl="1"><w:startOverride w:val="1" /></w:lvlOverride></w:num>)XML");
}

// docx-rs `abstract_numbering.rs::test_numbering`.
TEST_CASE("numbering: abstract numbering") {
  AbstractNumbering c(0);
  c.add_level(make_level(1));
  CHECK_EQ(build_of(c),
           R"XML(<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="1"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%4." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /></w:pPr><w:rPr /></w:lvl></w:abstractNum>)XML");
}

// docx-rs has no `multi_level_type` test; pinned here because
// `<w:multiLevelType>` is written before the levels.
TEST_CASE("numbering: abstract numbering multi level type") {
  AbstractNumbering c(3);
  c.multi_level_type("hybridMultilevel").add_level(make_level(1));
  CHECK_EQ(build_of(c),
           R"XML(<w:abstractNum w:abstractNumId="3"><w:multiLevelType w:val="hybridMultilevel" /><w:lvl w:ilvl="1"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%4." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /></w:pPr><w:rPr /></w:lvl></w:abstractNum>)XML");
}

// docx-rs `numberings.rs::test_numberings_default`: the built-in abstract
// numbering (id 1, nine levels) and the built-in numbering instance (id 1) are
// injected when the caller supplies none.
TEST_CASE("numbering: numberings default") {
  Numberings c;
  CHECK_EQ(build_of(c), R"XML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%1." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="420" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="(%2)" /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="840" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="2"><w:start w:val="1" /><w:numFmt w:val="decimalEnclosedCircle" /><w:lvlText w:val="%3" /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="1260" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="3"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%4." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="1680" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="4"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="(%5)" /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="2100" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="5"><w:start w:val="1" /><w:numFmt w:val="decimalEnclosedCircle" /><w:lvlText w:val="%6" /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="2520" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="6"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%7." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="2940" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="7"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="(%8)" /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="3360" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="8"><w:start w:val="1" /><w:numFmt w:val="decimalEnclosedCircle" /><w:lvlText w:val="%9" /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="3780" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1" /></w:num></w:numbering>)XML");
}

// docx-rs `numberings.rs::test_numberings_custom_abstract_numbering_replaces_default`:
// a caller supplied abstract numbering with id 1 suppresses the built-in one,
// but the built-in `<w:num w:numId="1">` is still emitted.
TEST_CASE("numbering: custom abstract numbering replaces default") {
  AbstractNumbering abstract_num(1);
  abstract_num.add_level(make_level(1));
  Numberings c;
  c.add_abstract_numbering(abstract_num);
  CHECK_EQ(build_of(c), R"XML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="1"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%4." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /></w:pPr><w:rPr /></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1" /></w:num></w:numbering>)XML");
}

// docx-rs `numberings.rs::test_numberings_custom_numbering_replaces_default`:
// a caller supplied numbering with id 1 suppresses the built-in
// `<w:num w:numId="1">`, while the built-in abstract numbering stays.
TEST_CASE("numbering: custom numbering replaces default") {
  AbstractNumbering abstract_num(2);
  abstract_num.add_level(make_level(1));
  Numberings c;
  c.add_abstract_numbering(abstract_num);
  Numbering num(1, 2);
  c.add_numbering(num);
  CHECK_EQ(build_of(c), R"XML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%1." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="420" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="(%2)" /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="840" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="2"><w:start w:val="1" /><w:numFmt w:val="decimalEnclosedCircle" /><w:lvlText w:val="%3" /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="1260" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="3"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%4." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="1680" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="4"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="(%5)" /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="2100" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="5"><w:start w:val="1" /><w:numFmt w:val="decimalEnclosedCircle" /><w:lvlText w:val="%6" /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="2520" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="6"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%7." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="2940" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="7"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="(%8)" /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="3360" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl><w:lvl w:ilvl="8"><w:start w:val="1" /><w:numFmt w:val="decimalEnclosedCircle" /><w:lvlText w:val="%9" /><w:lvlJc w:val="left" /><w:pPr><w:rPr /><w:ind w:left="3780" w:right="0" w:hanging="420" /></w:pPr><w:rPr /></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="1"><w:start w:val="1" /><w:numFmt w:val="decimal" /><w:lvlText w:val="%4." /><w:lvlJc w:val="left" /><w:pPr><w:rPr /></w:pPr><w:rPr /></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="2" /></w:num></w:numbering>)XML");
}

// The numbering part *does* carry an XML declaration (docx-rs
// `numberings.rs` calls `declaration(Some(true))`), unlike `<w:styles>`.
TEST_CASE("numbering: numbering part has an xml declaration") {
  Numberings c;
  const std::string xml = build_of(c);
  const std::string prefix =
      R"XML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering )XML";
  CHECK_EQ(xml.compare(0, prefix.size(), prefix), 0);
}

// `BuildXML::build()` (the convenience wrapper used by the Rust tests) must
// agree with `build_to`.
TEST_CASE("numbering: BuildXML::build matches build_to") {
  Numberings c;
  CHECK_EQ(c.build(), build_of(c));
}

TEST_CASE("numbering: level text and format are escaped") {
  Level level(0);
  level.format("decimal\"x").text("%1.&x");
  const std::string xml = build_of(level);
  CHECK(xml.find("w:val=\"decimal&quot;x\"") != std::string::npos);
  CHECK(xml.find("w:val=\"%1.&amp;x\"") != std::string::npos);
  CHECK(xml.find("&amp;amp;") == std::string::npos);
}