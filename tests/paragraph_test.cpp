// Tests for `<w:p>`, `<w:pPr>` and their children.
//
// Every expected string below is copied verbatim from the docx-rs unit tests in
// `documents/elements/{paragraph,paragraph_property,indent,line_spacing,
// numbering_property,hyperlink}.rs`, so the two implementations are held to the
// same bytes. Tests that only exist in JSON form in Rust (serde round-trips) are
// not ported; a few extra cases pin ordering rules the Rust suite leaves
// implicit.
#include <doctest/doctest.h>

#include <string>

#include "docx/paragraph.h"

using namespace docx;

namespace {

template <typename T>
std::string xml_of(const T& node) {
  xml::EventWriter writer;
  node.build_to(writer);
  return writer.into_inner();
}

}  // namespace

// ---------------------------------------------------------------------------
// indent.rs
// ---------------------------------------------------------------------------
TEST_CASE("indent: left only") {
  // Indent::new(Some(20), None, None, None)
  const std::string xml = xml_of(Indent(20));
  CHECK(xml == R"xml(<w:ind w:left="20" w:right="0" />)xml");
}

TEST_CASE("indent: no values at all") {
  const std::string xml = xml_of(Indent());
  CHECK(xml == R"xml(<w:ind w:left="0" w:right="0" />)xml");
}

TEST_CASE("indent: first line") {
  // Indent::new(Some(20), Some(SpecialIndentType::FirstLine(40)), None, None)
  const std::string xml = xml_of(Indent(20, SpecialIndentType::first_line(40)));
  CHECK(xml ==
        R"xml(<w:ind w:left="20" w:right="0" w:firstLine="40" />)xml");
}

TEST_CASE("indent: hanging") {
  // Indent::new(Some(20), Some(SpecialIndentType::Hanging(50)), None, None)
  const std::string xml = xml_of(Indent(20, SpecialIndentType::hanging(50)));
  CHECK(xml == R"xml(<w:ind w:left="20" w:right="0" w:hanging="50" />)xml");
}

TEST_CASE("indent: start chars") {
  // Indent::new(Some(840), None, None, Some(400))
  const std::string xml = xml_of(Indent(840, SpecialIndentType(), 0, 400));
  CHECK(xml == R"xml(<w:ind w:left="840" w:right="0" w:leftChars="400" />)xml");
}

TEST_CASE("indent: all chars with hanging") {
  // Indent::new(Some(840), Some(SpecialIndentType::Hanging(210)), Some(420),
  //            None).start_chars(400).end_chars(200).hanging_chars(100)
  Indent indent(840, SpecialIndentType::hanging(210), 420);
  indent.start_chars(400).end_chars(200).hanging_chars(100);
  const std::string xml = xml_of(indent);
  CHECK(xml ==
        R"xml(<w:ind w:left="840" w:right="420" w:leftChars="400" w:rightChars="200" w:hangingChars="100" w:hanging="210" />)xml");
}

TEST_CASE("indent: first line chars") {
  // Indent::new(None, Some(SpecialIndentType::FirstLine(210)), None, None)
  //     .first_line_chars(100)
  Indent indent(0, SpecialIndentType::first_line(210));
  indent.first_line_chars(100);
  const std::string xml = xml_of(indent);
  CHECK(xml ==
        R"xml(<w:ind w:left="0" w:right="0" w:firstLineChars="100" w:firstLine="210" />)xml");
}

TEST_CASE("indent: special_indent setter always emits") {
  Indent indent;
  indent.special_indent(SpecialIndentType::hanging(210));
  const std::string xml = xml_of(indent);
  CHECK(xml == R"xml(<w:ind w:left="0" w:right="0" w:hanging="210" />)xml");
}

// ---------------------------------------------------------------------------
// line_spacing.rs
// ---------------------------------------------------------------------------
TEST_CASE("line spacing: line rule and line") {
  // LineSpacing::new().line_rule(LineSpacingType::Auto).line(100)
  LineSpacing spacing;
  spacing.line_rule(LineSpacingType::Auto).line(100);
  const std::string xml = xml_of(spacing);
  CHECK(xml == R"xml(<w:spacing w:line="100" w:lineRule="auto" />)xml");
}

TEST_CASE("line spacing: after lines") {
  // LineSpacing::new().line_rule(LineSpacingType::Auto).after_lines(100)
  LineSpacing spacing;
  spacing.line_rule(LineSpacingType::Auto).after_lines(100);
  const std::string xml = xml_of(spacing);
  CHECK(xml ==
        R"xml(<w:spacing w:afterLines="100" w:lineRule="auto" />)xml");
}

TEST_CASE("line spacing: attribute order is before/after/lines/line/rule") {
  LineSpacing spacing;
  spacing.before(20)
      .after(30)
      .before_lines(40)
      .after_lines(50)
      .line(200)
      .line_rule(LineSpacingType::Exact);
  const std::string xml = xml_of(spacing);
  CHECK(xml ==
        R"xml(<w:spacing w:before="20" w:after="30" w:beforeLines="40" w:afterLines="50" w:line="200" w:lineRule="exact" />)xml");
}

// ---------------------------------------------------------------------------
// numbering_property.rs
// ---------------------------------------------------------------------------
TEST_CASE("numbering property") {
  // NumberingProperty::new().add_num(NumberingId::new(0), IndentLevel::new(3))
  NumberingProperty numbering(3, 0);
  const std::string xml = xml_of(numbering);
  CHECK(xml ==
        R"xml(<w:numPr><w:numId w:val="0" /><w:ilvl w:val="3" /></w:numPr>)xml");
}

TEST_CASE("numbering property: empty") {
  // NumberingProperty::new()
  const std::string xml = xml_of(NumberingProperty());
  CHECK(xml == R"xml(<w:numPr />)xml");
}

// ---------------------------------------------------------------------------
// paragraph_property.rs
// ---------------------------------------------------------------------------
TEST_CASE("paragraph property: default") {
  const std::string xml = xml_of(ParagraphProperty());
  CHECK(xml == R"xml(<w:pPr><w:rPr /></w:pPr>)xml");
}

TEST_CASE("paragraph property: bidi") {
  ParagraphProperty property;
  property.bidi();
  const std::string xml = xml_of(property);
  CHECK(xml == R"xml(<w:pPr><w:rPr /><w:bidi /></w:pPr>)xml");
}

TEST_CASE("paragraph property: alignment") {
  // ParagraphProperty::new().align(AlignmentType::Right)
  ParagraphProperty property;
  property.alignment(AlignmentType::Right);
  const std::string xml = xml_of(property);
  CHECK(xml == R"xml(<w:pPr><w:rPr /><w:jc w:val="right" /></w:pPr>)xml");
}

TEST_CASE("paragraph property: indent") {
  // ParagraphProperty::new().indent(Some(20), None, None, None)
  ParagraphProperty property;
  property.indent(Indent(20));
  const std::string xml = xml_of(property);
  CHECK(xml ==
        R"xml(<w:pPr><w:rPr /><w:ind w:left="20" w:right="0" /></w:pPr>)xml");
}

TEST_CASE("paragraph property: keep next") {
  ParagraphProperty property;
  property.keep_next();
  const std::string xml = xml_of(property);
  CHECK(xml == R"xml(<w:pPr><w:rPr /><w:keepNext /></w:pPr>)xml");
}

TEST_CASE("paragraph property: outline level") {
  // ParagraphProperty::new().outline_lvl(1)
  ParagraphProperty property;
  property.outline_lvl(1);
  const std::string xml = xml_of(property);
  CHECK(xml == R"xml(<w:pPr><w:rPr /><w:outlineLvl w:val="1" /></w:pPr>)xml");
}

TEST_CASE("paragraph property: line spacing") {
  // ParagraphProperty::new().line_spacing(
  //     LineSpacing::new().line_rule(LineSpacingType::AtLeast).line(100))
  LineSpacing spacing;
  spacing.line_rule(LineSpacingType::AtLeast).line(100);
  ParagraphProperty property;
  property.line_spacing(spacing);
  const std::string xml = xml_of(property);
  CHECK(xml ==
        R"xml(<w:pPr><w:rPr /><w:spacing w:line="100" w:lineRule="atLeast" /></w:pPr>)xml");
}

TEST_CASE("paragraph property: style, tabs and the paragraph flags") {
  ParagraphProperty property;
  property.alignment(AlignmentType::Center)
      .style("Heading1")
      .indent(Indent(20))
      .line_spacing(LineSpacing().line_rule(LineSpacingType::Auto).line(100))
      .outline_lvl(0)
      .keep_next()
      .keep_lines()
      .page_break_before()
      .bidi()
      .widow_control(false);

  Tab tab;
  tab.val(TabValueType::Left).pos(100);
  property.tabs({tab});

  RunProperty run_property;
  run_property.bold();
  property.run_property(run_property);

  const std::string xml = xml_of(property);
  CHECK(xml ==
        R"xml(<w:pPr><w:rPr><w:b /><w:bCs /></w:rPr><w:pStyle w:val="Heading1" /><w:jc w:val="center" /><w:ind w:left="20" w:right="0" /><w:spacing w:line="100" w:lineRule="auto" /><w:outlineLvl w:val="0" /><w:keepNext /><w:keepLines /><w:pageBreakBefore /><w:bidi /><w:widowControl w:val="0" /><w:tabs><w:tab w:val="left" w:pos="100" /></w:tabs></w:pPr>)xml");
}

TEST_CASE("paragraph property: outline level is clamped to 9") {
  ParagraphProperty property;
  property.outline_lvl(12);
  const std::string xml = xml_of(property);
  CHECK(xml == R"xml(<w:pPr><w:rPr /><w:outlineLvl w:val="9" /></w:pPr>)xml");
}

TEST_CASE("paragraph property: section property is the last pPr child") {
  ParagraphProperty property;
  Tab tab;
  tab.val(TabValueType::Left).pos(100);
  property.tabs({tab});
  property.section_property(SectionProperty());

  const std::string xml = xml_of(property);
  CHECK(xml.rfind("<w:pPr><w:rPr />", 0) == 0);

  const std::size_t tabs_at = xml.find("<w:tabs>");
  const std::size_t sect_at = xml.find("<w:sectPr");
  REQUIRE(tabs_at != std::string::npos);
  REQUIRE(sect_at != std::string::npos);
  CHECK(tabs_at < sect_at);
  CHECK(xml.substr(xml.size() - 8) == "</w:pPr>");
}

// ---------------------------------------------------------------------------
// hyperlink.rs
// ---------------------------------------------------------------------------
TEST_CASE("hyperlink: anchor") {
  // Hyperlink::new("ToC1", HyperlinkType::Anchor)
  //     .add_run(Run::new().add_text("hello"))
  Hyperlink link("ToC1", HyperlinkType::Anchor);
  link.add_run(Run().add_text("hello"));

  CHECK(link.rid().empty());
  CHECK(link.type() == HyperlinkType::Anchor);
  const std::string xml = xml_of(link);
  CHECK(xml ==
        R"xml(<w:hyperlink w:anchor="ToC1" w:history="1"><w:r><w:rPr /><w:t xml:space="preserve">hello</w:t></w:r></w:hyperlink>)xml");
}

TEST_CASE("hyperlink: external relationship id") {
  reset_hyperlink_id();
  Hyperlink link("https://example.com/x?a=1&b=2", HyperlinkType::External);
  link.add_run(Run().add_text("hi"));

  CHECK(link.rid() == "rIdHyperlink1");
  CHECK(link.link() == "https://example.com/x?a=1&amp;b=2");
  const std::string xml = xml_of(link);
  CHECK(xml ==
        R"xml(<w:hyperlink r:id="rIdHyperlink1" w:history="1"><w:r><w:rPr /><w:t xml:space="preserve">hi</w:t></w:r></w:hyperlink>)xml");

  // The allocator is a process-global counter, exactly like docx-rs.
  Hyperlink second("https://example.com/2", HyperlinkType::External);
  CHECK(second.rid() == "rIdHyperlink2");

  // Leave the counter at its initial value: document-level goldens in other
  // test files expect the first hyperlink they create to be `rIdHyperlink1`.
  reset_hyperlink_id();
}

TEST_CASE("hyperlink: anchor names are escaped") {
  Hyperlink link("a&b\"c", HyperlinkType::Anchor);
  const std::string xml = xml_of(link);
  CHECK(xml.find("w:anchor=\"a&amp;b&quot;c\"") != std::string::npos);
  CHECK(xml.find("&amp;amp;") == std::string::npos);
}

// ---------------------------------------------------------------------------
// paragraph.rs
// ---------------------------------------------------------------------------
TEST_CASE("paragraph: run") {
  // Paragraph::new().add_run(Run::new().add_text("Hello"))
  Paragraph paragraph;
  paragraph.add_run(Run().add_text("Hello"));
  const std::string xml = xml_of(paragraph);
  CHECK(xml ==
        R"xml(<w:p w14:paraId="12345678"><w:pPr><w:rPr /></w:pPr><w:r><w:rPr /><w:t xml:space="preserve">Hello</w:t></w:r></w:p>)xml");
}

TEST_CASE("paragraph: empty") {
  const std::string xml = xml_of(Paragraph());
  CHECK(xml == R"xml(<w:p w14:paraId="12345678"><w:pPr><w:rPr /></w:pPr></w:p>)xml");
}

TEST_CASE("paragraph: custom paragraph id") {
  Paragraph paragraph;
  paragraph.id("00000001");
  CHECK(paragraph.id() == "00000001");
  const std::string xml = xml_of(paragraph);
  CHECK(xml == R"xml(<w:p w14:paraId="00000001"><w:pPr><w:rPr /></w:pPr></w:p>)xml");
}

TEST_CASE("paragraph: bookmark") {
  // Paragraph::new().add_bookmark_start(0, "article")
  //     .add_run(Run::new().add_text("Hello")).add_bookmark_end(0)
  Paragraph paragraph;
  paragraph.add_bookmark_start(0, "article")
      .add_run(Run().add_text("Hello"))
      .add_bookmark_end(0);
  const std::string xml = xml_of(paragraph);
  CHECK(xml ==
        R"xml(<w:p w14:paraId="12345678"><w:pPr><w:rPr /></w:pPr><w:bookmarkStart w:id="0" w:name="article" /><w:r><w:rPr /><w:t xml:space="preserve">Hello</w:t></w:r><w:bookmarkEnd w:id="0" /></w:p>)xml");
}

TEST_CASE("paragraph: numbering") {
  // Paragraph::new().add_run(Run::new().add_text("Hello"))
  //     .numbering(NumberingId::new(0), IndentLevel::new(1))
  Paragraph paragraph;
  paragraph.add_run(Run().add_text("Hello")).numbering(NumberingProperty(1, 0));
  const std::string xml = xml_of(paragraph);
  CHECK(xml ==
        R"xml(<w:p w14:paraId="12345678"><w:pPr><w:rPr /><w:numPr><w:numId w:val="0" /><w:ilvl w:val="1" /></w:numPr></w:pPr><w:r><w:rPr /><w:t xml:space="preserve">Hello</w:t></w:r></w:p>)xml");
}

TEST_CASE("paragraph: line spacing") {
  // Paragraph::new().line_spacing(
  //     LineSpacing::new().line_rule(Auto).before(20).after(30).line(200))
  LineSpacing spacing;
  spacing.line_rule(LineSpacingType::Auto).before(20).after(30).line(200);
  Paragraph paragraph;
  paragraph.line_spacing(spacing).add_run(Run().add_text("Hello"));
  const std::string xml = xml_of(paragraph);
  CHECK(xml ==
        R"xml(<w:p w14:paraId="12345678"><w:pPr><w:rPr /><w:spacing w:before="20" w:after="30" w:line="200" w:lineRule="auto" /></w:pPr><w:r><w:rPr /><w:t xml:space="preserve">Hello</w:t></w:r></w:p>)xml");
}

TEST_CASE("paragraph: indent chars") {
  // Paragraph::new().add_run(Run::new().add_text("Hello"))
  //     .indent(Some(840), None, Some(420), None)
  //     .start_chars(400).end_chars(200).first_line_chars(100)
  Indent indent(840, SpecialIndentType(), 420);
  indent.start_chars(400).end_chars(200).first_line_chars(100);

  Paragraph paragraph;
  paragraph.indent(indent).add_run(Run().add_text("Hello"));
  const std::string xml = xml_of(paragraph);
  CHECK(xml ==
        R"xml(<w:p w14:paraId="12345678"><w:pPr><w:rPr /><w:ind w:left="840" w:right="420" w:leftChars="400" w:rightChars="200" w:firstLineChars="100" /></w:pPr><w:r><w:rPr /><w:t xml:space="preserve">Hello</w:t></w:r></w:p>)xml");
}

TEST_CASE("paragraph: style and alignment shortcuts reach the property") {
  Paragraph paragraph;
  paragraph.style("Heading1").align(AlignmentType::Center);
  CHECK(paragraph.property().empty() == false);
  const std::string xml = xml_of(paragraph);
  CHECK(xml ==
        R"xml(<w:p w14:paraId="12345678"><w:pPr><w:rPr /><w:pStyle w:val="Heading1" /><w:jc w:val="center" /></w:pPr></w:p>)xml");
}

TEST_CASE("paragraph: child kinds and copies") {
  Paragraph paragraph;
  paragraph.add_run(Run().add_text("Hello"))
      .add_hyperlink(Hyperlink("bookmark", HyperlinkType::Anchor))
      .add_bookmark_start(1, "bm")
      .add_bookmark_end(1);

  REQUIRE(paragraph.children().size() == 4);
  CHECK(paragraph.children()[0].kind() == ParagraphChild::Kind::Run);
  CHECK(paragraph.children()[1].kind() == ParagraphChild::Kind::Hyperlink);
  CHECK(paragraph.children()[2].kind() == ParagraphChild::Kind::BookmarkStart);
  CHECK(paragraph.children()[3].kind() == ParagraphChild::Kind::BookmarkEnd);
  CHECK(paragraph.children()[1].hyperlink().type() == HyperlinkType::Anchor);
  CHECK(paragraph.children()[1].hyperlink().link() == "bookmark");

  // Paragraph is a value type: copies must be independent and serializable.
  Paragraph copy = paragraph;
  CHECK(xml_of(copy) == xml_of(paragraph));
  copy.add_run(Run().add_text("!"));
  CHECK(copy.children().size() == 5);
  CHECK(paragraph.children().size() == 4);

  Paragraph moved = std::move(copy);
  CHECK(moved.children().size() == 5);
}

// ---------------------------------------------------------------------------
// Tracked changes
// ---------------------------------------------------------------------------

TEST_CASE("paragraph: a tracked insertion wraps its runs in w:ins") {
  docx::Insert insert;
  insert.id("1").author("alice").date("2021-01-01T00:00:00Z");
  insert.add_run(docx::Run().add_text("new"));

  docx::Paragraph paragraph;
  paragraph.add_insert(insert);

  const std::string expected =
      "<w:p w14:paraId=\"12345678\"><w:pPr><w:rPr /></w:pPr>"
      "<w:ins w:id=\"1\" w:author=\"alice\" w:date=\"2021-01-01T00:00:00Z\">"
      "<w:r><w:rPr /><w:t xml:space=\"preserve\">new</w:t></w:r></w:ins></w:p>";
  CHECK(xml_of(paragraph) == expected);
}

TEST_CASE("paragraph: a tracked deletion writes w:delText, not w:t") {
  docx::Delete deletion;
  deletion.id("2").author("bob").date("2021-02-02T00:00:00Z");
  deletion.add_text("gone");

  docx::Paragraph paragraph;
  paragraph.add_delete(deletion);

  const std::string expected =
      "<w:p w14:paraId=\"12345678\"><w:pPr><w:rPr /></w:pPr>"
      "<w:del w:id=\"2\" w:author=\"bob\" w:date=\"2021-02-02T00:00:00Z\">"
      "<w:r><w:rPr /><w:delText xml:space=\"preserve\">gone</w:delText></w:r></w:del></w:p>";
  CHECK(xml_of(paragraph) == expected);
}

TEST_CASE("paragraph: a deletion nested inside an insertion is preserved") {
  docx::Delete deletion;
  deletion.id("2").author("bob").date("2021-02-02T00:00:00Z");
  deletion.add_text("gone");

  docx::Insert insert;
  insert.id("1").author("alice").date("2021-01-01T00:00:00Z");
  insert.add_run(docx::Run().add_text("kept"));
  insert.add_delete(deletion);

  docx::Paragraph paragraph;
  paragraph.add_insert(insert);

  const std::string xml = xml_of(paragraph);
  const std::size_t ins = xml.find("<w:ins ");
  const std::size_t del = xml.find("<w:del ");
  CHECK(ins != std::string::npos);
  CHECK(del != std::string::npos);
  CHECK(ins < del);
  CHECK(xml.find(">kept<") != std::string::npos);
  CHECK(xml.find(">gone<") != std::string::npos);
  CHECK(xml.find("</w:del></w:ins>") != std::string::npos);
}

// ---------------------------------------------------------------------------
// Fields
// ---------------------------------------------------------------------------

TEST_CASE("field: a complex field writes begin, instruction, separate, result, end") {
  docx::Field field = docx::Field::complex(" PAGE ");
  field.add_result_run(docx::Run().add_text("1"));

  const std::string expected =
      "<w:r><w:fldChar w:fldCharType=\"begin\" /></w:r>"
      "<w:r><w:instrText xml:space=\"preserve\"> PAGE </w:instrText></w:r>"
      "<w:r><w:fldChar w:fldCharType=\"separate\" /></w:r>"
      "<w:r><w:rPr /><w:t xml:space=\"preserve\">1</w:t></w:r>"
      "<w:r><w:fldChar w:fldCharType=\"end\" /></w:r>";
  CHECK(xml_of(field) == expected);
}

TEST_CASE("field: a field with no cached result omits the separate step") {
  docx::Field field = docx::Field::complex(" PAGE ");
  const std::string xml = xml_of(field);
  CHECK(xml.find("separate") == std::string::npos);
  CHECK(xml.find("w:fldCharType=\"begin\"") != std::string::npos);
  CHECK(xml.find("w:fldCharType=\"end\"") != std::string::npos);
}

TEST_CASE("field: a dirty field marks the begin step") {
  docx::Field field = docx::Field::complex(" TOC \\o \"1-3\" ");
  field.dirty(true);
  const std::string xml = xml_of(field);
  CHECK(xml.find("w:fldCharType=\"begin\" w:dirty=\"true\"") != std::string::npos);
  // The instruction is escaped into the element text.
  CHECK(xml.find("TOC \\o &quot;1-3&quot;") != std::string::npos);
}

TEST_CASE("field: a simple field writes fldSimple with an escaped instruction") {
  docx::Field field = docx::Field::simple(" PAGE ");
  field.add_result_run(docx::Run().add_text("7"));

  const std::string expected =
      "<w:fldSimple w:instr=\" PAGE \"><w:r><w:rPr /><w:t xml:space=\"preserve\">7</w:t>"
      "</w:r></w:fldSimple>";
  CHECK(xml_of(field) == expected);
}
