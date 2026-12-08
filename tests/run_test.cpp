// Unit tests for the run-level elements (src/run.cpp, include/docx/run.h).
//
// Each case is a direct port of a `#[cfg(test)]` test from docx-rs:
//   documents/elements/{run,run_property,run_fonts,text,br,tab,run_style,
//                       underline,highlight,sz,sz_cs,character_spacing,
//                       instr_text,bookmark_start,bookmark_end,shading}.rs
//
// The expected strings are copied verbatim from the Rust assertions (docx-rs
// compares them byte for byte too), so a passing test means the C++ builder is
// byte-identical to the Rust builder for that node.
//
// Notes on the port:
//   * The Rust tests call `.build()`; in C++ that is the free `build()` helper
//     below, which runs `build_to` into a fresh EventWriter (exactly what
//     `BuildXML::build()` does).
//   * docx-rs keeps every run property in its own tiny node (`Sz`, `Underline`,
//     `Highlight`, `RunStyle`, `CharacterSpacing`, ...) with its own `build()`.
//     run.h folds those values into `RunProperty`, so the element-level Rust
//     expectation is asserted against the bytes between `<w:rPr>` and
//     `</w:rPr>` (`property_element()`), which is the same string.
//   * Serde-only tests (`test_*_json`) have no C++ counterpart and are not
//     ported: the model has no JSON representation.
#include <doctest/doctest.h>

#include <cstddef>
#include <string>

#include "docx/run.h"

namespace {

/// docx-rs `BuildXML::build()`: serialize `node` into a fresh writer.
template <class Node>
std::string build(const Node& node) {
  docx::xml::EventWriter writer;
  node.build_to(writer);
  return writer.into_inner();
}

/// The bytes `RunProperty::build_to` emits between `<w:rPr>` and `</w:rPr>`.
///
/// This is where the folded docx-rs nodes (`Sz`, `Underline`, `Highlight`,
/// `RunStyle`, `CharacterSpacing`) end up, so it is what their element-level
/// tests compare against.
std::string property_element(const docx::RunProperty& property) {
  const std::string::size_type open = sizeof("<w:rPr>") - 1;
  const std::string::size_type close = sizeof("</w:rPr>") - 1;
  const std::string xml = build(property);
  if (xml.size() < open + close || xml.compare(0, open, "<w:rPr>") != 0) {
    return std::string();
  }
  return xml.substr(open, xml.size() - open - close);
}

}  // namespace

// ---------------------------------------------------------------------------
// documents/elements/text.rs
// ---------------------------------------------------------------------------

TEST_CASE("text::test_build") {
  const docx::Text text("Hello");
  CHECK(build(text) == "<w:t xml:space=\"preserve\">Hello</w:t>");
}

TEST_CASE("text::escaping happens on construction") {
  // `Text::new` escapes via `escape_owned`; the writer never escapes.
  const docx::Text text("<Hello> & \"world\"");
  CHECK(build(text) == "<w:t xml:space=\"preserve\">&lt;Hello&gt; &amp; &quot;world&quot;</w:t>");
  CHECK(text.text() == "&lt;Hello&gt; &amp; &quot;world&quot;");
}

// ---------------------------------------------------------------------------
// documents/elements/run.rs
// ---------------------------------------------------------------------------

TEST_CASE("run::test_build") {
  docx::Run run;
  run.add_text("Hello");
  CHECK(build(run) == "<w:r><w:rPr /><w:t xml:space=\"preserve\">Hello</w:t></w:r>");
}

TEST_CASE("run::test_underline") {
  docx::Run run;
  run.add_text("Hello").underline("single");
  CHECK(build(run) ==
        "<w:r><w:rPr><w:u w:val=\"single\" /></w:rPr>"
        "<w:t xml:space=\"preserve\">Hello</w:t></w:r>");
}

TEST_CASE("run::test_strike") {
  docx::Run run;
  run.add_text("Hello").strike();
  CHECK(build(run) ==
        "<w:r><w:rPr><w:strike /></w:rPr>"
        "<w:t xml:space=\"preserve\">Hello</w:t></w:r>");
}

TEST_CASE("run::test_hyphens") {
  docx::Run run;
  run.add_text("long").add_no_break_hyphen().add_text("term").add_soft_hyphen();
  CHECK(build(run) ==
        "<w:r><w:rPr /><w:t xml:space=\"preserve\">long</w:t><w:noBreakHyphen />"
        "<w:t xml:space=\"preserve\">term</w:t><w:softHyphen /></w:r>");
}

TEST_CASE("run::children in order (run.rs test_run_json, XML part)") {
  docx::Run run;
  run.add_tab().add_text("Hello").add_break().add_carriage_return();
  CHECK(build(run) ==
        "<w:r><w:rPr /><w:tab /><w:t xml:space=\"preserve\">Hello</w:t>"
        "<w:br w:type=\"page\" /><w:cr /></w:r>");
}

TEST_CASE("run::formatting shortcuts") {
  docx::RunFonts fonts;
  fonts.ascii("Arial");
  docx::Run run;
  run.add_text("Hello").fonts(fonts).size(20).bold();
  CHECK(build(run) ==
        "<w:r><w:rPr><w:sz w:val=\"20\" /><w:szCs w:val=\"20\" />"
        "<w:b /><w:bCs /><w:rFonts w:ascii=\"Arial\" /></w:rPr>"
        "<w:t xml:space=\"preserve\">Hello</w:t></w:r>");
}

TEST_CASE("run::add_instr_text") {
  // instr_text.rs `test_toc_instr`: the instruction is written inside a bare
  // `<w:instrText>` and escaped (`TOC \o "1-3"` -> `TOC \o &quot;1-3&quot;`).
  docx::Run run;
  run.add_instr_text("TOC \\o \"1-3\"");
  CHECK(build(run) ==
        "<w:r><w:rPr /><w:instrText>TOC \\o &quot;1-3&quot;</w:instrText></w:r>");
}

// ---------------------------------------------------------------------------
// documents/elements/run_property.rs
// ---------------------------------------------------------------------------

TEST_CASE("run_property::test_size") {
  docx::RunProperty property;
  property.size(10).color("FFFFFF");
  CHECK(build(property) ==
        "<w:rPr><w:sz w:val=\"10\" /><w:szCs w:val=\"10\" />"
        "<w:color w:val=\"FFFFFF\" /></w:rPr>");
}

TEST_CASE("run_property::test_highlight") {
  docx::RunProperty property;
  property.highlight("FFFFFF");
  CHECK(build(property) == "<w:rPr><w:highlight w:val=\"FFFFFF\" /></w:rPr>");
}

TEST_CASE("run_property::test_bold") {
  docx::RunProperty property;
  property.bold();
  CHECK(build(property) == "<w:rPr><w:b /><w:bCs /></w:rPr>");
}

TEST_CASE("run_property::test_strike") {
  docx::RunProperty property;
  property.strike();
  CHECK(build(property) == "<w:rPr><w:strike /></w:rPr>");
}

TEST_CASE("run_property::test_underline") {
  docx::RunProperty property;
  property.underline("single");
  CHECK(build(property) == "<w:rPr><w:u w:val=\"single\" /></w:rPr>");
}

TEST_CASE("run_property::test_vanish") {
  docx::RunProperty property;
  property.vanish();
  CHECK(build(property) == "<w:rPr><w:vanish /></w:rPr>");
}

TEST_CASE("run_property::test_run_fonts") {
  docx::RunFonts fonts;
  fonts.east_asia("Hiragino");
  docx::RunProperty property;
  property.fonts(fonts);
  CHECK(build(property) == "<w:rPr><w:rFonts w:eastAsia=\"Hiragino\" /></w:rPr>");
}

TEST_CASE("run_property::test_character_spacing") {
  docx::RunProperty property;
  property.spacing(20);
  CHECK(build(property) == "<w:rPr><w:spacing w:val=\"20\" /></w:rPr>");
}

TEST_CASE("run_property::test_character_shading") {
  // `Shading::new().shd_type(ShdType::Clear).fill("FFFFFF").color("auto")`.
  const docx::Shading shading("clear", "auto", "FFFFFF");
  docx::RunProperty property;
  property.shading(shading);
  CHECK(build(property) ==
        "<w:rPr><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FFFFFF\" /></w:rPr>");
}

TEST_CASE("run_property::test_dstrike") {
  docx::RunProperty property;
  property.dstrike();
  CHECK(build(property) == "<w:rPr><w:dstrike /></w:rPr>");
}

TEST_CASE("run_property::strike and dstrike are mutually exclusive") {
  // docx-rs `strike()` clears `dstrike` and `dstrike()` clears `strike`.
  docx::RunProperty dstrike_wins;
  dstrike_wins.strike().dstrike();
  CHECK(build(dstrike_wins) == "<w:rPr><w:dstrike /></w:rPr>");

  docx::RunProperty strike_wins;
  strike_wins.dstrike().strike();
  CHECK(build(strike_wins) == "<w:rPr><w:strike /></w:rPr>");
}

TEST_CASE("run_property::disable_bold / disable_italic") {
  // `<w:bCs />` / `<w:iCs />` are emitted regardless of the flag: docx-rs
  // `BoldCs::build_to` and `ItalicCs::build_to` never look at `val`.
  docx::RunProperty bold_off;
  bold_off.disable_bold();
  CHECK(build(bold_off) == "<w:rPr><w:b w:val=\"false\" /><w:bCs /></w:rPr>");

  docx::RunProperty italic_off;
  italic_off.disable_italic();
  CHECK(build(italic_off) == "<w:rPr><w:i w:val=\"false\" /><w:iCs /></w:rPr>");

  docx::RunProperty italic_on;
  italic_on.italic();
  CHECK(build(italic_on) == "<w:rPr><w:i /><w:iCs /></w:rPr>");
}

TEST_CASE("run_property::caps / spec_vanish / vert_align") {
  // `Caps::build_to` passes `val.to_string()`, so the value is always written.
  docx::RunProperty caps;
  caps.caps();
  CHECK(build(caps) == "<w:rPr><w:caps w:val=\"true\" /></w:rPr>");

  docx::RunProperty spec_vanish;
  spec_vanish.spec_vanish();
  CHECK(build(spec_vanish) == "<w:rPr><w:specVanish /></w:rPr>");

  docx::RunProperty vert_align;
  vert_align.vert_align(docx::VertAlignType::SuperScript);
  CHECK(build(vert_align) == "<w:rPr><w:vertAlign w:val=\"superscript\" /></w:rPr>");
}

TEST_CASE("run_property::highlight color enum overload") {
  docx::RunProperty property;
  property.highlight(docx::HighlightColor::Yellow);
  CHECK(build(property) == "<w:rPr><w:highlight w:val=\"yellow\" /></w:rPr>");
}

TEST_CASE("run_property::empty") {
  docx::RunProperty empty;
  CHECK(empty.empty());

  docx::RunProperty bold;
  bold.bold();
  CHECK_FALSE(bold.empty());

  docx::RunProperty shaded;
  shaded.shading(docx::Shading("clear", "auto", "FFFFFF"));
  CHECK_FALSE(shaded.empty());
}

TEST_CASE("run_property::full serialization order") {
  // Mirrors the field order of `RunProperty::build_to` in run_property.rs:
  // sz, szCs, color, b, bCs, caps, i, iCs, strike, dstrike, highlight, u,
  // vanish, specVanish, rFonts, vertAlign, spacing, rStyle, shd.
  docx::RunProperty property;
  property.size(30)
      .color("C9211E")
      .highlight("yellow")
      .underline("single")
      .bold()
      .italic()
      .vanish()
      .spacing(100);
  CHECK(build(property) ==
        "<w:rPr><w:sz w:val=\"30\" /><w:szCs w:val=\"30\" />"
        "<w:color w:val=\"C9211E\" /><w:b /><w:bCs /><w:i /><w:iCs />"
        "<w:highlight w:val=\"yellow\" /><w:u w:val=\"single\" />"
        "<w:vanish /><w:spacing w:val=\"100\" /></w:rPr>");
}

// ---------------------------------------------------------------------------
// documents/elements/run_fonts.rs
// ---------------------------------------------------------------------------

TEST_CASE("run_fonts::test_run_fonts_east_asia_build") {
  docx::RunFonts fonts;
  fonts.east_asia("Hiragino");
  CHECK(build(fonts) == "<w:rFonts w:eastAsia=\"Hiragino\" />");
}

TEST_CASE("run_fonts::test_run_fonts_ascii_build") {
  docx::RunFonts fonts;
  fonts.ascii("Arial");
  CHECK(build(fonts) == "<w:rFonts w:ascii=\"Arial\" />");
}

TEST_CASE("run_fonts::test_run_fonts_hi_ansi_build") {
  docx::RunFonts fonts;
  fonts.hi_ansi("Arial");
  CHECK(build(fonts) == "<w:rFonts w:hAnsi=\"Arial\" />");
}

TEST_CASE("run_fonts::test_run_fonts_cs_build") {
  docx::RunFonts fonts;
  fonts.cs("Arial");
  CHECK(build(fonts) == "<w:rFonts w:cs=\"Arial\" />");
}

TEST_CASE("run_fonts::test_run_fonts_with_escape") {
  docx::RunFonts fonts;
  fonts.east_asia("\"Calibri\",sans-serif");
  CHECK(build(fonts) == "<w:rFonts w:eastAsia=\"&quot;Calibri&quot;,sans-serif\" />");
}

TEST_CASE("run_fonts::attribute order") {
  // Order fixed by `XMLBuilder::run_fonts`: ascii, hAnsi, cs, eastAsia,
  // asciiTheme, hAnsiTheme, cstheme, eastAsiaTheme, hint.
  docx::RunFonts fonts;
  fonts.ascii("A")
      .hi_ansi("B")
      .cs("C")
      .east_asia("D")
      .ascii_theme("E")
      .hi_ansi_theme("F")
      .cs_theme("G")
      .east_asia_theme("H")
      .hint("I");
  CHECK(build(fonts) ==
        "<w:rFonts w:ascii=\"A\" w:hAnsi=\"B\" w:cs=\"C\" w:eastAsia=\"D\" "
        "w:asciiTheme=\"E\" w:hAnsiTheme=\"F\" w:cstheme=\"G\" "
        "w:eastAsiaTheme=\"H\" w:hint=\"I\" />");
}

TEST_CASE("run_fonts::empty") {
  docx::RunFonts fonts;
  CHECK(fonts.empty());
  fonts.hint("eastAsia");
  CHECK_FALSE(fonts.empty());
  CHECK(build(fonts) == "<w:rFonts w:hint=\"eastAsia\" />");
}

// ---------------------------------------------------------------------------
// documents/elements/sz.rs, sz_cs.rs
// ---------------------------------------------------------------------------

TEST_CASE("sz::test_build") {
  // sz.rs: `Sz::new(20).build()` -> `<w:sz w:val="20" />`. run.h folds Sz into
  // RunProperty and `size()` sets `w:sz` and `w:szCs` together, so the
  // assertion covers the pair.
  docx::RunProperty property;
  property.size(20);
  CHECK(property_element(property) == "<w:sz w:val=\"20\" /><w:szCs w:val=\"20\" />");
  CHECK(build(property) == "<w:rPr><w:sz w:val=\"20\" /><w:szCs w:val=\"20\" /></w:rPr>");
}

TEST_CASE("sz_cs::test_sz_cs") {
  // sz_cs.rs: `SzCs::new(20).build()` -> `<w:szCs w:val="20" />`.
  docx::RunProperty property;
  property.size_cs(20);
  CHECK(property_element(property) == "<w:szCs w:val=\"20\" />");
}

// ---------------------------------------------------------------------------
// documents/elements/character_spacing.rs
// ---------------------------------------------------------------------------

TEST_CASE("character_spacing::test_spacing") {
  // character_spacing.rs: `CharacterSpacing::new(200).build()`.
  docx::RunProperty property;
  property.spacing(200);
  CHECK(property_element(property) == "<w:spacing w:val=\"200\" />");
}

// ---------------------------------------------------------------------------
// documents/elements/run_style.rs
// ---------------------------------------------------------------------------

TEST_CASE("run_style::test_r_style") {
  // run_style.rs: `RunStyle::new("Heading").build()` -> `<w:rStyle ... />`.
  docx::RunProperty property;
  property.style("Heading");
  CHECK(property_element(property) == "<w:rStyle w:val=\"Heading\" />");
  CHECK(build(property) == "<w:rPr><w:rStyle w:val=\"Heading\" /></w:rPr>");
}

// ---------------------------------------------------------------------------
// documents/elements/underline.rs
// ---------------------------------------------------------------------------

TEST_CASE("underline::test_underline") {
  docx::RunProperty property;
  property.underline("single");
  CHECK(property_element(property) == "<w:u w:val=\"single\" />");
}

// ---------------------------------------------------------------------------
// documents/elements/highlight.rs
// ---------------------------------------------------------------------------

TEST_CASE("highlight::test_highlight") {
  docx::RunProperty property;
  property.highlight("FFFFFF");
  CHECK(property_element(property) == "<w:highlight w:val=\"FFFFFF\" />");
}

// ---------------------------------------------------------------------------
// documents/elements/br.rs, tab.rs
//
// Neither file has a `#[cfg(test)]` module; the expected bytes come from the
// `closed!`/`XMLBuilder` definitions (and the reader tests in
// read/run.rs, which round-trip exactly these strings).
// ---------------------------------------------------------------------------

TEST_CASE("br::build") {
  const docx::Break page(docx::BreakType::Page);
  CHECK(build(page) == "<w:br w:type=\"page\" />");

  const docx::Break column(docx::BreakType::Column);
  CHECK(build(column) == "<w:br w:type=\"column\" />");

  const docx::Break text_wrapping(docx::BreakType::TextWrapping);
  CHECK(build(text_wrapping) == "<w:br w:type=\"textWrapping\" />");
}

TEST_CASE("tab::build") {
  const docx::Tab plain;
  CHECK(build(plain) == "<w:tab />");

  const docx::Tab positioned =
      docx::Tab().val(docx::TabValueType::Left).leader(docx::TabLeaderType::Dot).pos(100);
  CHECK(build(positioned) == "<w:tab w:val=\"left\" w:leader=\"dot\" w:pos=\"100\" />");
}

TEST_CASE("tab::optional attributes keep their order") {
  const docx::Tab leader_only = docx::Tab().leader(docx::TabLeaderType::None);
  CHECK(build(leader_only) == "<w:tab w:leader=\"none\" />");

  const docx::Tab pos_only = docx::Tab().pos(200);
  CHECK(build(pos_only) == "<w:tab w:pos=\"200\" />");
}

// ---------------------------------------------------------------------------
// documents/elements/cr.rs, no_break_hyphen.rs, soft_hyphen.rs
// ---------------------------------------------------------------------------

TEST_CASE("run_child::cr and hyphen elements") {
  CHECK(build(docx::RunChild::make_carriage_return()) == "<w:cr />");
  CHECK(build(docx::RunChild::make_no_break_hyphen()) == "<w:noBreakHyphen />");
  CHECK(build(docx::RunChild::make_soft_hyphen()) == "<w:softHyphen />");
}

// ---------------------------------------------------------------------------
// documents/elements/bookmark_start.rs, bookmark_end.rs
// ---------------------------------------------------------------------------

TEST_CASE("bookmark_start::test_bookmark_start") {
  const docx::BookmarkStart bookmark(0, "mockname");
  CHECK(build(bookmark) == "<w:bookmarkStart w:id=\"0\" w:name=\"mockname\" />");
}

TEST_CASE("bookmark_start::brief example") {
  const docx::BookmarkStart bookmark(1, "anchor");
  CHECK(build(bookmark) == "<w:bookmarkStart w:id=\"1\" w:name=\"anchor\" />");
}

TEST_CASE("bookmark_end::test_bookmark_end") {
  const docx::BookmarkEnd bookmark(0);
  CHECK(build(bookmark) == "<w:bookmarkEnd w:id=\"0\" />");
}

// ---------------------------------------------------------------------------
// documents/elements/shading.rs
// ---------------------------------------------------------------------------

TEST_CASE("shading::build") {
  const docx::Shading shading("clear", "auto", "FFFFFF");
  CHECK(build(shading) == "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FFFFFF\" />");
}

TEST_CASE("run: raw xml is re-emitted verbatim") {
  docx::Run run;
  run.add_raw("<w:pict><v:shape id=\"x\" /></w:pict>");
  const std::string xml = build(run);
  CHECK(xml.find("<w:pict><v:shape id=\"x\" /></w:pict>") != std::string::npos);
}

TEST_CASE("run: rvalue text strips newlines like the lvalue overload") {
  docx::Run run;
  run.add_text(std::string("first\nsecond"));
  CHECK(build(run) ==
        "<w:r><w:rPr /><w:t xml:space=\"preserve\">firstsecond</w:t></w:r>");
}

TEST_CASE("run: string properties are escaped once") {
  docx::RunProperty property;
  property.color("FF0000\"x").highlight("red&x").underline("single\"x");

  const std::string xml = build(property);
  CHECK(xml.find("<w:color w:val=\"FF0000&quot;x\" />") != std::string::npos);
  CHECK(xml.find("<w:highlight w:val=\"red&amp;x\" />") != std::string::npos);
  CHECK(xml.find("<w:u w:val=\"single&quot;x\" />") != std::string::npos);
  CHECK(xml.find("&amp;amp;") == std::string::npos);
}

TEST_CASE("shading: attribute values are escaped") {
  const docx::Shading shading("clear", "a&b", "c\"d");
  CHECK(build(shading) ==
        "<w:shd w:val=\"clear\" w:color=\"a&amp;b\" w:fill=\"c&quot;d\" />");
}
