// Unit tests for the inline picture elements (src/drawing.cpp,
// include/docx/drawing.h).
//
// The first two cases are direct ports of the `#[cfg(test)]` tests in docx-rs:
//   documents/elements/pic.rs       `test_pic_build`
//   documents/elements/drawing.rs   `test_drawing_build_with_pic`
// Their expected strings are copied verbatim from the Rust assertions (docx-rs
// compares byte for byte too), so they pin the whole element tree.
//
// The remaining cases vary one input at a time (size, rotation, name /
// description) and spell the expected bytes out in full again; the comment
// above each fragment names the docx-rs `xml_builder` helper that produces it,
// and the `#[test]` that fixed its spelling.
//
// Notes on the port:
//   * docx-rs picks the relationship id itself (`create_pic_rid(generate_pic_id())`
//     -> "rIdImage<number>", and the `#[cfg(test)]` stub always yields 123);
//     the frozen `Pic` header takes it as a constructor argument, so the tests
//     pass the same value in explicitly.
//   * `Pic::new_with_dimensions(buffer, 320, 240)` converts pixels with
//     `from_px(v) = v * 9525`, hence 3048000 x 2286000 in the Rust test.
//   * docx-rs keeps `name`/`description` nowhere: `pic:cNvPr` is hard-coded to
//     `id="0" name=""` and `wp:docPr` to `id="1" name="Figure"` (pic.rs:224,
//     drawing.rs:132). Byte identity therefore requires those literals to win
//     over `Pic::name()` / `Pic::description()`, which are carried by the model
//     but never serialized. See "pic::name and description have no output slot"
//     below, which asserts exactly that.
#include <doctest/doctest.h>

#include <cstdint>
#include <string>

#include "docx/drawing.h"

namespace {

/// docx-rs `BuildXML::build()`: serialize `node` into a fresh writer.
template <class Node>
std::string build(const Node& node) {
  docx::xml::EventWriter writer;
  node.build_to(writer);
  return writer.into_inner();
}

/// The verbatim expectation of `pic.rs::tests::test_pic_build`.
///
/// docx-rs builds `Pic::new_with_dimensions(Vec::new(), 320, 240)`, i.e.
/// `size = (from_px(320), from_px(240)) = (3048000, 2286000)` and
/// `id = create_pic_rid(123) = "rIdImage123"`, with `rot = 0`.
const char* const kDocxRsPicBuild =
    R"xml(<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">)xml"
    R"xml(<pic:nvPicPr><pic:cNvPr id="0" name="" /><pic:cNvPicPr>)xml"
    R"xml(<a:picLocks noChangeAspect="1" noChangeArrowheads="1" />)xml"
    R"xml(</pic:cNvPicPr></pic:nvPicPr><pic:blipFill>)xml"
    R"xml(<a:blip r:embed="rIdImage123" /><a:srcRect /><a:stretch><a:fillRect /></a:stretch>)xml"
    R"xml(</pic:blipFill><pic:spPr bwMode="auto"><a:xfrm rot="0">)xml"
    R"xml(<a:off x="0" y="0" /><a:ext cx="3048000" cy="2286000" /></a:xfrm>)xml"
    R"xml(<a:prstGeom prst="rect"><a:avLst /></a:prstGeom></pic:spPr></pic:pic>)xml";

/// The verbatim expectation of `drawing.rs::tests::test_drawing_build_with_pic`.
///
/// Same `Pic` as above (inline position type, `dist_* = 0`, `allow_overlap =
/// false`), wrapped by `Drawing::new().pic(...)`.
const char* const kDocxRsDrawingBuildWithPic =
    R"xml(<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">)xml"
    R"xml(<wp:extent cx="3048000" cy="2286000" /><wp:effectExtent b="0" l="0" r="0" t="0" />)xml"
    R"xml(<wp:docPr id="1" name="Figure" /><wp:cNvGraphicFramePr>)xml"
    R"xml(<a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1" />)xml"
    R"xml(</wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">)xml"
    R"xml(<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">)xml"
    R"xml(<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">)xml"
    R"xml(<pic:nvPicPr><pic:cNvPr id="0" name="" /><pic:cNvPicPr>)xml"
    R"xml(<a:picLocks noChangeAspect="1" noChangeArrowheads="1" />)xml"
    R"xml(</pic:cNvPicPr></pic:nvPicPr><pic:blipFill>)xml"
    R"xml(<a:blip r:embed="rIdImage123" /><a:srcRect /><a:stretch><a:fillRect /></a:stretch>)xml"
    R"xml(</pic:blipFill><pic:spPr bwMode="auto"><a:xfrm rot="0">)xml"
    R"xml(<a:off x="0" y="0" /><a:ext cx="3048000" cy="2286000" /></a:xfrm>)xml"
    R"xml(<a:prstGeom prst="rect"><a:avLst /></a:prstGeom></pic:spPr></pic:pic>)xml"
    R"xml(</a:graphicData></a:graphic></wp:inline></w:drawing>)xml";

}  // namespace

// ---------------------------------------------------------------------------
// documents/elements/pic.rs :: test_pic_build
// ---------------------------------------------------------------------------

TEST_CASE("pic::test_pic_build") {
  docx::Pic pic("rIdImage123", std::string());
  pic.size(3048000, 2286000);
  CHECK(build(pic) == kDocxRsPicBuild);
}

// ---------------------------------------------------------------------------
// documents/elements/drawing.rs :: test_drawing_build_with_pic
// ---------------------------------------------------------------------------

TEST_CASE("drawing::test_drawing_build_with_pic") {
  docx::Pic pic("rIdImage123", std::string());
  pic.size(3048000, 2286000);

  const docx::Drawing drawing(pic);
  CHECK(drawing.pic().id() == "rIdImage123");
  CHECK(drawing.pic().width() == 3048000u);
  CHECK(drawing.pic().height() == 2286000u);
  CHECK(build(drawing) == kDocxRsDrawingBuildWithPic);
}

// ---------------------------------------------------------------------------
// A minimal 1 x 1 EMU picture, id "rId5".
//
//   <w:drawing>                         drawing.rs  XMLBuilder::open_drawing
//   <wp:inline distT distB distL distR> drawing.rs  open_wp_inline, fed from
//                                       Pic::dist_t/b/l/r (all 0 by default)
//   <wp:extent cx cy />                 drawing.rs  wp_extent(p.size.0, p.size.1)
//   <wp:effectExtent b l r t />         drawing.rs  wp_effect_extent("0"x4),
//                                       declared order is b, l, r, t
//   <wp:docPr id="1" name="Figure" />   drawing.rs  wp_doc_pr("1", "Figure")
//   <wp:cNvGraphicFramePr>              drawing.rs  open_wp_c_nv_graphic_frame_pr
//     <a:graphicFrameLocks xmlns:a noChangeAspect="1" />
//   <a:graphic xmlns:a>                 drawing.rs  open_a_graphic(ns main)
//     <a:graphicData uri>               drawing.rs  open_a_graphic_data(ns picture)
//       <pic:pic ...>                   pic.rs      open_pic(ns picture)
// ---------------------------------------------------------------------------

TEST_CASE("drawing::minimal 1x1 EMU picture") {
  docx::Pic pic("rId5", std::string());
  pic.size(1, 1);
  CHECK(pic.width() == 1u);
  CHECK(pic.height() == 1u);

  const docx::Drawing drawing(pic);
  CHECK(build(drawing) ==
        R"xml(<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">)xml"
        R"xml(<wp:extent cx="1" cy="1" /><wp:effectExtent b="0" l="0" r="0" t="0" />)xml"
        R"xml(<wp:docPr id="1" name="Figure" /><wp:cNvGraphicFramePr>)xml"
        R"xml(<a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1" />)xml"
        R"xml(</wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">)xml"
        R"xml(<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">)xml"
        R"xml(<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">)xml"
        R"xml(<pic:nvPicPr><pic:cNvPr id="0" name="" /><pic:cNvPicPr>)xml"
        R"xml(<a:picLocks noChangeAspect="1" noChangeArrowheads="1" />)xml"
        R"xml(</pic:cNvPicPr></pic:nvPicPr><pic:blipFill>)xml"
        R"xml(<a:blip r:embed="rId5" /><a:srcRect /><a:stretch><a:fillRect /></a:stretch>)xml"
        R"xml(</pic:blipFill><pic:spPr bwMode="auto"><a:xfrm rot="0">)xml"
        R"xml(<a:off x="0" y="0" /><a:ext cx="1" cy="1" /></a:xfrm>)xml"
        R"xml(<a:prstGeom prst="rect"><a:avLst /></a:prstGeom></pic:spPr></pic:pic>)xml"
        R"xml(</a:graphicData></a:graphic></wp:inline></w:drawing>)xml");
}

// ---------------------------------------------------------------------------
// One pixel at 96 dpi: 9525 EMU on both axes.
//
//   <wp:extent cx="9525" cy="9525" />   drawing.rs  wp_extent  (display size)
//   <a:ext cx="9525" cy="9525" />       pic.rs      a_ext(self.size.0/1)
//                                       inside a:xfrm (open_a_xfrm_with_rot)
//   <a:off x="0" y="0" />               pic.rs      a_off("0", "0")
// ---------------------------------------------------------------------------

TEST_CASE("drawing::sized picture, one pixel at 96 dpi") {
  docx::Pic pic("rId7", std::string());
  pic.size(9525, 9525);

  const docx::Drawing drawing(pic);
  CHECK(build(drawing) ==
        R"xml(<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">)xml"
        R"xml(<wp:extent cx="9525" cy="9525" /><wp:effectExtent b="0" l="0" r="0" t="0" />)xml"
        R"xml(<wp:docPr id="1" name="Figure" /><wp:cNvGraphicFramePr>)xml"
        R"xml(<a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1" />)xml"
        R"xml(</wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">)xml"
        R"xml(<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">)xml"
        R"xml(<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">)xml"
        R"xml(<pic:nvPicPr><pic:cNvPr id="0" name="" /><pic:cNvPicPr>)xml"
        R"xml(<a:picLocks noChangeAspect="1" noChangeArrowheads="1" />)xml"
        R"xml(</pic:cNvPicPr></pic:nvPicPr><pic:blipFill>)xml"
        R"xml(<a:blip r:embed="rId7" /><a:srcRect /><a:stretch><a:fillRect /></a:stretch>)xml"
        R"xml(</pic:blipFill><pic:spPr bwMode="auto"><a:xfrm rot="0">)xml"
        R"xml(<a:off x="0" y="0" /><a:ext cx="9525" cy="9525" /></a:xfrm>)xml"
        R"xml(<a:prstGeom prst="rect"><a:avLst /></a:prstGeom></pic:spPr></pic:pic>)xml"
        R"xml(</a:graphicData></a:graphic></wp:inline></w:drawing>)xml");
}

// ---------------------------------------------------------------------------
// Non-zero rotation plus a name/description.
//
//   <a:xfrm rot="60000">   pic.rs  open_a_xfrm_with_rot, called with
//                          `(self.rot as u32) * 60 * 1000`. One degree is
//                          60000 units, which is the unit the frozen header
//                          documents, so `Pic::rotation(60000)` == `rotate(1)`.
//   <pic:cNvPr id="0" name="" />          pic.rs  pic_c_nv_pr("0", "")
//   <wp:docPr id="1" name="Figure" />     drawing.rs  wp_doc_pr("1", "Figure")
//
// docx-rs has no field for either string, so the two literals are what a
// byte-identical port must emit; see the dedicated case below.
// ---------------------------------------------------------------------------

TEST_CASE("drawing::rotation, name and description") {
  docx::Pic pic("rId9", "PNGDATA");
  pic.size(9525, 9525).rotation(60000).name("My picture").description("A picture");
  REQUIRE(pic.rotation().has());
  CHECK(pic.rotation().get() == 60000);

  const docx::Drawing drawing(pic);
  CHECK(build(drawing) ==
        R"xml(<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">)xml"
        R"xml(<wp:extent cx="9525" cy="9525" /><wp:effectExtent b="0" l="0" r="0" t="0" />)xml"
        R"xml(<wp:docPr id="1" name="Figure" /><wp:cNvGraphicFramePr>)xml"
        R"xml(<a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1" />)xml"
        R"xml(</wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">)xml"
        R"xml(<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">)xml"
        R"xml(<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">)xml"
        R"xml(<pic:nvPicPr><pic:cNvPr id="0" name="" /><pic:cNvPicPr>)xml"
        R"xml(<a:picLocks noChangeAspect="1" noChangeArrowheads="1" />)xml"
        R"xml(</pic:cNvPicPr></pic:nvPicPr><pic:blipFill>)xml"
        R"xml(<a:blip r:embed="rId9" /><a:srcRect /><a:stretch><a:fillRect /></a:stretch>)xml"
        R"xml(</pic:blipFill><pic:spPr bwMode="auto"><a:xfrm rot="60000">)xml"
        R"xml(<a:off x="0" y="0" /><a:ext cx="9525" cy="9525" /></a:xfrm>)xml"
        R"xml(<a:prstGeom prst="rect"><a:avLst /></a:prstGeom></pic:spPr></pic:pic>)xml"
        R"xml(</a:graphicData></a:graphic></wp:inline></w:drawing>)xml");
}

// ---------------------------------------------------------------------------
// `name`/`description` have no counterpart in docx-rs's writer: `pic:cNvPr`
// always carries `id="0" name=""` (pic.rs:224). They must not leak into the
// XML, otherwise the bytes would differ from the Rust crate.
// ---------------------------------------------------------------------------

TEST_CASE("pic::name and description have no output slot") {
  docx::Pic named("rId9", std::string());
  named.size(9525, 9525).name("My picture").description("A picture");
  docx::Pic plain("rId9", std::string());
  plain.size(9525, 9525);

  const docx::Drawing named_drawing(named);
  const docx::Drawing plain_drawing(plain);
  const std::string xml = build(named_drawing);

  CHECK(named.name() == "My picture");
  CHECK(named.description() == "A picture");
  CHECK(xml == build(plain_drawing));
  CHECK(xml.find("My picture") == std::string::npos);
  CHECK(xml.find("A picture") == std::string::npos);
  CHECK(xml.find(R"xml(<pic:cNvPr id="0" name="" />)xml") != std::string::npos);
  CHECK(xml.find(R"xml(<wp:docPr id="1" name="Figure" />)xml") != std::string::npos);
}

// ---------------------------------------------------------------------------
// `<wp:extent>` must carry `Pic::width()` / `Pic::height()`, and `a:ext` must
// repeat them (docx-rs passes `self.size.0`/`self.size.1` to both: drawing.rs
// `wp_extent` and pic.rs `a_ext`).
// ---------------------------------------------------------------------------

TEST_CASE("drawing::extent matches Pic::width and Pic::height") {
  docx::Pic pic("rId42", std::string());
  pic.size(914400, 457200);  // one inch by half an inch, in EMU

  const docx::Drawing drawing(pic);
  CHECK(drawing.pic().width() == 914400u);
  CHECK(drawing.pic().height() == 457200u);

  const std::string xml = build(drawing);
  CHECK(xml ==
        R"xml(<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">)xml"
        R"xml(<wp:extent cx="914400" cy="457200" /><wp:effectExtent b="0" l="0" r="0" t="0" />)xml"
        R"xml(<wp:docPr id="1" name="Figure" /><wp:cNvGraphicFramePr>)xml"
        R"xml(<a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1" />)xml"
        R"xml(</wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">)xml"
        R"xml(<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">)xml"
        R"xml(<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">)xml"
        R"xml(<pic:nvPicPr><pic:cNvPr id="0" name="" /><pic:cNvPicPr>)xml"
        R"xml(<a:picLocks noChangeAspect="1" noChangeArrowheads="1" />)xml"
        R"xml(</pic:cNvPicPr></pic:nvPicPr><pic:blipFill>)xml"
        R"xml(<a:blip r:embed="rId42" /><a:srcRect /><a:stretch><a:fillRect /></a:stretch>)xml"
        R"xml(</pic:blipFill><pic:spPr bwMode="auto"><a:xfrm rot="0">)xml"
        R"xml(<a:off x="0" y="0" /><a:ext cx="914400" cy="457200" /></a:xfrm>)xml"
        R"xml(<a:prstGeom prst="rect"><a:avLst /></a:prstGeom></pic:spPr></pic:pic>)xml"
        R"xml(</a:graphicData></a:graphic></wp:inline></w:drawing>)xml");

  // Spelled out again from the accessors themselves, so the element cannot
  // drift if `size()` semantics ever change.
  CHECK(xml.find("<wp:extent cx=\"" + std::to_string(drawing.pic().width()) +
                 "\" cy=\"" + std::to_string(drawing.pic().height()) + "\" />") !=
        std::string::npos);
  CHECK(xml.find("<a:ext cx=\"" + std::to_string(drawing.pic().width()) + "\" cy=\"" +
                 std::to_string(drawing.pic().height()) + "\" />") != std::string::npos);
}

// ---------------------------------------------------------------------------
// A default-constructed `Pic` equals docx-rs's `Pic::with_empty()` /
// `Default`: zero size, `rot = 0`, empty relationship id.
// ---------------------------------------------------------------------------

TEST_CASE("pic::defaults serialize as zero size and rot=0") {
  docx::Pic pic("", std::string());

  CHECK(pic.id() == "");
  CHECK(pic.data() == "");
  CHECK(pic.name() == "");
  CHECK(pic.description() == "");
  CHECK(pic.width() == 0u);
  CHECK(pic.height() == 0u);
  CHECK_FALSE(pic.rotation().has());

  const docx::Drawing drawing(pic);
  const std::string xml = build(drawing);
  CHECK(xml.find(R"xml(<wp:extent cx="0" cy="0" />)xml") != std::string::npos);
  CHECK(xml.find(R"xml(<a:ext cx="0" cy="0" />)xml") != std::string::npos);
  CHECK(xml.find(R"xml(<a:xfrm rot="0">)xml") != std::string::npos);
  CHECK(xml.find(R"xml(<a:blip r:embed="" />)xml") != std::string::npos);
  CHECK(xml.compare(0, sizeof("<w:drawing>") - 1, "<w:drawing>") == 0);
  CHECK(xml.size() >= sizeof("</w:drawing>") - 1);
  CHECK(xml.compare(xml.size() - (sizeof("</w:drawing>") - 1),
                    sizeof("</w:drawing>") - 1, "</w:drawing>") == 0);
}

// ---------------------------------------------------------------------------
// Setters and accessors round-trip; `Drawing` copies its picture.
// ---------------------------------------------------------------------------

TEST_CASE("pic::setters and accessors round trip") {
  docx::Pic pic("rId5", "PNGDATA");
  CHECK(pic.id() == "rId5");
  CHECK(pic.data() == "PNGDATA");

  docx::Pic& same = pic.size(9525, 19050).name("n").description("d").rotation(120000);
  CHECK(&same == &pic);  // setters chain like docx-rs's builder methods
  CHECK(pic.width() == 9525u);
  CHECK(pic.height() == 19050u);
  CHECK(pic.name() == "n");
  CHECK(pic.description() == "d");
  CHECK(pic.rotation().has());
  CHECK(pic.rotation().get() == 120000);

  // `Drawing` stores the `Pic` by value (drawing.h `Pic pic_`), so mutating the
  // source afterwards must not affect the already-built drawing.
  const docx::Drawing drawing(pic);
  pic.size(1, 1);
  CHECK(drawing.pic().width() == 9525u);
  CHECK(drawing.pic().height() == 19050u);
}

// ---------------------------------------------------------------------------
// Floating pictures
// ---------------------------------------------------------------------------

TEST_CASE("drawing: an anchored picture writes wp:anchor with its position") {
  docx::Pic pic("rIdImage1", std::string("\x89PNG", 4));
  pic.size(9525, 9525);

  docx::AnchorInfo anchor;
  anchor.dist_l = 114300;
  anchor.dist_r = 114300;
  anchor.relative_height = 251658240;
  anchor.horizontal.relative_from = docx::RelativeFrom::Margin;
  anchor.horizontal.offset = 798195;
  anchor.vertical.relative_from = docx::RelativeFrom::Paragraph;
  anchor.vertical.offset = 38100;
  anchor.wrap = docx::WrapType::Square;
  anchor.wrap_text = std::string("bothSides");
  anchor.doc_pr_id = "3";
  anchor.doc_pr_name = "Figure 3";
  anchor.doc_pr_description = std::string("a cat");
  pic.anchor(anchor);

  const std::string xml = build(docx::Drawing(pic));

  CHECK(xml.find("<wp:anchor ") != std::string::npos);
  CHECK(xml.find("distL=\"114300\"") != std::string::npos);
  CHECK(xml.find("relativeHeight=\"251658240\"") != std::string::npos);
  CHECK(xml.find("<wp:positionH relativeFrom=\"margin\"><wp:posOffset>798195") !=
        std::string::npos);
  CHECK(xml.find("<wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>38100") !=
        std::string::npos);
  CHECK(xml.find("<wp:wrapSquare wrapText=\"bothSides\" />") != std::string::npos);
  CHECK(xml.find("name=\"Figure 3\"") != std::string::npos);
  CHECK(xml.find("descr=\"a cat\"") != std::string::npos);
  CHECK(xml.find("<wp:inline") == std::string::npos);
}

TEST_CASE("drawing: an inline picture has no anchor") {
  docx::Pic pic("rIdImage1", std::string("\x89PNG", 4));
  pic.size(9525, 9525);
  const std::string xml = build(docx::Drawing(pic));
  CHECK(xml.find("<wp:inline") != std::string::npos);
  CHECK(xml.find("<wp:anchor") == std::string::npos);
}

TEST_CASE("drawing: wrapNone and an aligned position") {
  docx::Pic pic("rIdImage2", std::string("\x89PNG", 4));
  pic.size(100, 200);
  docx::AnchorInfo anchor;
  anchor.wrap = docx::WrapType::None;
  anchor.horizontal.relative_from = docx::RelativeFrom::Column;
  anchor.horizontal.align = std::string("center");
  pic.anchor(anchor);

  const std::string xml = build(docx::Drawing(pic));
  CHECK(xml.find("<wp:wrapNone />") != std::string::npos);
  CHECK(xml.find("<wp:align>center</wp:align>") != std::string::npos);
}

TEST_CASE("drawing: huge PNG dimensions clamp instead of wrapping") {
  std::string png(24, '\0');
  png[0] = static_cast<char>(0x89);
  png[1] = 'P'; png[2] = 'N'; png[3] = 'G';
  png[4] = '\r'; png[5] = '\n'; png[6] = static_cast<char>(0x1A); png[7] = '\n';
  png[12] = 'I'; png[13] = 'H'; png[14] = 'D'; png[15] = 'R';
  const auto put_be32 = [&png](int at, std::uint32_t value) {
    png[at] = static_cast<char>((value >> 24) & 0xFF);
    png[at + 1] = static_cast<char>((value >> 16) & 0xFF);
    png[at + 2] = static_cast<char>((value >> 8) & 0xFF);
    png[at + 3] = static_cast<char>(value & 0xFF);
  };
  put_be32(16, 0xFFFFFFFFu);
  put_be32(20, 1u);

  docx::Pic pic("rIdImage3", png);  // no explicit size
  const std::string xml = build(docx::Drawing(pic));
  CHECK(xml.find("cx=\"4294967295\"") != std::string::npos);
  CHECK(xml.find("cy=\"9525\"") != std::string::npos);
}
