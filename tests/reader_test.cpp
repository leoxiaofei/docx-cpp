// Reader tests: parse a package that this library produced and check that the
// model survives the round trip.
//
// The assertions are made on the *rebuilt* XML (`read.build().styles`,
// `.document`, `.numberings`, ...) rather than on internal model fields: that
// is what the rest of the suite checks, and it is what actually matters - a
// document read modifed and written again must still say the same thing.
//
// The package-manipulation helpers (`without_part`, `with_part`,
// `write_package`) rebuild a generated package with one part removed or
// replaced, which is how the degradation paths are exercised without having to
// check binary fixtures into the repository.
#include <doctest/doctest.h>

#include <cstdint>
#include <cstdio>
#include <string>
#include <vector>

#include "docx/docx.h"
#include "docx/reader.h"

namespace {

std::vector<std::uint8_t> to_bytes(const std::string& s) {
  return std::vector<std::uint8_t>(s.begin(), s.end());
}

bool contains(const std::string& haystack, const std::string& needle) {
  return haystack.find(needle) != std::string::npos;
}

std::size_t count_of(const std::string& haystack, const std::string& needle) {
  std::size_t count = 0;
  std::size_t pos = haystack.find(needle);
  while (pos != std::string::npos) {
    ++count;
    pos = haystack.find(needle, pos + needle.size());
  }
  return count;
}

/// First attribute value that follows `prefix` (e.g. `r:id="`), or "".
std::string value_of(const std::string& xml, const std::string& prefix) {
  const std::size_t at = xml.find(prefix);
  if (at == std::string::npos) {
    return std::string();
  }
  const std::size_t begin = at + prefix.size();
  const std::size_t end = xml.find('"', begin);
  return end == std::string::npos ? std::string() : xml.substr(begin, end - begin);
}

/// Copy a package, dropping `drop` (when non-empty) and replacing the part
/// `replace_name` by `replace_content` (when non-empty).
std::string write_package(const docx::ZipReader& reader, const std::string& drop,
                          const std::string& replace_name,
                          const std::string& replace_content) {
  docx::ZipWriter writer = docx::ZipWriter::create_memory();
  const std::vector<std::string> names = reader.names();
  for (std::size_t i = 0; i < names.size(); ++i) {
    const std::string& name = names[i];
    if (!drop.empty() && name == drop) {
      continue;
    }
    if (!name.empty() && name[name.size() - 1] == '/') {
      writer.add_dir(name.substr(0, name.size() - 1));
    } else if (!replace_name.empty() && name == replace_name) {
      writer.add_file(name, replace_content);
    } else {
      writer.add_file(name, reader.read(name));
    }
  }
  writer.finish();
  return writer.take_buffer();
}

std::string without_part(const std::string& bytes, const std::string& part) {
  const docx::ZipReader reader(to_bytes(bytes));
  return write_package(reader, part, std::string(), std::string());
}

std::string with_part(const std::string& bytes, const std::string& part,
                      const std::string& content) {
  const docx::ZipReader reader(to_bytes(bytes));
  return write_package(reader, std::string(), part, content);
}

}  // namespace

// ---------------------------------------------------------------------------
// Body
// ---------------------------------------------------------------------------

TEST_CASE("reader: round trip keeps paragraphs and text") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("first")));
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("second")));

  const std::string bytes = builder.pack_to_string();
  docx::Docx round = docx::read_docx(to_bytes(bytes));

  REQUIRE(round.document_ref().child_count() == 2);

  const std::string xml = round.build().document;
  CHECK(xml.find("first") != std::string::npos);
  CHECK(xml.find("second") != std::string::npos);
}

TEST_CASE("reader: run formatting is preserved") {
  docx::Paragraph paragraph;
  paragraph.add_run(docx::Run().add_text("bold").bold());
  paragraph.add_run(docx::Run().add_text("plain"));

  docx::Docx builder;
  builder.add_paragraph(paragraph);

  const std::string bytes = builder.pack_to_string();
  docx::Docx round = docx::read_docx(to_bytes(bytes));
  const std::string xml = round.build().document;

  CHECK(xml.find("<w:r><w:rPr><w:b /><w:bCs /></w:rPr>") != std::string::npos);
  CHECK(xml.find(">bold<") != std::string::npos);
  CHECK(xml.find(">plain<") != std::string::npos);
}

TEST_CASE("reader: entities survive a round trip") {
  docx::Docx builder;
  builder.add_paragraph(
      docx::Paragraph().add_run(docx::Run().add_text("a < b & c")));

  const std::string bytes = builder.pack_to_string();
  docx::Docx round = docx::read_docx(to_bytes(bytes));
  const std::string xml = round.build().document;

  CHECK(xml.find("a &lt; b &amp; c") != std::string::npos);
}

TEST_CASE("reader: section geometry is preserved") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("x")));
  builder.page_size(11906, 16838);
  builder.page_margin(docx::PageMargin(1000, 900, 800, 700, 500, 400, 0));

  const std::string bytes = builder.pack_to_string();
  docx::Docx round = docx::read_docx(to_bytes(bytes));
  const std::string xml = round.build().document;

  CHECK(xml.find("<w:pgSz w:w=\"11906\" w:h=\"16838\" />") != std::string::npos);
  CHECK(xml.find("w:top=\"1000\"") != std::string::npos);
  CHECK(xml.find("w:left=\"800\"") != std::string::npos);
}

TEST_CASE("reader: paragraph numbering and indentation are preserved") {
  docx::Paragraph paragraph;
  paragraph.add_run(docx::Run().add_text("item"));
  paragraph.numbering(docx::NumberingProperty(2, 1));
  paragraph.indent(docx::Indent(720, docx::SpecialIndentType::hanging(360)));

  docx::Docx builder;
  builder.add_paragraph(paragraph);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const std::string xml = round.build().document;

  CHECK(contains(xml, "<w:numPr><w:numId w:val=\"1\" /><w:ilvl w:val=\"2\" /></w:numPr>"));
  CHECK(contains(xml, "<w:ind w:left=\"720\" w:right=\"0\" w:hanging=\"360\" />"));
}

TEST_CASE("reader: an unknown element is skipped") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("kept")));

  const std::string bytes = builder.pack_to_string();
  docx::ZipReader reader(to_bytes(bytes));
  std::string document = reader.read("word/document.xml");
  const std::string body = "<w:body>";
  const std::size_t at = document.find(body);
  REQUIRE(at != std::string::npos);
  document.insert(at + body.size(), "<w:unknownElement w:unknownAttribute=\"1\" />");
  const std::string patched =
      write_package(reader, std::string(), "word/document.xml", document);

  docx::Docx round;
  REQUIRE_NOTHROW(round = docx::read_docx(to_bytes(patched)));
  CHECK(contains(round.build().document, ">kept<"));
}

TEST_CASE("reader: a negative tab stop cannot wrap into a huge position") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("kept")));

  docx::ZipReader reader(to_bytes(builder.pack_to_string()));
  std::string document = reader.read("word/document.xml");
  const std::string body = "<w:body>";
  const std::size_t at = document.find(body);
  REQUIRE(at != std::string::npos);
  // Word writes negative tab stops for some hanging indents; `Tab::pos` is
  // unsigned, so the stop has to be dropped rather than wrapped.
  document.insert(at + body.size(),
                  "<w:p><w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"-2000\" />"
                  "<w:tab w:val=\"left\" w:pos=\"2127\" /></w:tabs></w:pPr>"
                  "<w:r><w:t>tabbed</w:t></w:r></w:p>");
  const std::string patched =
      write_package(reader, std::string(), "word/document.xml", document);

  docx::Docx round;
  REQUIRE_NOTHROW(round = docx::read_docx(to_bytes(patched)));
  const std::string rebuilt = round.build().document;

  CHECK(contains(rebuilt, ">tabbed<"));
  CHECK(contains(rebuilt, "<w:tab w:val=\"left\" w:pos=\"2127\" />"));
  CHECK(!contains(rebuilt, "1844674407370955"));
}

// ---------------------------------------------------------------------------
// Styles
// ---------------------------------------------------------------------------

TEST_CASE("reader: styles round trip") {
  docx::Style heading(std::string("Heading1"), docx::StyleType::Paragraph);
  heading.name("Heading 1")
      .based_on("Normal")
      .next("Normal")
      .run_property(docx::RunProperty().bold())
      .paragraph_property(docx::ParagraphProperty().alignment(docx::AlignmentType::Center));
  docx::Style emphasis(std::string("Emphasis"), docx::StyleType::Character);
  emphasis.name("Emphasis").q_format(false);

  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("styled")));
  builder.add_style(heading).add_style(emphasis);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const docx::XMLDocx xml = round.build();

  // styleIds and names survive ...
  CHECK(contains(xml.styles, "w:styleId=\"Heading1\""));
  CHECK(contains(xml.styles, "<w:name w:val=\"Heading 1\" />"));
  CHECK(contains(xml.styles, "w:styleId=\"Emphasis\""));
  CHECK(contains(xml.styles, "<w:name w:val=\"Emphasis\" />"));

  // ... the run/paragraph properties inside the style do too, in writer order,
  // and `q_format(false)` is not resurrected as `<w:qFormat />`.
  CHECK(contains(xml.styles,
                 "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\">"
                 "<w:name w:val=\"Heading 1\" /><w:rPr><w:b /><w:bCs /></w:rPr>"
                 "<w:pPr><w:rPr /><w:jc w:val=\"center\" /></w:pPr>"
                 "<w:next w:val=\"Normal\" /><w:qFormat />"
                 "<w:basedOn w:val=\"Normal\" /></w:style>"));
  CHECK(contains(xml.styles,
                 "<w:style w:type=\"character\" w:styleId=\"Emphasis\">"
                 "<w:name w:val=\"Emphasis\" /><w:rPr /><w:pPr><w:rPr /></w:pPr>"
                 "</w:style>"));

  // The auto-injected `Normal` style is read back as a user style, so the
  // rebuilt part has exactly the three styles that were in it.
  CHECK(count_of(xml.styles, "<w:style ") == 3);
}

TEST_CASE("reader: style docDefaults round trip") {
  docx::Styles styles;
  styles.doc_defaults(docx::DocDefaults().run_property_default(
      docx::RunPropertyDefault().run_property(docx::RunProperty().bold())));
  styles.add_style(docx::Style(std::string("Quote"), docx::StyleType::Paragraph).name("Quote"));

  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("x")));
  builder.styles(styles);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const docx::XMLDocx xml = round.build();

  CHECK(contains(xml.styles,
                 "<w:docDefaults><w:rPrDefault><w:rPr><w:b /><w:bCs /></w:rPr>"
                 "</w:rPrDefault>"));
  CHECK(contains(xml.styles, "w:styleId=\"Quote\""));
}

TEST_CASE("reader: a package without word/styles.xml still reads") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("kept")));

  const std::string patched = without_part(builder.pack_to_string(), "word/styles.xml");

  docx::Docx round;
  REQUIRE_NOTHROW(round = docx::read_docx(to_bytes(patched)));

  const docx::XMLDocx xml = round.build();
  CHECK(contains(xml.document, ">kept<"));
  // The missing part is rebuilt with its default content, so the package the
  // reader hands back is still complete.
  CHECK(contains(xml.styles, "<w:styles"));
}

// ---------------------------------------------------------------------------
// Numbering
// ---------------------------------------------------------------------------

TEST_CASE("reader: numbering round trip") {
  docx::AbstractNumbering abstract(7);
  docx::Level level(0);
  level.start(1)
      .format("decimal")
      .text("%1.")
      .justification(docx::AlignmentType::Left)
      .indent(720);
  abstract.add_level(level);

  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("item")));
  builder.add_abstract_numbering(abstract);
  builder.add_numbering(docx::Numbering(3, 7));

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const docx::XMLDocx xml = round.build();

  CHECK(contains(xml.numberings, "<w:abstractNum w:abstractNumId=\"7\">"));
  CHECK(contains(xml.numberings, "<w:numFmt w:val=\"decimal\" />"));
  CHECK(contains(xml.numberings, "<w:lvlText w:val=\"%1.\" />"));
  CHECK(contains(xml.numberings, "<w:ind w:left=\"720\" w:right=\"0\" />"));
  CHECK(contains(xml.numberings, "<w:num w:numId=\"3\"><w:abstractNumId w:val=\"7\" />"));

  // The two abstract definitions and the two instances that were written are
  // read back exactly once - no duplicates and no re-injected defaults.
  CHECK(count_of(xml.numberings, "<w:abstractNum ") == 2);
  CHECK(count_of(xml.numberings, "<w:num ") == 2);
}

// ---------------------------------------------------------------------------
// Hyperlinks
// ---------------------------------------------------------------------------

TEST_CASE("reader: an external hyperlink round trip") {
  docx::reset_hyperlink_id();
  docx::Hyperlink link("https://example.com/a?b=1&c=2");
  link.add_run(docx::Run().add_text("example"));

  docx::Paragraph paragraph;
  paragraph.add_run(docx::Run().add_text("prefix"));
  paragraph.add_hyperlink(link);

  docx::Docx builder;
  builder.add_paragraph(paragraph);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const docx::XMLDocx xml = round.build();

  CHECK(contains(xml.document, "<w:hyperlink r:id=\""));
  CHECK(contains(xml.document, ">example<"));

  // The relationship id in the body and the one in word/_rels/document.xml.rels
  // have to agree, or Word reports a dangling r:id.
  const std::string rid = value_of(xml.document, "r:id=\"");
  REQUIRE(!rid.empty());
  CHECK(contains(xml.document_rels, "Id=\"" + rid + "\""));
  CHECK(contains(xml.document_rels, "Target=\"https://example.com/a?b=1&amp;c=2\""));
  CHECK(contains(xml.document_rels, "TargetMode=\"External\""));
  CHECK(contains(xml.document_rels, "relationships/hyperlink"));
}

TEST_CASE("reader: an anchor hyperlink round trip") {
  docx::reset_hyperlink_id();
  docx::Hyperlink link("ToC1", docx::HyperlinkType::Anchor);
  link.add_run(docx::Run().add_text("jump"));

  docx::Paragraph paragraph;
  paragraph.add_hyperlink(link);

  docx::Docx builder;
  builder.add_paragraph(paragraph);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const docx::XMLDocx xml = round.build();

  CHECK(contains(xml.document, "<w:hyperlink w:anchor=\"ToC1\" w:history=\"1\">"));
  CHECK(contains(xml.document, ">jump<"));
  // An anchor addresses a bookmark; it must not grow a relationship entry.
  CHECK(!contains(xml.document_rels, "Target=\"ToC1\""));
}

// ---------------------------------------------------------------------------
// Headers and footers
// ---------------------------------------------------------------------------

TEST_CASE("reader: a header round trip") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("body")));

  docx::Header header;
  header.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("header text")));
  builder.header(header);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const docx::XMLDocx xml = round.build();

  REQUIRE(xml.headers.size() == 1);
  CHECK(contains(xml.headers[0], ">header text<"));
  CHECK(contains(xml.document, "w:headerReference w:type=\"default\""));
  CHECK(contains(xml.document, ">body<"));
}

TEST_CASE("reader: a footer round trip") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("body")));

  docx::Footer footer;
  footer.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("footer text")));
  builder.footer(footer);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const docx::XMLDocx xml = round.build();

  REQUIRE(xml.footers.size() == 1);
  CHECK(contains(xml.footers[0], ">footer text<"));
  CHECK(contains(xml.document, "w:footerReference w:type=\"default\""));
}

TEST_CASE("reader: first/even header and footer references keep their type") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("body")));

  docx::Header first;
  first.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("first header")));
  builder.first_header(first);
  docx::Header even;
  even.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("even header")));
  builder.even_header(even);
  docx::Footer footer;
  footer.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("even footer")));
  builder.even_footer(footer);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const docx::XMLDocx xml = round.build();

  REQUIRE(xml.headers.size() == 2);
  REQUIRE(xml.footers.size() == 1);
  CHECK(contains(xml.document, "w:headerReference w:type=\"first\""));
  CHECK(contains(xml.document, "w:headerReference w:type=\"even\""));
  CHECK(contains(xml.document, "w:footerReference w:type=\"even\""));
  CHECK(contains(xml.headers[0], ">first header<"));
  CHECK(contains(xml.headers[1], ">even header<"));
}

TEST_CASE("reader: a hyperlink inside a header keeps its relationship part") {
  docx::reset_hyperlink_id();
  docx::Hyperlink link("https://example.com/head");
  link.add_run(docx::Run().add_text("site"));

  docx::Paragraph paragraph;
  paragraph.add_hyperlink(link);

  docx::Header header;
  header.add_paragraph(paragraph);

  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("body")));
  builder.header(header);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const docx::XMLDocx xml = round.build();

  REQUIRE(xml.headers.size() == 1);
  REQUIRE(xml.headers_rels.size() == 1);
  CHECK(contains(xml.headers[0], "<w:hyperlink r:id=\""));
  CHECK(contains(xml.headers_rels[0], "Target=\"https://example.com/head\""));
  CHECK(contains(xml.headers_rels[0], "TargetMode=\"External\""));
}

// ---------------------------------------------------------------------------
// Inline pictures
// ---------------------------------------------------------------------------

TEST_CASE("reader: an inline image round trip") {
  const std::string png("\x89PNG\r\n\x1a\n", 8);
  docx::Pic pic("rIdImage1", png);
  pic.size(914400, 457200);

  docx::Paragraph paragraph;
  paragraph.add_run(docx::Run().add_image(pic));

  docx::Docx builder;
  builder.add_paragraph(paragraph);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const docx::XMLDocx xml = round.build();

  // The media part is re-registered from the rebuilt model ...
  REQUIRE(xml.media.size() == 1);
  CHECK(xml.media[0].first == "image1.png");
  CHECK(xml.media[0].second == png);

  // ... and the drawing still references it with the same relationship id and
  // the same display geometry.
  CHECK(contains(xml.document_rels, "Id=\"rIdImage1\""));
  CHECK(contains(xml.document_rels, "media/image1.png"));
  CHECK(contains(xml.document, "r:embed=\"rIdImage1\""));
  CHECK(contains(xml.document, "<wp:extent cx=\"914400\" cy=\"457200\" />"));
}

TEST_CASE("reader: an image whose media part is missing is skipped") {
  const std::string png("\x89PNG\r\n\x1a\n", 8);
  docx::Pic pic("rIdImage1", png);
  pic.size(914400, 457200);

  docx::Docx builder;
  builder.add_paragraph(
      docx::Paragraph().add_run(docx::Run().add_text("before").add_image(pic)));

  const std::string patched =
      without_part(builder.pack_to_string(), "word/media/image1.png");

  docx::Docx round;
  REQUIRE_NOTHROW(round = docx::read_docx(to_bytes(patched)));
  const docx::XMLDocx xml = round.build();

  // The drawing is dropped, the run that carried it is not.
  CHECK(xml.media.empty());
  CHECK(!contains(xml.document, "r:embed="));
  CHECK(contains(xml.document, ">before<"));
}

TEST_CASE("reader: a header image resolves through the header rels part") {
  const std::string png("\x89PNG\r\n\x1a\n", 8);

  // Hand-built package: the image lives in the header and its relationship id
  // can only be resolved through word/_rels/header1.xml.rels.
  docx::ZipWriter zip = docx::ZipWriter::create_memory();
  zip.add_file("word/document.xml",
               R"xml(<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:t>body</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId5" /></w:sectPr></w:body></w:document>)xml");
  zip.add_file("word/_rels/document.xml.rels",
               R"xml(<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml" /></Relationships>)xml");
  zip.add_file("word/header1.xml",
               R"xml(<?xml version="1.0"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:p><w:r><w:drawing><wp:inline><wp:extent cx="9525" cy="19050" /><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdImage7" /></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="9525" cy="19050" /></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:hdr>)xml");
  zip.add_file("word/_rels/header1.xml.rels",
               R"xml(<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImage7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png" /></Relationships>)xml");
  zip.add_file("word/media/logo.png", png);
  zip.finish();

  docx::Docx round = docx::read_docx(to_bytes(zip.take_buffer()));
  const docx::XMLDocx xml = round.build();

  REQUIRE(xml.headers.size() == 1);
  // `Docx::build()` only registers media for the body today, so the header's
  // `r:embed` is carried through but not re-resolved here; what this checks is
  // that the reader resolved it against the header rels and kept the picture.
  CHECK(contains(xml.headers[0], "r:embed=\"rIdImage7\""));
  CHECK(contains(xml.headers[0], "<wp:extent cx=\"9525\" cy=\"19050\" />"));
  CHECK(contains(xml.document, ">body<"));
}

// ---------------------------------------------------------------------------
// Comments and footnotes
// ---------------------------------------------------------------------------

TEST_CASE("reader: comments and footnotes round trip") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("body")));

  docx::Comment comment(0, "author", "2020-01-01T00:00:00Z", "note text");
  comment.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("second para")));
  builder.add_comment(comment);
  builder.add_footnote(
      docx::Footnote(1, {docx::Paragraph().add_run(docx::Run().add_text("footnote body"))}));

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const docx::XMLDocx xml = round.build();

  CHECK(contains(xml.comments,
                 "<w:comment w:id=\"0\" w:author=\"author\" "
                 "w:date=\"2020-01-01T00:00:00Z\">"));
  CHECK(contains(xml.comments, ">note text<"));
  CHECK(contains(xml.comments, ">second para<"));
  CHECK(contains(xml.footnotes, "<w:footnote w:id=\"1\">"));
  CHECK(contains(xml.footnotes, ">footnote body<"));
}

TEST_CASE("reader: comment range markers survive") {
  docx::Paragraph paragraph;
  paragraph.add_run(docx::Run()
                        .add_text("marked")
                        .add_comment_range_start(0)
                        .add_comment_range_end(0));

  docx::Docx builder;
  builder.add_paragraph(paragraph);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const std::string xml = round.build().document;

  CHECK(contains(xml, "<w:commentRangeStart w:id=\"0\" />"));
  CHECK(contains(xml, "<w:commentRangeEnd w:id=\"0\" />"));
  CHECK(contains(xml, ">marked<"));
}

// ---------------------------------------------------------------------------
// Errors
// ---------------------------------------------------------------------------

TEST_CASE("reader: block-level wrappers are descended into, deletions are not") {
  // `w:sdt`/`w:ins` wrap live content, `w:del` holds removed content.
  const std::string body =
      "<w:sdt><w:sdtContent><w:p><w:r><w:t>inside control</w:t></w:r></w:p>"
      "</w:sdtContent></w:sdt>"
      "<w:ins w:id=\"1\" w:author=\"a\"><w:p><w:r><w:t>inserted</w:t></w:r></w:p></w:ins>"
      "<w:del w:id=\"2\" w:author=\"a\"><w:p><w:r><w:delText>deleted</w:delText></w:r></w:p></w:del>";

  docx::Docx base;
  base.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("anchor")));

  const std::string document =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
      "<w:body>" + body + "</w:body></w:document>";

  docx::Docx round =
      docx::read_docx(to_bytes(with_part(base.pack_to_string(), "word/document.xml", document)));
  const std::string rebuilt = round.build().document;

  CHECK(contains(rebuilt, ">inside control<"));
  CHECK(contains(rebuilt, ">inserted<"));
  CHECK(!contains(rebuilt, ">deleted<"));
}

TEST_CASE("reader: a sectPr inside pPr becomes a section-level paragraph property") {
  const std::string body =
      "<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"1000\" w:h=\"2000\" /></w:sectPr></w:pPr>"
      "<w:r><w:t>section break</w:t></w:r></w:p>";

  docx::Docx base;
  base.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("anchor")));

  const std::string document =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
      "<w:body>" + body + "</w:body></w:document>";

  docx::Docx round =
      docx::read_docx(to_bytes(with_part(base.pack_to_string(), "word/document.xml", document)));
  const std::string rebuilt = round.build().document;

  CHECK(contains(rebuilt, "<w:sectPr>"));
  CHECK(contains(rebuilt, "<w:pgSz w:w=\"1000\" w:h=\"2000\" />"));
}

TEST_CASE("reader: core properties survive a round trip") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("body")));
  builder.title("A title");
  builder.creator("An author");
  builder.created_at("2020-02-02T00:00:00Z");

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const std::string core = round.build().core;

  CHECK(contains(core, ">A title<"));
  CHECK(contains(core, ">An author<"));
  CHECK(contains(core, "2020-02-02T00:00:00Z"));
}

TEST_CASE("reader: custom properties survive a round trip") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("body")));
  builder.custom_property("Project", "docx-cpp");

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const std::string custom = round.build().custom;

  CHECK(contains(custom, "name=\"Project\""));
  CHECK(contains(custom, ">docx-cpp<"));
}

TEST_CASE("reader: settings survive a round trip") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("body")));
  builder.doc_id("ABC123");

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const std::string settings = round.build().settings;

  // The writer wraps the id in braces; the reader must not double them.
  CHECK(contains(settings, "w15:val=\"{ABC123}\""));
  CHECK(!contains(settings, "{{"));
}

TEST_CASE("reader: a nested table inside a cell survives the round trip") {
  const std::string inner =
      "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\" /></w:tblPr><w:tblGrid />"
      "<w:tr><w:tc><w:p><w:r><w:t>deep</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
  const std::string body =
      "<w:tbl><w:tblPr />"
      "<w:tr><w:tc><w:p><w:r><w:t>outer</w:t></w:r></w:p>" + inner + "</w:tc></w:tr>"
      "</w:tbl>";

  docx::Docx base;
  base.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("anchor")));

  const std::string document =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
      "<w:body>" + body + "</w:body></w:document>";

  docx::Docx round =
      docx::read_docx(to_bytes(with_part(base.pack_to_string(), "word/document.xml", document)));
  const std::string rebuilt = round.build().document;

  CHECK(count_of(rebuilt, "<w:tbl>") == 2);
  CHECK(contains(rebuilt, ">outer<"));
  CHECK(contains(rebuilt, ">deep<"));
  // The outer cell holds a paragraph and a table, so the writer adds no filler.
  CHECK(count_of(rebuilt, "<w:tc>") == 2);
}

TEST_CASE("reader: a docVar value with quotes is re-escaped, not emitted raw") {
  // Word stores arbitrary JSON in `w:docVar`, so the decoded value contains
  // quotes; writing it back unescaped would produce an unparseable part.
  const std::string settings =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<w:settings xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
      "<w:docVars><w:docVar w:name=\"comment\" w:val=\"{&quot;id&quot;:&quot;abc&quot;}\"/>"
      "</w:docVars></w:settings>";

  docx::Docx base;
  base.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("body")));

  const std::string package = with_part(base.pack_to_string(), "word/settings.xml", settings);

  // Reading succeeds only if the rebuilt part is well-formed.
  docx::Docx round = docx::read_docx(to_bytes(package));
  const std::string rebuilt = round.build().settings;

  CHECK(contains(rebuilt, "w:name=\"comment\""));
  CHECK(contains(rebuilt, "&quot;id&quot;"));
  CHECK(!contains(rebuilt, "{\"id\""));
}

TEST_CASE("reader: table look, grid slots and cell noWrap survive a round trip") {
  docx::Table table;
  docx::TableLook look;
  look.val = std::string("04A0");
  look.first_row = true;
  look.no_v_band = true;
  table.property().look(look);

  docx::TableRow row;
  row.property().grid_after(1);
  docx::TableCell cell;
  cell.property().no_wrap();
  cell.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("cell")));
  row.add_cell(cell);
  table.add_row(row);

  docx::Docx builder;
  builder.add_table(table);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const std::string rebuilt = round.build().document;

  CHECK(contains(rebuilt, "<w:tblLook w:val=\"04A0\""));
  CHECK(contains(rebuilt, "w:firstRow=\"1\""));
  CHECK(contains(rebuilt, "w:noVBand=\"1\""));
  CHECK(contains(rebuilt, "<w:gridAfter w:val=\"1\" />"));
  CHECK(contains(rebuilt, "<w:noWrap />"));
}

TEST_CASE("reader: footnote and endnote separator ids survive a round trip") {
  docx::Settings settings;
  settings.footnote_ids(std::vector<int>{-1, 0});
  settings.endnote_ids(std::vector<int>{-1, 0});

  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("body")));
  builder.settings(settings);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const std::string rebuilt = round.build().settings;

  CHECK(contains(rebuilt, "<w:footnotePr><w:footnote w:id=\"-1\" /><w:footnote w:id=\"0\" />"
                          "</w:footnotePr>"));
  CHECK(contains(rebuilt, "<w:endnotePr><w:endnote w:id=\"-1\" /><w:endnote w:id=\"0\" />"
                          "</w:endnotePr>"));
}

TEST_CASE("reader: tracked changes survive a round trip with their metadata") {
  docx::Insert insert;
  insert.id("7").author("alice").date("2021-01-01T00:00:00Z");
  insert.add_run(docx::Run().add_text("added"));

  docx::Delete deletion;
  deletion.id("8").author("bob").date("2021-02-02T00:00:00Z");
  deletion.add_text("removed");

  docx::Paragraph paragraph;
  paragraph.add_insert(insert);
  paragraph.add_delete(deletion);

  docx::Docx builder;
  builder.add_paragraph(paragraph);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const std::string rebuilt = round.build().document;

  CHECK(contains(rebuilt, "<w:ins w:id=\"7\" w:author=\"alice\" "
                          "w:date=\"2021-01-01T00:00:00Z\">"));
  CHECK(contains(rebuilt, "<w:del w:id=\"8\" w:author=\"bob\" "
                          "w:date=\"2021-02-02T00:00:00Z\">"));
  CHECK(contains(rebuilt, "<w:delText xml:space=\"preserve\">removed</w:delText>"));
  CHECK(contains(rebuilt, "<w:t xml:space=\"preserve\">added</w:t>"));
}

TEST_CASE("reader: a deletion nested inside an insertion survives") {
  const std::string body =
      "<w:p><w:ins w:id=\"2\" w:author=\"a1\" w:date=\"d1\">"
      "<w:del w:id=\"1\" w:author=\"a2\" w:date=\"d2\">"
      "<w:r><w:delText>Hello</w:delText></w:r></w:del></w:ins></w:p>";

  docx::Docx base;
  base.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("anchor")));

  const std::string document =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
      "<w:body>" + body + "</w:body></w:document>";

  docx::Docx round =
      docx::read_docx(to_bytes(with_part(base.pack_to_string(), "word/document.xml", document)));
  const std::string rebuilt = round.build().document;

  CHECK(contains(rebuilt, "<w:ins w:id=\"2\" w:author=\"a1\" w:date=\"d1\">"));
  CHECK(contains(rebuilt, "<w:del w:id=\"1\" w:author=\"a2\" w:date=\"d2\">"));
  CHECK(contains(rebuilt, ">Hello<"));
  CHECK(contains(rebuilt, "</w:del></w:ins>"));
}

TEST_CASE("reader: a complex field survives a round trip with its result") {
  docx::Field field = docx::Field::complex(" PAGE ");
  field.add_result_run(docx::Run().add_text("3"));

  docx::Paragraph paragraph;
  paragraph.add_field(field);

  docx::Docx builder;
  builder.add_paragraph(paragraph);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const std::string rebuilt = round.build().document;

  CHECK(contains(rebuilt, "<w:fldChar w:fldCharType=\"begin\" />"));
  CHECK(contains(rebuilt, "<w:instrText xml:space=\"preserve\"> PAGE </w:instrText>"));
  CHECK(contains(rebuilt, "<w:fldChar w:fldCharType=\"separate\" />"));
  CHECK(contains(rebuilt, "<w:fldChar w:fldCharType=\"end\" />"));
  CHECK(contains(rebuilt, ">3<"));
  // The run sequence is folded into one field, not left as loose runs.
  CHECK(count_of(rebuilt, "<w:instrText") == 1);
}

TEST_CASE("reader: a fldSimple field survives a round trip") {
  docx::Field field = docx::Field::simple(" PAGE ");
  field.add_result_run(docx::Run().add_text("9"));

  docx::Paragraph paragraph;
  paragraph.add_field(field);

  docx::Docx builder;
  builder.add_paragraph(paragraph);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const std::string rebuilt = round.build().document;

  CHECK(contains(rebuilt, "<w:fldSimple w:instr=\" PAGE \">"));
  CHECK(contains(rebuilt, ">9<"));
}

TEST_CASE("reader: a field split across runs is folded into one field") {
  // Word writes the begin / instruction / end steps as separate runs.
  const std::string body =
      "<w:p>"
      "<w:r><w:fldChar w:fldCharType=\"begin\" /></w:r>"
      "<w:r><w:instrText xml:space=\"preserve\"> NUMPAGES </w:instrText></w:r>"
      "<w:r><w:fldChar w:fldCharType=\"separate\" /></w:r>"
      "<w:r><w:t>12</w:t></w:r>"
      "<w:r><w:fldChar w:fldCharType=\"end\" /></w:r>"
      "</w:p>";

  docx::Docx base;
  base.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("anchor")));

  const std::string document =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
      "<w:body>" + body + "</w:body></w:document>";

  docx::Docx round =
      docx::read_docx(to_bytes(with_part(base.pack_to_string(), "word/document.xml", document)));
  const std::string rebuilt = round.build().document;

  CHECK(contains(rebuilt, "NUMPAGES"));
  CHECK(contains(rebuilt, ">12<"));
  CHECK(count_of(rebuilt, "w:fldCharType=\"begin\"") == 1);
  CHECK(count_of(rebuilt, "w:fldCharType=\"end\"") == 1);
}

TEST_CASE("reader: a floating picture survives with its position and wrap mode") {
  docx::Pic pic("rIdImage1", std::string("\x89PNG\r\n\x1a\n", 8));
  pic.size(9525, 9525);

  docx::AnchorInfo anchor;
  anchor.dist_l = 114300;
  anchor.relative_height = 251658240;
  anchor.horizontal.relative_from = docx::RelativeFrom::Margin;
  anchor.horizontal.offset = 798195;
  anchor.vertical.relative_from = docx::RelativeFrom::Paragraph;
  anchor.vertical.offset = 38100;
  anchor.wrap = docx::WrapType::Square;
  anchor.wrap_text = std::string("bothSides");
  anchor.doc_pr_name = "Figure 3";
  anchor.doc_pr_description = std::string("a cat");
  pic.anchor(anchor);

  docx::Paragraph paragraph;
  paragraph.add_run(docx::Run().add_image(pic));

  docx::Docx builder;
  builder.add_paragraph(paragraph);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const docx::XMLDocx xml = round.build();

  CHECK(contains(xml.document, "<wp:anchor "));
  CHECK(contains(xml.document, "distL=\"114300\""));
  CHECK(contains(xml.document, "<wp:positionH relativeFrom=\"margin\">"));
  CHECK(contains(xml.document, "<wp:posOffset>798195</wp:posOffset>"));
  CHECK(contains(xml.document, "<wp:wrapSquare wrapText=\"bothSides\" />"));
  CHECK(contains(xml.document, "name=\"Figure 3\""));
  CHECK(contains(xml.document, "descr=\"a cat\""));
  CHECK(!contains(xml.document, "<wp:inline"));
  // The media part and its relationship are still registered.
  REQUIRE(xml.media.size() == 1);
  CHECK(contains(xml.document_rels, "media/image1.png"));
}

TEST_CASE("reader: a VML text box is kept verbatim") {
  const std::string body =
      "<w:p><w:r><w:pict><v:shape id=\"box1\" style=\"width:100pt;height:50pt\">"
      "<v:textbox><w:txbxContent><w:p><w:r><w:t>inside</w:t></w:r></w:p>"
      "</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>";

  docx::Docx base;
  base.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("anchor")));

  const std::string document =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\""
      " xmlns:v=\"urn:schemas-microsoft-com:vml\">"
      "<w:body>" + body + "</w:body></w:document>";

  docx::Docx round =
      docx::read_docx(to_bytes(with_part(base.pack_to_string(), "word/document.xml", document)));
  const std::string rebuilt = round.build().document;

  CHECK(contains(rebuilt, "<w:pict>"));
  CHECK(contains(rebuilt, "v:textbox"));
  CHECK(contains(rebuilt, "inside"));
}

TEST_CASE("reader: an AlternateContent choice is read and the fallback skipped") {
  const std::string body =
      "<w:p><w:r><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/"
      "markup-compatibility/2006\"><mc:Choice Requires=\"wps\"><w:t>chosen</w:t></mc:Choice>"
      "<mc:Fallback><w:t>legacy</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>";

  docx::Docx base;
  base.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("anchor")));

  const std::string document =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
      "<w:body>" + body + "</w:body></w:document>";

  docx::Docx round =
      docx::read_docx(to_bytes(with_part(base.pack_to_string(), "word/document.xml", document)));
  const std::string rebuilt = round.build().document;

  CHECK(contains(rebuilt, ">chosen<"));
  CHECK(!contains(rebuilt, "legacy"));
}

TEST_CASE("reader: commentsExtended survives a round trip") {
  docx::CommentsExtended extended;
  extended.add(docx::CommentEx("00000064"));
  extended.add(docx::CommentEx("00000066", true).parent_para_id("00000064"));

  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("body")));
  builder.comments_extended(extended);

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const docx::XMLDocx xml = round.build();

  CHECK(contains(xml.comments_extended, "w15:paraId=\"00000064\""));
  CHECK(contains(xml.comments_extended, "w15:paraId=\"00000066\""));
  CHECK(contains(xml.comments_extended, "w15:paraIdParent=\"00000064\""));
  CHECK(contains(xml.comments_extended, "w15:done=\"1\""));
}

TEST_CASE("reader: an unmodelled part (a chart) survives a round trip") {
  docx::XMLDocx::ExtraPart chart;
  chart.name = "word/charts/chart1.xml";
  chart.content = "<c:chartSpace xmlns:c=\"chart\"/>";
  chart.rel_id = "rIdChart1";
  chart.rel_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
  chart.rel_target = "charts/chart1.xml";
  chart.content_type = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("with a chart")));
  builder.extra_parts(std::vector<docx::XMLDocx::ExtraPart>(1, chart));

  docx::Docx round = docx::read_docx(to_bytes(builder.pack_to_string()));
  const docx::XMLDocx xml = round.build();

  REQUIRE(xml.extra_parts.size() == 1);
  CHECK(xml.extra_parts[0].name == "word/charts/chart1.xml");
  CHECK(xml.extra_parts[0].rel_id == "rIdChart1");
  CHECK(contains(xml.document_rels, "charts/chart1.xml"));
  CHECK(contains(xml.content_type, "/word/charts/chart1.xml"));
  // The payload is carried byte for byte.
  CHECK(xml.extra_parts[0].content == "<c:chartSpace xmlns:c=\"chart\"/>");
}

TEST_CASE("reader: rejects a package without word/document.xml") {
  docx::ZipWriter zip = docx::ZipWriter::create_memory();
  zip.add_file("hello.txt", "not a docx");
  zip.finish();

  const std::string bytes = zip.take_buffer();
  CHECK_THROWS_AS(docx::read_docx(to_bytes(bytes)), docx::ReadDocxError);
}

TEST_CASE("reader: a malformed part is reported with its name") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("x")));

  const std::string patched =
      with_part(builder.pack_to_string(), "word/styles.xml", "<w:styles");
  try {
    docx::read_docx(to_bytes(patched));
    FAIL("expected a ReadDocxError for a malformed word/styles.xml");
  } catch (const docx::ReadDocxError& error) {
    CHECK(contains(error.what(), "word/styles.xml"));
  }
}

TEST_CASE("reader: a document part with the wrong root is reported") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("x")));

  const std::string patched = with_part(builder.pack_to_string(), "word/document.xml",
                                        "<?xml version=\"1.0\"?><w:notADocument />");
  try {
    docx::read_docx(to_bytes(patched));
    FAIL("expected a ReadDocxError for a wrong document root element");
  } catch (const docx::ReadDocxError& error) {
    CHECK(contains(error.what(), "word/document.xml"));
  }
}

TEST_CASE("reader: a corrupt archive is rejected as a ReadDocxError") {
  const std::vector<std::uint8_t> garbage(64, 0x7f);
  CHECK_THROWS_AS(docx::read_docx(garbage), docx::ReadDocxError);
  CHECK_THROWS_AS(docx::read_docx(static_cast<const void*>(nullptr), 0),
                  docx::ReadDocxError);
}

TEST_CASE("reader: the path overload reads what pack wrote") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("on disk")));

  const std::string path = "reader_roundtrip_test.docx";
  builder.pack(path);

  docx::Docx round = docx::read_docx(path);
  CHECK(contains(round.build().document, ">on disk<"));

  std::remove(path.c_str());
  CHECK_THROWS_AS(docx::read_docx(std::string("reader_missing_test.docx")),
                  docx::ReadDocxError);
}

TEST_CASE("reader: archive entry names longer than 511 bytes survive") {
  docx::ZipWriter writer = docx::ZipWriter::create_memory();
  const std::string long_name(600, 'a');
  writer.add_file(long_name, "payload");
  writer.finish();

  docx::ZipReader reader(to_bytes(writer.take_buffer()));
  const std::vector<std::string> names = reader.names();
  REQUIRE(names.size() == 1);
  CHECK(names[0] == long_name);
  CHECK(reader.read(long_name) == "payload");
}
