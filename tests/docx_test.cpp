// End-to-end tests: a whole document part, a whole package, and the archive.
//
// The expected document.xml is the literal golden string from the docx-rs
// `documents/document.rs` test, so this catches any drift in the element order
// of the layers below.

#include <doctest/doctest.h>

#include <string>
#include <vector>

#include "docx/docx.h"
#include "docx/zipper.h"

namespace {

// Golden output of docx-rs for
//   Document::new().add_paragraph(Paragraph::new().add_run(Run::new().add_text("Hello")))
const char* const kExpectedDocument =
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
    "<w:document xmlns:o=\"urn:schemas-microsoft-com:office:office\" "
    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
    "xmlns:v=\"urn:schemas-microsoft-com:vml\" "
    "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" "
    "xmlns:w10=\"urn:schemas-microsoft-com:office:word\" "
    "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" "
    "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" "
    "xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" "
    "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" "
    "xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\" "
    "xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" "
    "xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\" "
    "mc:Ignorable=\"w14 wp14\">"
    "<w:body>"
    "<w:p w14:paraId=\"12345678\"><w:pPr><w:rPr /></w:pPr>"
    "<w:r><w:rPr /><w:t xml:space=\"preserve\">Hello</w:t></w:r></w:p>"
    "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\" />"
    "<w:pgMar w:top=\"1985\" w:right=\"1701\" w:bottom=\"1701\" w:left=\"1701\" "
    "w:header=\"851\" w:footer=\"992\" w:gutter=\"0\" />"
    "<w:cols w:space=\"425\" w:num=\"1\" /></w:sectPr>"
    "</w:body></w:document>";

bool contains(const std::string& haystack, const std::string& needle) {
  return haystack.find(needle) != std::string::npos;
}

std::size_t count_of(const std::string& haystack, const std::string& needle) {
  std::size_t count = 0;
  std::size_t at = 0;
  while ((at = haystack.find(needle, at)) != std::string::npos) {
    ++count;
    at += needle.size();
  }
  return count;
}

}  // namespace

TEST_CASE("document: hello world matches the docx-rs golden string") {
  docx::Document document;
  document.add_paragraph(
      docx::Paragraph().add_run(docx::Run().add_text("Hello")));

  const std::string xml = document.build();
  CHECK(xml == kExpectedDocument);
}

TEST_CASE("docx: build fills every required package part") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("Hello")));

  const docx::XMLDocx xml = builder.build();

  CHECK(contains(xml.content_type, "<Types"));
  CHECK(contains(xml.content_type, "/word/document.xml"));
  CHECK(contains(xml.rels, "officeDocument"));
  CHECK(contains(xml.document, "<w:document"));
  CHECK(contains(xml.document, "<w:t xml:space=\"preserve\">Hello</w:t>"));
  CHECK(contains(xml.document_rels, "styles.xml"));
  CHECK(contains(xml.core, "<cp:coreProperties"));
  CHECK(contains(xml.app, "<Properties"));
  CHECK(contains(xml.custom, "<Properties"));
  CHECK(!xml.styles.empty());
  CHECK(!xml.settings.empty());
  CHECK(!xml.numberings.empty());
  CHECK(!xml.font_table.empty());
}

TEST_CASE("docx: two paragraphs are serialized in insertion order") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("first")));
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("second")));

  const std::string xml = builder.build().document;
  const std::size_t first = xml.find("first");
  const std::size_t second = xml.find("second");
  REQUIRE(first != std::string::npos);
  REQUIRE(second != std::string::npos);
  CHECK(first < second);
}

TEST_CASE("docx: escape sequences survive the whole pipeline") {
  docx::Docx builder;
  builder.add_paragraph(
      docx::Paragraph().add_run(docx::Run().add_text("a < b & c > d \"quoted\"")));

  const std::string xml = builder.build().document;
  CHECK(contains(xml, "a &lt; b &amp; c &gt; d &quot;quoted&quot;"));
}

TEST_CASE("docx: a header adds a part and a relationship") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("body")));

  docx::Header header;
  header.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("head")));
  builder.header(header);

  const docx::XMLDocx xml = builder.build();
  REQUIRE(xml.headers.size() == 1);
  CHECK(contains(xml.headers[0], "<w:hdr"));
  CHECK(contains(xml.headers[0], ">head<"));
  CHECK(contains(xml.document, "<w:headerReference"));
  CHECK(contains(xml.document_rels, "header1.xml"));
  CHECK(contains(xml.content_type, "/word/header1.xml"));
}

TEST_CASE("zip: pack_to_string produces a readable archive") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("zipped")));

  const std::string bytes = builder.pack_to_string();
  REQUIRE(bytes.size() > 0);

  const std::vector<std::uint8_t> data(bytes.begin(), bytes.end());
  docx::ZipReader reader(data);

  CHECK(reader.has("[Content_Types].xml"));
  CHECK(reader.has("word/document.xml"));
  CHECK(reader.has("word/styles.xml"));
  CHECK(reader.has("_rels/.rels"));

  const std::string document = reader.read("word/document.xml");
  CHECK(contains(document, ">zipped<"));
}

TEST_CASE("docx: an external hyperlink gets a relationship entry") {
  docx::reset_hyperlink_id();  // ids come from a process-wide counter, as in docx-rs
  docx::Hyperlink link("https://example.com/a?b=1&c=2");
  link.add_run(docx::Run().add_text("example"));

  docx::Paragraph paragraph;
  paragraph.add_hyperlink(link);

  docx::Docx builder;
  builder.add_paragraph(paragraph);

  const docx::XMLDocx xml = builder.build();

  // The body reference and the relationship must agree, or Word reports a
  // dangling r:id.
  CHECK(contains(xml.document, "r:id=\"rIdHyperlink1\""));
  CHECK(contains(xml.document_rels, "Id=\"rIdHyperlink1\""));
  CHECK(contains(xml.document_rels, "TargetMode=\"External\""));
  CHECK(contains(xml.document_rels, "relationships/hyperlink"));
  // The target is escaped once, at construction.
  CHECK(contains(xml.document_rels, "https://example.com/a?b=1&amp;c=2"));
}

TEST_CASE("docx: an internal anchor needs no relationship") {
  docx::reset_hyperlink_id();
  docx::Hyperlink link("Anchor1", docx::HyperlinkType::Anchor);
  link.add_run(docx::Run().add_text("jump"));

  docx::Paragraph paragraph;
  paragraph.add_hyperlink(link);

  docx::Docx builder;
  builder.add_paragraph(paragraph);

  const docx::XMLDocx xml = builder.build();
  CHECK(contains(xml.document, "w:anchor=\"Anchor1\""));
  CHECK(!contains(xml.document_rels, "rIdHyperlink"));
}

TEST_CASE("docx: a hyperlink in a header emits a header rels part") {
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

  const docx::XMLDocx xml = builder.build();
  REQUIRE(xml.headers_rels.size() == 1);
  CHECK(!xml.headers_rels[0].empty());
  CHECK(contains(xml.headers_rels[0], "rIdHyperlink1"));
}

TEST_CASE("docx: an image adds a media part and an image relationship") {
  docx::Docx builder;
  docx::Pic pic("rIdImage1", std::string("\x89PNG\r\n\x1a\n", 8));
  pic.size(9525, 9525).name("pixel");

  docx::Paragraph paragraph;
  paragraph.add_run(docx::Run().add_image(pic));
  builder.add_paragraph(paragraph);

  const docx::XMLDocx xml = builder.build();

  REQUIRE(xml.media.size() == 1);
  CHECK(xml.media[0].first == "image1.png");
  CHECK(contains(xml.document, "<w:drawing>"));
  CHECK(contains(xml.document, "r:embed=\"rIdImage1\""));
  CHECK(contains(xml.document, "cx=\"9525\" cy=\"9525\""));
  CHECK(contains(xml.document_rels, "media/image1.png"));
  CHECK(contains(xml.content_type, "image/png"));
}

TEST_CASE("docx: comments land in word/comments.xml") {
  docx::Docx builder;

  docx::Paragraph paragraph;
  paragraph.add_run(docx::Run().add_comment_range_start(0));
  paragraph.add_run(docx::Run().add_text("reviewed"));
  paragraph.add_run(docx::Run().add_comment_range_end(0));
  builder.add_paragraph(paragraph);

  docx::Comments comments;
  comments.add_comment(docx::Comment(0, "leoxiaofei", "2026-01-01T00:00:00Z", "a note"));
  builder.comments(comments);

  const docx::XMLDocx xml = builder.build();

  CHECK(contains(xml.document, "<w:commentRangeStart w:id=\"0\" />"));
  CHECK(contains(xml.document, "<w:commentRangeEnd w:id=\"0\" />"));
  CHECK(contains(xml.comments, "<w:comment w:id=\"0\""));
  CHECK(contains(xml.comments, "w:author=\"leoxiaofei\""));
  CHECK(contains(xml.comments, ">a note<"));
  CHECK(contains(xml.content_type, "/word/comments.xml"));
}

TEST_CASE("docx: footnotes land in word/footnotes.xml") {
  docx::Docx builder;

  docx::Paragraph paragraph;
  paragraph.add_run(docx::Run().add_text("text"));
  paragraph.add_run(docx::Run().add_footnote_reference(2));
  builder.add_paragraph(paragraph);

  docx::Footnotes footnotes;
  footnotes.add_footnote(docx::Footnote(
      2, std::vector<docx::Paragraph>(
             1, docx::Paragraph().add_run(docx::Run().add_text("the note")))));
  builder.footnotes(footnotes);

  const docx::XMLDocx xml = builder.build();

  CHECK(contains(xml.document, "<w:footnoteReference w:id=\"2\" />"));
  // docx-rs applies the FootnoteReference character style to the anchor run.
  CHECK(contains(xml.document, "w:rStyle w:val=\"FootnoteReference\""));
  CHECK(contains(xml.footnotes, "<w:footnote w:id=\"2\">"));
  CHECK(contains(xml.footnotes, ">the note<"));
  CHECK(contains(xml.content_type, "/word/footnotes.xml"));
}

TEST_CASE("docx: a table style carries tcPr then tblPr") {
  docx::Style table_style("TableStyle1", docx::StyleType::Table);
  table_style.name("Table Style");

  docx::Styles styles;
  styles.add_style(table_style);

  const std::string xml = styles.build();
  const std::size_t tc = xml.find("<w:tcPr");
  const std::size_t tbl = xml.find("<w:tblPr");

  REQUIRE(tc != std::string::npos);
  REQUIRE(tbl != std::string::npos);
  // docx-rs writes the cell properties before the table properties.
  CHECK(tc < tbl);
  CHECK(contains(xml, "<w:tcPr />"));
}

TEST_CASE("docx: a paragraph style has no table properties") {
  docx::Style paragraph_style("Heading9", docx::StyleType::Paragraph);
  paragraph_style.name("Heading 9");

  docx::Styles styles;
  styles.add_style(paragraph_style);

  const std::string xml = styles.build();
  CHECK(!contains(xml, "<w:tblPr"));
  CHECK(!contains(xml, "<w:tcPr"));
}

TEST_CASE("docx: pack writes a file that can be read back") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("on disk")));

  const std::string path = "docx_roundtrip_test.docx";
  builder.pack(path);

  docx::ZipReader reader(path);
  CHECK(reader.has("word/document.xml"));
  CHECK(contains(reader.read("word/document.xml"), ">on disk<"));
}

TEST_CASE("docx: a content control wraps its content in sdtPr and sdtContent") {
  docx::SdtProperties properties;
  properties.alias("Name").tag("name").id(3);
  properties.lock(docx::SdtLockType::SdtLocked);

  docx::StructuredDataTag control;
  control.properties(properties);
  control.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("value")));

  docx::Docx builder;
  builder.add_content_control(control);

  const docx::XMLDocx xml = builder.build();

  CHECK(contains(xml.document, "<w:sdt><w:sdtPr>"));
  CHECK(contains(xml.document, "<w:alias w:val=\"Name\" />"));
  CHECK(contains(xml.document, "<w:tag w:val=\"name\" />"));
  CHECK(contains(xml.document, "<w:id w:val=\"3\" />"));
  CHECK(contains(xml.document, "<w:lock w:val=\"sdtLocked\" />"));
  CHECK(contains(xml.document, "<w:sdtContent><w:p"));
  CHECK(contains(xml.document, ">value<"));
  CHECK(contains(xml.document, "</w:sdtContent></w:sdt>"));
}

TEST_CASE("docx: commentsExtended is written only when it has entries") {
  docx::Docx plain;
  plain.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("no comments")));
  const docx::XMLDocx without = plain.build();
  CHECK(without.comments_extended.empty());
  CHECK(!contains(without.document_rels, "commentsExtended"));
  CHECK(!contains(without.content_type, "commentsExtended"));

  docx::CommentsExtended extended;
  extended.add(docx::CommentEx("00000064"));
  extended.add(docx::CommentEx("00000066").parent_para_id("00000064"));

  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("with comments")));
  builder.comments_extended(extended);

  const docx::XMLDocx xml = builder.build();
  CHECK(contains(xml.comments_extended, "<w15:commentsEx "));
  CHECK(contains(xml.comments_extended, "<w15:commentEx w15:paraId=\"00000064\" w15:done=\"0\" />"));
  CHECK(contains(xml.comments_extended,
                 "w15:paraId=\"00000066\" w15:paraIdParent=\"00000064\" w15:done=\"0\" />"));
  CHECK(contains(xml.document_rels, "commentsExtended.xml"));
  CHECK(contains(xml.content_type, "/word/commentsExtended.xml"));
}

TEST_CASE("docx: an unmodelled part keeps its relationship and content type") {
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

  const docx::XMLDocx xml = builder.build();
  CHECK(contains(xml.document_rels, "rIdChart1"));
  CHECK(contains(xml.document_rels, "charts/chart1.xml"));
  CHECK(contains(xml.content_type, "/word/charts/chart1.xml"));
  REQUIRE(xml.extra_parts.size() == 1);
  CHECK(xml.extra_parts[0].name == "word/charts/chart1.xml");
}

TEST_CASE("docx: pictures and hyperlinks inside a table cell get relationships") {
  docx::Paragraph cell_paragraph;
  cell_paragraph.add_hyperlink(docx::Hyperlink("https://example.com/", docx::HyperlinkType::External));

  docx::Pic pic("rIdImage1", std::string("\x89PNG\r\n\x1a\n", 8));
  pic.size(9525, 9525);
  cell_paragraph.add_run(docx::Run().add_image(pic));

  docx::TableCell cell;
  cell.add_paragraph(cell_paragraph);
  docx::TableRow row;
  row.add_cell(cell);
  docx::Table table;
  table.add_row(row);

  docx::Docx builder;
  builder.add_table(table);
  const docx::XMLDocx xml = builder.build();

  // A drawing inside a cell still references its media part by id, so the
  // relationship has to exist or Word shows a broken picture.
  CHECK(contains(xml.document, "r:embed=\"rIdImage1\""));
  CHECK(contains(xml.document_rels, "rIdImage1"));
  CHECK(contains(xml.document_rels, "media/image1.png"));
  REQUIRE(xml.media.size() == 1);

  // Same for an external hyperlink inside a cell.
  CHECK(contains(xml.document, "<w:hyperlink r:id="));
  CHECK(contains(xml.document_rels, "relationships/hyperlink"));
}

TEST_CASE("docx: a JPEG keeps its own extension and content type") {
  // A JPEG handed back by the reader must not be relabelled as a PNG: the bytes
  // would no longer match the declared content type.
  const std::string jpeg("\xFF\xD8\xFF\xE0", 4);
  docx::Pic pic("rIdImage1", jpeg);
  pic.size(9525, 9525);

  docx::Paragraph paragraph;
  paragraph.add_run(docx::Run().add_image(pic));
  docx::Docx builder;
  builder.add_paragraph(paragraph);

  const docx::XMLDocx xml = builder.build();
  REQUIRE(xml.media.size() == 1);
  CHECK(xml.media[0].first == "image1.jpeg");
  CHECK(contains(xml.document_rels, "media/image1.jpeg"));
  CHECK(contains(xml.content_type, "image/jpeg"));
}

TEST_CASE("docx: a picture with no explicit size takes it from the image bytes") {
  // The canonical 1x1 transparent PNG.
  const std::string png(
      "\x89PNG\r\n\x1a\n\x00\x00\x00\x0DIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00"
      "\x1F\x15\xC4\x89\x00\x00\x00\x0AIDATx\x9C" "c\x00\x01\x00\x00\x05\x00\x01\x0D\x0A\x2D\xB4"
      "\x00\x00\x00\x00IEND\xAE\x42\x60\x82",
      67);
  docx::Pic pic("rIdImage1", png);  // no size() call

  docx::Paragraph paragraph;
  paragraph.add_run(docx::Run().add_image(pic));
  docx::Docx builder;
  builder.add_paragraph(paragraph);

  const docx::XMLDocx xml = builder.build();
  // 1 px at 96 dpi = 9525 EMU; a zero extent would make the picture invisible.
  CHECK(contains(xml.document, "cx=\"9525\" cy=\"9525\""));
  CHECK(xml.media[0].first == "image1.png");
}

TEST_CASE("docx: generated paragraph ids are unique within a part") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_text("one"));
  builder.add_paragraph(docx::Paragraph().add_text("two"));

  const std::string xml = builder.build().document;
  CHECK(contains(xml, "w14:paraId=\"12345678\""));
  CHECK(contains(xml, "w14:paraId=\"12345679\""));
  CHECK(!contains(xml, "w14:paraId=\"12345678\"><w:pPr><w:rPr /></w:pPr></w:p><w:p w14:paraId=\"12345678\""));
}

TEST_CASE("docx: a preserved numeric hyperlink rId is not reused") {
  docx::reset_hyperlink_id();
  docx::Hyperlink link("https://example.com");
  link.rid("rId1");  // what a reader sees in a real Word package

  docx::Paragraph paragraph;
  paragraph.add_hyperlink(link);
  docx::Docx builder;
  builder.add_paragraph(paragraph);

  const docx::XMLDocx xml = builder.build();
  CHECK(count_of(xml.document_rels, "Id=\"rId1\"") == 1);
  CHECK(contains(xml.document_rels, "relationships/hyperlink"));
  CHECK(!contains(xml.document_rels, "Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\""));
}

TEST_CASE("docx: an extra part rId is not reused by a generated part") {
  docx::XMLDocx::ExtraPart part;
  part.name = "word/charts/chart1.xml";
  part.content = "<chart />";
  part.rel_id = "rId1";
  part.rel_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
  part.rel_target = "charts/chart1.xml";
  part.content_type = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

  docx::Docx builder;
  builder.extra_parts(std::vector<docx::XMLDocx::ExtraPart>(1, part));
  const docx::XMLDocx xml = builder.build();

  CHECK(count_of(xml.document_rels, "Id=\"rId1\"") == 1);
  CHECK(contains(xml.document_rels, "chart1.xml"));
}

TEST_CASE("docx: copying a linked paragraph emits one relationship") {
  docx::reset_hyperlink_id();
  docx::Hyperlink link("https://example.com/twice");
  docx::Paragraph paragraph;
  paragraph.add_hyperlink(link);

  docx::Docx builder;
  builder.add_paragraph(paragraph);
  builder.add_paragraph(paragraph);

  const docx::XMLDocx xml = builder.build();
  CHECK(count_of(xml.document, "r:id=\"rIdHyperlink1\"") == 2);
  CHECK(count_of(xml.document_rels, "Id=\"rIdHyperlink1\"") == 1);
}

TEST_CASE("docx: two JPEGs declare the jpeg content type once") {
  const std::string jpeg("\xFF\xD8\xFF\xE0", 4);
  docx::Docx builder;
  docx::Paragraph paragraph;
  paragraph.add_run(docx::Run().add_image(docx::Pic("rIdImage1", jpeg)));
  paragraph.add_run(docx::Run().add_image(docx::Pic("rIdImage2", jpeg)));
  builder.add_paragraph(paragraph);

  const docx::XMLDocx xml = builder.build();
  REQUIRE(xml.media.size() == 2);
  CHECK(count_of(xml.content_type, "Extension=\"jpeg\"") == 1);
}

TEST_CASE("docx: a header-only JPEG declares image/jpeg in Content_Types") {
  const std::string jpeg("\xFF\xD8\xFF\xE0", 4);
  docx::Header header;
  header.add_paragraph(
      docx::Paragraph().add_run(docx::Run().add_image(docx::Pic("rIdImageHeader", jpeg))));

  docx::Docx builder;
  builder.header(header);
  const docx::XMLDocx xml = builder.build();

  REQUIRE(xml.media.size() == 1);
  CHECK(xml.media[0].first == "image1.jpeg");
  REQUIRE(xml.headers_rels.size() == 1);
  CHECK(contains(xml.headers_rels[0], "media/image1.jpeg"));
  CHECK(contains(xml.content_type, "Extension=\"jpeg\""));
  CHECK(contains(xml.content_type, "image/jpeg"));
}

TEST_CASE("docx: user-supplied strings in attributes are escaped") {
  docx::Docx builder;
  builder.created_at("2026-01-01T00:00:00Z&x");
  docx::Comment comment(1, "author", "2026-01-01T00:00:00Z\"x", "text");
  builder.add_comment(comment);
  builder.add_bookmark_start(7, "a&b");
  docx::Hyperlink link("jump&here", docx::HyperlinkType::Anchor);
  docx::Paragraph paragraph;
  paragraph.add_hyperlink(link);
  builder.add_paragraph(paragraph);

  const docx::XMLDocx xml = builder.build();
  CHECK(contains(xml.core, "2026-01-01T00:00:00Z&amp;x"));
  CHECK(contains(xml.comments, "w:date=\"2026-01-01T00:00:00Z&quot;x\""));
  CHECK(contains(xml.document, "w:name=\"a&amp;b\""));
  CHECK(contains(xml.document, "w:anchor=\"jump&amp;here\""));
}
