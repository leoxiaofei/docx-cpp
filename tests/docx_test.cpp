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

TEST_CASE("docx: pack writes a file that can be read back") {
  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("on disk")));

  const std::string path = "docx_roundtrip_test.docx";
  builder.pack(path);

  docx::ZipReader reader(path);
  CHECK(reader.has("word/document.xml"));
  CHECK(contains(reader.read("word/document.xml"), ">on disk<"));
}
