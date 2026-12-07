// Reader tests: parse a package that this library produced and check that the
// model survives the round trip.

#include <doctest/doctest.h>

#include <cstdint>
#include <string>
#include <vector>

#include "docx/docx.h"
#include "docx/reader.h"

namespace {

std::vector<std::uint8_t> to_bytes(const std::string& s) {
  return std::vector<std::uint8_t>(s.begin(), s.end());
}

}  // namespace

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

TEST_CASE("reader: rejects a package without word/document.xml") {
  docx::ZipWriter zip = docx::ZipWriter::create_memory();
  zip.add_file("hello.txt", "not a docx");
  zip.finish();

  const std::string bytes = zip.take_buffer();
  CHECK_THROWS_AS(docx::read_docx(to_bytes(bytes)), docx::ReadDocxError);
}
