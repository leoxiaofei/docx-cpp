// The "whole document" test: one package that uses every feature this library
// supports, read back and written again.
//
// The per-module tests check each element in isolation. This one checks that they
// survive *together*: relationships compete for ids, media is collected across
// body/header/footer, and a bug in one part can corrupt the numbering of
// another. It also pins the round trip itself -- reading a document this library
// wrote and writing it again must be byte-identical, which is the property the
// fixture sweep asserts for foreign documents.
#include <cstdint>
#include <string>
#include <vector>

#include "doctest/doctest.h"
#include "docx/docx.h"
#include "docx/reader.h"

namespace {

bool contains(const std::string& haystack, const std::string& needle) {
  return haystack.find(needle) != std::string::npos;
}

std::size_t count_of(const std::string& haystack, const std::string& needle) {
  std::size_t total = 0;
  for (std::size_t at = haystack.find(needle); at != std::string::npos;
       at = haystack.find(needle, at + needle.size())) {
    ++total;
  }
  return total;
}

std::vector<std::uint8_t> to_bytes(const std::string& text) {
  return std::vector<std::uint8_t>(text.begin(), text.end());
}

docx::Table make_table() {
  docx::TableLook look;
  look.val = std::string("04A0");
  look.first_row = true;
  look.no_v_band = true;

  docx::Table table;
  table.property().look(look);

  docx::TableRow header_row;
  header_row.property().grid_after(1);
  docx::TableCell header_cell;
  header_cell.property().no_wrap();
  header_cell.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("head")));
  header_row.add_cell(header_cell);
  table.add_row(header_row);

  docx::TableRow body_row;
  docx::TableCell body_cell;
  docx::TableCellProperty cell_property;
  cell_property.grid_span(2);
  body_cell.property() = cell_property;

  // A picture and a link *inside a cell*: their relationships have to be
  // collected from the table subtree, not just from the body paragraphs.
  docx::Pic cell_pic("rIdImageCell", std::string("\x89PNG\r\n\x1a\n", 8));
  cell_pic.size(9525, 9525);
  docx::Paragraph cell_paragraph;
  cell_paragraph.add_hyperlink(
      docx::Hyperlink("https://example.com/cell", docx::HyperlinkType::External));
  cell_paragraph.add_run(docx::Run().add_text("spanning"));
  cell_paragraph.add_run(docx::Run().add_image(cell_pic));
  body_cell.add_paragraph(cell_paragraph);
  body_row.add_cell(body_cell);
  table.add_row(body_row);

  return table;
}

/// Builds the cover-all document.
docx::Docx build_kitchen_sink() {
  docx::Docx builder;

  // --- body text -----------------------------------------------------------
  docx::Paragraph intro;
  intro.add_run(docx::Run().add_text("Preface text, with "));
  intro.add_hyperlink(docx::Hyperlink("https://example.com/", docx::HyperlinkType::External));
  intro.add_bookmark_start(1, "mark");
  intro.add_run(docx::Run().add_text("a bookmarked run"));
  intro.add_bookmark_end(1);
  builder.add_paragraph(intro);

  // --- tracked changes -----------------------------------------------------
  docx::Insert insertion;
  insertion.id("11").author("alice").date("2026-01-01T00:00:00Z");
  insertion.add_run(docx::Run().add_text("inserted"));

  docx::Delete deletion;
  deletion.id("12").author("bob").date("2026-01-02T00:00:00Z");
  deletion.add_text("deleted");

  docx::Paragraph revisions;
  revisions.add_insert(insertion);
  revisions.add_delete(deletion);
  builder.add_paragraph(revisions);

  // --- field ---------------------------------------------------------------
  docx::Field field = docx::Field::complex(" TOC \\o \"1-3\" ");
  field.dirty(true);
  field.add_result_run(docx::Run().add_text("Table of Contents"));

  docx::Paragraph field_paragraph;
  field_paragraph.add_field(field);
  builder.add_paragraph(field_paragraph);

  // --- pictures ------------------------------------------------------------
  docx::Pic inline_pic("rIdImage1", std::string("\x89PNG\r\n\x1a\n", 8));
  inline_pic.size(9525, 9525).name("inline pixel");
  docx::Paragraph image_paragraph;
  image_paragraph.add_run(docx::Run().add_image(inline_pic));
  builder.add_paragraph(image_paragraph);

  docx::Pic floating_pic("rIdImage2", std::string("\x89PNG\r\n\x1a\n", 8));
  floating_pic.size(19050, 19050).name("floating pixel");
  docx::AnchorInfo anchor;
  anchor.horizontal.relative_from = docx::RelativeFrom::Margin;
  anchor.horizontal.offset = 12700;
  anchor.vertical.relative_from = docx::RelativeFrom::Paragraph;
  anchor.vertical.offset = 25400;
  anchor.wrap = docx::WrapType::Square;
  anchor.wrap_text = std::string("bothSides");
  anchor.doc_pr_name = "floating pixel";
  anchor.doc_pr_description = std::string("alt text");
  floating_pic.anchor(anchor);
  docx::Paragraph floating_paragraph;
  floating_paragraph.add_run(docx::Run().add_image(floating_pic));
  builder.add_paragraph(floating_paragraph);

  // --- table ---------------------------------------------------------------
  builder.add_table(make_table());

  // --- content control -----------------------------------------------------
  docx::SdtProperties control_properties;
  control_properties.alias("Greeting").tag("greeting").id(7);
  control_properties.lock(docx::SdtLockType::ContentLocked);

  docx::StructuredDataTag control;
  control.properties(control_properties);
  control.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("inside control")));
  builder.add_content_control(control);

  // --- header and footer ---------------------------------------------------
  docx::Header header;
  header.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("head text")));
  builder.header(header);

  docx::Footer footer;
  footer.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("foot text")));
  builder.footer(footer);

  // --- comment and footnote ------------------------------------------------
  docx::Paragraph commented;
  commented.add_run(docx::Run().add_comment_range_start(0));
  commented.add_run(docx::Run().add_text("reviewed run"));
  commented.add_run(docx::Run().add_comment_range_end(0));
  commented.add_run(docx::Run().add_footnote_reference(2));
  builder.add_paragraph(commented);

  docx::Comments comments;
  comments.add_comment(docx::Comment(0, "reviewer", "2026-01-03T00:00:00Z", "a note"));
  builder.comments(comments);

  docx::Footnotes footnotes;
  footnotes.add_footnote(docx::Footnote(
      2, std::vector<docx::Paragraph>(
             1, docx::Paragraph().add_run(docx::Run().add_text("the note")))));
  builder.footnotes(footnotes);

  // --- settings ------------------------------------------------------------
  docx::Settings settings;
  settings.footnote_ids(std::vector<int>{-1, 0});
  settings.endnote_ids(std::vector<int>{-1, 0});
  settings.even_and_odd_headers();
  builder.settings(settings);

  return builder;
}

/// Every marker the cover-all document must keep across a read/write cycle.
struct Marker {
  const char* name;
  const char* needle;
};

const Marker kMarkers[] = {
    {"paragraph text", "Preface text, with "},
    {"external hyperlink", "<w:hyperlink r:id="},
    {"bookmark start", "<w:bookmarkStart w:id=\"1\""},
    {"bookmark end", "<w:bookmarkEnd w:id=\"1\""},
    {"tracked insertion", "<w:ins w:id=\"11\" w:author=\"alice\""},
    {"tracked deletion", "<w:del w:id=\"12\" w:author=\"bob\""},
    {"deleted text", "<w:delText xml:space=\"preserve\">deleted</w:delText>"},
    {"complex field", "<w:fldChar w:fldCharType=\"begin\""},
    {"field instruction", "TOC \\o &quot;1-3&quot;"},
    {"field result", ">Table of Contents<"},
    {"inline picture", "<wp:inline "},
    {"floating picture", "<wp:anchor "},
    {"anchor wrap", "<wp:wrapSquare wrapText=\"bothSides\" />"},
    {"anchor alt text", "descr=\"alt text\""},
    {"table look", "<w:tblLook "},
    {"row gridAfter", "<w:gridAfter w:val=\"1\" />"},
    {"cell noWrap", "<w:noWrap />"},
    {"cell gridSpan", "<w:gridSpan w:val=\"2\" />"},
    {"content control", "<w:sdt>"},
    {"control alias", "<w:alias w:val=\"Greeting\" />"},
    {"control tag", "<w:tag w:val=\"greeting\" />"},
    {"control lock", "<w:lock w:val=\"contentLocked\" />"},
    {"control content", ">inside control<"},
    {"header reference", "<w:headerReference "},
    {"footer reference", "<w:footerReference "},
    {"comment range", "<w:commentRangeStart w:id=\"0\" />"},
    {"footnote reference", "<w:footnoteReference w:id=\"2\" />"},
    {"even and odd headers", "<w:evenAndOddHeaders />"},
};

}  // namespace

TEST_CASE("kitchen sink: one document with every supported feature round trips") {
  docx::Docx builder = build_kitchen_sink();
  const docx::XMLDocx first = builder.build();

  // The package holds every part the document needs.
  REQUIRE(first.media.size() == 3);
  REQUIRE(first.headers.size() == 1);
  REQUIRE(first.footers.size() == 1);
  CHECK(contains(first.comments, "<w:comment w:id=\"0\""));
  CHECK(contains(first.footnotes, "<w:footnote w:id=\"2\""));
  CHECK(contains(first.settings, "<w:footnotePr>"));
  CHECK(contains(first.settings, "<w:endnotePr>"));

  const std::string packed = builder.pack_to_string();

  docx::Docx reloaded = docx::read_docx(to_bytes(packed));
  const docx::XMLDocx second = reloaded.build();

  for (const Marker& marker : kMarkers) {
    INFO(marker.name);
    CHECK(contains(second.document + second.headers[0] + second.footers[0] + second.settings,
                   marker.needle));
  }

  // Media, relationships and the auxiliary parts survive too.
  CHECK(second.media.size() == 3);
  CHECK(second.headers.size() == 1);
  CHECK(second.footers.size() == 1);
  CHECK(contains(second.comments, ">a note<"));
  CHECK(contains(second.footnotes, ">the note<"));
  CHECK(contains(second.settings, "<w:evenAndOddHeaders />"));

  // Both the body link and the one inside the table cell must resolve.
  CHECK(count_of(second.document_rels, "relationships/hyperlink") == 2);
  CHECK(count_of(second.document_rels, "relationships/image") == 3);
}

TEST_CASE("kitchen sink: writing the reloaded document is byte-identical") {
  docx::Docx builder = build_kitchen_sink();
  const std::string packed = builder.pack_to_string();

  docx::Docx once = docx::read_docx(to_bytes(packed));
  const docx::XMLDocx first = once.build();

  docx::Docx twice = docx::read_docx(to_bytes(once.pack_to_string()));
  const docx::XMLDocx second = twice.build();

  CHECK(first.document == second.document);
  CHECK(first.rels == second.rels);
  CHECK(first.settings == second.settings);
  CHECK(first.comments == second.comments);
  CHECK(first.footnotes == second.footnotes);
  REQUIRE(first.headers.size() == second.headers.size());
  CHECK(first.headers[0] == second.headers[0]);
}
