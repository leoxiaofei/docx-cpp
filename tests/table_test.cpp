// Unit tests for the table-level elements (src/table.cpp, include/docx/table.h).
//
// Each case is a direct port of a `#[cfg(test)]` test from docx-rs
//   documents/elements/{table,table_property,table_borders,table_cell_borders,
//                       table_row,table_row_property,table_cell,
//                       table_cell_property,table_cell_margins,cell_margins,
//                       table_width,table_cell_width,table_grid,table_indent,
//                       table_position_property,justification}.rs
// or, where the Rust file has no test, derived from the `open!` / `closed!` /
// `closed_border_el!` / `closed_w_with_type_el!` macro it expands to (the
// comment on each case says which).
//
// The expected strings are copied verbatim from the Rust assertions; docx-rs
// compares them byte for byte as well (`assert_xml_eq` asserts the compact form
// after asserting the prettified one), so a passing CASE means the C++ builder
// is byte-identical to the Rust builder for that node.
//
// Notes on the port:
//   * The Rust tests call `.build()`; in C++ that is the free `build()` helper
//     below, which runs `build_to` into a fresh EventWriter (exactly what
//     `BuildXML::build()` does).
//   * `TableRow` and `TableCell` always emit an empty `Paragraph` when they
//     have no content (`Paragraph::new()` in docx-rs). The bytes of that
//     paragraph belong to paragraph.h, not to this header, so those cases
//     compose the expected string from `build(Paragraph())` and assert that the
//     surrounding table bytes are exact. Hard-coding another module's
//     serialization here would make this test file fail for reasons that have
//     nothing to do with the table model.
//   * docx-rs keeps some values in separate tiny nodes (`TableWidth`,
//     `TableCellWidth`, `Justification`, `GridSpan`, `VMerge`, `VAlign`,
//     `CantSplit`, `TableStyle`, `TableLayout`, `TableGrid`). table.h folds
//     them into the property/model classes that emit them, so those
//     element-level Rust expectations are asserted through the owner.
//   * Serde-only tests (`test_*_json`) have no C++ counterpart and are not
//     ported: the model has no JSON representation.
#include <doctest/doctest.h>

#include <cstddef>
#include <string>
#include <utility>
#include <vector>

#include "docx/paragraph.h"
#include "docx/run.h"
#include "docx/table.h"

namespace {

/// docx-rs `BuildXML::build()`: serialize `node` into a fresh writer.
template <class Node>
std::string build(const Node& node) {
  docx::xml::EventWriter writer;
  node.build_to(writer);
  return writer.into_inner();
}

/// `TableBorders::default()` — the six 2pt single black sides docx-rs emits for
/// every table that does not override them (table_borders.rs `test_table_borders`).
const std::string kDefaultBorders =
    "<w:tblBorders>"
    "<w:top w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
    "<w:left w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
    "<w:bottom w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
    "<w:right w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
    "<w:insideH w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
    "<w:insideV w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
    "</w:tblBorders>";

/// `TableProperty::default()` (table_property.rs `test_default`):
/// width 0/auto, justification left, the default borders.
const std::string kDefaultWidthAndJustification =
    "<w:tblW w:w=\"0\" w:type=\"auto\" /><w:jc w:val=\"left\" />";

const std::string kDefaultTableProperty =
    "<w:tblPr>" + kDefaultWidthAndJustification + kDefaultBorders + "</w:tblPr>";

}  // namespace

// ---------------------------------------------------------------------------
// documents/elements/table_property.rs
// ---------------------------------------------------------------------------

TEST_CASE("table_property::test_default") {
  const docx::TableProperty property;
  CHECK(build(property) == kDefaultTableProperty);
}

TEST_CASE("table_property::style comes before everything else") {
  // `TableProperty::build_to` writes the style first on purpose: "If a style
  // is set, it has to come first, otherwise everything before the style might
  // be ignored by word."
  docx::TableProperty property;
  property.style("TableGrid");
  CHECK(build(property) ==
        "<w:tblPr><w:tblStyle w:val=\"TableGrid\" />" +
            kDefaultWidthAndJustification + kDefaultBorders + "</w:tblPr>");
}

TEST_CASE("table_property::optional children keep docx-rs order") {
  // margins, indent, layout, position are appended in that order, right after
  // the always-present width/justification/borders.
  docx::TableProperty property;
  property.width(docx::TableWidth{200, docx::WidthType::Dxa})
      .alignment(docx::TableAlignmentType::Center)
      .cell_margins(docx::TableCellMargins().margin(10, 20, 30, 40))
      .indent(docx::TableIndent(100, docx::WidthType::Dxa))
      .layout(docx::TableLayoutType::Fixed)
      .position(docx::TablePositionProperty().left_from_text(142));
  CHECK(build(property) ==
        "<w:tblPr>"
        "<w:tblW w:w=\"200\" w:type=\"dxa\" /><w:jc w:val=\"center\" />" +
            kDefaultBorders +
            "<w:tblCellMar>"
            "<w:top w:w=\"10\" w:type=\"dxa\" />"
            "<w:left w:w=\"40\" w:type=\"dxa\" />"
            "<w:bottom w:w=\"30\" w:type=\"dxa\" />"
            "<w:right w:w=\"20\" w:type=\"dxa\" />"
            "</w:tblCellMar>"
            "<w:tblInd w:w=\"100\" w:type=\"dxa\" />"
            "<w:tblLayout w:type=\"fixed\" />"
            "<w:tblpPr w:leftFromText=\"142\" />"
            "</w:tblPr>");
}

TEST_CASE("table_property::without_borders") {
  // table_property.rs `without_borders()`: default width/alignment, and a
  // `TableBorders::with_empty()` which serializes as a self-closing
  // `<w:tblBorders />`.
  const docx::TableProperty property = docx::TableProperty::without_borders();
  CHECK(build(property) ==
        "<w:tblPr>" + kDefaultWidthAndJustification + "<w:tblBorders /></w:tblPr>");
}

// ---------------------------------------------------------------------------
// documents/elements/table_borders.rs
// ---------------------------------------------------------------------------

TEST_CASE("table_borders::test_table_borders") {
  CHECK(build(docx::TableBorders()) == kDefaultBorders);
}

TEST_CASE("table_borders::test_table_borders_set") {
  // `TableBorders::new().set(TableBorder::new(Left).color("AAAAAA"))
  //                   .clear(TableBorderPosition::Top)`
  docx::TableBorder left;
  left.color = "AAAAAA";
  docx::TableBorders borders;
  borders.set(docx::BorderPosition::Left, left).clear(docx::BorderPosition::Top);
  CHECK(build(borders) ==
        "<w:tblBorders>"
        "<w:top w:val=\"nil\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:left w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"AAAAAA\" />"
        "<w:bottom w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:right w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:insideH w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:insideV w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "</w:tblBorders>");
}

TEST_CASE("table_borders::with_empty and clear_all") {
  // No docx-rs test covers these two builders; both come from table_borders.rs
  // `with_empty()` / `clear_all()`.
  CHECK(build(docx::TableBorders::with_empty()) == "<w:tblBorders />");

  CHECK(build(docx::TableBorders().clear_all()) ==
        "<w:tblBorders>"
        "<w:top w:val=\"nil\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:left w:val=\"nil\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:bottom w:val=\"nil\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:right w:val=\"nil\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:insideH w:val=\"nil\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:insideV w:val=\"nil\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "</w:tblBorders>");
}

// ---------------------------------------------------------------------------
// documents/elements/table_cell_borders.rs
//
// table_cell_borders.rs has no `#[cfg(test)]` module; the expected bytes are the
// `closed_border_el!` expansion in the order `build_to` adds the children
// (top, left, bottom, right, insideH, insideV, tl2br, tr2bl).
// ---------------------------------------------------------------------------

TEST_CASE("table_cell_borders::build") {
  CHECK(build(docx::TableCellBorders()) ==
        "<w:tcBorders>"
        "<w:top w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:left w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:bottom w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:right w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:insideH w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:insideV w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "</w:tcBorders>");
}

TEST_CASE("table_cell_borders::diagonals are only written when set") {
  docx::TableBorder red;
  red.color = "FF0000";
  docx::TableCellBorders borders;
  borders.top(red).tl2br(red).tr2bl(red);
  CHECK(build(borders) ==
        "<w:tcBorders>"
        "<w:top w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"FF0000\" />"
        "<w:left w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:bottom w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:right w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:insideH w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:insideV w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"000000\" />"
        "<w:tl2br w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"FF0000\" />"
        "<w:tr2bl w:val=\"single\" w:sz=\"2\" w:space=\"0\" w:color=\"FF0000\" />"
        "</w:tcBorders>");
}

TEST_CASE("table_cell_borders::with_empty") {
  CHECK(build(docx::TableCellBorders::with_empty()) == "<w:tcBorders />");
}

// ---------------------------------------------------------------------------
// documents/elements/table_cell_margins.rs
// ---------------------------------------------------------------------------

TEST_CASE("table_cell_margins::test_table_cell_margin") {
  // All four margins are always written: top/bottom 0, left/right 55.
  CHECK(build(docx::TableCellMargins()) ==
        "<w:tblCellMar>"
        "<w:top w:w=\"0\" w:type=\"dxa\" />"
        "<w:left w:w=\"55\" w:type=\"dxa\" />"
        "<w:bottom w:w=\"0\" w:type=\"dxa\" />"
        "<w:right w:w=\"55\" w:type=\"dxa\" />"
        "</w:tblCellMar>");
}

TEST_CASE("table_cell_margins::test_table_cell_margin_setter") {
  // `TableCellMargins::new().margin(10, 20, 30, 40)`
  CHECK(build(docx::TableCellMargins().margin(10, 20, 30, 40)) ==
        "<w:tblCellMar>"
        "<w:top w:w=\"10\" w:type=\"dxa\" />"
        "<w:left w:w=\"40\" w:type=\"dxa\" />"
        "<w:bottom w:w=\"30\" w:type=\"dxa\" />"
        "<w:right w:w=\"20\" w:type=\"dxa\" />"
        "</w:tblCellMar>");
}

TEST_CASE("table_cell_margins::single side setter keeps the other defaults") {
  CHECK(build(docx::TableCellMargins().top(100)) ==
        "<w:tblCellMar>"
        "<w:top w:w=\"100\" w:type=\"dxa\" />"
        "<w:left w:w=\"55\" w:type=\"dxa\" />"
        "<w:bottom w:w=\"0\" w:type=\"dxa\" />"
        "<w:right w:w=\"55\" w:type=\"dxa\" />"
        "</w:tblCellMar>");
}

// ---------------------------------------------------------------------------
// documents/elements/cell_margins.rs
// ---------------------------------------------------------------------------

TEST_CASE("cell_margins::test_cell_margin") {
  // `CellMargins::new().margin_top(10, WidthType::Dxa)` — only the set side is
  // written, so `<w:tcMar>` never gets the docx-rs defaults.
  CHECK(build(docx::CellMargins().top(10)) ==
        "<w:tcMar><w:top w:w=\"10\" w:type=\"dxa\" /></w:tcMar>");
}

TEST_CASE("cell_margins::empty") {
  CHECK(build(docx::CellMargins()) == "<w:tcMar />");
}

// ---------------------------------------------------------------------------
// documents/elements/table_width.rs, table_cell_width.rs, table_indent.rs
// ---------------------------------------------------------------------------

TEST_CASE("table_width::test_table_width") {
  // `<w:tblW>` always goes through `TableProperty`, so assert it there — and it
  // is the first child of `<w:tblPr>` when no style is set.
  docx::TableProperty property;
  property.width(docx::TableWidth{20, docx::WidthType::Dxa});
  CHECK(build(property) ==
        "<w:tblPr><w:tblW w:w=\"20\" w:type=\"dxa\" />" +
            std::string("<w:jc w:val=\"left\" />") + kDefaultBorders + "</w:tblPr>");
}

TEST_CASE("table_cell_width::test_table_width") {
  // `<w:tcW>` always goes through `TableCellProperty`.
  docx::TableCellProperty property;
  property.width(docx::TableCellWidth{20, docx::WidthType::Dxa});
  CHECK(build(property) == "<w:tcPr><w:tcW w:w=\"20\" w:type=\"dxa\" /></w:tcPr>");
}

TEST_CASE("table_indent::test_table_indent") {
  const docx::TableIndent indent(20, docx::WidthType::Dxa);
  CHECK(build(indent) == "<w:tblInd w:w=\"20\" w:type=\"dxa\" />");
}

// ---------------------------------------------------------------------------
// documents/elements/justification.rs, table_layout.rs, table_style.rs
//
// docx-rs keeps `Justification`/`TableStyle` as free strings and `TableLayout`
// in its own node; the C++ port models them as enum/string fields of
// TableProperty. The cases below pin element name, attribute name and position.
// ---------------------------------------------------------------------------

TEST_CASE("justification::test_justification") {
  docx::TableProperty property;
  property.alignment(docx::TableAlignmentType::Center);
  CHECK(build(property) ==
        "<w:tblPr>" + std::string("<w:tblW w:w=\"0\" w:type=\"auto\" />") +
            "<w:jc w:val=\"center\" />" + kDefaultBorders + "</w:tblPr>");
}

TEST_CASE("table_layout::build") {
  docx::TableProperty property;
  property.layout(docx::TableLayoutType::Autofit);
  CHECK(build(property) ==
        "<w:tblPr>" + kDefaultWidthAndJustification + kDefaultBorders +
            "<w:tblLayout w:type=\"autofit\" /></w:tblPr>");
}

TEST_CASE("table_style::build") {
  docx::TableProperty property;
  property.style("TableGrid");
  CHECK(build(property) ==
        "<w:tblPr><w:tblStyle w:val=\"TableGrid\" />" +
            kDefaultWidthAndJustification + kDefaultBorders + "</w:tblPr>");
}

// ---------------------------------------------------------------------------
// documents/elements/table_position_property.rs
// ---------------------------------------------------------------------------

TEST_CASE("table_position_property::test_default") {
  const docx::TablePositionProperty property;
  CHECK(build(property) == "<w:tblpPr />");
}

TEST_CASE("table_position_property::test_some_attrs") {
  const docx::TablePositionProperty property =
      docx::TablePositionProperty()
          .left_from_text(142)
          .right_from_text(142)
          .vertical_anchor("text")
          .horizontal_anchor("margin")
          .position_x_alignment("right")
          .position_y(511);
  CHECK(build(property) ==
        "<w:tblpPr w:leftFromText=\"142\" w:rightFromText=\"142\" "
        "w:vertAnchor=\"text\" w:horzAnchor=\"margin\" w:tblpXSpec=\"right\" "
        "w:tblpY=\"511\" />");
}

// ---------------------------------------------------------------------------
// documents/elements/table_row_property.rs
// ---------------------------------------------------------------------------

TEST_CASE("table_row_property::test_default") {
  CHECK(build(docx::TableRowProperty()) == "<w:trPr />");
}

TEST_CASE("table_row_property::test_cant_split") {
  CHECK(build(docx::TableRowProperty().cant_split()) ==
        "<w:trPr><w:cantSplit /></w:trPr>");
}

TEST_CASE("table_row_property::trHeight") {
  // No docx-rs test; `table_row_height` is `closed!(…, "w:val", "w:hRule")`, and
  // `build_to` only emits it when a row height is set (`height_rule` alone is
  // swallowed by `apply_opt(self.row_height, …)`).
  docx::TableRowProperty property;
  property.height(100, docx::HeightRule::AtLeast);
  CHECK(build(property) ==
        "<w:trPr><w:trHeight w:val=\"100\" w:hRule=\"atLeast\" /></w:trPr>");

  docx::TableRowProperty exact;
  exact.height(20, docx::HeightRule::Exact);
  CHECK(build(exact) ==
        "<w:trPr><w:trHeight w:val=\"20\" w:hRule=\"exact\" /></w:trPr>");
}

TEST_CASE("table_row_property::cantSplit comes before trHeight") {
  docx::TableRowProperty property;
  property.height(100, docx::HeightRule::Auto).cant_split();
  CHECK(build(property) ==
        "<w:trPr><w:cantSplit />"
        "<w:trHeight w:val=\"100\" w:hRule=\"auto\" /></w:trPr>");
}

TEST_CASE("table_row_property::table_header and alignment (extensions)") {
  // docx-rs 0.4.22 has neither field; both are appended after `trHeight`, so the
  // docx-rs output above is unchanged when they are not used.
  docx::TableRowProperty property;
  property.table_header().alignment(docx::AlignmentType::Center);
  CHECK(build(property) ==
        "<w:trPr><w:tblHeader /><w:jc w:val=\"center\" /></w:trPr>");
}

// ---------------------------------------------------------------------------
// documents/elements/table_cell_property.rs
// ---------------------------------------------------------------------------

TEST_CASE("table_cell_property::test_default") {
  CHECK(build(docx::TableCellProperty()) == "<w:tcPr />");
}

TEST_CASE("table_cell_property::test_grid_span") {
  // GridSpan::new(3) -> `<w:gridSpan w:val="3" />`.
  docx::TableCellProperty property;
  property.grid_span(3);
  CHECK(build(property) == "<w:tcPr><w:gridSpan w:val=\"3\" /></w:tcPr>");
}

TEST_CASE("table_cell_property::test_vmerge") {
  // VMerge::new(Continue) -> `<w:vMerge w:val="continue" />`.
  docx::TableCellProperty property;
  property.vertical_merge(docx::VMergeType::Continue);
  CHECK(build(property) == "<w:tcPr><w:vMerge w:val=\"continue\" /></w:tcPr>");

  docx::TableCellProperty restart;
  restart.vertical_merge(docx::VMergeType::Restart);
  CHECK(build(restart) == "<w:tcPr><w:vMerge w:val=\"restart\" /></w:tcPr>");
}

TEST_CASE("table_cell_property::test_valign") {
  // VAlign::new(Center) -> `<w:vAlign w:val="center" />`.
  docx::TableCellProperty property;
  property.vertical_align(docx::VAlignType::Center);
  CHECK(build(property) == "<w:tcPr><w:vAlign w:val=\"center\" /></w:tcPr>");
}

TEST_CASE("table_cell_property::test_shd") {
  // `Shading::new().shd_type(ShdType::Clear).fill("FF0000")` — the colour stays
  // at its "auto" default, the fill is the one that was set.
  docx::TableCellProperty property;
  property.shading(docx::Shading("clear", "auto", "FF0000"));
  CHECK(build(property) ==
        "<w:tcPr><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FF0000\" />"
        "</w:tcPr>");
}

TEST_CASE("table_cell_property::serialization order") {
  // table_cell_property.rs `build_to`: width, borders, gridSpan, vMerge,
  // vAlign, textDirection, shd, margins.
  docx::TableCellProperty property;
  property.width(docx::TableCellWidth{200, docx::WidthType::Dxa})
      .borders(docx::TableCellBorders::with_empty())
      .grid_span(2)
      .vertical_merge(docx::VMergeType::Restart)
      .vertical_align(docx::VAlignType::Bottom)
      .text_direction(docx::TextDirectionType::TbRl)
      .shading(docx::Shading("clear", "auto", "FFFFFF"))
      .margins(docx::CellMargins().top(10));
  CHECK(build(property) ==
        "<w:tcPr>"
        "<w:tcW w:w=\"200\" w:type=\"dxa\" />"
        "<w:tcBorders />"
        "<w:gridSpan w:val=\"2\" />"
        "<w:vMerge w:val=\"restart\" />"
        "<w:vAlign w:val=\"bottom\" />"
        "<w:textDirection w:val=\"tbRl\" />"
        "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FFFFFF\" />"
        "<w:tcMar><w:top w:w=\"10\" w:type=\"dxa\" /></w:tcMar>"
        "</w:tcPr>");
}

// ---------------------------------------------------------------------------
// documents/elements/table_cell.rs
// ---------------------------------------------------------------------------

TEST_CASE("table_cell::test_cell") {
  // An empty cell still gets one empty `Paragraph` so the `<w:tc>` holds a
  // block-level element. The paragraph bytes come from paragraph.h, so they are
  // composed in rather than hard-coded here.
  CHECK(build(docx::TableCell()) ==
        "<w:tc><w:tcPr />" + build(docx::Paragraph()) + "</w:tc>");
}

TEST_CASE("table_cell::test_cell_add_p") {
  docx::Paragraph paragraph;
  paragraph.add_run(docx::Run().add_text("Hello"));
  const docx::TableCell cell = docx::TableCell().add_paragraph(paragraph);
  CHECK(build(cell) == "<w:tc><w:tcPr />" + build(paragraph) + "</w:tc>");
  // ... and the paragraph itself must carry the run with the text.
  const std::string paragraph_xml = build(paragraph);
  CHECK(paragraph_xml.find("<w:r>") != std::string::npos);
  CHECK(paragraph_xml.find(">Hello<") != std::string::npos);
}

TEST_CASE("table_cell::two paragraphs keep their order") {
  docx::Paragraph first;
  first.add_run(docx::Run().add_text("one"));
  docx::Paragraph second;
  second.add_run(docx::Run().add_text("two"));
  const docx::TableCell cell =
      docx::TableCell().add_paragraph(first).add_paragraph(second);
  CHECK(build(cell) ==
        "<w:tc><w:tcPr />" + build(first) + build(second) + "</w:tc>");
}

// ---------------------------------------------------------------------------
// documents/elements/table_row.rs
// ---------------------------------------------------------------------------

TEST_CASE("table_row::test_row") {
  const docx::TableRow row = docx::TableRow().add_cell(docx::TableCell());
  CHECK(build(row) ==
        "<w:tr><w:trPr /><w:tc><w:tcPr />" + build(docx::Paragraph()) +
            "</w:tc></w:tr>");
}

TEST_CASE("table_row::test_row_cant_split") {
  docx::TableRowProperty property;
  property.cant_split();
  const docx::TableRow row =
      docx::TableRow().add_cell(docx::TableCell()).set_property(property);
  CHECK(build(row) ==
        "<w:tr><w:trPr><w:cantSplit /></w:trPr><w:tc><w:tcPr />" +
            build(docx::Paragraph()) + "</w:tc></w:tr>");
}

TEST_CASE("table_row::no cells") {
  // `TableRow::new(vec![])` — `<w:trPr />` and nothing else.
  CHECK(build(docx::TableRow()) == "<w:tr><w:trPr /></w:tr>");
}

// ---------------------------------------------------------------------------
// documents/elements/table.rs
// ---------------------------------------------------------------------------

TEST_CASE("table::test_table") {
  // `Table::new(vec![TableRow::new(vec![])])`
  CHECK(build(docx::Table().add_row(docx::TableRow())) ==
        "<w:tbl>" + kDefaultTableProperty +
            "<w:tblGrid /><w:tr><w:trPr /></w:tr></w:tbl>");
}

TEST_CASE("table::test_table_grid") {
  // table.rs `set_grid(vec![100, 200])`; the C++ API appends one column at a
  // time, and `TableGrid::build_to` always writes `w:type="dxa"`.
  docx::Table table;
  table.add_row(docx::TableRow()).add_grid_column(100).add_grid_column(200);
  CHECK(build(table) ==
        "<w:tbl>" + kDefaultTableProperty +
            "<w:tblGrid>"
            "<w:gridCol w:w=\"100\" w:type=\"dxa\" />"
            "<w:gridCol w:w=\"200\" w:type=\"dxa\" />"
            "</w:tblGrid>"
            "<w:tr><w:trPr /></w:tr></w:tbl>");
}

TEST_CASE("table::no rows") {
  // `Table::new(vec![])`: tblPr and an empty tblGrid, no rows.
  CHECK(build(docx::Table()) ==
        "<w:tbl>" + kDefaultTableProperty + "<w:tblGrid /></w:tbl>");
}

TEST_CASE("table::rows and cells are emitted in insertion order") {
  docx::TableCell plain;
  plain.add_paragraph(docx::Paragraph());
  docx::TableCell spanning;
  docx::TableCellProperty spanning_property;
  spanning_property.grid_span(2).vertical_merge(docx::VMergeType::Restart);
  spanning.set_property(spanning_property);

  docx::Table table;
  table.add_row(docx::TableRow().add_cell(plain).add_cell(spanning));
  table.add_row(docx::TableRow().add_cell(plain));
  table.add_grid_column(100);

  const std::string xml = build(table);
  const std::string prefix = "<w:tbl>" + kDefaultTableProperty;
  CHECK(xml.compare(0, prefix.size(), prefix) == 0);
  CHECK(xml.find("<w:tblGrid><w:gridCol w:w=\"100\" w:type=\"dxa\" /></w:tblGrid>") !=
        std::string::npos);
  CHECK(xml.find("<w:tcPr><w:gridSpan w:val=\"2\" />"
                 "<w:vMerge w:val=\"restart\" /></w:tcPr>") != std::string::npos);

  std::size_t rows = 0;
  for (std::size_t pos = xml.find("<w:tr>"); pos != std::string::npos;
       pos = xml.find("<w:tr>", pos + 1)) {
    ++rows;
  }
  CHECK(rows == 2u);
}

TEST_CASE("table::is a copyable, movable value type") {
  docx::Table table;
  table.add_row(docx::TableRow().add_cell(docx::TableCell()));
  table.add_grid_column(100);
  table.property().width(docx::TableWidth{200, docx::WidthType::Dxa});

  const std::string expected = build(table);

  docx::Table copy(table);  // copy construction
  CHECK(build(copy) == expected);

  docx::Table assigned;  // copy assignment
  assigned = copy;
  CHECK(build(assigned) == expected);

  docx::Table moved(std::move(copy));  // move construction
  CHECK(build(moved) == expected);

  // The document model keeps a `std::vector<Table>`.
  std::vector<docx::Table> tables;
  tables.push_back(moved);
  tables.push_back(table);
  CHECK(build(tables[0]) == expected);
  CHECK(build(tables[1]) == expected);
}
