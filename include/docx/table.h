// Table-level elements: `<w:tbl>`, `<w:tr>`, `<w:tc>` and their property
// blocks.
//
// Mirrors docx-rs `src/documents/elements/{table,table_row,table_cell,
// table_property,table_row_property,table_cell_property,table_borders,
// table_cell_borders,table_width,table_cell_width,table_grid,table_indent,
// table_layout,table_position_property,table_cell_margins,cell_margins}.rs`.
//
// The child order and the attribute order of every element below are copied
// from the Rust `build_to` implementations (and from the `open!` / `closed!` /
// `closed_border_el!` / `closed_w_with_type_el!` macros they expand to), which
// is what keeps the serialization byte-identical to docx-rs.
//
// Element and attribute order follow docx-rs. Unlike the original, this port
// escapes user-supplied strings (style ids, border colours, table-position
// anchors and similar) at serialization time so arbitrary input cannot produce
// malformed XML. Enum values and fixed namespace URIs are unchanged.
#pragma once

#include <cstddef>
#include <cstdint>
#include <memory>
#include <string>
#include <vector>

#include "docx/build_xml.h"
#include "docx/optional.h"
#include "docx/paragraph.h"
#include "docx/run.h"  // Shading
#include "docx/types.h"

namespace docx {

// ---------------------------------------------------------------------------
// Widths
// ---------------------------------------------------------------------------

/// `<w:tblW w:w="0" w:type="auto" />`
///
/// docx-rs `TableWidth`; defaults are the ones `TableProperty::default()` uses.
struct TableWidth {
  std::int32_t width = 0;
  WidthType type = WidthType::Auto;
};

/// `<w:tcW w:w="…" w:type="…" />`
///
/// docx-rs `TableCellWidth`.
struct TableCellWidth {
  std::int32_t width = 0;
  WidthType type = WidthType::Dxa;
};

// ---------------------------------------------------------------------------
// Borders
// ---------------------------------------------------------------------------

/// One side of a table or cell border.
///
/// docx-rs keeps the side in the `TableBorder` value itself; here the side is
/// implied by the slot of TableBorders/TableCellBorders the value is stored in,
/// so a border is a plain value that can be reused for any side.
struct TableBorder {
  BorderType border = BorderType::Single;
  std::size_t size = 2;
  std::size_t space = 0;
  std::string color = "000000";
};

/// `<w:tblBorders>` — the six sides of a table.
///
/// All six are `Some` by default, exactly like `TableBorders::default()`, so a
/// default table draws the same 2pt single black grid docx-rs draws. Use
/// `with_empty()` for `Table::without_borders()` (all sides `None`).
class TableBorders {
 public:
  TableBorders();
  /// docx-rs `TableBorders::with_empty()`: no side set, emits `<w:tblBorders />`.
  static TableBorders with_empty();

  TableBorders& top(const TableBorder& b);
  TableBorders& left(const TableBorder& b);
  TableBorders& bottom(const TableBorder& b);
  TableBorders& right(const TableBorder& b);
  TableBorders& inside_h(const TableBorder& b);
  TableBorders& inside_v(const TableBorder& b);

  /// docx-rs `TableBorders::set`: store `b` in the slot named by `position`.
  TableBorders& set(BorderPosition position, const TableBorder& b);
  /// docx-rs `TableBorders::clear`: replace one side by a `nil` border.
  TableBorders& clear(BorderPosition position);
  /// docx-rs `TableBorders::clear_all`: every side becomes a `nil` border.
  TableBorders& clear_all();

  void build_to(xml::EventWriter& w) const;

 private:
  Maybe<TableBorder> top_;
  Maybe<TableBorder> left_;
  Maybe<TableBorder> bottom_;
  Maybe<TableBorder> right_;
  Maybe<TableBorder> inside_h_;
  Maybe<TableBorder> inside_v_;
};

/// `<w:tcBorders>` — the sides of a single cell.
///
/// The default is the docx-rs one: top/left/bottom/right/insideH/insideV set,
/// the diagonals unset.
///
/// docx-rs 0.4.22 names the sides top/left/bottom/right/insideH/insideV plus
/// the diagonals tl2br/tr2bl; `start`/`end` are the Strict-OOXML spellings and
/// have no counterpart in the Rust crate. They are kept here because the C++
/// API exposes them, are unset by default, and only ever add bytes when set;
/// the emission order follows the `CT_TcBorders` sequence
/// (top, start, left, bottom, end, right, insideH, insideV, tl2br, tr2bl), so
/// the docx-rs subset keeps its exact Rust order.
class TableCellBorders {
 public:
  TableCellBorders();
  /// docx-rs `TableCellBorders::with_empty()`: no side set at all.
  static TableCellBorders with_empty();

  TableCellBorders& top(const TableBorder& b);
  TableCellBorders& start(const TableBorder& b);
  TableCellBorders& left(const TableBorder& b);
  TableCellBorders& bottom(const TableBorder& b);
  TableCellBorders& end(const TableBorder& b);
  TableCellBorders& right(const TableBorder& b);
  TableCellBorders& inside_h(const TableBorder& b);
  TableCellBorders& inside_v(const TableBorder& b);
  TableCellBorders& tl2br(const TableBorder& b);
  TableCellBorders& tr2bl(const TableBorder& b);

  /// docx-rs `TableCellBorders::set`. `BorderPosition` covers the eight
  /// non-diagonal sides; use `tl2br()` / `tr2bl()` for the diagonals.
  TableCellBorders& set(BorderPosition position, const TableBorder& b);
  /// docx-rs `TableCellBorders::clear`: replace one side by a `nil` border.
  TableCellBorders& clear(BorderPosition position);
  /// docx-rs `TableCellBorders::clear_all`: the eight docx-rs sides become
  /// `nil`; `start`/`end` are left untouched so the output stays identical to
  /// the Rust implementation.
  TableCellBorders& clear_all();

  void build_to(xml::EventWriter& w) const;

 private:
  Maybe<TableBorder> top_;
  Maybe<TableBorder> start_;
  Maybe<TableBorder> left_;
  Maybe<TableBorder> bottom_;
  Maybe<TableBorder> end_;
  Maybe<TableBorder> right_;
  Maybe<TableBorder> inside_h_;
  Maybe<TableBorder> inside_v_;
  Maybe<TableBorder> tl2br_;
  Maybe<TableBorder> tr2bl_;
};

// ---------------------------------------------------------------------------
// Margins
// ---------------------------------------------------------------------------

/// `<w:top w:w="55" w:type="dxa" />` — one cell margin.
///
/// docx-rs `CellMargin`: the default is 55 dxa, not zero.
struct CellMargin {
  CellMargin() = default;
  CellMargin(std::size_t width, WidthType type) : width(width), type(type) {}
  explicit CellMargin(std::size_t width) : width(width) {}

  std::size_t width = 55;
  WidthType type = WidthType::Dxa;
};

/// `<w:tblCellMar>` — the table-wide default cell margins.
///
/// docx-rs `TableCellMargins` stores four required margins (no `Option`), and
/// `build_to` always writes all four: `top=0`, `left=55`, `bottom=0`,
/// `right=55` for a fresh value. The Rust test `test_table_cell_margin` pins
/// exactly that, so the four slots are values here, not `Maybe`.
///
/// `start`/`end` are the Strict-OOXML spellings with no docx-rs counterpart;
/// they are unset by default.
class TableCellMargins {
 public:
  TableCellMargins();

  TableCellMargins& top(std::size_t width, WidthType type = WidthType::Dxa);
  TableCellMargins& left(std::size_t width, WidthType type = WidthType::Dxa);
  TableCellMargins& bottom(std::size_t width, WidthType type = WidthType::Dxa);
  TableCellMargins& right(std::size_t width, WidthType type = WidthType::Dxa);
  TableCellMargins& start(std::size_t width, WidthType type = WidthType::Dxa);
  TableCellMargins& end(std::size_t width, WidthType type = WidthType::Dxa);

  /// docx-rs `TableCellMargins::margin(top, right, bottom, left)`, all `dxa`.
  TableCellMargins& margin(std::size_t top, std::size_t right, std::size_t bottom,
                           std::size_t left);

  void build_to(xml::EventWriter& w) const;

 private:
  CellMargin top_;
  CellMargin left_;
  CellMargin bottom_;
  CellMargin right_;
  Maybe<CellMargin> start_;
  Maybe<CellMargin> end_;
};

/// `<w:tcMar>` — per-cell margin overrides.
///
/// docx-rs `CellMargins` is all-optional: only the sides that were set are
/// written, so a fresh value emits `<w:tcMar />`.
class CellMargins {
 public:
  CellMargins() = default;

  CellMargins& top(std::size_t width, WidthType type = WidthType::Dxa);
  CellMargins& left(std::size_t width, WidthType type = WidthType::Dxa);
  CellMargins& bottom(std::size_t width, WidthType type = WidthType::Dxa);
  CellMargins& right(std::size_t width, WidthType type = WidthType::Dxa);
  CellMargins& start(std::size_t width, WidthType type = WidthType::Dxa);
  CellMargins& end(std::size_t width, WidthType type = WidthType::Dxa);

  void build_to(xml::EventWriter& w) const;

 private:
  Maybe<CellMargin> top_;
  Maybe<CellMargin> left_;
  Maybe<CellMargin> bottom_;
  Maybe<CellMargin> right_;
  Maybe<CellMargin> start_;
  Maybe<CellMargin> end_;
};

// ---------------------------------------------------------------------------
// `<w:tblInd>`, `<w:tblLayout>`, `<w:tblpPr>`
// ---------------------------------------------------------------------------

/// `<w:tblInd w:w="20" w:type="dxa" />`
///
/// docx-rs `TableIndent::new(width, width_type)` takes a `WidthType`, hence the
/// second parameter type. Default-constructible because `Maybe<T>` stores its
/// value inline.
class TableIndent {
 public:
  TableIndent() = default;
  TableIndent(std::int32_t width, WidthType type) : width_(width), type_(type) {}

  void build_to(xml::EventWriter& w) const;

 private:
  std::int32_t width_ = 0;
  WidthType type_ = WidthType::Dxa;
};

/// `<w:tblpPr … />` — floating-table positioning.
///
/// docx-rs `TablePositionProperty`: every attribute is optional and only the
/// set ones are written, in this order.
class TablePositionProperty {
 public:
  TablePositionProperty() = default;

  TablePositionProperty& left_from_text(std::int32_t v);
  TablePositionProperty& right_from_text(std::int32_t v);
  TablePositionProperty& vertical_anchor(const std::string& v);
  TablePositionProperty& horizontal_anchor(const std::string& v);
  TablePositionProperty& position_x_alignment(const std::string& v);
  TablePositionProperty& position_y_alignment(const std::string& v);
  TablePositionProperty& position_x(std::int32_t v);
  TablePositionProperty& position_y(std::int32_t v);

  void build_to(xml::EventWriter& w) const;

 private:
  Maybe<std::int32_t> left_from_text_;
  Maybe<std::int32_t> right_from_text_;
  Maybe<std::string> vertical_anchor_;
  Maybe<std::string> horizontal_anchor_;
  Maybe<std::string> position_x_alignment_;
  Maybe<std::string> position_y_alignment_;
  Maybe<std::int32_t> position_x_;
  Maybe<std::int32_t> position_y_;
};

// ---------------------------------------------------------------------------
// `<w:tblPr>`
// ---------------------------------------------------------------------------

/// `<w:tblPr>` — table-wide formatting.
///
/// The serialization order is the docx-rs one: style, width, justification,
/// borders, margins, indent, layout, position. Style comes first on purpose
/// (docx-rs comment: anything before the style may be ignored by Word), and
/// width/justification/borders are always written, the rest only when set.
/// `<w:tblLook>` — the table "look" flags (header row, banding, ...).
///
/// docx-rs does not model this element; it is carried so that reading and
/// re-writing a document does not silently change how a table is formatted.
struct TableLook {
  Maybe<std::string> val;  // hex mask, e.g. "04A0"
  Maybe<bool> first_row;
  Maybe<bool> last_row;
  Maybe<bool> first_column;
  Maybe<bool> last_column;
  Maybe<bool> no_h_band;
  Maybe<bool> no_v_band;
};

class TableProperty {
 public:
  TableProperty() = default;

  /// docx-rs `TableProperty::without_borders()`: default width/alignment but
  /// no borders at all (`<w:tblBorders />`).
  static TableProperty without_borders();

  TableProperty& style(const std::string& id);
  TableProperty& width(const TableWidth& w);
  TableProperty& alignment(TableAlignmentType type);
  TableProperty& layout(TableLayoutType type);
  TableProperty& borders(const TableBorders& b);
  TableProperty& cell_margins(const TableCellMargins& m);
  TableProperty& indent(const TableIndent& i);
  /// Convenience form of `indent(TableIndent(w, WidthType::Dxa))`, mirroring
  /// `TableProperty::indent(v)` in docx-rs.
  TableProperty& indent(std::int32_t w, WidthType type = WidthType::Dxa);
  TableProperty& position(const TablePositionProperty& p);
  /// `<w:tblLook … />`, written last.
  TableProperty& look(const TableLook& value) {
    look_ = value;
    return *this;
  }

  const TableWidth& width() const { return width_; }
  const TableBorders& borders() const { return borders_; }
  const Maybe<TableCellMargins>& cell_margins() const { return margins_; }
  const Maybe<TableIndent>& indent() const { return indent_; }
  const Maybe<std::string>& style() const { return style_; }
  const Maybe<TableLayoutType>& layout() const { return layout_; }
  const Maybe<TableLook>& look() const { return look_; }

  void build_to(xml::EventWriter& w) const;

 private:
  TableWidth width_;
  TableAlignmentType justification_ = TableAlignmentType::Left;
  TableBorders borders_;
  Maybe<TableCellMargins> margins_;
  Maybe<TableIndent> indent_;
  Maybe<std::string> style_;
  Maybe<TableLayoutType> layout_;
  Maybe<TablePositionProperty> position_;
  Maybe<TableLook> look_;
};

// ---------------------------------------------------------------------------
// `<w:trPr>`
// ---------------------------------------------------------------------------

/// `<w:trPr>` — row formatting.
///
/// docx-rs order: `cantSplit`, `trHeight`. `table_header()` and
/// `alignment()` have no docx-rs 0.4.22 counterpart (its `TableRowProperty`
/// has neither field); they append `<w:tblHeader />` and `<w:jc w:val="…" />`
/// after `trHeight`, so the docx-rs output is unchanged when they are unused.
class TableRowProperty {
 public:
  TableRowProperty() = default;

  TableRowProperty& cant_split();
  TableRowProperty& height(std::size_t val, HeightRule rule);
  TableRowProperty& table_header();
  TableRowProperty& alignment(AlignmentType type);
  /// `<w:gridBefore w:val="…" />` — leading grid slots the row does not occupy.
  TableRowProperty& grid_before(std::size_t v) {
    grid_before_ = v;
    return *this;
  }
  /// `<w:gridAfter w:val="…" />` — trailing grid slots the row does not occupy.
  TableRowProperty& grid_after(std::size_t v) {
    grid_after_ = v;
    return *this;
  }

  const Maybe<std::size_t>& height() const { return row_height_; }
  const Maybe<HeightRule>& height_rule() const { return height_rule_; }
  const Maybe<AlignmentType>& alignment() const { return alignment_; }
  const Maybe<std::size_t>& grid_before() const { return grid_before_; }
  const Maybe<std::size_t>& grid_after() const { return grid_after_; }

  void build_to(xml::EventWriter& w) const;

 private:
  Maybe<std::size_t> grid_before_;
  Maybe<std::size_t> grid_after_;
  Maybe<std::size_t> row_height_;
  Maybe<HeightRule> height_rule_;
  bool cant_split_ = false;
  bool table_header_ = false;
  Maybe<AlignmentType> alignment_;
};

// ---------------------------------------------------------------------------
// `<w:tcPr>`
// ---------------------------------------------------------------------------

/// `<w:tcPr>` — cell formatting.
///
/// Serialization order (docx-rs): width, borders, gridSpan, vMerge, vAlign,
/// textDirection, shd, margins. Everything is optional, so a fresh property
/// emits `<w:tcPr />`.
class TableCellProperty {
 public:
  TableCellProperty() = default;

  TableCellProperty& width(const TableCellWidth& w);
  TableCellProperty& borders(const TableCellBorders& b);
  TableCellProperty& margins(const CellMargins& m);
  TableCellProperty& grid_span(std::size_t v);
  TableCellProperty& vertical_merge(VMergeType type);
  TableCellProperty& vertical_align(VAlignType type);
  TableCellProperty& text_direction(TextDirectionType type);
  TableCellProperty& shading(const Shading& s);
  /// `<w:noWrap />` — cell content is not wrapped.
  TableCellProperty& no_wrap() {
    no_wrap_ = true;
    return *this;
  }
  /// `<w:tcFitText />` — fit the text rather than the cell width.
  TableCellProperty& fit_text() {
    fit_text_ = true;
    return *this;
  }

  const Maybe<TableCellWidth>& width() const { return width_; }
  const Maybe<TableCellBorders>& borders() const { return borders_; }
  const Maybe<CellMargins>& margins() const { return margins_; }
  const Maybe<std::size_t>& grid_span() const { return grid_span_; }
  const Maybe<VMergeType>& vertical_merge() const { return vertical_merge_; }
  const Maybe<VAlignType>& vertical_align() const { return vertical_align_; }
  const Maybe<Shading>& shading() const { return shading_; }
  bool no_wrap() const { return no_wrap_; }
  bool fit_text() const { return fit_text_; }

  void build_to(xml::EventWriter& w) const;

 private:
  Maybe<TableCellWidth> width_;
  Maybe<TableCellBorders> borders_;
  Maybe<std::size_t> grid_span_;
  Maybe<VMergeType> vertical_merge_;
  Maybe<VAlignType> vertical_align_;
  Maybe<TextDirectionType> text_direction_;
  Maybe<Shading> shading_;
  Maybe<CellMargins> margins_;
  bool no_wrap_ = false;
  bool fit_text_ = false;
};

// ---------------------------------------------------------------------------
// `<w:tc>`
// ---------------------------------------------------------------------------

// `Table` is defined at the bottom of this header, after `TableCell`, which
// stores nested tables behind a `std::shared_ptr<const Table>` (a shared_ptr
// may name an incomplete type; only copying and destroying it have to work
// here, and both do).
class Table;

/// One block-level child of a `<w:tc>`, in document order.
///
/// docx-rs models this as the `TableCellContent` enum (`Paragraph`, `Table`,
/// `StructuredDataTag`, `TableOfContents`); the C++ port exposes the two kinds a
/// cell can hold today. This is a lightweight *view* into the owning cell, not
/// an owning value: it stays valid while that cell is unchanged, and
/// `paragraph()` / `table()` are only meaningful for the matching `kind()`.
class TableCellContent {
 public:
  enum class Kind { Paragraph, Table };

  Kind kind() const { return kind_; }
  bool is_paragraph() const { return kind_ == Kind::Paragraph; }
  bool is_table() const { return kind_ == Kind::Table; }

  /// The paragraph; only meaningful when `is_paragraph()`.
  const Paragraph& paragraph() const { return *paragraph_; }
  /// The nested table; only meaningful when `is_table()`.
  const Table& table() const;

  /// Serialize this child, exactly like the `b.add_child(&**p)` /
  /// `b.add_child(&**t)` arms of the docx-rs `apply_each` in `table_cell.rs`.
  void build_to(xml::EventWriter& w) const;

 private:
  friend class TableCell;

  TableCellContent(Kind kind, const Paragraph* p, const Table* t)
      : kind_(kind), paragraph_(p), table_(t) {}

  Kind kind_;
  const Paragraph* paragraph_ = nullptr;
  const Table* table_ = nullptr;
};

/// `<w:tc>` — a table cell: `<w:tcPr>` followed by its block children.
///
/// docx-rs `TableCell` holds an ordered `Vec<TableCellContent>`, so the children
/// of a cell interleave freely (`<w:p>`, `<w:tbl>`, `<w:p>`) and are written in
/// insertion order. The C++ port keeps that order in `children_` (a list of
/// kind/index pairs) while storing the two kinds in parallel containers:
///
///   * `paragraphs_` holds every paragraph, in document order, so `paragraphs()`
///     keeps returning a stable `const std::vector<Paragraph>&`
///     (src/reader.cpp and existing tests rely on that signature);
///   * `tables_` holds the nested tables behind `std::shared_ptr<const Table>`,
///     the same pattern `DocumentChild` uses for paragraphs in
///     include/docx/document.h: the pointed-to table is immutable once
///     inserted, so a copied `TableCell` shares it and never observes later
///     changes to the source value.
///
/// Like docx-rs, a cell with no children still gets one empty `Paragraph` so the
/// `<w:tc>` always contains a block-level element, and a cell whose *only*
/// child is a table gets one extra empty paragraph after that table (docx-rs
/// `table_cell.rs`: `apply_if(self.children.len() == 1, …)`); see `build_to()`
/// in src/table.cpp for the exact condition.
class TableCell {
 public:
  TableCell() = default;

  TableCell& add_paragraph(const Paragraph& p);
  /// Move overload: avoids a full `Paragraph` copy on the hot construction
  /// path, exactly like `Document::add_paragraph(Paragraph&&)`.
  TableCell& add_paragraph(Paragraph&& p);

  /// Append a nested table (`<w:tbl>`) after the children added so far.
  ///
  /// The table is copied (or moved) into shared, immutable storage, so later
  /// mutations of `t` do not leak into the cell — `TableCell` stays an ordinary
  /// copyable value type, like `DocumentChild::of(const Table&)`.
  TableCell& add_table(const Table& t);
  TableCell& add_table(Table&& t);

  TableCell& set_property(const TableCellProperty& p);
  TableCellProperty& property() { return property_; }
  const TableCellProperty& property() const { return property_; }

  /// The paragraphs in document order, with nested tables filtered out. The
  /// returned reference is to a member, so it stays valid for the lifetime of
  /// the cell (adding a paragraph changes the *contents*, never the reference).
  const std::vector<Paragraph>& paragraphs() const { return paragraphs_; }

  /// The block children in document order (paragraphs *and* nested tables).
  /// Cheap: one small vector of views, no paragraph or table is copied.
  std::vector<TableCellContent> children() const;

  /// Number of block children, paragraphs and nested tables alike.
  std::size_t child_count() const { return children_.size(); }

  /// docx-rs `has_numbering`. docx-rs sets it while building the cell
  /// (`add_paragraph` when `p.has_numbering`, `add_table` when
  /// `t.has_numbering`); the C++ `Paragraph` contract does not expose
  /// numbering, so for paragraphs the caller has to set the flag here, while a
  /// nested `Table` that already reports `has_numbering()` flips it on insert,
  /// matching docx-rs `add_table`.
  bool has_numbering() const { return has_numbering_; }
  void set_has_numbering(bool v) { has_numbering_ = v; }

  void build_to(xml::EventWriter& w) const;

 private:
  /// One entry of the ordered child list. `index` addresses `paragraphs_` for
  /// `Kind::Paragraph` and `tables_` for `Kind::Table`; indices are stable
  /// across reallocation, unlike iterators or pointers.
  struct Child {
    TableCellContent::Kind kind;
    std::size_t index;
  };

  std::vector<Paragraph> paragraphs_;
  std::vector<std::shared_ptr<const Table>> tables_;
  std::vector<Child> children_;
  TableCellProperty property_;
  bool has_numbering_ = false;
};

// ---------------------------------------------------------------------------
// `<w:tr>`
// ---------------------------------------------------------------------------

/// `<w:tr>` — a table row: `<w:trPr>` followed by its cells.
class TableRow {
 public:
  TableRow() = default;

  TableRow& add_cell(const TableCell& c);

  TableRow& set_property(const TableRowProperty& p);
  TableRowProperty& property() { return property_; }
  const TableRowProperty& property() const { return property_; }

  const std::vector<TableCell>& cells() const { return cells_; }

  bool has_numbering() const { return has_numbering_; }
  void set_has_numbering(bool v) { has_numbering_ = v; }

  void build_to(xml::EventWriter& w) const;

 private:
  std::vector<TableCell> cells_;
  TableRowProperty property_;
  bool has_numbering_ = false;
};

// ---------------------------------------------------------------------------
// `<w:tbl>`
// ---------------------------------------------------------------------------

/// `<w:tbl>` — `<w:tblPr>`, `<w:tblGrid>` and the rows, in that order.
///
/// A copyable/movable value type: the document model keeps a
/// `std::vector<Table>`.
class Table {
 public:
  Table() = default;

  Table& add_row(const TableRow& row);
  /// docx-rs `Table::set_grid`: one `<w:gridCol w:w="…" w:type="dxa" />` per
  /// column. A fresh table has no grid column, so it emits `<w:tblGrid />`.
  Table& add_grid_column(std::int32_t width_twips);

  Table& set_property(const TableProperty& p);
  TableProperty& property() { return property_; }
  const TableProperty& property() const { return property_; }

  const std::vector<TableRow>& rows() const { return rows_; }
  const std::vector<std::int32_t>& grid() const { return grid_; }

  bool has_numbering() const { return has_numbering_; }
  void set_has_numbering(bool v) { has_numbering_ = v; }

  void build_to(xml::EventWriter& w) const;

 private:
  std::vector<TableRow> rows_;
  std::vector<std::int32_t> grid_;
  TableProperty property_;
  bool has_numbering_ = false;
};

}  // namespace docx
