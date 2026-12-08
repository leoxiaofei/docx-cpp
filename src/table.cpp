#include "docx/table.h"

#include <cstddef>
#include <cstdint>
#include <memory>
#include <utility>
#include <vector>

#include "docx/escape.h"

namespace docx {
namespace {

// ---------------------------------------------------------------------------
// Emission helpers
//
// Each one mirrors the expansion of a docx-rs xml_builder macro:
//   closed_border_el!        -> w:val, w:sz, w:space, w:color
//   closed_w_with_type_el!   -> w:w, w:type
//   closed_with_str!         -> w:val
// ---------------------------------------------------------------------------

/// docx-rs `closed_border_el!`: `<w:top w:val="single" w:sz="2" … />`.
void write_border(xml::EventWriter& w, const char* name, const TableBorder& b) {
  w.start(name);
  w.attr("w:val", to_string(b.border));
  w.attr_uint("w:sz", static_cast<unsigned long long>(b.size));
  w.attr_uint("w:space", static_cast<unsigned long long>(b.space));
  w.attr("w:color", escape_owned(b.color));
  w.end();
}

/// docx-rs `closed_w_with_type_el!`: `<w:tblW w:w="0" w:type="auto" />`.
void write_width(xml::EventWriter& w, const char* name, std::int32_t width,
                 WidthType type) {
  w.start(name);
  w.attr_int("w:w", static_cast<long long>(width));
  w.attr("w:type", to_string(type));
  w.end();
}

/// docx-rs `closed_w_with_type_el!` for the cell margins:
/// `<w:top w:w="55" w:type="dxa" />`.
void write_margin(xml::EventWriter& w, const char* name, const CellMargin& m) {
  w.start(name);
  w.attr_uint("w:w", static_cast<unsigned long long>(m.width));
  w.attr("w:type", to_string(m.type));
  w.end();
}

void write_optional_margin(xml::EventWriter& w, const char* name,
                           const Maybe<CellMargin>& m) {
  if (m.has()) {
    write_margin(w, name, m.get());
  }
}

/// The border docx-rs `clear()`/`clear_all()` install: defaults of
/// `TableBorder::new(position)` with `border_type(Nil)`.
TableBorder nil_border() {
  TableBorder b;
  b.border = BorderType::Nil;
  return b;
}

}  // namespace

// ---------------------------------------------------------------------------
// TableBorders
// ---------------------------------------------------------------------------

TableBorders::TableBorders()
    : top_(TableBorder()),
      left_(TableBorder()),
      bottom_(TableBorder()),
      right_(TableBorder()),
      inside_h_(TableBorder()),
      inside_v_(TableBorder()) {}

TableBorders TableBorders::with_empty() {
  TableBorders borders;
  borders.top_.reset();
  borders.left_.reset();
  borders.bottom_.reset();
  borders.right_.reset();
  borders.inside_h_.reset();
  borders.inside_v_.reset();
  return borders;
}

TableBorders& TableBorders::top(const TableBorder& b) {
  top_ = b;
  return *this;
}

TableBorders& TableBorders::left(const TableBorder& b) {
  left_ = b;
  return *this;
}

TableBorders& TableBorders::bottom(const TableBorder& b) {
  bottom_ = b;
  return *this;
}

TableBorders& TableBorders::right(const TableBorder& b) {
  right_ = b;
  return *this;
}

TableBorders& TableBorders::inside_h(const TableBorder& b) {
  inside_h_ = b;
  return *this;
}

TableBorders& TableBorders::inside_v(const TableBorder& b) {
  inside_v_ = b;
  return *this;
}

TableBorders& TableBorders::set(BorderPosition position, const TableBorder& b) {
  switch (position) {
    case BorderPosition::Top:
      top_ = b;
      break;
    case BorderPosition::Left:
      left_ = b;
      break;
    case BorderPosition::Bottom:
      bottom_ = b;
      break;
    case BorderPosition::Right:
      right_ = b;
      break;
    case BorderPosition::InsideH:
      inside_h_ = b;
      break;
    case BorderPosition::InsideV:
      inside_v_ = b;
      break;
    // `<w:tblBorders>` has no start/end in docx-rs; they are the Strict-OOXML
    // spellings of left/right, so they land in the same slots.
    case BorderPosition::Start:
      left_ = b;
      break;
    case BorderPosition::End:
      right_ = b;
      break;
  }
  return *this;
}

TableBorders& TableBorders::clear(BorderPosition position) {
  return set(position, nil_border());
}

TableBorders& TableBorders::clear_all() {
  top_ = nil_border();
  left_ = nil_border();
  bottom_ = nil_border();
  right_ = nil_border();
  inside_h_ = nil_border();
  inside_v_ = nil_border();
  return *this;
}

void TableBorders::build_to(xml::EventWriter& w) const {
  // docx-rs order: top, left, bottom, right, insideH, insideV.
  w.start("w:tblBorders");
  if (top_.has()) {
    write_border(w, "w:top", top_.get());
  }
  if (left_.has()) {
    write_border(w, "w:left", left_.get());
  }
  if (bottom_.has()) {
    write_border(w, "w:bottom", bottom_.get());
  }
  if (right_.has()) {
    write_border(w, "w:right", right_.get());
  }
  if (inside_h_.has()) {
    write_border(w, "w:insideH", inside_h_.get());
  }
  if (inside_v_.has()) {
    write_border(w, "w:insideV", inside_v_.get());
  }
  w.end();
}

// ---------------------------------------------------------------------------
// TableCellBorders
// ---------------------------------------------------------------------------

TableCellBorders::TableCellBorders()
    : top_(TableBorder()),
      left_(TableBorder()),
      bottom_(TableBorder()),
      right_(TableBorder()),
      inside_h_(TableBorder()),
      inside_v_(TableBorder()) {}

TableCellBorders TableCellBorders::with_empty() {
  TableCellBorders borders;
  borders.top_.reset();
  borders.start_.reset();
  borders.left_.reset();
  borders.bottom_.reset();
  borders.end_.reset();
  borders.right_.reset();
  borders.inside_h_.reset();
  borders.inside_v_.reset();
  borders.tl2br_.reset();
  borders.tr2bl_.reset();
  return borders;
}

TableCellBorders& TableCellBorders::top(const TableBorder& b) {
  top_ = b;
  return *this;
}

TableCellBorders& TableCellBorders::start(const TableBorder& b) {
  start_ = b;
  return *this;
}

TableCellBorders& TableCellBorders::left(const TableBorder& b) {
  left_ = b;
  return *this;
}

TableCellBorders& TableCellBorders::bottom(const TableBorder& b) {
  bottom_ = b;
  return *this;
}

TableCellBorders& TableCellBorders::end(const TableBorder& b) {
  end_ = b;
  return *this;
}

TableCellBorders& TableCellBorders::right(const TableBorder& b) {
  right_ = b;
  return *this;
}

TableCellBorders& TableCellBorders::inside_h(const TableBorder& b) {
  inside_h_ = b;
  return *this;
}

TableCellBorders& TableCellBorders::inside_v(const TableBorder& b) {
  inside_v_ = b;
  return *this;
}

TableCellBorders& TableCellBorders::tl2br(const TableBorder& b) {
  tl2br_ = b;
  return *this;
}

TableCellBorders& TableCellBorders::tr2bl(const TableBorder& b) {
  tr2bl_ = b;
  return *this;
}

TableCellBorders& TableCellBorders::set(BorderPosition position,
                                        const TableBorder& b) {
  switch (position) {
    case BorderPosition::Top:
      top_ = b;
      break;
    case BorderPosition::Start:
      start_ = b;
      break;
    case BorderPosition::Left:
      left_ = b;
      break;
    case BorderPosition::Bottom:
      bottom_ = b;
      break;
    case BorderPosition::End:
      end_ = b;
      break;
    case BorderPosition::Right:
      right_ = b;
      break;
    case BorderPosition::InsideH:
      inside_h_ = b;
      break;
    case BorderPosition::InsideV:
      inside_v_ = b;
      break;
  }
  return *this;
}

TableCellBorders& TableCellBorders::clear(BorderPosition position) {
  return set(position, nil_border());
}

TableCellBorders& TableCellBorders::clear_all() {
  // Only the eight sides docx-rs knows about: start/end stay untouched so the
  // bytes match `TableCellBorders::clear_all()`.
  top_ = nil_border();
  left_ = nil_border();
  bottom_ = nil_border();
  right_ = nil_border();
  inside_h_ = nil_border();
  inside_v_ = nil_border();
  tl2br_ = nil_border();
  tr2bl_ = nil_border();
  return *this;
}

void TableCellBorders::build_to(xml::EventWriter& w) const {
  // CT_TcBorders sequence. With start/end unset this is the docx-rs order:
  // top, left, bottom, right, insideH, insideV, tl2br, tr2bl.
  w.start("w:tcBorders");
  if (top_.has()) {
    write_border(w, "w:top", top_.get());
  }
  if (start_.has()) {
    write_border(w, "w:start", start_.get());
  }
  if (left_.has()) {
    write_border(w, "w:left", left_.get());
  }
  if (bottom_.has()) {
    write_border(w, "w:bottom", bottom_.get());
  }
  if (end_.has()) {
    write_border(w, "w:end", end_.get());
  }
  if (right_.has()) {
    write_border(w, "w:right", right_.get());
  }
  if (inside_h_.has()) {
    write_border(w, "w:insideH", inside_h_.get());
  }
  if (inside_v_.has()) {
    write_border(w, "w:insideV", inside_v_.get());
  }
  if (tl2br_.has()) {
    write_border(w, "w:tl2br", tl2br_.get());
  }
  if (tr2bl_.has()) {
    write_border(w, "w:tr2bl", tr2bl_.get());
  }
  w.end();
}

// ---------------------------------------------------------------------------
// TableCellMargins
// ---------------------------------------------------------------------------

TableCellMargins::TableCellMargins()
    // docx-rs defaults: top 0, left 55, bottom 0, right 55 (all dxa).
    : top_(0, WidthType::Dxa),
      left_(55, WidthType::Dxa),
      bottom_(0, WidthType::Dxa),
      right_(55, WidthType::Dxa) {}

TableCellMargins& TableCellMargins::top(std::size_t width, WidthType type) {
  top_ = CellMargin(width, type);
  return *this;
}

TableCellMargins& TableCellMargins::left(std::size_t width, WidthType type) {
  left_ = CellMargin(width, type);
  return *this;
}

TableCellMargins& TableCellMargins::bottom(std::size_t width, WidthType type) {
  bottom_ = CellMargin(width, type);
  return *this;
}

TableCellMargins& TableCellMargins::right(std::size_t width, WidthType type) {
  right_ = CellMargin(width, type);
  return *this;
}

TableCellMargins& TableCellMargins::start(std::size_t width, WidthType type) {
  start_ = CellMargin(width, type);
  return *this;
}

TableCellMargins& TableCellMargins::end(std::size_t width, WidthType type) {
  end_ = CellMargin(width, type);
  return *this;
}

TableCellMargins& TableCellMargins::margin(std::size_t top, std::size_t right,
                                           std::size_t bottom,
                                           std::size_t left) {
  top_ = CellMargin(top, WidthType::Dxa);
  right_ = CellMargin(right, WidthType::Dxa);
  bottom_ = CellMargin(bottom, WidthType::Dxa);
  left_ = CellMargin(left, WidthType::Dxa);
  return *this;
}

void TableCellMargins::build_to(xml::EventWriter& w) const {
  // The four docx-rs margins are always written, in docx-rs order.
  w.start("w:tblCellMar");
  write_margin(w, "w:top", top_);
  if (start_.has()) {
    write_margin(w, "w:start", start_.get());
  }
  write_margin(w, "w:left", left_);
  write_margin(w, "w:bottom", bottom_);
  if (end_.has()) {
    write_margin(w, "w:end", end_.get());
  }
  write_margin(w, "w:right", right_);
  w.end();
}

// ---------------------------------------------------------------------------
// CellMargins
// ---------------------------------------------------------------------------

CellMargins& CellMargins::top(std::size_t width, WidthType type) {
  top_ = CellMargin(width, type);
  return *this;
}

CellMargins& CellMargins::left(std::size_t width, WidthType type) {
  left_ = CellMargin(width, type);
  return *this;
}

CellMargins& CellMargins::bottom(std::size_t width, WidthType type) {
  bottom_ = CellMargin(width, type);
  return *this;
}

CellMargins& CellMargins::right(std::size_t width, WidthType type) {
  right_ = CellMargin(width, type);
  return *this;
}

CellMargins& CellMargins::start(std::size_t width, WidthType type) {
  start_ = CellMargin(width, type);
  return *this;
}

CellMargins& CellMargins::end(std::size_t width, WidthType type) {
  end_ = CellMargin(width, type);
  return *this;
}

void CellMargins::build_to(xml::EventWriter& w) const {
  // docx-rs order: top, left, bottom, right (only the set ones).
  w.start("w:tcMar");
  write_optional_margin(w, "w:top", top_);
  if (start_.has()) {
    write_margin(w, "w:start", start_.get());
  }
  write_optional_margin(w, "w:left", left_);
  write_optional_margin(w, "w:bottom", bottom_);
  if (end_.has()) {
    write_margin(w, "w:end", end_.get());
  }
  write_optional_margin(w, "w:right", right_);
  w.end();
}

// ---------------------------------------------------------------------------
// TableIndent
// ---------------------------------------------------------------------------

void TableIndent::build_to(xml::EventWriter& w) const {
  write_width(w, "w:tblInd", width_, type_);
}

// ---------------------------------------------------------------------------
// TablePositionProperty
// ---------------------------------------------------------------------------

TablePositionProperty& TablePositionProperty::left_from_text(std::int32_t v) {
  left_from_text_ = v;
  return *this;
}

TablePositionProperty& TablePositionProperty::right_from_text(std::int32_t v) {
  right_from_text_ = v;
  return *this;
}

TablePositionProperty& TablePositionProperty::vertical_anchor(
    const std::string& v) {
  vertical_anchor_ = v;
  return *this;
}

TablePositionProperty& TablePositionProperty::horizontal_anchor(
    const std::string& v) {
  horizontal_anchor_ = v;
  return *this;
}

TablePositionProperty& TablePositionProperty::position_x_alignment(
    const std::string& v) {
  position_x_alignment_ = v;
  return *this;
}

TablePositionProperty& TablePositionProperty::position_y_alignment(
    const std::string& v) {
  position_y_alignment_ = v;
  return *this;
}

TablePositionProperty& TablePositionProperty::position_x(std::int32_t v) {
  position_x_ = v;
  return *this;
}

TablePositionProperty& TablePositionProperty::position_y(std::int32_t v) {
  position_y_ = v;
  return *this;
}

void TablePositionProperty::build_to(xml::EventWriter& w) const {
  // docx-rs `XMLBuilder::table_position_property` order.
  w.start("w:tblpPr");
  if (left_from_text_.has()) {
    w.attr_int("w:leftFromText", static_cast<long long>(left_from_text_.get()));
  }
  if (right_from_text_.has()) {
    w.attr_int("w:rightFromText",
               static_cast<long long>(right_from_text_.get()));
  }
  if (vertical_anchor_.has()) {
    w.attr("w:vertAnchor", escape_owned(vertical_anchor_.get()));
  }
  if (horizontal_anchor_.has()) {
    w.attr("w:horzAnchor", escape_owned(horizontal_anchor_.get()));
  }
  if (position_x_alignment_.has()) {
    w.attr("w:tblpXSpec", escape_owned(position_x_alignment_.get()));
  }
  if (position_y_alignment_.has()) {
    w.attr("w:tblpYSpec", escape_owned(position_y_alignment_.get()));
  }
  if (position_x_.has()) {
    w.attr_int("w:tblpX", static_cast<long long>(position_x_.get()));
  }
  if (position_y_.has()) {
    w.attr_int("w:tblpY", static_cast<long long>(position_y_.get()));
  }
  w.end();
}

// ---------------------------------------------------------------------------
// TableProperty
// ---------------------------------------------------------------------------

TableProperty TableProperty::without_borders() {
  TableProperty property;
  property.borders_ = TableBorders::with_empty();
  return property;
}

TableProperty& TableProperty::style(const std::string& id) {
  style_ = id;
  return *this;
}

TableProperty& TableProperty::width(const TableWidth& w) {
  width_ = w;
  return *this;
}

TableProperty& TableProperty::alignment(TableAlignmentType type) {
  justification_ = type;
  return *this;
}

TableProperty& TableProperty::layout(TableLayoutType type) {
  layout_ = type;
  return *this;
}

TableProperty& TableProperty::borders(const TableBorders& b) {
  borders_ = b;
  return *this;
}

TableProperty& TableProperty::cell_margins(const TableCellMargins& m) {
  margins_ = m;
  return *this;
}

TableProperty& TableProperty::indent(const TableIndent& i) {
  indent_ = i;
  return *this;
}

TableProperty& TableProperty::indent(std::int32_t w, WidthType type) {
  indent_ = TableIndent(w, type);
  return *this;
}

TableProperty& TableProperty::position(const TablePositionProperty& p) {
  position_ = p;
  return *this;
}

void TableProperty::build_to(xml::EventWriter& w) const {
  w.start("w:tblPr");

  // A style has to come first, otherwise everything before it may be ignored
  // by Word (docx-rs comment in table_property.rs).
  if (style_.has()) {
    w.start("w:tblStyle").attr("w:val", escape_owned(style_.get())).end();
  }

  write_width(w, "w:tblW", width_.width, width_.type);

  // <w:jc w:val="left" /> — always present.
  w.start("w:jc").attr("w:val", to_string(justification_)).end();

  borders_.build_to(w);

  if (margins_.has()) {
    margins_->build_to(w);
  }
  if (indent_.has()) {
    indent_->build_to(w);
  }
  if (layout_.has()) {
    w.start("w:tblLayout").attr("w:type", to_string(layout_.get())).end();
  }
  if (position_.has()) {
    position_->build_to(w);
  }
  if (look_.has()) {
    // Not modelled by docx-rs; carried so the table keeps its "look" (header
    // row, banding) across a read/write cycle. Written last, as in the schema.
    w.start("w:tblLook");
    if (look_->val.has()) w.attr("w:val", escape_owned(look_->val.get()));
    if (look_->first_row.has()) w.attr("w:firstRow", look_->first_row.get() ? "1" : "0");
    if (look_->last_row.has()) w.attr("w:lastRow", look_->last_row.get() ? "1" : "0");
    if (look_->first_column.has()) {
      w.attr("w:firstColumn", look_->first_column.get() ? "1" : "0");
    }
    if (look_->last_column.has()) {
      w.attr("w:lastColumn", look_->last_column.get() ? "1" : "0");
    }
    if (look_->no_h_band.has()) w.attr("w:noHBand", look_->no_h_band.get() ? "1" : "0");
    if (look_->no_v_band.has()) w.attr("w:noVBand", look_->no_v_band.get() ? "1" : "0");
    w.end();
  }

  w.end();
}

// ---------------------------------------------------------------------------
// TableRowProperty
// ---------------------------------------------------------------------------

TableRowProperty& TableRowProperty::cant_split() {
  cant_split_ = true;
  return *this;
}

TableRowProperty& TableRowProperty::height(std::size_t val, HeightRule rule) {
  row_height_ = val;
  height_rule_ = rule;
  return *this;
}

TableRowProperty& TableRowProperty::table_header() {
  table_header_ = true;
  return *this;
}

TableRowProperty& TableRowProperty::alignment(AlignmentType type) {
  alignment_ = type;
  return *this;
}

void TableRowProperty::build_to(xml::EventWriter& w) const {
  w.start("w:trPr");

  // Leading/trailing grid slots the row leaves empty. They precede the other
  // row properties in the schema.
  if (grid_before_.has()) {
    w.start("w:gridBefore");
    w.attr_uint("w:val", static_cast<unsigned long long>(grid_before_.get()));
    w.end();
  }
  if (grid_after_.has()) {
    w.start("w:gridAfter");
    w.attr_uint("w:val", static_cast<unsigned long long>(grid_after_.get()));
    w.end();
  }
  if (cant_split_) {
    w.start("w:cantSplit").end();
  }
  if (row_height_.has()) {
    // docx-rs emits `<w:trHeight>` only when a row height is set and falls
    // back to the default `HeightRule` (atLeast) for the rule attribute.
    w.start("w:trHeight");
    w.attr_int("w:val", static_cast<long long>(row_height_.get()));
    w.attr("w:hRule", to_string(height_rule_.value_or(HeightRule::AtLeast)));
    w.end();
  }
  if (table_header_) {
    w.start("w:tblHeader").end();
  }
  if (alignment_.has()) {
    w.start("w:jc").attr("w:val", to_string(alignment_.get())).end();
  }

  w.end();
}

// ---------------------------------------------------------------------------
// TableCellProperty
// ---------------------------------------------------------------------------

TableCellProperty& TableCellProperty::width(const TableCellWidth& w) {
  width_ = w;
  return *this;
}

TableCellProperty& TableCellProperty::borders(const TableCellBorders& b) {
  borders_ = b;
  return *this;
}

TableCellProperty& TableCellProperty::margins(const CellMargins& m) {
  margins_ = m;
  return *this;
}

TableCellProperty& TableCellProperty::grid_span(std::size_t v) {
  grid_span_ = v;
  return *this;
}

TableCellProperty& TableCellProperty::vertical_merge(VMergeType type) {
  vertical_merge_ = type;
  return *this;
}

TableCellProperty& TableCellProperty::vertical_align(VAlignType type) {
  vertical_align_ = type;
  return *this;
}

TableCellProperty& TableCellProperty::text_direction(TextDirectionType type) {
  text_direction_ = type;
  return *this;
}

TableCellProperty& TableCellProperty::shading(const Shading& s) {
  shading_ = s;
  return *this;
}

void TableCellProperty::build_to(xml::EventWriter& w) const {
  w.start("w:tcPr");

  // docx-rs order: width, borders, gridSpan, vMerge, vAlign, textDirection,
  // shd, margins.
  if (width_.has()) {
    write_width(w, "w:tcW", width_->width, width_->type);
  }
  if (borders_.has()) {
    borders_->build_to(w);
  }
  if (grid_span_.has()) {
    w.start("w:gridSpan");
    w.attr_uint("w:val", static_cast<unsigned long long>(grid_span_.get()));
    w.end();
  }
  if (vertical_merge_.has()) {
    w.start("w:vMerge").attr("w:val", to_string(vertical_merge_.get())).end();
  }
  if (vertical_align_.has()) {
    w.start("w:vAlign").attr("w:val", to_string(vertical_align_.get())).end();
  }
  if (text_direction_.has()) {
    w.start("w:textDirection")
        .attr("w:val", to_string(text_direction_.get()))
        .end();
  }
  if (shading_.has()) {
    shading_->build_to(w);
  }
  if (margins_.has()) {
    margins_->build_to(w);
  }
  // Not modelled by docx-rs; carried for round-trip fidelity.
  if (no_wrap_) {
    w.start("w:noWrap").end();
  }
  if (fit_text_) {
    w.start("w:tcFitText").end();
  }

  w.end();
}

// ---------------------------------------------------------------------------
// TableCellContent
// ---------------------------------------------------------------------------

const Table& TableCellContent::table() const { return *table_; }

void TableCellContent::build_to(xml::EventWriter& w) const {
  if (kind_ == Kind::Paragraph) {
    paragraph_->build_to(w);
  } else if (kind_ == Kind::Table) {
    table_->build_to(w);
  }
}

// ---------------------------------------------------------------------------
// TableCell
// ---------------------------------------------------------------------------

TableCell& TableCell::add_paragraph(const Paragraph& p) {
  paragraphs_.push_back(p);
  children_.push_back(Child{TableCellContent::Kind::Paragraph,
                            paragraphs_.size() - 1});
  return *this;
}

TableCell& TableCell::add_paragraph(Paragraph&& p) {
  paragraphs_.push_back(std::move(p));
  children_.push_back(Child{TableCellContent::Kind::Paragraph,
                            paragraphs_.size() - 1});
  return *this;
}

TableCell& TableCell::add_table(const Table& t) {
  if (t.has_numbering()) {
    has_numbering_ = true;
  }
  // Shared, immutable copy: `Table` is incomplete in the header, and sharing
  // keeps `TableCell` copyable without deep-copying the nested table.
  tables_.push_back(std::make_shared<const Table>(t));
  children_.push_back(Child{TableCellContent::Kind::Table, tables_.size() - 1});
  return *this;
}

TableCell& TableCell::add_table(Table&& t) {
  if (t.has_numbering()) {
    has_numbering_ = true;
  }
  tables_.push_back(std::make_shared<const Table>(std::move(t)));
  children_.push_back(Child{TableCellContent::Kind::Table, tables_.size() - 1});
  return *this;
}

TableCell& TableCell::set_property(const TableCellProperty& p) {
  property_ = p;
  return *this;
}

std::vector<TableCellContent> TableCell::children() const {
  std::vector<TableCellContent> out;
  out.reserve(children_.size());
  for (std::size_t i = 0; i < children_.size(); ++i) {
    const Child& child = children_[i];
    if (child.kind == TableCellContent::Kind::Paragraph) {
      out.push_back(
          TableCellContent(child.kind, &paragraphs_[child.index], nullptr));
    } else {
      out.push_back(
          TableCellContent(child.kind, nullptr, tables_[child.index].get()));
    }
  }
  return out;
}

void TableCell::build_to(xml::EventWriter& w) const {
  w.start("w:tc");
  property_.build_to(w);

  if (children_.empty()) {
    // docx-rs: a cell must contain at least one block-level element.
    const Paragraph empty;
    empty.build_to(w);
    w.end();
    return;
  }

  // docx-rs `table_cell.rs` (0.4.22), inside `apply_each` over the children:
  //
  //     TableCellContent::Table(t) => b.add_child(&**t)?
  //         .apply_if(self.children.len() == 1, |b| b.add_child(&Paragraph::new()))
  //
  // The filler paragraph therefore appears only when the table is the cell's
  // *only* child (`<w:tc><w:tcPr /><w:tbl>…</w:tbl><w:p /></w:tc>`). docx-rs
  // does NOT add it whenever the last child happens to be a table: a cell
  // `p, tbl` keeps ending with `</w:tbl>`. Reproduced verbatim here so the
  // output stays byte-identical to the Rust builder.
  const bool table_is_sole_child = children_.size() == 1;
  for (std::size_t i = 0; i < children_.size(); ++i) {
    const Child& child = children_[i];
    if (child.kind == TableCellContent::Kind::Paragraph) {
      paragraphs_[child.index].build_to(w);
    } else {
      tables_[child.index]->build_to(w);
      if (table_is_sole_child) {
        const Paragraph empty;
        empty.build_to(w);
      }
    }
  }

  w.end();
}

// ---------------------------------------------------------------------------
// TableRow
// ---------------------------------------------------------------------------

TableRow& TableRow::add_cell(const TableCell& c) {
  cells_.push_back(c);
  return *this;
}

TableRow& TableRow::set_property(const TableRowProperty& p) {
  property_ = p;
  return *this;
}

void TableRow::build_to(xml::EventWriter& w) const {
  w.start("w:tr");
  property_.build_to(w);
  for (std::size_t i = 0; i < cells_.size(); ++i) {
    cells_[i].build_to(w);
  }
  w.end();
}

// ---------------------------------------------------------------------------
// Table
// ---------------------------------------------------------------------------

Table& Table::add_row(const TableRow& row) {
  rows_.push_back(row);
  return *this;
}

Table& Table::add_grid_column(std::int32_t width_twips) {
  grid_.push_back(width_twips);
  return *this;
}

Table& Table::set_property(const TableProperty& p) {
  property_ = p;
  return *this;
}

void Table::build_to(xml::EventWriter& w) const {
  w.start("w:tbl");
  property_.build_to(w);

  // `<w:tblGrid>` is always written; a table without grid columns emits the
  // self-closing `<w:tblGrid />`.
  w.start("w:tblGrid");
  for (std::size_t i = 0; i < grid_.size(); ++i) {
    write_width(w, "w:gridCol", grid_[i], WidthType::Dxa);
  }
  w.end();

  for (std::size_t i = 0; i < rows_.size(); ++i) {
    rows_[i].build_to(w);
  }

  w.end();
}

}  // namespace docx
