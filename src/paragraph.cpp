#include "docx/paragraph.h"

#include <atomic>
#include <utility>

#include "docx/escape.h"

namespace docx {
namespace {

/// docx-rs `documents/hyperlink_id.rs`: a process-global counter starting at 1.
std::atomic<std::size_t> g_hyperlink_id(1);

}  // namespace

std::string create_hyperlink_rid(std::size_t id) {
  std::string rid = "rIdHyperlink";
  rid += std::to_string(id);
  return rid;
}

std::size_t generate_hyperlink_id() {
  return g_hyperlink_id.fetch_add(1, std::memory_order_relaxed);
}

void reset_hyperlink_id(std::size_t next) {
  g_hyperlink_id.store(next, std::memory_order_relaxed);
}

// ---------------------------------------------------------------------------
// Indent
// ---------------------------------------------------------------------------
Indent::Indent(std::int32_t start, SpecialIndentType special, std::int32_t end,
               std::int32_t start_chars)
    : start_(start), end_(end) {
  // Rust takes `Option<SpecialIndentType>` / `Option<i32>` here; the defaulted
  // arguments above play the role of `None`. Both a zero-width special indent
  // and a zero `leftChars` are meaningless values, so they stand in for `None`.
  if (special.kind == SpecialIndentType::Kind::Hanging || special.value != 0) {
    special_ = special;
  }
  if (start_chars != 0) {
    start_chars_ = start_chars;
  }
}

Indent& Indent::start(std::int32_t value) {
  start_ = value;
  return *this;
}

Indent& Indent::end(std::int32_t value) {
  end_ = value;
  return *this;
}

Indent& Indent::start_chars(std::int32_t value) {
  start_chars_ = value;
  return *this;
}

Indent& Indent::end_chars(std::int32_t value) {
  end_chars_ = value;
  return *this;
}

Indent& Indent::hanging_chars(std::int32_t value) {
  hanging_chars_ = value;
  return *this;
}

Indent& Indent::first_line_chars(std::int32_t value) {
  first_line_chars_ = value;
  return *this;
}

Indent& Indent::special_indent(SpecialIndentType value) {
  special_ = value;
  return *this;
}

// `<w:ind w:left="…" w:right="…" [w:leftChars] [w:rightChars] [w:hangingChars]
//  [w:firstLineChars] [w:firstLine|w:hanging] />`
//
// Byte order follows docx-rs `XMLBuilder::indent`: `w:left` and `w:right` are
// always present (defaulting to 0), then the character-unit values, then the
// absolute special indent.
void Indent::build_to(xml::EventWriter& w) const {
  w.start("w:ind");
  w.attr_int("w:left", start_.has() ? *start_ : 0);
  w.attr_int("w:right", end_.has() ? *end_ : 0);
  if (start_chars_.has()) {
    w.attr_int("w:leftChars", *start_chars_);
  }
  if (end_chars_.has()) {
    w.attr_int("w:rightChars", *end_chars_);
  }
  if (hanging_chars_.has()) {
    w.attr_int("w:hangingChars", *hanging_chars_);
  }
  if (first_line_chars_.has()) {
    w.attr_int("w:firstLineChars", *first_line_chars_);
  }
  if (special_.has()) {
    if (special_->kind == SpecialIndentType::Kind::FirstLine) {
      w.attr_int("w:firstLine", special_->value);
    } else {
      w.attr_int("w:hanging", special_->value);
    }
  }
  w.end();
}

// ---------------------------------------------------------------------------
// LineSpacing
// ---------------------------------------------------------------------------
LineSpacing& LineSpacing::line_rule(LineSpacingType type) {
  line_rule_ = type;
  return *this;
}

LineSpacing& LineSpacing::before(std::uint32_t value) {
  before_ = value;
  return *this;
}

LineSpacing& LineSpacing::after(std::uint32_t value) {
  after_ = value;
  return *this;
}

LineSpacing& LineSpacing::before_lines(std::uint32_t value) {
  before_lines_ = value;
  return *this;
}

LineSpacing& LineSpacing::after_lines(std::uint32_t value) {
  after_lines_ = value;
  return *this;
}

LineSpacing& LineSpacing::line(std::int32_t value) {
  line_ = value;
  return *this;
}

// `<w:spacing [w:before] [w:after] [w:beforeLines] [w:afterLines] [w:line]
//  [w:lineRule] />`, the attribute order of docx-rs `XMLBuilder::line_spacing`.
void LineSpacing::build_to(xml::EventWriter& w) const {
  w.start("w:spacing");
  if (before_.has()) {
    w.attr_uint("w:before", *before_);
  }
  if (after_.has()) {
    w.attr_uint("w:after", *after_);
  }
  if (before_lines_.has()) {
    w.attr_uint("w:beforeLines", *before_lines_);
  }
  if (after_lines_.has()) {
    w.attr_uint("w:afterLines", *after_lines_);
  }
  if (line_.has()) {
    w.attr_int("w:line", *line_);
  }
  if (line_rule_.has()) {
    w.attr("w:lineRule", to_string(*line_rule_));
  }
  w.end();
}

// ---------------------------------------------------------------------------
// NumberingProperty
// ---------------------------------------------------------------------------
NumberingProperty::NumberingProperty(std::size_t ilvl, std::size_t num_id)
    : ilvl_(ilvl), num_id_(num_id) {}

// `<w:numPr><w:numId w:val="…" /><w:ilvl w:val="…" /></w:numPr>`
//
// `numId` really is emitted before `ilvl`; docx-rs pins that order in its own
// tests even though the OOXML schema lists `ilvl` first.
void NumberingProperty::build_to(xml::EventWriter& w) const {
  w.start("w:numPr");
  if (num_id_.has()) {
    w.start("w:numId").attr_uint("w:val", *num_id_).end();
  }
  if (ilvl_.has()) {
    w.start("w:ilvl").attr_uint("w:val", *ilvl_).end();
  }
  w.end();
}

// ---------------------------------------------------------------------------
// ParagraphProperty
// ---------------------------------------------------------------------------
ParagraphProperty& ParagraphProperty::style(const std::string& style_id) {
  // docx-rs `ParagraphStyle::new` escapes the id at construction time.
  style_ = escape_owned(style_id);
  return *this;
}

ParagraphProperty& ParagraphProperty::alignment(AlignmentType type) {
  alignment_ = type;
  return *this;
}

ParagraphProperty& ParagraphProperty::indent(const Indent& value) {
  indent_ = value;
  return *this;
}

ParagraphProperty& ParagraphProperty::line_spacing(const LineSpacing& value) {
  line_spacing_ = value;
  return *this;
}

ParagraphProperty& ParagraphProperty::numbering_property(
    const NumberingProperty& value) {
  numbering_property_ = value;
  return *this;
}

ParagraphProperty& ParagraphProperty::outline_lvl(std::size_t value) {
  // docx-rs clamps out-of-range levels to 9 instead of asserting.
  outline_lvl_ = value >= 10 ? 9 : value;
  return *this;
}

ParagraphProperty& ParagraphProperty::keep_next() {
  keep_next_ = true;
  return *this;
}

ParagraphProperty& ParagraphProperty::keep_lines() {
  keep_lines_ = true;
  return *this;
}

ParagraphProperty& ParagraphProperty::page_break_before() {
  page_break_before_ = true;
  return *this;
}

ParagraphProperty& ParagraphProperty::bidi() {
  bidi_ = true;
  return *this;
}

ParagraphProperty& ParagraphProperty::widow_control(bool value) {
  widow_control_ = value;
  return *this;
}

ParagraphProperty& ParagraphProperty::tabs(const std::vector<Tab>& values) {
  tabs_.insert(tabs_.end(), values.begin(), values.end());
  return *this;
}

ParagraphProperty& ParagraphProperty::run_property(const RunProperty& value) {
  run_property_ = value;
  return *this;
}

ParagraphProperty& ParagraphProperty::section_property(
    const SectionProperty& value) {
  section_property_ = value;
  return *this;
}

bool ParagraphProperty::empty() const {
  return run_property_.empty() && !style_.has() && !numbering_property_.has() &&
         !alignment_.has() && !indent_.has() && !line_spacing_.has() &&
         !outline_lvl_.has() && !keep_next_ && !keep_lines_ &&
         !page_break_before_ && !bidi_ && !widow_control_.has() &&
         tabs_.empty() && !section_property_.has();
}

void ParagraphProperty::build_to(xml::EventWriter& w) const {
  w.start("w:pPr");
  // `<w:rPr>` is unconditional, so an empty property still serializes as
  // `<w:pPr><w:rPr /></w:pPr>`.
  run_property_.build_to(w);
  if (style_.has()) {
    w.start("w:pStyle").attr("w:val", *style_).end();
  }
  if (numbering_property_.has()) {
    numbering_property_->build_to(w);
  }
  if (alignment_.has()) {
    w.start("w:jc").attr("w:val", to_string(*alignment_)).end();
  }
  if (indent_.has()) {
    indent_->build_to(w);
  }
  if (line_spacing_.has()) {
    line_spacing_->build_to(w);
  }
  if (outline_lvl_.has()) {
    w.start("w:outlineLvl").attr_uint("w:val", *outline_lvl_).end();
  }
  if (keep_next_) {
    w.start("w:keepNext").end();
  }
  if (keep_lines_) {
    w.start("w:keepLines").end();
  }
  if (page_break_before_) {
    w.start("w:pageBreakBefore").end();
  }
  if (bidi_) {
    w.start("w:bidi").end();
  }
  if (widow_control_.has()) {
    w.start("w:widowControl").attr("w:val", widow_control_.get() ? "1" : "0").end();
  }
  if (!tabs_.empty()) {
    w.start("w:tabs");
    for (std::size_t i = 0; i < tabs_.size(); ++i) {
      tabs_[i].build_to(w);
    }
    w.end();
  }
  if (section_property_.has()) {
    section_property_->build_to(w);
  }
  w.end();
}

// ---------------------------------------------------------------------------
// ParagraphChild
// ---------------------------------------------------------------------------
ParagraphChild ParagraphChild::of(Run run) {
  // Construct straight into the member slot rather than default-constructing a
  // Run and then move-assigning it into place.
  return ParagraphChild(std::move(run));
}

ParagraphChild ParagraphChild::of(Hyperlink link) {
  ParagraphChild child(Kind::Hyperlink);
  child.hyperlink_.reset(new Hyperlink(std::move(link)));
  return child;
}

ParagraphChild ParagraphChild::of(BookmarkStart bm) {
  ParagraphChild child(Kind::BookmarkStart);
  child.bookmark_start_.reset(new BookmarkStart(std::move(bm)));
  return child;
}

ParagraphChild ParagraphChild::of(BookmarkEnd bm) {
  ParagraphChild child(Kind::BookmarkEnd);
  child.bookmark_end_.reset(new BookmarkEnd(std::move(bm)));
  return child;
}

ParagraphChild::ParagraphChild(const ParagraphChild& other)
    : kind_(other.kind_), run_(other.run_) {
  // Deep copy: a copied paragraph must not alias another paragraph's
  // hyperlinks or bookmarks.
  if (other.hyperlink_) {
    hyperlink_.reset(new Hyperlink(*other.hyperlink_));
  }
  if (other.bookmark_start_) {
    bookmark_start_.reset(new BookmarkStart(*other.bookmark_start_));
  }
  if (other.bookmark_end_) {
    bookmark_end_.reset(new BookmarkEnd(*other.bookmark_end_));
  }
  if (other.insert_) {
    insert_.reset(new Insert(*other.insert_));
  }
  if (other.delete_) {
    delete_.reset(new Delete(*other.delete_));
  }
  if (other.field_) {
    field_.reset(new Field(*other.field_));
  }
}

ParagraphChild& ParagraphChild::operator=(const ParagraphChild& other) {
  if (this != &other) {
    ParagraphChild tmp(other);
    *this = std::move(tmp);
  }
  return *this;
}

const Hyperlink& ParagraphChild::hyperlink() const {
  if (hyperlink_) {
    return *hyperlink_;
  }
  // Empty stand-in so a stray call on a non-hyperlink child cannot crash.
  // Constructed as an anchor: anchors allocate no relationship id.
  static const Hyperlink kEmptyLink("", HyperlinkType::Anchor);
  return kEmptyLink;
}

void ParagraphChild::build_to(xml::EventWriter& w) const {
  switch (kind_) {
    case Kind::Run:
      run_.build_to(w);
      break;
    case Kind::Hyperlink:
      if (hyperlink_) {
        hyperlink_->build_to(w);
      }
      break;
    case Kind::Insert:
      if (insert_) {
        insert_->build_to(w);
      }
      break;
    case Kind::Delete:
      if (delete_) {
        delete_->build_to(w);
      }
      break;
    case Kind::Field:
      if (field_) {
        field_->build_to(w);
      }
      break;
    case Kind::BookmarkStart:
      if (bookmark_start_) {
        bookmark_start_->build_to(w);
      }
      break;
    case Kind::BookmarkEnd:
      if (bookmark_end_) {
        bookmark_end_->build_to(w);
      }
      break;
  }
}

// ---------------------------------------------------------------------------
// Hyperlink
// ---------------------------------------------------------------------------
Hyperlink::Hyperlink(const std::string& link, HyperlinkType type) : type_(type) {
  if (type_ == HyperlinkType::Anchor) {
    // Bookmarks are XML attributes too, so escape anchors even though docx-rs
    // stores them verbatim.
    link_ = escape_owned(link);
  } else {
    link_ = escape_owned(link);
    rid_ = create_hyperlink_rid(generate_hyperlink_id());
  }
}

Hyperlink& Hyperlink::add_run(const Run& run) {
  children_.push_back(ParagraphChild::of(run));
  return *this;
}

Hyperlink& Hyperlink::add_run(Run&& run) {
  children_.push_back(ParagraphChild::of(std::move(run)));
  return *this;
}

// `<w:hyperlink [r:id|w:anchor] w:history="1">…</w:hyperlink>`
void Hyperlink::build_to(xml::EventWriter& w) const {
  w.start("w:hyperlink");
  if (type_ == HyperlinkType::Anchor) {
    w.attr("w:anchor", link_);
  } else {
    w.attr("r:id", escape_owned(rid_));
  }
  w.attr_uint("w:history", 1u);
  for (std::size_t i = 0; i < children_.size(); ++i) {
    children_[i].build_to(w);
  }
  w.end();
}

// ---------------------------------------------------------------------------
// Paragraph
// ---------------------------------------------------------------------------
Paragraph& Paragraph::id(const std::string& para_id) {
  id_ = escape_owned(para_id);
  return *this;
}

Paragraph& Paragraph::add_run(const Run& run) {
  children_.push_back(ParagraphChild::of(run));
  return *this;
}

Paragraph& Paragraph::add_run(Run&& run) {
  // Construct the child directly in the vector slot: a ParagraphChild embeds a
  // whole Run, so avoiding the temporary halves the bytes moved per run.
  children_.emplace_back(std::move(run));
  return *this;
}

Paragraph& Paragraph::add_text(const std::string& text) {
  Run run;
  run.add_text(text);
  return add_run(std::move(run));
}

Paragraph& Paragraph::add_hyperlink(Hyperlink link) {
  children_.push_back(ParagraphChild::of(std::move(link)));
  return *this;
}

Paragraph& Paragraph::add_bookmark_start(std::size_t id,
                                        const std::string& name) {
  children_.push_back(ParagraphChild::of(BookmarkStart(id, name)));
  return *this;
}

Paragraph& Paragraph::add_bookmark_end(std::size_t id) {
  children_.push_back(ParagraphChild::of(BookmarkEnd(id)));
  return *this;
}

Paragraph& Paragraph::style(const std::string& style_id) {
  property_.style(style_id);
  return *this;
}

Paragraph& Paragraph::align(AlignmentType type) {
  property_.alignment(type);
  return *this;
}

Paragraph& Paragraph::indent(const Indent& value) {
  property_.indent(value);
  return *this;
}

Paragraph& Paragraph::line_spacing(const LineSpacing& value) {
  property_.line_spacing(value);
  return *this;
}

Paragraph& Paragraph::numbering(const NumberingProperty& value) {
  property_.numbering_property(value);
  return *this;
}

Paragraph& Paragraph::keep_next() {
  property_.keep_next();
  return *this;
}

Paragraph& Paragraph::keep_lines() {
  property_.keep_lines();
  return *this;
}

Paragraph& Paragraph::page_break_before() {
  property_.page_break_before();
  return *this;
}

Paragraph& Paragraph::outline_lvl(std::size_t value) {
  property_.outline_lvl(value);
  return *this;
}

void Paragraph::build_to(xml::EventWriter& w) const {
  const std::string para_id = id_ == kDefaultParaId ? w.next_para_id() : id_;
  w.start("w:p").attr("w14:paraId", para_id);
  property_.build_to(w);
  for (std::size_t i = 0; i < children_.size(); ++i) {
    children_[i].build_to(w);
  }
  w.end();
}

// ---------------------------------------------------------------------------
// Tracked changes
// ---------------------------------------------------------------------------

ParagraphChild ParagraphChild::of(const Insert& insert) {
  ParagraphChild child(Kind::Insert);
  child.insert_.reset(new Insert(insert));
  return child;
}

ParagraphChild ParagraphChild::of(const Delete& deletion) {
  ParagraphChild child(Kind::Delete);
  child.delete_.reset(new Delete(deletion));
  return child;
}

const Insert& ParagraphChild::insert() const {
  static const Insert kEmpty;
  return insert_ ? *insert_ : kEmpty;
}

const Delete& ParagraphChild::deletion() const {
  static const Delete kEmpty;
  return delete_ ? *delete_ : kEmpty;
}

Insert::Insert(const Run& run) { children_.push_back(ParagraphChild::of(run)); }

Insert& Insert::add_run(const Run& run) {
  children_.push_back(ParagraphChild::of(run));
  return *this;
}

Insert& Insert::add_delete(const Delete& deletion) {
  children_.push_back(ParagraphChild::of(deletion));
  return *this;
}

void Insert::build_to(xml::EventWriter& w) const {
  // Attribute order matches docx-rs `open_insert`: id, author, date.
  w.start("w:ins");
  if (!id_.empty()) {
    w.attr("w:id", id_);
  }
  w.attr("w:author", author_);
  w.attr("w:date", date_);
  for (std::size_t i = 0; i < children_.size(); ++i) {
    children_[i].build_to(w);
  }
  w.end();
}

Delete& Delete::add_text(const std::string& text) {
  Run run;
  run.add_delete_text(text);
  children_.push_back(run);
  return *this;
}

void Delete::build_to(xml::EventWriter& w) const {
  w.start("w:del");
  if (!id_.empty()) {
    w.attr("w:id", id_);
  }
  w.attr("w:author", author_);
  w.attr("w:date", date_);
  for (std::size_t i = 0; i < children_.size(); ++i) {
    children_[i].build_to(w);
  }
  w.end();
}

Paragraph& Paragraph::add_insert(Insert insert) {
  children_.push_back(ParagraphChild::of(insert));
  return *this;
}

Paragraph& Paragraph::add_delete(Delete deletion) {
  children_.push_back(ParagraphChild::of(deletion));
  return *this;
}

Paragraph& Paragraph::add_field(const Field& field) {
  children_.push_back(ParagraphChild::of(field));
  return *this;
}

// ---------------------------------------------------------------------------
// Fields
// ---------------------------------------------------------------------------

ParagraphChild ParagraphChild::of(const Field& field) {
  ParagraphChild child(Kind::Field);
  child.field_.reset(new Field(field));
  return child;
}

const Field& ParagraphChild::field() const {
  static const Field kEmpty;
  return field_ ? *field_ : kEmpty;
}

namespace {

/// `<w:r><w:fldChar …/></w:r>` — one step of a complex field. Word writes these
/// as bare runs (no `<w:rPr>`), so the model does too.
void write_field_char(xml::EventWriter& w, FieldCharType type, bool dirty = false) {
  w.start("w:r").start("w:fldChar").attr("w:fldCharType", to_string(type));
  if (dirty) {
    w.attr("w:dirty", "true");
  }
  w.end().end();
}

}  // namespace

void Field::build_to(xml::EventWriter& w) const {
  if (kind_ == Kind::Simple) {
    // The instruction is an attribute, so it has to be escaped here: the model
    // keeps the decoded text.
    w.start("w:fldSimple").attr("w:instr", escape_owned(instruction_));
    for (std::size_t i = 0; i < result_.size(); ++i) {
      result_[i].build_to(w);
    }
    w.end();
    return;
  }

  write_field_char(w, FieldCharType::Begin, dirty_);

  w.start("w:r");
  w.start("w:instrText").attr("xml:space", "preserve");
  w.text(escape_owned(instruction_));
  w.end();
  w.end();

  if (!result_.empty()) {
    write_field_char(w, FieldCharType::Separate);
    for (std::size_t i = 0; i < result_.size(); ++i) {
      result_[i].build_to(w);
    }
  }

  write_field_char(w, FieldCharType::End);
}

}  // namespace docx
