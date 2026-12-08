// Paragraph-level elements: `<w:p>`, `<w:pPr>` and the block children of a
// paragraph.
//
// Mirrors docx-rs `src/documents/elements/{paragraph,paragraph_property,
// indent,line_spacing,numbering_property,hyperlink,paragraph_style,
// justification,outline_lvl,tabs}.rs`.
//
// Serialization order is the one docx-rs emits, which is what keeps the output
// byte-identical:
//
//   <w:p w14:paraId="…">
//     <w:pPr>
//       <w:rPr />, <w:pStyle />, <w:numPr />, <w:jc />, <w:ind />,
//       <w:spacing />, <w:outlineLvl />, <w:keepNext />, <w:keepLines />,
//       <w:pageBreakBefore />, <w:bidi />, <w:widowControl />, <w:tabs />,
//       <w:sectPr />
//     </w:pPr>
//     run / hyperlink / bookmark children
//   </w:p>
#pragma once

#include <cstddef>
#include <cstdint>
#include <memory>
#include <string>
#include <utility>
#include <vector>

#include "docx/build_xml.h"
#include "docx/optional.h"
#include "docx/run.h"
#include "docx/section_property.h"
#include "docx/types.h"

namespace docx {

/// Default `w14:paraId` used by a standalone paragraph and as the first id of
/// every generated part. `Docx`/`Document` assign fresh ids to paragraphs that
/// still carry this sentinel.
constexpr const char* kDefaultParaId = "12345678";

// ---------------------------------------------------------------------------
// Hyperlink relationship ids
// ---------------------------------------------------------------------------
// docx-rs `documents/hyperlink_id.rs`. The id ends up both in the
// `<w:hyperlink r:id="…">` attribute and in `document.xml.rels`, so both sides
// must use the same allocator.
std::string create_hyperlink_rid(std::size_t id);

/// Next free id, starting at 1 (docx-rs increments a process-global counter).
std::size_t generate_hyperlink_id();

/// Rewind the allocator; only useful for tests and the reader.
void reset_hyperlink_id(std::size_t next = 1);

// ---------------------------------------------------------------------------
// Indent
// ---------------------------------------------------------------------------
/// `types::SpecialIndentType`: `FirstLine(i32)` | `Hanging(i32)`.
///
/// A default-constructed value (`FirstLine`, value 0) is what
/// `Indent(std::int32_t)` passes to mean "no special indent" — Rust passes
/// `Option<SpecialIndentType>` there, so the defaulted argument plays the role
/// of `None`. `Indent::special_indent()` always emits.
struct SpecialIndentType {
  enum class Kind { FirstLine, Hanging } kind;
  int value;

  static SpecialIndentType first_line(int v) {
    SpecialIndentType s;
    s.kind = Kind::FirstLine;
    s.value = v;
    return s;
  }
  static SpecialIndentType hanging(int v) {
    SpecialIndentType s;
    s.kind = Kind::Hanging;
    s.value = v;
    return s;
  }
};

/// `<w:ind>` — paragraph indentation.
class Indent {
 public:
  Indent() = default;

  /// Rust `Indent::new(start, special_indent, end, start_chars)`.
  ///
  /// `special` and `start_chars` are optional in Rust: the defaulted
  /// `SpecialIndentType` (`FirstLine` 0) and `start_chars == 0` stand in for
  /// `None`, because both are meaningless as explicit values.
  explicit Indent(std::int32_t start, SpecialIndentType special = {},
                  std::int32_t end = 0, std::int32_t start_chars = 0);

  Indent& start(std::int32_t value);
  Indent& end(std::int32_t value);
  Indent& start_chars(std::int32_t value);
  Indent& end_chars(std::int32_t value);
  Indent& hanging_chars(std::int32_t value);
  Indent& first_line_chars(std::int32_t value);
  Indent& special_indent(SpecialIndentType value);

  void build_to(xml::EventWriter& w) const;

 private:
  Maybe<std::int32_t> start_;
  Maybe<std::int32_t> end_;
  Maybe<SpecialIndentType> special_;
  Maybe<std::int32_t> start_chars_;
  Maybe<std::int32_t> end_chars_;
  Maybe<std::int32_t> hanging_chars_;
  Maybe<std::int32_t> first_line_chars_;
};

// ---------------------------------------------------------------------------
// LineSpacing
// ---------------------------------------------------------------------------
/// `<w:spacing>` in its line-spacing flavour (not the run `w:spacing`).
class LineSpacing {
 public:
  LineSpacing& line_rule(LineSpacingType type);
  LineSpacing& before(std::uint32_t value);
  LineSpacing& after(std::uint32_t value);
  LineSpacing& before_lines(std::uint32_t value);
  LineSpacing& after_lines(std::uint32_t value);
  LineSpacing& line(std::int32_t value);

  void build_to(xml::EventWriter& w) const;

 private:
  Maybe<LineSpacingType> line_rule_;
  Maybe<std::uint32_t> before_;
  Maybe<std::uint32_t> after_;
  Maybe<std::uint32_t> before_lines_;
  Maybe<std::uint32_t> after_lines_;
  Maybe<std::int32_t> line_;
};

// ---------------------------------------------------------------------------
// NumberingProperty
// ---------------------------------------------------------------------------
/// `<w:numPr><w:numId w:val="…" /><w:ilvl w:val="…" /></w:numPr>`
///
/// Note the emission order: docx-rs writes `numId` before `ilvl`.
class NumberingProperty {
 public:
  NumberingProperty() = default;
  NumberingProperty(std::size_t ilvl, std::size_t num_id);

  void build_to(xml::EventWriter& w) const;

 private:
  Maybe<std::size_t> ilvl_;
  Maybe<std::size_t> num_id_;
};

// ---------------------------------------------------------------------------
// ParagraphProperty
// ---------------------------------------------------------------------------
/// `<w:pPr>` — paragraph formatting.
///
/// `<w:pPr>` is always emitted (an empty property still yields
/// `<w:pPr><w:rPr /></w:pPr>`), exactly like docx-rs.
class ParagraphProperty {
 public:
  ParagraphProperty() = default;

  ParagraphProperty& style(const std::string& style_id);
  ParagraphProperty& alignment(AlignmentType type);
  ParagraphProperty& indent(const Indent& value);
  ParagraphProperty& line_spacing(const LineSpacing& value);
  ParagraphProperty& numbering_property(const NumberingProperty& value);
  ParagraphProperty& outline_lvl(std::size_t value);
  ParagraphProperty& keep_next();
  ParagraphProperty& keep_lines();
  ParagraphProperty& page_break_before();
  ParagraphProperty& bidi();
  /// `<w:widowControl w:val="1|0" />` — docx-rs always writes an explicit value.
  ParagraphProperty& widow_control(bool value);
  /// Appends to the tab list, like docx-rs `Paragraph::tabs` (a loop over
  /// `add_tab`); `<w:tabs>` is emitted only when the list is not empty.
  ParagraphProperty& tabs(const std::vector<Tab>& values);
  ParagraphProperty& run_property(const RunProperty& value);
  ParagraphProperty& section_property(const SectionProperty& value);

  const RunProperty& run_property() const { return run_property_; }
  /// True when nothing but the mandatory `<w:rPr />` would be emitted.
  bool empty() const;

  void build_to(xml::EventWriter& w) const;

 private:
  RunProperty run_property_;
  Maybe<std::string> style_;
  Maybe<NumberingProperty> numbering_property_;
  Maybe<AlignmentType> alignment_;
  Maybe<Indent> indent_;
  Maybe<LineSpacing> line_spacing_;
  Maybe<std::size_t> outline_lvl_;
  bool keep_next_ = false;
  bool keep_lines_ = false;
  bool page_break_before_ = false;
  bool bidi_ = false;
  Maybe<bool> widow_control_;
  std::vector<Tab> tabs_;
  Maybe<SectionProperty> section_property_;
};

// ---------------------------------------------------------------------------
// Paragraph children
// ---------------------------------------------------------------------------
class Hyperlink;
class Insert;
class Delete;
class Field;

/// One block child of a paragraph.
///
/// docx-rs uses an enum here; a tagged struct keeps a `Run` inline (the hot
/// path) and stores the rarer hyperlink/bookmark children behind a shared_ptr so
/// the union stays copyable and movable. Copies are deep: a copied paragraph
/// owns its own hyperlinks.
class ParagraphChild {
 public:
  enum class Kind { Run, Hyperlink, BookmarkStart, BookmarkEnd, Insert, Delete, Field };

  /// In-place construction from a run (lets containers emplace instead of copy).
  explicit ParagraphChild(Run&& run) : kind_(Kind::Run), run_(std::move(run)) {}

  static ParagraphChild of(Run run);
  static ParagraphChild of(Hyperlink link);
  static ParagraphChild of(BookmarkStart bm);
  static ParagraphChild of(BookmarkEnd bm);
  /// `<w:ins>` / `<w:del>` — a tracked insertion or deletion.
  static ParagraphChild of(const Insert& insert);
  static ParagraphChild of(const Delete& deletion);
  /// `<w:fldSimple>` or the `fldChar` run sequence of a complex field.
  static ParagraphChild of(const Field& field);

  ParagraphChild(const ParagraphChild& other);
  ParagraphChild& operator=(const ParagraphChild& other);
  ParagraphChild(ParagraphChild&&) = default;
  ParagraphChild& operator=(ParagraphChild&&) = default;
  ~ParagraphChild() = default;

  Kind kind() const { return kind_; }
  const Run& run() const { return run_; }
  /// The wrapped hyperlink; meaningful only when `kind() == Kind::Hyperlink`.
  const Hyperlink& hyperlink() const;
  /// The wrapped revision; meaningful for `Kind::Insert` / `Kind::Delete`.
  const Insert& insert() const;
  const Delete& deletion() const;
  /// The wrapped field; meaningful for `Kind::Field`.
  const Field& field() const;

  void build_to(xml::EventWriter& w) const;

 private:
  explicit ParagraphChild(Kind kind) : kind_(kind) {}

  Kind kind_;
  Run run_;
  std::shared_ptr<Hyperlink> hyperlink_;
  std::shared_ptr<BookmarkStart> bookmark_start_;
  std::shared_ptr<BookmarkEnd> bookmark_end_;
  std::shared_ptr<Insert> insert_;
  std::shared_ptr<Delete> delete_;
  std::shared_ptr<Field> field_;
};

// ---------------------------------------------------------------------------
// Hyperlink
// ---------------------------------------------------------------------------
/// `<w:hyperlink r:id="…" w:history="1">…</w:hyperlink>`
///
/// For `HyperlinkType::Anchor` the `r:id` attribute is replaced by `w:anchor`.
/// docx-rs escapes the external target but stores the anchor verbatim.
class Hyperlink {
 public:
  explicit Hyperlink(const std::string& link,
                     HyperlinkType type = HyperlinkType::External);

  Hyperlink& add_run(const Run& run);
  Hyperlink& add_run(Run&& run);

  HyperlinkType type() const { return type_; }
  /// External link target (escaped) or anchor name, matching docx-rs.
  const std::string& link() const { return link_; }
  /// Relationship id; empty for `HyperlinkType::Anchor`.
  const std::string& rid() const { return rid_; }
  /// Overrides the generated `rIdHyperlinkN`. Copies keep the same id so
  /// repeated occurrences of one link share one relationship; `Docx::build()`
  /// de-duplicates relationship entries.
  Hyperlink& rid(const std::string& id) {
    rid_ = id;
    return *this;
  }
  const std::vector<ParagraphChild>& children() const { return children_; }

  void build_to(xml::EventWriter& w) const;

 private:
  HyperlinkType type_;
  std::string link_;
  std::string rid_;
  std::vector<ParagraphChild> children_;
};

// ---------------------------------------------------------------------------
// Tracked changes
// ---------------------------------------------------------------------------

/// `<w:del w:id="…" w:author="…" w:date="…">` — a tracked deletion.
///
/// It wraps the runs whose text is written as `<w:delText>`; `Delete::add_text`
/// takes care of that so callers do not have to know the distinction.
class Delete {
 public:
  Delete() = default;
  explicit Delete(const Run& run) { children_.push_back(run); }

  Delete& id(std::string v) {
    id_ = std::move(v);
    return *this;
  }
  Delete& author(std::string v) {
    author_ = std::move(v);
    return *this;
  }
  Delete& date(std::string v) {
    date_ = std::move(v);
    return *this;
  }
  /// Append a run whose text becomes `<w:delText>`.
  Delete& add_text(const std::string& text);
  Delete& add_run(const Run& run) {
    children_.push_back(run);
    return *this;
  }

  const std::string& id() const { return id_; }
  const std::string& author() const { return author_; }
  const std::string& date() const { return date_; }
  const std::vector<Run>& children() const { return children_; }

  void build_to(xml::EventWriter& w) const;

 private:
  std::string id_;
  std::string author_;
  std::string date_;
  std::vector<Run> children_;
};

/// `<w:ins w:id="…" w:author="…" w:date="…">` — a tracked insertion.
///
/// Children are paragraph children, because Word nests a `<w:del>` inside a
/// `<w:ins>` when text was inserted and then deleted before accepting the
/// change.
class Insert {
 public:
  Insert() = default;
  explicit Insert(const Run& run);

  Insert& id(std::string v) {
    id_ = std::move(v);
    return *this;
  }
  Insert& author(std::string v) {
    author_ = std::move(v);
    return *this;
  }
  Insert& date(std::string v) {
    date_ = std::move(v);
    return *this;
  }
  Insert& add_run(const Run& run);
  Insert& add_delete(const Delete& deletion);
  /// Append an already-built child (used to flatten a nested `<w:ins>`, which
  /// the model does not nest).
  Insert& add_child(const ParagraphChild& child) {
    children_.push_back(child);
    return *this;
  }

  const std::string& id() const { return id_; }
  const std::string& author() const { return author_; }
  const std::string& date() const { return date_; }
  const std::vector<ParagraphChild>& children() const { return children_; }

  void build_to(xml::EventWriter& w) const;

 private:
  std::string id_;
  std::string author_;
  std::string date_;
  std::vector<ParagraphChild> children_;
};

// ---------------------------------------------------------------------------
// Fields
// ---------------------------------------------------------------------------

/// A Word field: `<w:fldSimple w:instr="…">` or the complex run sequence
/// `fldChar begin` → `instrText` → `fldChar separate` → result → `fldChar end`.
///
/// The model stores the instruction and the cached result, and always writes the
/// form it was created with, so a document keeps the shape Word wrote. A field
/// with an instruction but no result (a page number before it is laid out, for
/// instance) is written without the `separate` step.
class Field {
 public:
  Field() = default;

  static Field simple(std::string instruction) {
    Field field;
    field.kind_ = Kind::Simple;
    field.instruction_ = std::move(instruction);
    return field;
  }
  static Field complex(std::string instruction) {
    Field field;
    field.kind_ = Kind::Complex;
    field.instruction_ = std::move(instruction);
    return field;
  }

  enum class Kind { Simple, Complex };

  Field& dirty(bool value) {
    dirty_ = value;
    return *this;
  }
  /// Append a run of the cached result.
  Field& add_result_run(const Run& run) {
    result_.push_back(run);
    return *this;
  }

  Kind kind() const { return kind_; }
  bool is_simple() const { return kind_ == Kind::Simple; }
  const std::string& instruction() const { return instruction_; }
  bool dirty() const { return dirty_; }
  const std::vector<Run>& result() const { return result_; }

  void build_to(xml::EventWriter& w) const;

 private:
  Kind kind_ = Kind::Complex;
  std::string instruction_;
  bool dirty_ = false;
  std::vector<Run> result_;
};

// ---------------------------------------------------------------------------
// Paragraph
// ---------------------------------------------------------------------------
/// `<w:p w14:paraId="…">`
class Paragraph {
 public:
  Paragraph() = default;

  /// `w14:paraId`, the same attribute docx-rs fills with `generate_para_id()`.
  Paragraph& id(const std::string& para_id);
  const std::string& id() const { return id_; }

  Paragraph& add_run(const Run& run);
  Paragraph& add_run(Run&& run);
  Paragraph& add_text(const std::string& text);
  Paragraph& add_hyperlink(Hyperlink link);
  /// `<w:ins>` — a tracked insertion wrapping runs (and nested deletions).
  Paragraph& add_insert(Insert insert);
  /// `<w:del>` — a tracked deletion wrapping runs whose text is `w:delText`.
  Paragraph& add_delete(Delete deletion);
  /// A field (`<w:fldSimple>` or the `fldChar` run sequence).
  Paragraph& add_field(const Field& field);
  Paragraph& add_bookmark_start(std::size_t id, const std::string& name);
  Paragraph& add_bookmark_end(std::size_t id);

  Paragraph& style(const std::string& style_id);
  Paragraph& align(AlignmentType type);
  Paragraph& indent(const Indent& value);
  Paragraph& line_spacing(const LineSpacing& value);
  Paragraph& numbering(const NumberingProperty& value);
  Paragraph& keep_next();
  Paragraph& keep_lines();
  Paragraph& page_break_before();
  Paragraph& outline_lvl(std::size_t value);

  ParagraphProperty& property() { return property_; }
  const ParagraphProperty& property() const { return property_; }
  const std::vector<ParagraphChild>& children() const { return children_; }

  void build_to(xml::EventWriter& w) const;

 private:
  std::string id_ = kDefaultParaId;
  std::vector<ParagraphChild> children_;
  ParagraphProperty property_;
};

}  // namespace docx
