// Run-level elements: `<w:r>`, `<w:rPr>` and the inline children of a run.
//
// Mirrors docx-rs `src/documents/elements/{run,run_property,run_fonts,text,
// br,tab,run_style,underline,highlight,color,sz,...}.rs`.
#pragma once

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <string>
#include <utility>
#include <vector>

#include "docx/build_xml.h"
#include "docx/drawing.h"
#include "docx/escape.h"
#include "docx/optional.h"
#include "docx/types.h"

namespace docx {

/// `<w:t xml:space="preserve">…</w:t>`
///
/// The text is escaped on construction, exactly like `Text::new` in docx-rs.
class Text {
 public:
  explicit Text(const std::string& text) : text_(escape_owned_copy(text)) {}
  explicit Text(std::string&& text) : text_(escape_owned(std::move(text))) {}

  /// Internal: keep the bytes verbatim (used by the reader round-trip).
  static Text without_escape(std::string text) {
    Text t;
    t.text_ = std::move(text);
    return t;
  }

  const std::string& text() const { return text_; }
  void build_to(xml::EventWriter& w) const;

 private:
  // `RunChild` stores a `Text` by value and therefore has to default-construct
  // and default-initialize one even for the non-text children.
  friend class RunChild;

  Text() = default;
  static std::string escape_owned_copy(const std::string& value);
  static std::string escape_owned(std::string value);

  std::string text_;
  bool preserve_space_ = true;
};

/// `<w:br w:type="page" />`
class Break {
 public:
  explicit Break(BreakType type) : type_(type) {}
  void build_to(xml::EventWriter& w) const;

 private:
  BreakType type_;
};

/// `<w:tab … />`, also used for the `w:tabs` entries of a paragraph.
class Tab {
 public:
  Tab() = default;

  Tab& val(TabValueType v) {
    val_ = v;
    return *this;
  }
  Tab& leader(TabLeaderType v) {
    leader_ = v;
    return *this;
  }
  Tab& pos(std::size_t v) {
    pos_ = v;
    return *this;
  }

  void build_to(xml::EventWriter& w) const;

 private:
  Maybe<TabValueType> val_;
  Maybe<TabLeaderType> leader_;
  Maybe<std::size_t> pos_;
};

/// `<w:rFonts … />`
class RunFonts {
 public:
  RunFonts& ascii(const std::string& f) {
    ascii_ = escape_owned_str(f);
    return *this;
  }
  RunFonts& hi_ansi(const std::string& f) {
    hi_ansi_ = escape_owned_str(f);
    return *this;
  }
  RunFonts& east_asia(const std::string& f) {
    east_asia_ = escape_owned_str(f);
    return *this;
  }
  RunFonts& cs(const std::string& f) {
    cs_ = escape_owned_str(f);
    return *this;
  }
  RunFonts& ascii_theme(const std::string& f) {
    ascii_theme_ = escape_owned_str(f);
    return *this;
  }
  RunFonts& hi_ansi_theme(const std::string& f) {
    hi_ansi_theme_ = escape_owned_str(f);
    return *this;
  }
  RunFonts& east_asia_theme(const std::string& f) {
    east_asia_theme_ = escape_owned_str(f);
    return *this;
  }
  RunFonts& cs_theme(const std::string& f) {
    cs_theme_ = escape_owned_str(f);
    return *this;
  }
  RunFonts& hint(const std::string& f) {
    hint_ = escape_owned_str(f);
    return *this;
  }

  bool empty() const {
    return !ascii_.has() && !hi_ansi_.has() && !east_asia_.has() && !cs_.has() &&
           !ascii_theme_.has() && !hi_ansi_theme_.has() && !east_asia_theme_.has() &&
           !cs_theme_.has() && !hint_.has();
  }

  void build_to(xml::EventWriter& w) const;

 private:
  static std::string escape_owned_str(const std::string& value);

  Maybe<std::string> ascii_;
  Maybe<std::string> hi_ansi_;
  Maybe<std::string> east_asia_;
  Maybe<std::string> cs_;
  Maybe<std::string> ascii_theme_;
  Maybe<std::string> hi_ansi_theme_;
  Maybe<std::string> east_asia_theme_;
  Maybe<std::string> cs_theme_;
  Maybe<std::string> hint_;
};

/// `<w:shd w:val="…" w:color="…" w:fill="…" />`
class Shading {
 public:
  Shading() = default;
  Shading(std::string val, std::string color, std::string fill)
      : val_(escape_owned(std::move(val))),
        color_(escape_owned(std::move(color))),
        fill_(escape_owned(std::move(fill))) {}

  void build_to(xml::EventWriter& w) const;

 private:
  std::string val_;
  std::string color_;
  std::string fill_;
};

/// `<w:rPr>` — run formatting.
///
/// The field set and the serialization order follow docx-rs `RunProperty`.
class RunProperty {
 public:
  RunProperty() = default;

  RunProperty& style(const std::string& id);
  /// Sets both `w:sz` and `w:szCs`, as docx-rs does.
  RunProperty& size(std::uint32_t half_points);
  RunProperty& size_cs(std::uint32_t half_points);
  RunProperty& spacing(std::int32_t value);
  RunProperty& color(const std::string& value);
  RunProperty& highlight(const std::string& value);
  RunProperty& highlight(HighlightColor color) { return highlight(to_string(color)); }
  RunProperty& vert_align(VertAlignType a);
  RunProperty& underline(const std::string& value);
  RunProperty& bold();
  RunProperty& disable_bold();
  RunProperty& italic();
  RunProperty& disable_italic();
  RunProperty& strike();
  RunProperty& dstrike();
  RunProperty& caps();
  RunProperty& vanish();
  RunProperty& spec_vanish();
  RunProperty& fonts(const RunFonts& f);
  RunProperty& shading(const Shading& s);

  /// True when no formatting attribute is set at all.
  bool empty() const;

  void build_to(xml::EventWriter& w) const;

 private:
  Maybe<std::uint32_t> sz_;
  Maybe<std::uint32_t> sz_cs_;
  Maybe<std::string> color_;
  Maybe<bool> bold_;
  Maybe<bool> bold_cs_;
  Maybe<bool> caps_;
  Maybe<bool> italic_;
  Maybe<bool> italic_cs_;
  Maybe<bool> strike_;
  Maybe<bool> dstrike_;
  Maybe<std::string> highlight_;
  Maybe<std::string> underline_;
  Maybe<bool> vanish_;
  Maybe<bool> spec_vanish_;
  Maybe<RunFonts> fonts_;
  Maybe<VertAlignType> vert_align_;
  Maybe<std::int32_t> character_spacing_;
  Maybe<std::string> style_;
  Maybe<Shading> shading_;
};

/// One inline child of a run.
///
/// docx-rs uses an enum here; a tagged struct keeps the common cases (text,
/// breaks, tabs) inline so the write path allocates nothing for them. The rarer
/// children — drawings, comment anchors, footnote references — are reference
/// counted, which keeps this type small.
class RunChild {
 public:
  enum class Kind {
    Text,
    DeleteText,
    Break,
    Tab,
    CarriageReturn,
    NoBreakHyphen,
    SoftHyphen,
    InstrText,
    FieldChar,
    Drawing,
    Raw,
    CommentStart,
    CommentEnd,
    FootnoteReference,
  };

  static RunChild make_text(Text t) {
    RunChild c(Kind::Text);
    c.text_ = std::move(t);
    return c;
  }
  /// `<w:delText>` — the text of a run inside `<w:del>` (tracked deletion).
  static RunChild make_delete_text(Text t) {
    RunChild c(Kind::DeleteText);
    c.text_ = std::move(t);
    return c;
  }
  static RunChild make_break(BreakType type) {
    RunChild c(Kind::Break);
    c.break_type_ = type;
    return c;
  }
  static RunChild make_tab(Tab t) {
    RunChild c(Kind::Tab);
    c.tab_ = std::move(t);
    return c;
  }
  static RunChild make_carriage_return() { return RunChild(Kind::CarriageReturn); }
  static RunChild make_no_break_hyphen() { return RunChild(Kind::NoBreakHyphen); }
  static RunChild make_soft_hyphen() { return RunChild(Kind::SoftHyphen); }
  static RunChild make_instr_text(std::string instruction) {
    RunChild c(Kind::InstrText);
    c.instr_ = escape(instruction);
    return c;
  }
  /// Verbatim XML for an element the model does not represent (VML `<w:pict>`,
  /// a DrawingML text box, ...). Re-emitted exactly as it was read.
  static RunChild make_raw(std::string xml) {
    RunChild c(Kind::Raw);
    c.raw_ = std::move(xml);
    return c;
  }
  /// `<w:fldChar w:fldCharType="…" />` — one step of a complex field.
  static RunChild make_field_char(FieldCharType type, bool dirty = false) {
    RunChild c(Kind::FieldChar);
    c.field_char_type_ = type;
    c.field_char_dirty_ = dirty;
    return c;
  }
  static RunChild make_drawing(const Drawing& d);
  static RunChild make_comment_start(std::size_t id) {
    RunChild c(Kind::CommentStart);
    c.mark_id_ = id;
    return c;
  }
  static RunChild make_comment_end(std::size_t id) {
    RunChild c(Kind::CommentEnd);
    c.mark_id_ = id;
    return c;
  }
  static RunChild make_footnote_reference(std::size_t id) {
    RunChild c(Kind::FootnoteReference);
    c.mark_id_ = id;
    return c;
  }

  Kind kind() const { return kind_; }
  const Text& text() const { return text_; }
  /// Valid when `kind() == Kind::Drawing`.
  const Drawing* drawing() const { return drawing_.get(); }
  /// Valid when `kind() == Kind::InstrText`; the text is stored escaped.
  const std::string& instr_text() const { return instr_; }
  FieldCharType field_char_type() const { return field_char_type_; }
  bool field_char_dirty() const { return field_char_dirty_; }

  void build_to(xml::EventWriter& w) const;

 private:
  explicit RunChild(Kind kind) : kind_(kind) {}

  Kind kind_;
  Text text_;
  Tab tab_;
  BreakType break_type_ = BreakType::TextWrapping;
  std::string instr_;
  std::shared_ptr<const Drawing> drawing_;
  std::size_t mark_id_ = 0;
  FieldCharType field_char_type_ = FieldCharType::Begin;
  bool field_char_dirty_ = false;
  std::string raw_;
};

/// docx-rs strips newlines in `Run::add_text` before escaping the text
/// (`text.into().replace('\n', "")`); the same filter is applied here.
inline std::string strip_newlines(const std::string& text) {
  if (text.find('\n') == std::string::npos) {
    return text;
  }
  std::string out;
  out.reserve(text.size());
  for (std::size_t i = 0; i < text.size(); ++i) {
    if (text[i] != '\n') {
      out.push_back(text[i]);
    }
  }
  return out;
}

/// Rvalue overload: remove the newlines in place, avoiding a second copy.
inline std::string strip_newlines(std::string&& text) {
  text.erase(std::remove(text.begin(), text.end(), '\n'), text.end());
  return std::move(text);
}

/// `<w:r>` — a run of text with shared formatting.
class Run {
 public:
  Run() = default;

  Run& add_text(const std::string& text) {
    // Avoid the intermediate copy strip_newlines() would make for text that
    // contains no newline at all (the common case).
    if (text.find('\n') == std::string::npos) {
      children_.push_back(RunChild::make_text(Text(text)));
    } else {
      children_.push_back(RunChild::make_text(Text(strip_newlines(text))));
    }
    return *this;
  }
  Run& add_text(std::string&& text) {
    children_.push_back(RunChild::make_text(Text(strip_newlines(std::move(text)))));
    return *this;
  }
  Run& add_text(Text text) {
    children_.push_back(RunChild::make_text(std::move(text)));
    return *this;
  }
  /// Text of a run inside `<w:del>`; the writer emits `<w:delText>`.
  Run& add_delete_text(const std::string& text) {
    if (text.find('\n') == std::string::npos) {
      children_.push_back(RunChild::make_delete_text(Text(text)));
    } else {
      children_.push_back(RunChild::make_delete_text(Text(strip_newlines(text))));
    }
    return *this;
  }
  Run& add_delete_text(Text text) {
    children_.push_back(RunChild::make_delete_text(std::move(text)));
    return *this;
  }
  Run& add_break(BreakType type = BreakType::Page) {
    children_.push_back(RunChild::make_break(type));
    return *this;
  }
  Run& add_tab(Tab tab = Tab()) {
    children_.push_back(RunChild::make_tab(std::move(tab)));
    return *this;
  }
  Run& add_carriage_return() {
    children_.push_back(RunChild::make_carriage_return());
    return *this;
  }
  Run& add_no_break_hyphen() {
    children_.push_back(RunChild::make_no_break_hyphen());
    return *this;
  }
  Run& add_soft_hyphen() {
    children_.push_back(RunChild::make_soft_hyphen());
    return *this;
  }
  Run& add_instr_text(const std::string& instruction) {
    children_.push_back(RunChild::make_instr_text(instruction));
    return *this;
  }
  /// One step of a complex field (`begin` / `separate` / `end`).
  Run& add_field_char(FieldCharType type, bool dirty = false) {
    children_.push_back(RunChild::make_field_char(type, dirty));
    return *this;
  }
  /// Keep an element verbatim because the model has no representation for it.
  Run& add_raw(const std::string& xml) {
    children_.push_back(RunChild::make_raw(xml));
    return *this;
  }
  /// `<w:drawing>` with an inline picture, like docx-rs `Run::add_image`.
  Run& add_image(const Pic& pic) {
    children_.push_back(RunChild::make_drawing(Drawing(pic)));
    return *this;
  }
  Run& add_drawing(const Drawing& drawing) {
    children_.push_back(RunChild::make_drawing(drawing));
    return *this;
  }
  Run& add_comment_range_start(std::size_t id) {
    children_.push_back(RunChild::make_comment_start(id));
    return *this;
  }
  Run& add_comment_range_end(std::size_t id) {
    children_.push_back(RunChild::make_comment_end(id));
    return *this;
  }
  /// Anchors a footnote: docx-rs also applies the `FootnoteReference` run style.
  Run& add_footnote_reference(std::size_t id);
  const std::vector<RunChild>& children() const { return children_; }

  // Formatting shortcuts, mirroring the corresponding `Run` methods.
  Run& bold() {
    run_property_.bold();
    return *this;
  }
  Run& italic() {
    run_property_.italic();
    return *this;
  }
  Run& strike() {
    run_property_.strike();
    return *this;
  }
  Run& underline(const std::string& value) {
    run_property_.underline(value);
    return *this;
  }
  Run& color(const std::string& value) {
    run_property_.color(value);
    return *this;
  }
  Run& size(std::uint32_t half_points) {
    run_property_.size(half_points);
    return *this;
  }
  Run& highlight(const std::string& value) {
    run_property_.highlight(value);
    return *this;
  }
  Run& fonts(const RunFonts& f) {
    run_property_.fonts(f);
    return *this;
  }
  Run& vert_align(VertAlignType a) {
    run_property_.vert_align(a);
    return *this;
  }
  Run& shading(const Shading& s) {
    run_property_.shading(s);
    return *this;
  }
  Run& style(const std::string& id) {
    run_property_.style(id);
    return *this;
  }

  Run& set_property(const RunProperty& p) {
    run_property_ = p;
    return *this;
  }

  const RunProperty& run_property() const { return run_property_; }

  void build_to(xml::EventWriter& w) const;

 private:
  RunProperty run_property_;
  std::vector<RunChild> children_;
};

/// `<w:bookmarkStart w:id="…" w:name="…" />`
class BookmarkStart {
 public:
  BookmarkStart(std::size_t id, std::string name) : id_(id), name_(std::move(name)) {}
  std::size_t id() const { return id_; }
  const std::string& name() const { return name_; }
  void build_to(xml::EventWriter& w) const;

 private:
  std::size_t id_;
  std::string name_;
};

/// `<w:bookmarkEnd w:id="…" />`
class BookmarkEnd {
 public:
  explicit BookmarkEnd(std::size_t id) : id_(id) {}
  std::size_t id() const { return id_; }
  void build_to(xml::EventWriter& w) const;

 private:
  std::size_t id_;
};

}  // namespace docx
