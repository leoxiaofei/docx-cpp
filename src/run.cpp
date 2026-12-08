// BuildXML implementations for the run-level elements declared in run.h.
//
// Every builder below mirrors the matching `impl BuildXML for ...` in docx-rs
// `src/documents/elements/*.rs`: the element order, the attribute order and
// the decision whether an attribute is emitted at all come straight from the
// Rust source, because the output has to stay byte-identical.
//
// Conventions inherited from docx-rs:
//   * values are escaped when the model is constructed (see docx/escape.h),
//     never here;
//   * an element whose builder is a `closed!(...)` macro with no attributes
//     renders as ` />`, which is what EventWriter::start + end produces.
#include "docx/run.h"

#include <cstddef>
#include <string>
#include <utility>

#include "docx/comments.h"
#include "docx/escape.h"
#include "docx/footnotes.h"

namespace docx {
namespace {

/// `<name />` - docx-rs `closed!(x, name)`: a start element immediately
/// followed by an end element with nothing in between.
inline void empty_element(xml::EventWriter& w, const char* name) {
  w.start(name);
  w.end();
}

/// `<name w:val="value" />` - docx-rs `closed_with_str!(x, name)`.
inline void val_element(xml::EventWriter& w, const char* name, const std::string& value) {
  w.start(name);
  w.attr("w:val", value);
  w.end();
}

/// `<name w:val="false" />` - docx-rs `disable_bold`/`disable_italic`/...
inline void false_val_element(xml::EventWriter& w, const char* name) {
  w.start(name);
  w.attr("w:val", "false");
  w.end();
}

/// `<name w:val="<n>" />` - docx-rs `closed_with_usize!(x, name)`.
inline void uint_val_element(xml::EventWriter& w, const char* name, unsigned long long value) {
  w.start(name);
  w.attr_uint("w:val", value);
  w.end();
}

}  // namespace

// ---------------------------------------------------------------------------
// Text
// ---------------------------------------------------------------------------

std::string Text::escape_owned_copy(const std::string& value) {
  // The copy is unavoidable for the `&str` overload: `escape_owned` consumes
  // its argument, exactly like `Text::new(text.into())` does in Rust.
  return docx::escape_owned(value);
}

std::string Text::escape_owned(std::string value) {
  return docx::escape_owned(std::move(value));
}

void Text::build_to(xml::EventWriter& w) const {
  // docx-rs `XMLBuilder::text`: `preserve` when `preserve_space` is set.
  w.start("w:t");
  w.attr("xml:space", preserve_space_ ? "preserve" : "default");
  w.text(text_);
  w.end();
}

// ---------------------------------------------------------------------------
// Break
// ---------------------------------------------------------------------------

void Break::build_to(xml::EventWriter& w) const {
  w.start("w:br");
  w.attr("w:type", to_string(type_));
  w.end();
}

// ---------------------------------------------------------------------------
// Tab
// ---------------------------------------------------------------------------

void Tab::build_to(xml::EventWriter& w) const {
  // docx-rs `XMLBuilder::tab`: optional attributes, always in this order.
  w.start("w:tab");
  if (val_.has()) {
    w.attr("w:val", to_string(val_.get()));
  }
  if (leader_.has()) {
    w.attr("w:leader", to_string(leader_.get()));
  }
  if (pos_.has()) {
    w.attr_uint("w:pos", static_cast<unsigned long long>(pos_.get()));
  }
  w.end();
}

// ---------------------------------------------------------------------------
// RunFonts
// ---------------------------------------------------------------------------

std::string RunFonts::escape_owned_str(const std::string& value) {
  return docx::escape_owned(value);
}

void RunFonts::build_to(xml::EventWriter& w) const {
  // Attribute order is fixed by docx-rs `XMLBuilder::run_fonts`. Note that the
  // Rust source spells the complex-script theme slot `w:cstheme` (lower-case,
  // matching the OOXML schema) rather than `w:csTheme`, and that `w:cs`
  // precedes `w:eastAsia`.
  w.start("w:rFonts");
  if (ascii_.has()) {
    w.attr("w:ascii", ascii_.get());
  }
  if (hi_ansi_.has()) {
    w.attr("w:hAnsi", hi_ansi_.get());
  }
  if (cs_.has()) {
    w.attr("w:cs", cs_.get());
  }
  if (east_asia_.has()) {
    w.attr("w:eastAsia", east_asia_.get());
  }
  if (ascii_theme_.has()) {
    w.attr("w:asciiTheme", ascii_theme_.get());
  }
  if (hi_ansi_theme_.has()) {
    w.attr("w:hAnsiTheme", hi_ansi_theme_.get());
  }
  if (cs_theme_.has()) {
    w.attr("w:cstheme", cs_theme_.get());
  }
  if (east_asia_theme_.has()) {
    w.attr("w:eastAsiaTheme", east_asia_theme_.get());
  }
  if (hint_.has()) {
    w.attr("w:hint", hint_.get());
  }
  w.end();
}

// ---------------------------------------------------------------------------
// Shading
// ---------------------------------------------------------------------------

void Shading::build_to(xml::EventWriter& w) const {
  // docx-rs `closed!(shd, "w:shd", "w:val", "w:color", "w:fill")`: all three
  // attributes are required and always emitted in this order.
  w.start("w:shd");
  w.attr("w:val", val_);
  w.attr("w:color", color_);
  w.attr("w:fill", fill_);
  w.end();
}

// ---------------------------------------------------------------------------
// RunProperty
// ---------------------------------------------------------------------------

RunProperty& RunProperty::style(const std::string& id) {
  // `RunStyle::new` escapes its value at construction time.
  style_ = docx::escape_owned(id);
  return *this;
}

RunProperty& RunProperty::size(std::uint32_t half_points) {
  // docx-rs `RunProperty::size` sets both `w:sz` and `w:szCs`.
  sz_ = half_points;
  sz_cs_ = half_points;
  return *this;
}

RunProperty& RunProperty::size_cs(std::uint32_t half_points) {
  sz_cs_ = half_points;
  return *this;
}

RunProperty& RunProperty::spacing(std::int32_t value) {
  // Character spacing: `<w:spacing w:val="200" />`.
  character_spacing_ = value;
  return *this;
}

RunProperty& RunProperty::color(const std::string& value) {
  // `Color::new` stores the value verbatim (a hex string or `auto`).
  color_ = value;
  return *this;
}

RunProperty& RunProperty::highlight(const std::string& value) {
  // `Highlight::new` stores the value verbatim.
  highlight_ = value;
  return *this;
}

RunProperty& RunProperty::vert_align(VertAlignType a) {
  vert_align_ = a;
  return *this;
}

RunProperty& RunProperty::underline(const std::string& value) {
  // `Underline::new` stores the value verbatim.
  underline_ = value;
  return *this;
}

RunProperty& RunProperty::bold() {
  bold_ = true;
  bold_cs_ = true;
  return *this;
}

RunProperty& RunProperty::disable_bold() {
  bold_ = false;
  bold_cs_ = false;
  return *this;
}

RunProperty& RunProperty::italic() {
  italic_ = true;
  italic_cs_ = true;
  return *this;
}

RunProperty& RunProperty::disable_italic() {
  italic_ = false;
  italic_cs_ = false;
  return *this;
}

RunProperty& RunProperty::strike() {
  // docx-rs makes the two strike variants mutually exclusive.
  strike_ = true;
  dstrike_.reset();
  return *this;
}

RunProperty& RunProperty::dstrike() {
  dstrike_ = true;
  strike_.reset();
  return *this;
}

RunProperty& RunProperty::caps() {
  caps_ = true;
  return *this;
}

RunProperty& RunProperty::vanish() {
  vanish_ = true;
  return *this;
}

RunProperty& RunProperty::spec_vanish() {
  spec_vanish_ = true;
  return *this;
}

RunProperty& RunProperty::fonts(const RunFonts& f) {
  fonts_ = f;
  return *this;
}

RunProperty& RunProperty::shading(const Shading& s) {
  shading_ = s;
  return *this;
}

bool RunProperty::empty() const {
  return !sz_.has() && !sz_cs_.has() && !color_.has() && !bold_.has() && !bold_cs_.has() &&
         !caps_.has() && !italic_.has() && !italic_cs_.has() && !strike_.has() &&
         !dstrike_.has() && !highlight_.has() && !underline_.has() && !vanish_.has() &&
         !spec_vanish_.has() && !fonts_.has() && !vert_align_.has() &&
         !character_spacing_.has() && !style_.has() && !shading_.has();
}

void RunProperty::build_to(xml::EventWriter& w) const {
  // The order below is the order of the `add_optional_child` chain in docx-rs
  // `RunProperty::build_to`; the surrounding `<w:rPr>` is emitted even when
  // nothing is set (it then becomes `<w:rPr />`).
  w.start("w:rPr");
  if (sz_.has()) {
    uint_val_element(w, "w:sz", sz_.get());
  }
  if (sz_cs_.has()) {
    uint_val_element(w, "w:szCs", sz_cs_.get());
  }
  if (color_.has()) {
    val_element(w, "w:color", color_.get());
  }
  if (bold_.has()) {
    if (bold_.get()) {
      empty_element(w, "w:b");
    } else {
      false_val_element(w, "w:b");
    }
  }
  // docx-rs `BoldCs::build_to` always emits `<w:bCs />`, even after
  // `disable_bold()`, so the flag is deliberately ignored here.
  if (bold_cs_.has()) {
    empty_element(w, "w:bCs");
  }
  if (caps_.has()) {
    // `Caps::build_to` passes `val.to_string()`, so the attribute is always
    // written out (`<w:caps w:val="true" />`).
    w.start("w:caps");
    w.attr("w:val", caps_.get() ? "true" : "false");
    w.end();
  }
  if (italic_.has()) {
    if (italic_.get()) {
      empty_element(w, "w:i");
    } else {
      false_val_element(w, "w:i");
    }
  }
  // Same quirk as `w:bCs`: `<w:iCs />` regardless of the flag.
  if (italic_cs_.has()) {
    empty_element(w, "w:iCs");
  }
  if (strike_.has()) {
    if (strike_.get()) {
      empty_element(w, "w:strike");
    } else {
      false_val_element(w, "w:strike");
    }
  }
  if (dstrike_.has()) {
    if (dstrike_.get()) {
      empty_element(w, "w:dstrike");
    } else {
      false_val_element(w, "w:dstrike");
    }
  }
  if (highlight_.has()) {
    val_element(w, "w:highlight", highlight_.get());
  }
  if (underline_.has()) {
    val_element(w, "w:u", underline_.get());
  }
  if (vanish_.has()) {
    empty_element(w, "w:vanish");
  }
  if (spec_vanish_.has()) {
    empty_element(w, "w:specVanish");
  }
  if (fonts_.has()) {
    fonts_.get().build_to(w);
  }
  if (vert_align_.has()) {
    w.start("w:vertAlign");
    w.attr("w:val", to_string(vert_align_.get()));
    w.end();
  }
  if (character_spacing_.has()) {
    w.start("w:spacing");
    w.attr_int("w:val", static_cast<long long>(character_spacing_.get()));
    w.end();
  }
  if (style_.has()) {
    val_element(w, "w:rStyle", style_.get());
  }
  if (shading_.has()) {
    shading_.get().build_to(w);
  }
  w.end();
}

// ---------------------------------------------------------------------------
// RunChild / Run
// ---------------------------------------------------------------------------

void RunChild::build_to(xml::EventWriter& w) const {
  switch (kind_) {
    case Kind::Text:
      text_.build_to(w);
      break;
    case Kind::DeleteText: {
      // Same shape as `<w:t>`, but this is the text of a tracked deletion.
      w.start("w:delText").attr("xml:space", "preserve");
      w.text(text_.text());
      w.end();
      break;
    }
    case Kind::Break: {
      const Break line_break(break_type_);
      line_break.build_to(w);
      break;
    }
    case Kind::Tab:
      tab_.build_to(w);
      break;
    case Kind::CarriageReturn:
      empty_element(w, "w:cr");
      break;
    case Kind::NoBreakHyphen:
      empty_element(w, "w:noBreakHyphen");
      break;
    case Kind::SoftHyphen:
      empty_element(w, "w:softHyphen");
      break;
    case Kind::InstrText:
      // docx-rs `RunChild::InstrText` opens a bare `<w:instrText>` and writes
      // the instruction inside it (the typed/`Unsupported` writer path; the
      // `xml:space="preserve"` variant only exists on the reader side).
      w.start("w:instrText");
      w.text(instr_);
      w.end();
      break;
    case Kind::FieldChar:
      w.start("w:fldChar").attr("w:fldCharType", to_string(field_char_type_));
      if (field_char_dirty_) {
        w.attr("w:dirty", "true");
      }
      w.end();
      break;
    case Kind::Raw:
      // Bytes captured from the source document, re-emitted unchanged.
      w.text(raw_);
      break;
    case Kind::Drawing:
      if (drawing_) {
        drawing_->build_to(w);
      }
      break;
    case Kind::CommentStart:
      CommentRangeStart(mark_id_).build_to(w);
      break;
    case Kind::CommentEnd:
      CommentRangeEnd(mark_id_).build_to(w);
      break;
    case Kind::FootnoteReference:
      FootnoteReference(mark_id_).build_to(w);
      break;
  }
}

void Run::build_to(xml::EventWriter& w) const {
  // `open_run` + `add_child(run_property)` + `add_children` + `close`.
  w.start("w:r");
  run_property_.build_to(w);
  for (std::size_t i = 0; i < children_.size(); ++i) {
    children_[i].build_to(w);
  }
  w.end();
}

// ---------------------------------------------------------------------------
// Bookmarks
// ---------------------------------------------------------------------------

void BookmarkStart::build_to(xml::EventWriter& w) const {
  // docx-rs passes both values as strings; the name is stored verbatim there.
  w.start("w:bookmarkStart");
  w.attr_uint("w:id", static_cast<unsigned long long>(id_));
  w.attr("w:name", name_);
  w.end();
}

void BookmarkEnd::build_to(xml::EventWriter& w) const {
  w.start("w:bookmarkEnd");
  w.attr_uint("w:id", static_cast<unsigned long long>(id_));
  w.end();
}

RunChild RunChild::make_drawing(const Drawing& d) {
  RunChild c(Kind::Drawing);
  c.drawing_ = std::make_shared<const Drawing>(d);
  return c;
}

Run& Run::add_footnote_reference(std::size_t id) {
  // docx-rs applies the FootnoteReference character style to the anchoring run.
  run_property_.style("FootnoteReference");
  children_.push_back(RunChild::make_footnote_reference(id));
  return *this;
}

}  // namespace docx
