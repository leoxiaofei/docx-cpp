// Implementation of the styles part, ported from docx-rs
// `src/documents/styles.rs` and `src/documents/elements/{style,doc_defaults,
// run_property_default,paragraph_property_default}.rs`.
//
// Every value is escaped when the model is built (docx/escape.h), never by the
// writer: the same split docx-rs uses, which is what makes the emitted bytes
// identical.
#include "docx/styles.h"

#include <utility>

namespace docx {
namespace {

// Attribute order of docx-rs `XMLBuilder::open_styles`.
const char kStylesMc[] =
    "http://schemas.openxmlformats.org/markup-compatibility/2006";
const char kStylesR[] =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const char kStylesW[] =
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const char kStylesW14[] = "http://schemas.microsoft.com/office/word/2010/wordml";
const char kStylesW15[] = "http://schemas.microsoft.com/office/word/2012/wordml";

}  // namespace

void RunPropertyDefault::build_to(xml::EventWriter& w) const {
  w.start("w:rPrDefault");
  run_property_.build_to(w);
  w.end();
}

void ParagraphPropertyDefault::build_to(xml::EventWriter& w) const {
  w.start("w:pPrDefault");
  paragraph_property_.build_to(w);
  w.end();
}

void DocDefaults::build_to(xml::EventWriter& w) const {
  w.start("w:docDefaults");
  run_property_default_.build_to(w);
  paragraph_property_default_.build_to(w);
  w.end();
}

Style::Style(std::string style_id, StyleType type)
    : style_id_(escape_owned(std::move(style_id))), style_type_(type) {}

Style::Style() = default;

void Style::build_to(xml::EventWriter& w) const {
  // `<w:style w:type="..." w:styleId="..."[ w:default="1"]>`, in the attribute
  // order of docx-rs `XMLBuilder::open_style`.
  w.start("w:style");
  w.attr("w:type", to_string(style_type_));
  w.attr("w:styleId", style_id_);
  if (is_default_) {
    w.attr("w:default", "1");
  }

  w.start("w:name").attr("w:val", name_).end();
  run_property_.build_to(w);
  paragraph_property_.build_to(w);
  // Table styles carry cell and table properties, in this order. docx-rs writes
  // both for StyleType::Table even when they hold nothing, so the empty case is
  // an empty element rather than absent.
  if (style_type_ == StyleType::Table) {
    if (table_cell_property_.has()) {
      table_cell_property_->build_to(w);
    } else {
      w.start("w:tcPr").end();
    }
    if (table_property_.has()) {
      table_property_->build_to(w);
    } else {
      w.start("w:tblPr").end();
    }
  }
  if (next_.has()) {
    w.start("w:next").attr("w:val", next_.get()).end();
  }
  if (link_.has()) {
    w.start("w:link").attr("w:val", link_.get()).end();
  }
  if (q_format_) {
    w.start("w:qFormat").end();
  }
  if (ui_priority_.has()) {
    w.start("w:uiPriority");
    w.attr_uint("w:val", static_cast<unsigned long long>(ui_priority_.get()));
    w.end();
  }
  if (semi_hidden_) {
    w.start("w:semiHidden").end();
  }
  if (unhide_when_used_) {
    w.start("w:unhideWhenUsed").end();
  }
  // docx-rs writes w:basedOn last, after the qFormat/visibility block.
  if (based_on_.has()) {
    w.start("w:basedOn").attr("w:val", based_on_.get()).end();
  }
  w.end();
}

Styles& Styles::default_style(const Style& s) {
  default_style_ = s;
  return *this;
}

void Styles::build_to(xml::EventWriter& w) const {
  // No `<?xml ...?>` declaration: docx-rs `styles.rs` calls `open_styles()`
  // directly, and its generated word/styles.xml really starts with
  // `<w:styles`. (`Numberings` does write one.) See docx/styles.h.
  w.start("w:styles");
  w.attr("xmlns:mc", kStylesMc);
  w.attr("xmlns:r", kStylesR);
  w.attr("xmlns:w", kStylesW);
  w.attr("xmlns:w14", kStylesW14);
  w.attr("xmlns:w15", kStylesW15);
  w.attr("mc:Ignorable", "w14 w15");

  doc_defaults_.build_to(w);

  // docx-rs injects a default `Normal` paragraph style whenever the caller did
  // not add one: `Style::new("Normal", StyleType::Paragraph).name("Normal")`,
  // i.e. with its default `<w:rPr />`, `<w:pPr><w:rPr /></w:pPr>` and
  // `<w:qFormat />` children, not just the `<w:name>`.
  bool has_normal = false;
  for (std::size_t i = 0; i < styles_.size(); ++i) {
    if (styles_[i].style_id() == "Normal") {
      has_normal = true;
      break;
    }
  }
  if (!has_normal) {
    if (default_style_.has()) {
      default_style_.get().build_to(w);
    } else {
      Style normal("Normal", StyleType::Paragraph);
      normal.name("Normal");
      normal.build_to(w);
    }
  }

  for (std::size_t i = 0; i < styles_.size(); ++i) {
    styles_[i].build_to(w);
  }

  w.end();
}

}  // namespace docx
