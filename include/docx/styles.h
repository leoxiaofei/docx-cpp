// Styles part (`word/styles.xml`) plus the style-level property defaults.
//
// Mirrors docx-rs `src/documents/styles.rs` and
// `src/documents/elements/{style,doc_defaults,run_property_default,
// paragraph_property_default,based_on,next,link,q_format}.rs`.
//
// Three deliberate asymmetries with the rest of the package, all copied from
// docx-rs. Do not "fix" them: byte parity with the Rust crate is the goal.
//
//   * `Styles::build_to` writes **no** `<?xml ...?>` declaration: docx-rs
//     `styles.rs` calls `open_styles()` directly (its `build_to` test and a
//     docx-rs generated package both start word/styles.xml with `<w:styles`).
//     `Numberings::build_to` in `docx/numbering.h` *does* write one.
//   * `Styles::build_to` injects a default `Normal` paragraph style whenever
//     the caller did not add one, between `<w:docDefaults>` and the user
//     styles, exactly as docx-rs does.
//   * Inside `<w:style>` the `w:basedOn` child is written **last**, i.e. after
//     `w:qFormat`/`w:uiPriority`/`w:semiHidden`/`w:unhideWhenUsed`. That is
//     the order of docx-rs `Style::build_to`, odd as it looks.
#pragma once

#include <cstddef>
#include <string>
#include <utility>
#include <vector>

#include "docx/build_xml.h"
#include "docx/escape.h"
#include "docx/optional.h"
#include "docx/paragraph.h"
#include "docx/run.h"
#include "docx/table.h"
#include "docx/types.h"
#include "docx/xml_writer.h"

namespace docx {

/// `<w:rPrDefault>`: the run properties of every unformatted run.
class RunPropertyDefault {
 public:
  RunPropertyDefault& run_property(const RunProperty& p) {
    run_property_ = p;
    return *this;
  }

  void build_to(xml::EventWriter& w) const;

 private:
  RunProperty run_property_;
};

/// `<w:pPrDefault>`: the paragraph properties of every unformatted paragraph.
class ParagraphPropertyDefault {
 public:
  ParagraphPropertyDefault& paragraph_property(const ParagraphProperty& p) {
    paragraph_property_ = p;
    return *this;
  }

  void build_to(xml::EventWriter& w) const;

 private:
  ParagraphProperty paragraph_property_;
};

/// `<w:docDefaults>`: run/paragraph defaults applied document-wide.
class DocDefaults {
 public:
  DocDefaults& run_property_default(const RunPropertyDefault& v) {
    run_property_default_ = v;
    return *this;
  }
  DocDefaults& paragraph_property_default(const ParagraphPropertyDefault& v) {
    paragraph_property_default_ = v;
    return *this;
  }

  void build_to(xml::EventWriter& w) const;

 private:
  RunPropertyDefault run_property_default_;
  ParagraphPropertyDefault paragraph_property_default_;
};

/// `<w:style>`: one named style definition.
class Style {
 public:
  /// Same shape as docx-rs `Style::new`.
  Style(std::string style_id, StyleType type);

  /// Same values as Rust's `impl Default for Style` (empty id, paragraph type,
  /// empty name, `qFormat` on). Needed so `Styles` can hold one in a `Maybe`.
  Style();

  /// `<w:name w:val="..."/>`, escaped like `Name::new`.
  Style& name(std::string v) {
    name_ = escape_owned(std::move(v));
    return *this;
  }
  /// `<w:basedOn w:val="..."/>`, escaped like `BasedOn::new`.
  Style& based_on(std::string v) {
    based_on_ = escape_owned(std::move(v));
    return *this;
  }
  /// `<w:next w:val="..."/>`. Style ids are user data, so escape them here.
  Style& next(std::string v) {
    next_ = escape_owned(std::move(v));
    return *this;
  }
  /// `<w:link w:val="..."/>`, escaped like `Link::new`.
  Style& link(std::string v) {
    link_ = escape_owned(std::move(v));
    return *this;
  }

  Style& run_property(const RunProperty& p) {
    run_property_ = p;
    return *this;
  }
  Style& paragraph_property(const ParagraphProperty& p) {
    paragraph_property_ = p;
    return *this;
  }

  /// `<w:qFormat />` (primary style). docx-rs defaults it to `true`; the
  /// argument mirrors Rust's `q_format(bool)` and may be omitted.
  Style& q_format(bool value = true) {
    q_format_ = value;
    return *this;
  }
  /// `<w:uiPriority w:val="..."/>`
  Style& ui_priority(std::size_t v) {
    ui_priority_ = v;
    return *this;
  }
  /// `<w:semiHidden />`
  Style& semi_hidden() {
    semi_hidden_ = true;
    return *this;
  }
  /// `<w:unhideWhenUsed />`
  Style& unhide_when_used() {
    unhide_when_used_ = true;
    return *this;
  }

  /// Adds `w:default="1"` to the `<w:style>` start tag.
  Style& default_style() {
    is_default_ = true;
    return *this;
  }

  /// `<w:tcPr>` inside a table style. Only emitted for `StyleType::Table`,
  /// and always emitted (as `<w:tcPr />`) for that type, like docx-rs.
  Style& table_cell_property(const TableCellProperty& p) {
    table_cell_property_ = p;
    return *this;
  }
  /// `<w:tblPr>` inside a table style, written after `<w:tcPr>`.
  Style& table_property(const TableProperty& p) {
    table_property_ = p;
    return *this;
  }

  const std::string& style_id() const { return style_id_; }

  void build_to(xml::EventWriter& w) const;

 private:
  std::string style_id_;
  StyleType style_type_ = StyleType::Paragraph;
  bool is_default_ = false;
  std::string name_;
  RunProperty run_property_;
  ParagraphProperty paragraph_property_;
  Maybe<TableCellProperty> table_cell_property_;
  Maybe<TableProperty> table_property_;
  Maybe<std::string> based_on_;
  Maybe<std::string> next_;
  Maybe<std::string> link_;
  bool q_format_ = true;
  Maybe<std::size_t> ui_priority_;
  bool semi_hidden_ = false;
  bool unhide_when_used_ = false;
};

/// `word/styles.xml`: the whole styles part (a top-level package part).
class Styles : public BuildXML {
 public:
  /// Replaces the implicit `Normal` style that `Styles` emits when the caller
  /// never added a style with id `"Normal"`. docx-rs has no equivalent setter;
  /// left unused the output is byte-identical to the Rust crate.
  Styles& default_style(const Style& s);

  Styles& add_style(Style s) {
    styles_.push_back(std::move(s));
    return *this;
  }

  Styles& doc_defaults(const DocDefaults& d) {
    doc_defaults_ = d;
    return *this;
  }

  const std::vector<Style>& styles() const { return styles_; }

  void build_to(xml::EventWriter& w) const override;

 private:
  DocDefaults doc_defaults_;
  std::vector<Style> styles_;
  Maybe<Style> default_style_;
};

}  // namespace docx
