// Numbering part (`word/numbering.xml`): abstract definitions and the
// numbering instances that paragraphs reference.
//
// Mirrors docx-rs `src/documents/numberings.rs` and
// `src/documents/elements/{abstract_numbering,numbering,level,level_override,
// level_text,level_jc,level_restart,number_format,start,multi_level_type,
// suffix}.rs`.
//
// Asymmetry copied from docx-rs on purpose: `Numberings::build_to` writes
// `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` before
// `<w:numbering>`, while `Styles::build_to` (docx/styles.h) writes no
// declaration at all. Do not "fix" either one: byte parity with the Rust
// crate is the goal.
#pragma once

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "docx/build_xml.h"
#include "docx/escape.h"
#include "docx/optional.h"
#include "docx/paragraph.h"
#include "docx/run.h"
#include "docx/types.h"
#include "docx/xml_writer.h"

namespace docx {

/// `<w:lvl>`: one numbering level of an `<w:abstractNum>`.
///
/// docx-rs `Level::new` always writes `w:start`, `w:numFmt`, `w:lvlText` and
/// `w:lvlJc`, so the members keep the same defaults as the Rust constructor's
/// arguments (`Start` defaults to 0, a level is left justified and uses the
/// `decimal` format when the caller does not say otherwise). `w:suff` is only
/// emitted when it differs from the docx-rs default `tab`.
class Level {
 public:
  explicit Level(std::size_t ilvl) : level_(ilvl) {}
  /// Only needed so a `Maybe<Level>` (Rust `Option<Level>`) can hold one;
  /// docx-rs never builds a level without an index.
  Level() : level_(0) {}

  /// `<w:start w:val="..."/>`
  Level& start(std::uint32_t v) {
    start_ = v;
    return *this;
  }
  /// `<w:numFmt w:val="..."/>` (`decimal`, `decimalEnclosedCircle`, ...)
  Level& format(const std::string& num_fmt) {
    format_ = escape_owned(num_fmt);
    return *this;
  }
  /// `<w:lvlText w:val="..."/>` (`"%1."`, `"(%2)"`, ...)
  Level& text(const std::string& lvl_text) {
    text_ = escape_owned(lvl_text);
    return *this;
  }
  /// `<w:lvlJc w:val="..."/>`
  Level& justification(AlignmentType jc) {
    justification_ = jc;
    return *this;
  }

  Level& run_property(const RunProperty& p) {
    run_property_ = p;
    return *this;
  }
  /// `<w:pStyle w:val="..."/>`, escaped like `ParagraphStyle::new`.
  Level& paragraph_style(const std::string& style_id) {
    pstyle_ = escape_owned(style_id);
    return *this;
  }
  /// `<w:suff w:val="..."/>`; the `tab` default is not serialized.
  Level& suffix(LevelSuffixType s) {
    suffix_ = s;
    return *this;
  }
  /// `<w:lvlRestart w:val="..."/>`
  Level& level_restart(std::size_t v) {
    level_restart_ = v;
    return *this;
  }

  Level& paragraph_property(const ParagraphProperty& p) {
    paragraph_property_ = p;
    return *this;
  }

  /// Forwards to the level's paragraph property, exactly like Rust
  /// `Level::indent(left, special_indent, end, start_chars)`:
  /// `left` maps to `w:left`, `special` to `w:firstLine`/`w:hanging`,
  /// `end` to `w:right` and `start_chars` to `w:leftChars`.
  Level& indent(std::int32_t left, SpecialIndentType special = SpecialIndentType(),
                std::int32_t end = 0, std::int32_t start_chars = 0);

  void build_to(xml::EventWriter& w) const;

 private:
  std::size_t level_;
  std::uint32_t start_ = 0;
  std::string format_ = "decimal";
  std::string text_;
  AlignmentType justification_ = AlignmentType::Left;
  ParagraphProperty paragraph_property_;
  RunProperty run_property_;
  Maybe<std::string> pstyle_;
  Maybe<std::size_t> level_restart_;
  LevelSuffixType suffix_ = LevelSuffixType::Tab;
};

/// `<w:lvlOverride>`: override of one level for a single numbering instance.
///
/// Child order follows docx-rs `LevelOverride::build_to`: the replacement
/// `<w:lvl>` first, then `<w:startOverride>`.
class LevelOverride {
 public:
  explicit LevelOverride(std::size_t ilvl) : level_(ilvl) {}

  /// `<w:startOverride w:val="..."/>`
  LevelOverride& start_override(std::uint32_t v) {
    override_start_ = v;
    return *this;
  }
  /// Replaces the level definition (`<w:lvl>`).
  LevelOverride& level(const Level& l) {
    override_level_ = l;
    return *this;
  }

  void build_to(xml::EventWriter& w) const;

 private:
  std::size_t level_;
  Maybe<std::uint32_t> override_start_;
  Maybe<Level> override_level_;
};

/// `<w:abstractNum w:abstractNumId="...">`: a reusable numbering definition.
class AbstractNumbering {
 public:
  explicit AbstractNumbering(std::size_t id) : id_(id) {}

  AbstractNumbering& add_level(const Level& l) {
    levels_.push_back(l);
    return *this;
  }
  /// `<w:multiLevelType w:val="..."/>`, written before the levels.
  AbstractNumbering& multi_level_type(const std::string& v) {
    multi_level_type_ = v;
    return *this;
  }

  std::size_t id() const { return id_; }
  const std::vector<Level>& levels() const { return levels_; }

  void build_to(xml::EventWriter& w) const;

 private:
  std::size_t id_;
  std::vector<Level> levels_;
  Maybe<std::string> multi_level_type_;
};

/// `<w:num w:numId="...">`: a numbering instance pointing at an abstract one.
class Numbering {
 public:
  Numbering(std::size_t num_id, std::size_t abstract_num_id)
      : id_(num_id), abstract_num_id_(abstract_num_id) {}

  Numbering& add_level_override(const LevelOverride& o) {
    level_overrides_.push_back(o);
    return *this;
  }

  std::size_t id() const { return id_; }
  std::size_t abstract_num_id() const { return abstract_num_id_; }

  void build_to(xml::EventWriter& w) const;

 private:
  std::size_t id_;
  std::size_t abstract_num_id_;
  std::vector<LevelOverride> level_overrides_;
};

/// `word/numbering.xml`: the whole numbering part (a top-level package part).
class Numberings : public BuildXML {
 public:
  Numberings& add_abstract_numbering(const AbstractNumbering& n) {
    abstract_nums_.push_back(n);
    return *this;
  }
  Numberings& add_numbering(const Numbering& n) {
    numberings_.push_back(n);
    return *this;
  }

  const std::vector<AbstractNumbering>& abstract_nums() const {
    return abstract_nums_;
  }
  const std::vector<Numbering>& numberings() const { return numberings_; }

  void build_to(xml::EventWriter& w) const override;

 private:
  std::vector<AbstractNumbering> abstract_nums_;
  std::vector<Numbering> numberings_;
};

}  // namespace docx
