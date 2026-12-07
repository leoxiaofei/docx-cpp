// Implementation of the numbering part, ported from docx-rs
// `src/documents/numberings.rs` and
// `src/documents/elements/{abstract_numbering,numbering,level,level_override}.rs`.
#include "docx/numbering.h"

namespace docx {
namespace {

// Attribute order of docx-rs `XMLBuilder::open_numbering`.
const char kNumberingR[] =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const char kNumberingO[] = "urn:schemas-microsoft-com:office:office";
const char kNumberingV[] = "urn:schemas-microsoft-com:vml";
const char kNumberingW[] =
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/// `Level::new(ilvl, Start::new(1), NumberFormat::new(fmt), LevelText::new(text),
/// LevelJc::new("left")).indent(Some(left), Some(SpecialIndentType::Hanging(420)),
/// None, None)`: the shape every level of docx-rs `create_default_numbering`
/// has.
Level default_level(std::size_t ilvl, const char* num_fmt, const char* lvl_text,
                    std::int32_t left) {
  Level lvl(ilvl);
  lvl.start(1).format(num_fmt).text(lvl_text).justification(AlignmentType::Left);
  lvl.indent(left, SpecialIndentType{SpecialIndentType::Kind::Hanging, 420});
  return lvl;
}

/// `create_default_numbering()` from docx-rs `numberings.rs`: the built-in
/// abstract numbering that is emitted whenever the caller did not supply one
/// with id 1.
AbstractNumbering create_default_numbering() {
  AbstractNumbering n(1);
  n.add_level(default_level(0, "decimal", "%1.", 420));
  n.add_level(default_level(1, "decimal", "(%2)", 840));
  n.add_level(default_level(2, "decimalEnclosedCircle", "%3", 1260));
  n.add_level(default_level(3, "decimal", "%4.", 1680));
  n.add_level(default_level(4, "decimal", "(%5)", 2100));
  n.add_level(default_level(5, "decimalEnclosedCircle", "%6", 2520));
  n.add_level(default_level(6, "decimal", "%7.", 2940));
  n.add_level(default_level(7, "decimal", "(%8)", 3360));
  n.add_level(default_level(8, "decimalEnclosedCircle", "%9", 3780));
  return n;
}

}  // namespace

Level& Level::indent(std::int32_t left, SpecialIndentType special, std::int32_t end,
                     std::int32_t start_chars) {
  // docx-rs `Level::indent` only forwards to the level's paragraph property.
  paragraph_property_.indent(Indent(left, special, end, start_chars));
  return *this;
}

void Level::build_to(xml::EventWriter& w) const {
  w.start("w:lvl");
  w.attr_uint("w:ilvl", static_cast<unsigned long long>(level_));

  // Child order of docx-rs `Level::build_to`.
  w.start("w:start");
  w.attr_uint("w:val", static_cast<unsigned long long>(start_));
  w.end();
  w.start("w:numFmt").attr("w:val", format_).end();
  w.start("w:lvlText").attr("w:val", text_).end();
  w.start("w:lvlJc").attr("w:val", to_string(justification_)).end();
  paragraph_property_.build_to(w);
  run_property_.build_to(w);
  if (pstyle_.has()) {
    w.start("w:pStyle").attr("w:val", pstyle_.get()).end();
  }
  if (level_restart_.has()) {
    w.start("w:lvlRestart");
    w.attr_uint("w:val", static_cast<unsigned long long>(level_restart_.get()));
    w.end();
  }
  // docx-rs also writes `<w:isLgl />` here; it is not part of the C++ Level
  // contract.
  // `w:suff` is only serialized when it differs from the default `tab`.
  if (suffix_ != LevelSuffixType::Tab) {
    w.start("w:suff").attr("w:val", to_string(suffix_)).end();
  }
  w.end();
}

void LevelOverride::build_to(xml::EventWriter& w) const {
  w.start("w:lvlOverride");
  w.attr_uint("w:ilvl", static_cast<unsigned long long>(level_));
  // docx-rs order: the replacement `<w:lvl>` first, then `<w:startOverride>`.
  if (override_level_.has()) {
    override_level_.get().build_to(w);
  }
  if (override_start_.has()) {
    w.start("w:startOverride");
    w.attr_uint("w:val", static_cast<unsigned long long>(override_start_.get()));
    w.end();
  }
  w.end();
}

void AbstractNumbering::build_to(xml::EventWriter& w) const {
  w.start("w:abstractNum");
  w.attr_uint("w:abstractNumId", static_cast<unsigned long long>(id_));
  // `<w:multiLevelType>` is written before the levels, as in docx-rs.
  if (multi_level_type_.has()) {
    w.start("w:multiLevelType").attr("w:val", multi_level_type_.get()).end();
  }
  for (std::size_t i = 0; i < levels_.size(); ++i) {
    levels_[i].build_to(w);
  }
  w.end();
}

void Numbering::build_to(xml::EventWriter& w) const {
  w.start("w:num");
  w.attr_uint("w:numId", static_cast<unsigned long long>(id_));
  w.start("w:abstractNumId");
  w.attr_uint("w:val", static_cast<unsigned long long>(abstract_num_id_));
  w.end();
  for (std::size_t i = 0; i < level_overrides_.size(); ++i) {
    level_overrides_[i].build_to(w);
  }
  w.end();
}

void Numberings::build_to(xml::EventWriter& w) const {
  // Unlike `<w:styles>`, docx-rs really does declare the XML version here
  // (`declaration(Some(true))` in `numberings.rs`). See docx/numbering.h.
  w.declaration(true);

  w.start("w:numbering");
  w.attr("xmlns:r", kNumberingR);
  w.attr("xmlns:o", kNumberingO);
  w.attr("xmlns:v", kNumberingV);
  w.attr("xmlns:w", kNumberingW);

  // docx-rs emits a built-in abstract numbering (id 1) and a built-in
  // numbering instance (id 1) unless the caller provided ones with those ids.
  bool has_abstract_1 = false;
  for (std::size_t i = 0; i < abstract_nums_.size(); ++i) {
    if (abstract_nums_[i].id() == 1) {
      has_abstract_1 = true;
      break;
    }
  }
  if (!has_abstract_1) {
    create_default_numbering().build_to(w);
  }
  for (std::size_t i = 0; i < abstract_nums_.size(); ++i) {
    abstract_nums_[i].build_to(w);
  }

  bool has_numbering_1 = false;
  for (std::size_t i = 0; i < numberings_.size(); ++i) {
    if (numberings_[i].id() == 1) {
      has_numbering_1 = true;
      break;
    }
  }
  if (!has_numbering_1) {
    Numbering(1, 1).build_to(w);
  }
  for (std::size_t i = 0; i < numberings_.size(); ++i) {
    numberings_[i].build_to(w);
  }

  w.end();
}

}  // namespace docx
