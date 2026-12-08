#include "docx/package_parts.h"

#include <utility>

#include "docx/escape.h"

namespace docx {
namespace {

constexpr const char* kWordprocessingNs =
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
constexpr const char* kWord2010Ns =
    "http://schemas.microsoft.com/office/word/2010/wordml";
constexpr const char* kWord2012Ns =
    "http://schemas.microsoft.com/office/word/2012/wordml";
constexpr const char* kCompatUri = "http://schemas.microsoft.com/office/word";

/// The fixed `<w:compatSetting>` tail of docx-rs `Settings::build_to`.
struct CompatSetting {
  const char* name;
  const char* value;
};

const CompatSetting kCompatSettings[] = {
    {"compatibilityMode", "15"},
    {"overrideTableStyleFontSizeAndJustification", "1"},
    {"enableOpenTypeFeatures", "1"},
    {"doNotFlipMirrorIndents", "1"},
    {"differentiateMultirowTableHeaders", "1"},
    {"useWord2013TrackBottomHyphenation", "0"},
};

}  // namespace

Settings& Settings::default_tab_stop(std::uint32_t value) {
  default_tab_stop_ = value;
  return *this;
}

Settings& Settings::doc_id(std::string id) {
  doc_id_ = std::move(id);
  return *this;
}

Settings& Settings::add_doc_var(std::string name, std::string value) {
  doc_vars_.emplace_back(std::move(name), std::move(value));
  return *this;
}

Settings& Settings::even_and_odd_headers() {
  even_and_odd_headers_ = true;
  return *this;
}

Settings& Settings::adjust_line_height_in_table() {
  adjust_line_height_in_table_ = true;
  return *this;
}

Settings& Settings::footnote_ids(std::vector<int> ids) {
  footnote_ids_ = std::move(ids);
  has_footnote_pr_ = true;
  return *this;
}

Settings& Settings::endnote_ids(std::vector<int> ids) {
  endnote_ids_ = std::move(ids);
  has_endnote_pr_ = true;
  return *this;
}
Settings& Settings::character_spacing_control(CharacterSpacingValues value) {
  character_spacing_control_ = value;
  return *this;
}

void Settings::build_to(xml::EventWriter& writer) const {
  // `XMLBuilder::declaration(Some(true))` - settings.xml is standalone.
  writer.declaration(true);

  writer.start("w:settings");
  writer.attr("xmlns:w", kWordprocessingNs);
  writer.attr("xmlns:w14", kWord2010Ns);
  writer.attr("xmlns:w15", kWord2012Ns);

  writer.start("w:defaultTabStop").attr_uint("w:val", default_tab_stop_).end();
  // docx-rs has no setter for the zoom level; it is always `<w:zoom
  // w:percent="100" />` (`Zoom::new(100)`).
  writer.start("w:zoom").attr_uint("w:percent", 100).end();

  writer.start("w:compat");
  writer.start("w:spaceForUL").end();
  writer.start("w:balanceSingleByteDoubleByteWidth").end();
  writer.start("w:doNotLeaveBackslashAlone").end();
  writer.start("w:ulTrailSpace").end();
  writer.start("w:doNotExpandShiftReturn").end();
  if (character_spacing_control_.has()) {
    writer.start("w:characterSpacingControl")
        .attr("w:val", to_string(character_spacing_control_.get()))
        .end();
  }
  if (adjust_line_height_in_table_) {
    writer.start("w:adjustLineHeightInTable").end();
  }
  writer.start("w:useFELayout").end();
  for (const CompatSetting& setting : kCompatSettings) {
    writer.start("w:compatSetting");
    writer.attr("w:name", setting.name);
    writer.attr("w:uri", kCompatUri);
    writer.attr("w:val", setting.value);
    writer.end();
  }
  writer.end();

  if (doc_id_.has()) {
    // docx-rs `DocId::build_to`: the id is wrapped in literal braces.
    std::string value;
    value.reserve(doc_id_.get().size() + 2);
    value.push_back('{');
    value += escape_owned(doc_id_.get());
    value.push_back('}');
    writer.start("w15:docId").attr("w15:val", value).end();
  }

  if (!doc_vars_.empty()) {
    writer.start("w:docVars");
    for (const std::pair<std::string, std::string>& doc_var : doc_vars_) {
      writer.start("w:docVar");
      // docVar values are arbitrary user data and are written into an attribute,
      // so they have to be escaped; a value holding `"` or `&` would otherwise
      // produce a settings part that no XML parser accepts.
      writer.attr("w:name", escape_owned(doc_var.first));
      writer.attr("w:val", escape_owned(doc_var.second));
      writer.end();
    }
    writer.end();
  }

  if (even_and_odd_headers_) {
    writer.start("w:evenAndOddHeaders").end();
  }

  // Footnote/endnote separator ids. docx-rs does not emit these; they are
  // carried so a re-written document keeps the numbering a reader relies on.
  if (has_footnote_pr_) {
    writer.start("w:footnotePr");
    for (std::size_t i = 0; i < footnote_ids_.size(); ++i) {
      writer.start("w:footnote").attr_int("w:id", footnote_ids_[i]).end();
    }
    writer.end();
  }
  if (has_endnote_pr_) {
    writer.start("w:endnotePr");
    for (std::size_t i = 0; i < endnote_ids_.size(); ++i) {
      writer.start("w:endnote").attr_int("w:id", endnote_ids_[i]).end();
    }
    writer.end();
  }

  writer.end();
}

}  // namespace docx
