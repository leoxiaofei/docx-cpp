// Inline pictures and the `<w:drawing>` element that carries them.
//
// Mirrors docx-rs `src/documents/elements/{drawing,pic,a_graphic,
// a_graphic_data,wp_inline,wp_extent}.rs`, limited to the inline (not floating)
// case, which is what `Run::add_image` produces.
#pragma once

#include <cstdint>
#include <string>

#include "docx/build_xml.h"
#include "docx/optional.h"

namespace docx {

/// Where a floating picture is positioned relative to.
enum class RelativeFrom {
  Margin,
  Page,
  Column,
  Paragraph,
  Character,
  Line,
  Text,
  TopMargin,
  BottomMargin,
  InsideMargin,
  OutsideMargin,
};

inline const char* to_string(RelativeFrom v) {
  switch (v) {
    case RelativeFrom::Margin: return "margin";
    case RelativeFrom::Page: return "page";
    case RelativeFrom::Column: return "column";
    case RelativeFrom::Paragraph: return "paragraph";
    case RelativeFrom::Character: return "character";
    case RelativeFrom::Line: return "line";
    case RelativeFrom::Text: return "text";
    case RelativeFrom::TopMargin: return "topMargin";
    case RelativeFrom::BottomMargin: return "bottomMargin";
    case RelativeFrom::InsideMargin: return "insideMargin";
    case RelativeFrom::OutsideMargin: return "outsideMargin";
  }
  return "column";
}

/// How text flows around a floating picture.
enum class WrapType { None, Square, Tight, Through, TopAndBottom };

inline const char* to_string(WrapType v) {
  switch (v) {
    case WrapType::None: return "none";
    case WrapType::Square: return "square";
    case WrapType::Tight: return "tight";
    case WrapType::Through: return "through";
    case WrapType::TopAndBottom: return "topAndBottom";
  }
  return "none";
}

/// One axis of a floating picture's position: `relativeFrom` plus either an
/// absolute offset in EMU (`wp:posOffset`) or an alignment (`wp:align`).
struct AnchorPosition {
  RelativeFrom relative_from = RelativeFrom::Column;
  std::int64_t offset = 0;
  Maybe<std::string> align;
};

/// `<wp:anchor>` — a floating picture.
///
/// docx-rs models only part of this; the fields here are the ones real documents
/// carry, kept so a floating image survives a save with its position, its wrap
/// mode and its alternative text intact.
struct AnchorInfo {
  std::int32_t dist_t = 0;
  std::int32_t dist_b = 0;
  std::int32_t dist_l = 0;
  std::int32_t dist_r = 0;
  bool simple_pos = false;
  std::uint32_t relative_height = 0;
  bool behind_doc = false;
  bool locked = false;
  bool layout_in_cell = true;
  bool allow_overlap = true;
  AnchorPosition horizontal;
  AnchorPosition vertical;
  WrapType wrap = WrapType::None;
  Maybe<std::string> wrap_text;  // e.g. "bothSides", "largest"
  std::string doc_pr_id = "1";
  std::string doc_pr_name = "Figure";
  Maybe<std::string> doc_pr_description;
  Maybe<std::string> anchor_id;  // wp14:anchorId
  Maybe<std::string> edit_id;    // wp14:editId
};

/// A picture reference: the image bytes plus the geometry Word needs.
///
/// `id` is the relationship id that links `document.xml` to the media part.
/// Callers must supply an id unique within the part; the reader preserves the
/// original id when round-tripping a package.
class Pic {
 public:
  /// `data` holds the encoded image (PNG today, matching docx-rs's media
  /// handling); `w_emu`/`h_emu` are the display size in EMU.
  Pic(std::string id, std::string data);

  Pic& size(std::uint32_t w_emu, std::uint32_t h_emu) {
    w_emu_ = w_emu;
    h_emu_ = h_emu;
    return *this;
  }
  Pic& name(std::string value) {
    name_ = std::move(value);
    return *this;
  }
  Pic& description(std::string value) {
    description_ = std::move(value);
    return *this;
  }
  /// Rotation in 1/60000 of a degree.
  Pic& rotation(std::int32_t value) {
    rotation_ = value;
    return *this;
  }

  const std::string& id() const { return id_; }
  const std::string& data() const { return data_; }
  const std::string& name() const { return name_; }
  const std::string& description() const { return description_; }
  std::uint32_t width() const { return w_emu_; }
  std::uint32_t height() const { return h_emu_; }
  Maybe<std::int32_t> rotation() const { return rotation_; }

  /// Makes this a floating picture: the drawing is written as `<wp:anchor>`
  /// instead of `<wp:inline>`.
  Pic& anchor(const AnchorInfo& info) {
    anchor_ = info;
    return *this;
  }
  const Maybe<AnchorInfo>& anchor() const { return anchor_; }

  void build_to(xml::EventWriter& w) const;

 private:
  std::string id_;
  std::string data_;
  std::string name_;
  std::string description_;
  std::uint32_t w_emu_ = 0;
  std::uint32_t h_emu_ = 0;
  Maybe<std::int32_t> rotation_;
  Maybe<AnchorInfo> anchor_;
};

/// `<w:drawing>` wrapping one inline picture.
class Drawing : public BuildXML {
 public:
  explicit Drawing(const Pic& pic) : pic_(pic) {}

  const Pic& pic() const { return pic_; }

  void build_to(xml::EventWriter& w) const override;

 private:
  Pic pic_;
};

}  // namespace docx
