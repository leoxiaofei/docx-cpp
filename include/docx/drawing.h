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

/// A picture reference: the image bytes plus the geometry Word needs.
///
/// `id` is the relationship id (`rId5`-style) that links `document.xml` to the
/// media part; `Docx` assigns it when the package is built.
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

  void build_to(xml::EventWriter& w) const;

 private:
  std::string id_;
  std::string data_;
  std::string name_;
  std::string description_;
  std::uint32_t w_emu_ = 0;
  std::uint32_t h_emu_ = 0;
  Maybe<std::int32_t> rotation_;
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
