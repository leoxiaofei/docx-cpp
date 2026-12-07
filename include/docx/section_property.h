// `<w:sectPr>` and the page geometry it carries.
//
// Mirrors docx-rs `src/documents/elements/{section_property,page_size,
// page_margin,header_reference,footer_reference,doc_grid}.rs`.
#pragma once

#include <cstdint>
#include <string>

#include "docx/build_xml.h"
#include "docx/optional.h"
#include "docx/types.h"

namespace docx {

/// `w:type` of a header/footer reference: default, first, even.
enum class HeaderFooterType { Default, First, Even };

inline const char* to_string(HeaderFooterType v) {
  switch (v) {
    case HeaderFooterType::Default: return "default";
    case HeaderFooterType::First: return "first";
    case HeaderFooterType::Even: return "even";
  }
  return "default";
}

/// `<w:pgSz w:w="11906" w:h="16838" [w:orient="landscape"] />`
struct PageSize {
  PageSize() = default;
  PageSize(std::uint32_t w_, std::uint32_t h_) : w(w_), h(h_) {}

  PageSize& orientation(PageOrientationType o) {
    orient = o;
    return *this;
  }

  std::uint32_t w = 11906;  // A4 width in twips
  std::uint32_t h = 16838;
  Maybe<PageOrientationType> orient;
};

/// `<w:docGrid w:type="…" w:linePitch="…" />`
struct DocGrid {
  DocGridType type = DocGridType::Default;
  std::int32_t line_pitch = 360;
};

/// `<w:sectPr>` — page setup plus header/footer wiring for one section.
class SectionProperty {
 public:
  SectionProperty() = default;

  SectionProperty& page_size(const PageSize& s) {
    page_size_ = s;
    return *this;
  }
  SectionProperty& page_margin(const PageMargin& m) {
    page_margin_ = m;
    return *this;
  }
  SectionProperty& section_type(SectionType t) {
    section_type_ = t;
    return *this;
  }
  SectionProperty& title_pg() {
    title_pg_ = true;
    return *this;
  }
  SectionProperty& doc_grid(const DocGrid& g) {
    doc_grid_ = g;
    return *this;
  }
  SectionProperty& columns(std::uint32_t space, std::uint32_t num) {
    space_ = space;
    columns_ = num;
    return *this;
  }
  SectionProperty& text_direction(TextDirectionType d) {
    text_direction_ = d;
    return *this;
  }

  SectionProperty& header_reference(HeaderFooterType type, const std::string& rel_id);
  SectionProperty& footer_reference(HeaderFooterType type, const std::string& rel_id);

  const PageSize& page_size() const { return page_size_; }
  const PageMargin& page_margin() const { return page_margin_; }

  void build_to(xml::EventWriter& w) const;

 private:
  PageSize page_size_;
  PageMargin page_margin_;
  Maybe<DocGrid> doc_grid_;

  // At most one reference of each flavour, like docx-rs.
  Maybe<std::string> header_default_, header_first_, header_even_;
  Maybe<std::string> footer_default_, footer_first_, footer_even_;

  std::uint32_t space_ = 425;
  std::uint32_t columns_ = 1;
  Maybe<TextDirectionType> text_direction_;
  Maybe<SectionType> section_type_;
  bool title_pg_ = false;
};

}  // namespace docx
