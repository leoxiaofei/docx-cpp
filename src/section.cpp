#include "docx/section_property.h"

namespace docx {

SectionProperty& SectionProperty::header_reference(HeaderFooterType type,
                                                   const std::string& rel_id) {
  switch (type) {
    case HeaderFooterType::Default:
      header_default_ = rel_id;
      break;
    case HeaderFooterType::First:
      header_first_ = rel_id;
      break;
    case HeaderFooterType::Even:
      header_even_ = rel_id;
      break;
  }
  return *this;
}

SectionProperty& SectionProperty::footer_reference(HeaderFooterType type,
                                                   const std::string& rel_id) {
  switch (type) {
    case HeaderFooterType::Default:
      footer_default_ = rel_id;
      break;
    case HeaderFooterType::First:
      footer_first_ = rel_id;
      break;
    case HeaderFooterType::Even:
      footer_even_ = rel_id;
      break;
  }
  return *this;
}

namespace {

void write_reference(xml::EventWriter& w, const char* element, HeaderFooterType type,
                     const Maybe<std::string>& rel_id) {
  if (!rel_id.has()) {
    return;
  }
  w.start(element).attr("w:type", to_string(type)).attr("r:id", rel_id.get()).end();
}

}  // namespace

void SectionProperty::build_to(xml::EventWriter& w) const {
  w.start("w:sectPr");

  // <w:pgSz>
  w.start("w:pgSz");
  w.attr_uint("w:w", page_size_.w);
  w.attr_uint("w:h", page_size_.h);
  if (page_size_.orient.has()) {
    w.attr("w:orient", to_string(page_size_.orient.get()));
  }
  w.end();

  // <w:pgMar> — attribute order: top, right, bottom, left, header, footer, gutter
  w.start("w:pgMar");
  w.attr_int("w:top", page_margin_.top);
  w.attr_int("w:right", page_margin_.right);
  w.attr_int("w:bottom", page_margin_.bottom);
  w.attr_int("w:left", page_margin_.left);
  w.attr_int("w:header", page_margin_.header);
  w.attr_int("w:footer", page_margin_.footer);
  w.attr_int("w:gutter", page_margin_.gutter);
  w.end();

  // <w:cols>
  w.start("w:cols").attr_uint("w:space", space_).attr_uint("w:num", columns_).end();

  if (doc_grid_.has()) {
    w.start("w:docGrid");
    w.attr("w:type", to_string(doc_grid_->type));
    w.attr_int("w:linePitch", doc_grid_->line_pitch);
    w.end();
  }

  write_reference(w, "w:headerReference", HeaderFooterType::Default, header_default_);
  write_reference(w, "w:headerReference", HeaderFooterType::First, header_first_);
  write_reference(w, "w:headerReference", HeaderFooterType::Even, header_even_);
  write_reference(w, "w:footerReference", HeaderFooterType::Default, footer_default_);
  write_reference(w, "w:footerReference", HeaderFooterType::First, footer_first_);
  write_reference(w, "w:footerReference", HeaderFooterType::Even, footer_even_);

  if (text_direction_.has() && text_direction_.get() != TextDirectionType::Lr) {
    w.start("w:textDirection").attr("w:val", to_string(text_direction_.get())).end();
  }
  if (section_type_.has()) {
    w.start("w:type").attr("w:val", to_string(section_type_.get())).end();
  }
  if (title_pg_) {
    w.start("w:titlePg").end();
  }
  w.end();
}

}  // namespace docx
