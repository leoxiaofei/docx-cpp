#include "docx/document.h"

#include "docx/escape.h"

namespace docx {
namespace {

// Namespace sets, copied verbatim from docx-rs xml_builder/{document,header,footer}.rs
// so the produced parts are interchangeable with the Rust crate's.
const char* const kWordNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const char* const kRelNs =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

// The namespaces that follow the leading two, identical for every part.
void write_common_namespaces(xml::EventWriter& w) {
  w.attr("xmlns:v", "urn:schemas-microsoft-com:vml");
  w.attr("xmlns:w", kWordNs);
  w.attr("xmlns:w10", "urn:schemas-microsoft-com:office:word");
  w.attr("xmlns:wp",
         "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing");
  w.attr("xmlns:wps",
         "http://schemas.microsoft.com/office/word/2010/wordprocessingShape");
  w.attr("xmlns:wpg",
         "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup");
  w.attr("xmlns:mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
  w.attr("xmlns:wp14",
         "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing");
  w.attr("xmlns:w14", "http://schemas.microsoft.com/office/word/2010/wordml");
  w.attr("xmlns:w15", "http://schemas.microsoft.com/office/word/2012/wordml");
  w.attr("mc:Ignorable", "w14 wp14");
}

// docx-rs writes a different namespace order for the document part than for
// the header/footer parts, and both are reproduced here verbatim.
void write_document_root(xml::EventWriter& w) {
  w.start("w:document");
  w.attr("xmlns:o", "urn:schemas-microsoft-com:office:office");
  w.attr("xmlns:r", kRelNs);
  write_common_namespaces(w);
}

void write_header_footer_root(xml::EventWriter& w, const char* element) {
  w.start(element);
  w.attr("xmlns:r", kRelNs);
  w.attr("xmlns:o", "urn:schemas-microsoft-com:office:office");
  write_common_namespaces(w);
}

}  // namespace

const Paragraph& DocumentChild::paragraph() const {
  static const Paragraph kEmpty;
  return paragraph_ ? *paragraph_ : kEmpty;
}

DocumentChild DocumentChild::of(const StructuredDataTag& sdt) {
  DocumentChild child(Kind::Sdt);
  child.sdt_ = std::make_shared<const StructuredDataTag>(sdt);
  return child;
}

const Table& DocumentChild::table() const {
  static const Table kEmpty;
  return table_ ? *table_ : kEmpty;
}

const Table& HeaderChild::table() const {
  static const Table kEmpty;
  return table_ ? *table_ : kEmpty;
}

const StructuredDataTag& DocumentChild::sdt() const {
  static const StructuredDataTag kEmpty;
  return sdt_ ? *sdt_ : kEmpty;
}

void SdtProperties::build_to(xml::EventWriter& w) const {
  // Schema order: alias, tag, id, lock.
  if (alias_.has()) {
    w.start("w:alias").attr("w:val", escape_owned(alias_.get())).end();
  }
  if (tag_.has()) {
    w.start("w:tag").attr("w:val", escape_owned(tag_.get())).end();
  }
  if (id_.has()) {
    w.start("w:id").attr_int("w:val", id_.get()).end();
  }
  if (lock_.has()) {
    w.start("w:lock").attr("w:val", to_string(lock_.get())).end();
  }
}

void StructuredDataTag::build_to(xml::EventWriter& w) const {
  w.start("w:sdt");
  w.start("w:sdtPr");
  properties_.build_to(w);
  w.end();
  w.start("w:sdtContent");
  for (std::size_t i = 0; i < children_.size(); ++i) {
    children_[i].build_to(w);
  }
  w.end();
  w.end();
}

void DocumentChild::build_to(xml::EventWriter& w) const {
  switch (kind_) {
    case Kind::Paragraph:
      paragraph().build_to(w);
      break;
    case Kind::Table:
      if (table_) {
        table_->build_to(w);
      }
      break;
    case Kind::Sdt:
      if (sdt_) {
        sdt_->build_to(w);
      }
      break;
    case Kind::BookmarkStart:
      BookmarkStart(bookmark_id_, bookmark_name_).build_to(w);
      break;
    case Kind::BookmarkEnd:
      BookmarkEnd(bookmark_id_).build_to(w);
      break;
  }
}

void Document::build_to(xml::EventWriter& w) const {
  w.assign_para_ids();
  w.declaration(true);
  write_document_root(w);
  w.start("w:body");
  for (std::size_t i = 0; i < children_.size(); ++i) {
    children_[i].build_to(w);
  }
  section_property_.build_to(w);
  w.end();  // </w:body>
  w.end();  // </w:document>
}

void HeaderChild::build_to(xml::EventWriter& w) const {
  switch (kind_) {
    case Kind::Paragraph:
      paragraph_.build_to(w);
      break;
    case Kind::Table:
      if (table_) {
        table_->build_to(w);
      }
      break;
  }
}

void Header::build_to(xml::EventWriter& w) const {
  w.assign_para_ids();
  w.declaration(true);
  write_header_footer_root(w, "w:hdr");
  for (std::size_t i = 0; i < children_.size(); ++i) {
    children_[i].build_to(w);
  }
  w.end();
}

void Footer::build_to(xml::EventWriter& w) const {
  w.assign_para_ids();
  w.declaration(true);
  write_header_footer_root(w, "w:ftr");
  for (std::size_t i = 0; i < children_.size(); ++i) {
    children_[i].build_to(w);
  }
  w.end();
}

}  // namespace docx
