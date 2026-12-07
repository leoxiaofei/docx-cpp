#include "docx/docx.h"

#include <algorithm>

#include "docx/build_xml.h"

namespace docx {
namespace {

const char* const kRelTypeBase =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const char* const kPackageRelBase =
    "http://schemas.openxmlformats.org/package/2006/relationships/";

const char* const kContentTypeMain =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
const char* const kContentTypeStyles =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";
const char* const kContentTypeSettings =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";
const char* const kContentTypeNumbering =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
const char* const kContentTypeFontTable =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml";
const char* const kContentTypeHeader =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
const char* const kContentTypeFooter =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";
const char* const kContentTypeCore =
    "application/vnd.openxmlformats-package.core-properties+xml";
const char* const kContentTypeApp =
    "application/vnd.openxmlformats-officedocument.extended-properties+xml";
const char* const kContentTypeCustom =
    "application/vnd.openxmlformats-officedocument.custom-properties+xml";

std::string number_suffix(std::size_t index) { return std::to_string(index + 1); }

/// `<w:fonts … />` — docx-rs writes an empty font table unless fonts are added.
std::string build_font_table() {
  std::string out;
  xml::EventWriter w(512);
  w.declaration(true);
  w.start("w:fonts");
  w.attr("xmlns:r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
  w.attr("xmlns:w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
  w.end();
  return w.into_inner();
}

}  // namespace

// ---------------------------------------------------------------------------
// XMLDocx
// ---------------------------------------------------------------------------
void XMLDocx::pack_to(ZipWriter& zip) const {
  zip.add_dir("word/");
  zip.add_dir("word/_rels");
  zip.add_dir("_rels/");
  zip.add_dir("docProps/");

  zip.add_file("[Content_Types].xml", content_type);
  zip.add_file("_rels/.rels", rels);
  zip.add_file("docProps/app.xml", app);
  zip.add_file("docProps/core.xml", core);
  zip.add_file("docProps/custom.xml", custom);
  zip.add_file("word/_rels/document.xml.rels", document_rels);
  zip.add_file("word/document.xml", document);
  zip.add_file("word/styles.xml", styles);
  zip.add_file("word/settings.xml", settings);
  zip.add_file("word/fontTable.xml", font_table);
  zip.add_file("word/numbering.xml", numberings);

  for (std::size_t i = 0; i < headers.size(); ++i) {
    zip.add_file("word/header" + number_suffix(i) + ".xml", headers[i]);
  }
  for (std::size_t i = 0; i < footers.size(); ++i) {
    zip.add_file("word/footer" + number_suffix(i) + ".xml", footers[i]);
  }
}

void XMLDocx::pack(const std::string& path) const {
  ZipWriter zip = ZipWriter::create_file(path);
  pack_to(zip);
  zip.finish();
}

std::string XMLDocx::pack_to_string() const {
  ZipWriter zip = ZipWriter::create_memory();
  pack_to(zip);
  zip.finish();
  return zip.take_buffer();
}

// ---------------------------------------------------------------------------
// Docx
// ---------------------------------------------------------------------------
Docx::Docx() {
  core_props_.created = "2021-01-01T00:00:00Z";
  core_props_.updated = "2021-01-01T00:00:00Z";
  core_props_.creator = "docx-cpp";
  core_props_.last_modified_by = "docx-cpp";
  core_props_.revision = "1";
  doc_id_ = "12345678";
}

Docx& Docx::header(const Header& h) {
  headers_.push_back(h);
  header_types_.push_back(HeaderFooterType::Default);
  return *this;
}

Docx& Docx::first_header(const Header& h) {
  headers_.push_back(h);
  header_types_.push_back(HeaderFooterType::First);
  return *this;
}

Docx& Docx::even_header(const Header& h) {
  headers_.push_back(h);
  header_types_.push_back(HeaderFooterType::Even);
  return *this;
}

Docx& Docx::footer(const Footer& f) {
  footers_.push_back(f);
  footer_types_.push_back(HeaderFooterType::Default);
  return *this;
}

Docx& Docx::first_footer(const Footer& f) {
  footers_.push_back(f);
  footer_types_.push_back(HeaderFooterType::First);
  return *this;
}

Docx& Docx::even_footer(const Footer& f) {
  footers_.push_back(f);
  footer_types_.push_back(HeaderFooterType::Even);
  return *this;
}

Docx& Docx::page_size(std::uint32_t w, std::uint32_t h) {
  SectionProperty& sp = document_.section_property();
  sp.page_size(PageSize(w, h));
  return *this;
}

Docx& Docx::page_margin(const PageMargin& m) {
  document_.section_property().page_margin(m);
  return *this;
}

Docx& Docx::page_orient(PageOrientationType o) {
  PageSize size = document_.section_property().page_size();
  size.orientation(o);
  document_.section_property().page_size(size);
  return *this;
}

Docx& Docx::title_pg() {
  document_.section_property().title_pg();
  return *this;
}

Docx& Docx::created_at(const std::string& date) {
  core_props_.created = date;
  return *this;
}

Docx& Docx::updated_at(const std::string& date) {
  core_props_.updated = date;
  return *this;
}

Docx& Docx::title(const std::string& value) {
  core_props_.title = value;
  return *this;
}

Docx& Docx::creator(const std::string& value) {
  core_props_.creator = value;
  return *this;
}

Docx& Docx::custom_property(const std::string& name, const std::string& value) {
  custom_props_.add_property(name, value);
  return *this;
}

Docx& Docx::doc_id(const std::string& id) {
  doc_id_ = id;
  return *this;
}

XMLDocx Docx::build() {
  XMLDocx out;

  // --- relationships inside word/ -----------------------------------------
  DocumentRels document_rels;
  std::uint32_t next_rel = 1;
  const std::uint32_t styles_rel = next_rel++;
  const std::uint32_t settings_rel = next_rel++;
  const std::uint32_t numbering_rel = next_rel++;
  const std::uint32_t font_table_rel = next_rel++;

  document_rels.add_relationship(
      Relationship("rId" + std::to_string(styles_rel), std::string(kRelTypeBase) + "styles",
                   "styles.xml"));
  document_rels.add_relationship(
      Relationship("rId" + std::to_string(settings_rel), std::string(kRelTypeBase) + "settings",
                   "settings.xml"));
  document_rels.add_relationship(
      Relationship("rId" + std::to_string(numbering_rel), std::string(kRelTypeBase) + "numbering",
                   "numbering.xml"));
  document_rels.add_relationship(
      Relationship("rId" + std::to_string(font_table_rel), std::string(kRelTypeBase) + "fontTable",
                   "fontTable.xml"));

  // Header/footer parts get their ids from the section property.
  SectionProperty& section = document_.section_property();
  for (std::size_t i = 0; i < headers_.size(); ++i) {
    const std::string rel_id = "rId" + std::to_string(next_rel++);
    document_rels.add_relationship(
        Relationship(rel_id, std::string(kRelTypeBase) + "header",
                     "header" + number_suffix(i) + ".xml"));
    section.header_reference(header_types_[i], rel_id);
  }
  for (std::size_t i = 0; i < footers_.size(); ++i) {
    const std::string rel_id = "rId" + std::to_string(next_rel++);
    document_rels.add_relationship(
        Relationship(rel_id, std::string(kRelTypeBase) + "footer",
                     "footer" + number_suffix(i) + ".xml"));
    section.footer_reference(footer_types_[i], rel_id);
  }

  // --- package rels --------------------------------------------------------
  Rels package_rels;
  package_rels.add_relationship(Relationship(
      "rId1", std::string(kRelTypeBase) + "officeDocument", "word/document.xml"));
  package_rels.add_relationship(Relationship(
      "rId2", std::string(kPackageRelBase) + "metadata/core-properties",
      "docProps/core.xml"));
  package_rels.add_relationship(Relationship(
      "rId3", std::string(kRelTypeBase) + "extended-properties", "docProps/app.xml"));
  package_rels.add_relationship(Relationship(
      "rId4", std::string(kRelTypeBase) + "custom-properties", "docProps/custom.xml"));

  // --- content types -------------------------------------------------------
  ContentTypes content_types;
  content_types.add_default("rels",
                            "application/vnd.openxmlformats-package.relationships+xml");
  content_types.add_default("xml", "application/xml");
  content_types.add_override("/word/document.xml", kContentTypeMain);
  content_types.add_override("/word/styles.xml", kContentTypeStyles);
  content_types.add_override("/word/settings.xml", kContentTypeSettings);
  content_types.add_override("/word/numbering.xml", kContentTypeNumbering);
  content_types.add_override("/word/fontTable.xml", kContentTypeFontTable);
  content_types.add_override("/docProps/core.xml", kContentTypeCore);
  content_types.add_override("/docProps/app.xml", kContentTypeApp);
  content_types.add_override("/docProps/custom.xml", kContentTypeCustom);
  for (std::size_t i = 0; i < headers_.size(); ++i) {
    content_types.add_override("/word/header" + number_suffix(i) + ".xml", kContentTypeHeader);
  }
  for (std::size_t i = 0; i < footers_.size(); ++i) {
    content_types.add_override("/word/footer" + number_suffix(i) + ".xml", kContentTypeFooter);
  }

  // --- parts ---------------------------------------------------------------
  out.document = document_.build();
  out.styles = styles_.build();
  out.settings = settings_.build();
  out.numberings = numberings_.build();
  out.font_table = build_font_table();
  out.content_type = content_types.build();
  out.rels = package_rels.build();
  out.document_rels = document_rels.build();
  out.core = DocPropsCore(core_props_).build();
  out.app = DocPropsApp().build();
  out.custom = custom_props_.build();

  out.headers.reserve(headers_.size());
  for (std::size_t i = 0; i < headers_.size(); ++i) {
    out.headers.push_back(headers_[i].build());
  }
  out.footers.reserve(footers_.size());
  for (std::size_t i = 0; i < footers_.size(); ++i) {
    out.footers.push_back(footers_[i].build());
  }
  return out;
}

void Docx::pack(const std::string& path) { build().pack(path); }

std::string Docx::pack_to_string() { return build().pack_to_string(); }

}  // namespace docx
