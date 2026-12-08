#include "docx/package_parts.h"

#include <cstddef>

#include "docx/escape.h"

namespace docx {
namespace {

// --- core.xml -------------------------------------------------------------

// docx-rs `open_core_properties(...)`.
constexpr const char* kCorePropertiesNs =
    "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
constexpr const char* kDcNs = "http://purl.org/dc/elements/1.1/";
constexpr const char* kDcTermsNs = "http://purl.org/dc/terms/";
constexpr const char* kDcMiTypeNs = "http://purl.org/dc/dcmitype/";
constexpr const char* kXsiNs = "http://www.w3.org/2001/XMLSchema-instance";

// Fallbacks used by docx-rs `CoreProps::build_to`.
constexpr const char* kDefaultDate = "1970-01-01T00:00:00Z";
constexpr const char* kUnknown = "unknown";
constexpr const char* kDefaultRevision = "1";

/// `<name>value</name>` (`closed_with_child!`).
void write_text_element(xml::EventWriter& writer, const char* element,
                        const std::string& value) {
  writer.start(element);
  // Property values are user data; the writer emits text verbatim, so escape
  // here. For ordinary values this is a no-op, which keeps the output
  // byte-identical to docx-rs.
  writer.text(escape_owned(value));
  writer.end();
}

/// `<name xsi:type="dcterms:W3CDTF">value</name>`
void write_w3cdtf_element(xml::EventWriter& writer, const char* element,
                          const std::string& value) {
  writer.start(element).attr("xsi:type", "dcterms:W3CDTF");
  writer.text(escape_owned(value));
  writer.end();
}

// --- app.xml --------------------------------------------------------------

constexpr const char* kExtendedPropertiesNs =
    "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";

// --- custom.xml -----------------------------------------------------------

constexpr const char* kCustomPropertiesNs =
    "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
// The `vt` namespace is shared by app.xml and custom.xml.
constexpr const char* kDocPropsVTypesNs =
    "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
// docx-rs hard-codes this fmtid, with the comment "I can not find spec about
// this id."
constexpr const char* kPropertyFmtId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";

}  // namespace

// ---------------------------------------------------------------------------
// DocPropsCore
// ---------------------------------------------------------------------------

DocPropsCore::DocPropsCore() = default;

DocPropsCore::DocPropsCore(const CoreProps& props) : props_(props) {}

void DocPropsCore::build_to(xml::EventWriter& writer) const {
  // `XMLBuilder::declaration(Some(true))`.
  writer.declaration(true);

  writer.start("cp:coreProperties");
  writer.attr("xmlns:cp", kCorePropertiesNs);
  writer.attr("xmlns:dc", kDcNs);
  writer.attr("xmlns:dcterms", kDcTermsNs);
  writer.attr("xmlns:dcmitype", kDcMiTypeNs);
  writer.attr("xmlns:xsi", kXsiNs);

  // Fixed head, in docx-rs order.
  write_w3cdtf_element(writer, "dcterms:created",
                       props_.created.empty() ? kDefaultDate : props_.created);
  write_text_element(writer, "dc:creator",
                     props_.creator.empty() ? kUnknown : props_.creator);
  write_text_element(writer, "cp:lastModifiedBy",
                     props_.last_modified_by.empty() ? kUnknown : props_.last_modified_by);
  write_w3cdtf_element(writer, "dcterms:modified",
                       props_.updated.empty() ? kDefaultDate : props_.updated);
  write_text_element(writer, "cp:revision",
                     props_.revision.empty() ? kDefaultRevision : props_.revision);

  // Optional tail, in docx-rs order: description, language, subject, title.
  // (`props_.keywords` is deliberately not written - docx-rs never emits
  // `<cp:keywords>`.)
  if (!props_.description.empty()) {
    write_text_element(writer, "dc:description", props_.description);
  }
  if (!props_.language.empty()) {
    write_text_element(writer, "dc:language", props_.language);
  }
  if (!props_.subject.empty()) {
    write_text_element(writer, "dc:subject", props_.subject);
  }
  if (!props_.title.empty()) {
    write_text_element(writer, "dc:title", props_.title);
  }

  writer.end();
}

// ---------------------------------------------------------------------------
// DocPropsApp
// ---------------------------------------------------------------------------

void DocPropsApp::build_to(xml::EventWriter& writer) const {
  // `XMLBuilder::declaration(Some(true))`.
  writer.declaration(true);

  // docx-rs `AppProps` carries no data, so the root element stays empty.
  writer.start("Properties");
  writer.attr("xmlns", kExtendedPropertiesNs);
  writer.attr("xmlns:vt", kDocPropsVTypesNs);
  writer.end();
}

// ---------------------------------------------------------------------------
// DocPropsCustom
// ---------------------------------------------------------------------------

DocPropsCustom& DocPropsCustom::add_property(const std::string& name,
                                             const std::string& value) {
  for (std::pair<std::string, std::string>& property : properties_) {
    if (property.first == name) {
      // `HashMap::insert` semantics: a repeated name replaces the value.
      property.second = value;
      return *this;
    }
  }
  properties_.emplace_back(name, value);
  return *this;
}

void DocPropsCustom::build_to(xml::EventWriter& writer) const {
  // `XMLBuilder::declaration(Some(true))`.
  writer.declaration(true);

  writer.start("Properties");
  writer.attr("xmlns", kCustomPropertiesNs);
  writer.attr("xmlns:vt", kDocPropsVTypesNs);

  for (std::size_t i = 0; i < properties_.size(); ++i) {
    // `open_property(fmtid, pid, name)`: fmtid, pid, name in this order.
    writer.start("property");
    writer.attr("fmtid", kPropertyFmtId);
    // docx-rs starts at 2 because "It is invalid if pid starts from 1".
    writer.attr_uint("pid", i + 2);
    writer.attr("name", escape_owned(properties_[i].first));

    writer.start("vt:lpwstr");
    writer.text(escape_owned(properties_[i].second));
    writer.end();

    writer.end();
  }

  writer.end();
}

}  // namespace docx
