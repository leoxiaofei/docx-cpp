#include "docx/package_parts.h"

namespace docx {
namespace {

// docx-rs `ContentTypes::build_to` -> `open_types(...)`.
constexpr const char* kContentTypesNamespace =
    "http://schemas.openxmlformats.org/package/2006/content-types";

}  // namespace

ContentTypes& ContentTypes::add_default(const std::string& extension,
                                       const std::string& content_type) {
  defaults_.emplace_back(extension, content_type);
  return *this;
}

ContentTypes& ContentTypes::add_override(const std::string& part_name,
                                        const std::string& content_type) {
  overrides_.emplace_back(part_name, content_type);
  return *this;
}

void ContentTypes::build_to(xml::EventWriter& writer) const {
  // `XMLBuilder::declaration(None)` - this part has no standalone attribute.
  writer.declaration();
  writer.start("Types").attr("xmlns", kContentTypesNamespace);

  // `XMLBuilder::add_default` is called as `add_default(name, extension)` but
  // emits `.attr("ContentType", extension).attr("Extension", name)`, so every
  // `<Default>` carries ContentType before Extension.
  for (const std::pair<std::string, std::string>& entry : defaults_) {
    writer.start("Default");
    writer.attr("ContentType", entry.second);
    writer.attr("Extension", entry.first);
    writer.end();
  }

  // `XMLBuilder::add_override` emits PartName before ContentType.
  for (const std::pair<std::string, std::string>& entry : overrides_) {
    writer.start("Override");
    writer.attr("PartName", entry.first);
    writer.attr("ContentType", entry.second);
    writer.end();
  }

  writer.end();
}

}  // namespace docx
