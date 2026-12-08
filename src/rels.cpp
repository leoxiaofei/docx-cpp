#include "docx/package_parts.h"

#include <utility>

namespace docx {
namespace {

// docx-rs `Rels::build_to` -> `open_relationships(...)`.
constexpr const char* kRelationshipsNamespace =
    "http://schemas.openxmlformats.org/package/2006/relationships";

}  // namespace

Relationship::Relationship(std::string id, std::string type, std::string target)
    : id_(std::move(id)), type_(std::move(type)), target_(std::move(target)) {}

Relationship& Relationship::target_mode(std::string mode) {
  target_mode_ = std::move(mode);
  return *this;
}

Rels& Rels::add_relationship(const Relationship& relationship) {
  relationships_.push_back(relationship);
  return *this;
}

bool Rels::has_id(const std::string& id) const {
  for (std::size_t i = 0; i < relationships_.size(); ++i) {
    if (relationships_[i].id() == id) {
      return true;
    }
  }
  return false;
}

void Rels::build_to(xml::EventWriter& writer) const {
  // `XMLBuilder::declaration(None)` - rels parts are never standalone.
  writer.declaration();
  writer.start("Relationships").attr("xmlns", kRelationshipsNamespace);

  // `XMLBuilder::relationship` writes Id, Type, Target; the `_with_mode`
  // variant appends TargetMode.
  for (const Relationship& relationship : relationships_) {
    writer.start("Relationship");
    writer.attr("Id", relationship.id());
    writer.attr("Type", relationship.type());
    writer.attr("Target", relationship.target());
    if (relationship.has_target_mode()) {
      writer.attr("TargetMode", relationship.target_mode());
    }
    writer.end();
  }

  writer.end();
}

}  // namespace docx
