// BuildXML: the single interface every document node implements.
//
// docx-rs models this as the `BuildXML` trait with `build()` / `build_to()`.
// The C++ port keeps the same shape: a node serializes itself into an
// EventWriter and never allocates an intermediate string of its own.
#pragma once

#include <string>

#include "docx/xml_writer.h"

namespace docx {

class BuildXML {
 public:
  virtual ~BuildXML() {}

  /// Serialize this node into `writer`.
  virtual void build_to(xml::EventWriter& writer) const = 0;

  /// Convenience wrapper returning the serialized bytes.
  std::string build() const {
    xml::EventWriter writer;
    build_to(writer);
    return writer.into_inner();
  }
};

/// Estimate used to reserve output buffers; keeps reallocation out of the hot
/// path for documents of a known rough size.
constexpr std::size_t kDefaultReserve = 16u * 1024u;

}  // namespace docx
