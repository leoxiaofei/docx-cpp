// Reading existing .docx packages back into the document model.
//
// Mirrors docx-rs `read_docx` (src/reader/read_docx.rs): the Rust crate parses
// a package and returns the same `Docx` builder type it writes, so a document
// can be read, modified and written again.
#pragma once

#include <cstddef>
#include <stdexcept>
#include <string>
#include <vector>

#include "docx/docx.h"

namespace docx {

class ReadDocxError : public std::runtime_error {
 public:
  explicit ReadDocxError(const std::string& what) : std::runtime_error(what) {}
};

/// Parse a .docx file into the builder model.
Docx read_docx(const std::string& path);

/// Parse a .docx package held in memory.
Docx read_docx(const void* data, std::size_t size);
Docx read_docx(const std::vector<std::uint8_t>& bytes);

/// Parse an XML part. Exposed mainly for tests and for custom package layouts.
///
/// `part` selects the interpretation, mirroring the Rust reader dispatch.
enum class Part { Document, Header, Footer, Styles, Numbering, Settings };

}  // namespace docx
