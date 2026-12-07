// ZIP container handling for the .docx package.
//
// Backed by miniz (vendored as a git submodule): a single-package, C, zlib
// compatible DEFLATE + ZIP implementation that is both faster than zlib on the
// write path and has no external dependencies.
//
// docx-rs uses the `zip` crate; the on-disk contract that matters is the same
// set of parts in a deflated archive. Entry order and names mirror
// `src/zipper/mod.rs` so the produced packages are interchangeable.
#pragma once

#include <cstdint>
#include <stdexcept>
#include <string>
#include <vector>

namespace docx {

class ZipError : public std::runtime_error {
 public:
  explicit ZipError(const std::string& what) : std::runtime_error(what) {}
};

/// Writes a .docx style archive, either straight to a file or into memory.
class ZipWriter {
 public:
  /// Streaming writer: entries are deflated directly into `path`.
  static ZipWriter create_file(const std::string& path);
  /// In-memory writer, for `Docx::pack_to_string()` style usage.
  static ZipWriter create_memory(std::size_t reserve = 64u * 1024u);

  ZipWriter(ZipWriter&& other) noexcept;
  ZipWriter& operator=(ZipWriter&& other) noexcept;
  ~ZipWriter();

  ZipWriter(const ZipWriter&) = delete;
  ZipWriter& operator=(const ZipWriter&) = delete;

  /// Add a directory entry (name is suffixed with '/').
  void add_dir(const std::string& name);
  /// Add a file entry, deflated.
  void add_file(const std::string& name, const std::string& data);
  void add_file(const std::string& name, const void* data, std::size_t size);

  /// Finalize the archive. Must be called before `take_buffer()`.
  void finish();

  /// Valid only for writers created with `create_memory`.
  const std::string& buffer() const { return buffer_; }
  std::string take_buffer() { return std::move(buffer_); }

 private:
  ZipWriter();
  struct Impl;
  Impl* impl_;
  std::string buffer_;
  bool finished_;
};

/// Reads entries out of a .docx package.
class ZipReader {
 public:
  explicit ZipReader(const std::string& path);
  explicit ZipReader(const std::vector<std::uint8_t>& bytes);
  ZipReader(const void* data, std::size_t size);
  ~ZipReader();

  ZipReader(const ZipReader&) = delete;
  ZipReader& operator=(const ZipReader&) = delete;

  bool has(const std::string& name) const;
  std::string read(const std::string& name) const;
  std::vector<std::string> names() const;

 private:
  struct Impl;
  Impl* impl_;
};

}  // namespace docx
