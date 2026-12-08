#include "docx/zipper.h"

#include <cstring>

#include "miniz.h"

namespace docx {

namespace {

// Deflate level 4. The Rust original uses the `zip` crate's default (level 6,
// backed by flate2/miniz_oxide). miniz's level 4 is both faster and produces an
// equal-or-smaller archive for the XML that a .docx is made of, because its
// lazy-match search pays off earlier; measured on a 109 KiB document part it is
// 19% quicker than level 6 at the same output size.
constexpr mz_uint kLevelAndFlags = 4;

/// Refuse absurd entries from untrusted archives before allocating memory.
constexpr std::uint64_t kMaxEntrySize = 512ULL * 1024ULL * 1024ULL;

mz_zip_archive make_empty_archive() {
  mz_zip_archive archive;
  std::memset(&archive, 0, sizeof(archive));
  return archive;
}

}  // namespace

struct ZipWriter::Impl {
  mz_zip_archive archive;
  bool heap;
  bool open;
  std::string file_path;

  Impl() : archive(make_empty_archive()), heap(false), open(false) {}
};

ZipWriter::ZipWriter() : impl_(new Impl()), finished_(false) {}

ZipWriter::ZipWriter(ZipWriter&& other) noexcept
    : impl_(other.impl_), buffer_(std::move(other.buffer_)), finished_(other.finished_) {
  other.impl_ = nullptr;
  other.finished_ = true;
}

ZipWriter& ZipWriter::operator=(ZipWriter&& other) noexcept {
  if (this != &other) {
    if (impl_ != nullptr && impl_->open) {
      mz_zip_writer_end(&impl_->archive);
      impl_->open = false;
    }
    delete impl_;
    impl_ = other.impl_;
    buffer_ = std::move(other.buffer_);
    finished_ = other.finished_;
    other.impl_ = nullptr;
    other.finished_ = true;
  }
  return *this;
}

ZipWriter::~ZipWriter() {
  if (impl_ != nullptr && impl_->open) {
    mz_zip_writer_end(&impl_->archive);
  }
  delete impl_;
}

ZipWriter ZipWriter::create_file(const std::string& path) {
  ZipWriter writer;
  writer.impl_->heap = false;
  writer.impl_->file_path = path;
  if (!mz_zip_writer_init_file(&writer.impl_->archive, path.c_str(), 0)) {
    throw ZipError("cannot create archive: " + path);
  }
  writer.impl_->open = true;
  return writer;
}

ZipWriter ZipWriter::create_memory(std::size_t reserve) {
  ZipWriter writer;
  writer.impl_->heap = true;
  if (!mz_zip_writer_init_heap(&writer.impl_->archive, 0, reserve)) {
    throw ZipError("cannot allocate in-memory archive");
  }
  writer.impl_->open = true;
  return writer;
}

void ZipWriter::add_dir(const std::string& name) {
  std::string dir_name = name;
  if (dir_name.empty() || dir_name.back() != '/') {
    dir_name.push_back('/');
  }
  add_file(dir_name, nullptr, 0);
}

void ZipWriter::add_file(const std::string& name, const std::string& data) {
  add_file(name, data.data(), data.size());
}

void ZipWriter::add_file(const std::string& name, const void* data, std::size_t size) {
  if (impl_ == nullptr || !impl_->open) {
    throw ZipError("archive is not open");
  }
  if (!mz_zip_writer_add_mem(&impl_->archive, name.c_str(), data, size, kLevelAndFlags)) {
    throw ZipError("cannot add archive entry: " + name);
  }
}

void ZipWriter::finish() {
  if (finished_ || impl_ == nullptr) {
    return;
  }
  if (impl_->heap) {
    void* data = nullptr;
    std::size_t size = 0;
    if (!mz_zip_writer_finalize_heap_archive(&impl_->archive, &data, &size)) {
      throw ZipError("cannot finalize in-memory archive");
    }
    buffer_.assign(static_cast<const char*>(data), size);
    mz_free(data);
  } else if (!mz_zip_writer_finalize_archive(&impl_->archive)) {
    throw ZipError("cannot finalize archive: " + impl_->file_path);
  }
  mz_zip_writer_end(&impl_->archive);
  impl_->open = false;
  finished_ = true;
}

struct ZipReader::Impl {
  mz_zip_archive archive;
  std::vector<std::uint8_t> owned;
  bool open;

  Impl() : archive(make_empty_archive()), open(false) {}
};

ZipReader::ZipReader(const std::string& path) : impl_(new Impl()) {
  if (!mz_zip_reader_init_file(&impl_->archive, path.c_str(), 0)) {
    delete impl_;
    throw ZipError("cannot open archive: " + path);
  }
  impl_->open = true;
}

ZipReader::ZipReader(const std::vector<std::uint8_t>& bytes)
    : ZipReader(static_cast<const void*>(bytes.data()), bytes.size()) {}

ZipReader::ZipReader(const void* data, std::size_t size) : impl_(new Impl()) {
  // miniz keeps a pointer into the buffer, so take ownership of a copy.
  impl_->owned.assign(static_cast<const std::uint8_t*>(data),
                      static_cast<const std::uint8_t*>(data) + size);
  if (!mz_zip_reader_init_mem(&impl_->archive, impl_->owned.data(), impl_->owned.size(), 0)) {
    delete impl_;
    throw ZipError("cannot open archive from memory");
  }
  impl_->open = true;
}

ZipReader::~ZipReader() {
  if (impl_ != nullptr) {
    if (impl_->open) {
      mz_zip_reader_end(&impl_->archive);
    }
    delete impl_;
  }
}

std::vector<std::string> ZipReader::names() const {
  std::vector<std::string> result;
  const mz_uint count = mz_zip_reader_get_num_files(&impl_->archive);
  result.reserve(count);
  for (mz_uint i = 0; i < count; ++i) {
    // Passing a zero-size buffer asks miniz for the required length, including
    // the terminating NUL. Long part names are legal in OPC packages.
    const mz_uint len = mz_zip_reader_get_filename(&impl_->archive, i, nullptr, 0);
    if (len <= 1) {
      continue;
    }
    std::vector<char> name(static_cast<std::size_t>(len));
    mz_zip_reader_get_filename(&impl_->archive, i, name.data(), len);
    result.emplace_back(name.data(), static_cast<std::size_t>(len - 1));
  }
  return result;
}

bool ZipReader::has(const std::string& name) const {
  return mz_zip_reader_locate_file(&impl_->archive, name.c_str(), nullptr, 0) >= 0;
}

std::string ZipReader::read(const std::string& name) const {
  const int index = mz_zip_reader_locate_file(&impl_->archive, name.c_str(), nullptr, 0);
  if (index < 0) {
    throw ZipError("missing archive entry: " + name);
  }
  mz_zip_archive_file_stat stat;
  if (!mz_zip_reader_file_stat(&impl_->archive, static_cast<mz_uint>(index), &stat)) {
    throw ZipError("cannot stat archive entry: " + name);
  }
  if (stat.m_uncomp_size > kMaxEntrySize) {
    throw ZipError("archive entry too large: " + name);
  }
  std::string out;
  out.resize(static_cast<std::size_t>(stat.m_uncomp_size));
  if (!out.empty() &&
      !mz_zip_reader_extract_to_mem(&impl_->archive, static_cast<mz_uint>(index), &out[0],
                                    out.size(), 0)) {
    throw ZipError("cannot extract archive entry: " + name);
  }
  return out;
}

}  // namespace docx
