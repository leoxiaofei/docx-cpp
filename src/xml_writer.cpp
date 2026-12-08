#include "docx/xml_writer.h"

#include <cstring>

namespace docx {
namespace xml {
namespace {

/// Writes an unsigned value into `buf` and returns the number of bytes used.
/// Equivalent to `std::to_string` but without the allocation.
inline std::size_t format_uint(char* buf, unsigned long long value) {
  char tmp[24];
  std::size_t len = 0;
  do {
    tmp[len++] = static_cast<char>('0' + (value % 10));
    value /= 10;
  } while (value != 0);
  for (std::size_t i = 0; i < len; ++i) {
    buf[i] = tmp[len - 1 - i];
  }
  return len;
}

inline std::size_t format_int(char* buf, long long value) {
  if (value < 0) {
    // Avoid UB on LLONG_MIN by working on the unsigned magnitude.
    const unsigned long long magnitude =
        static_cast<unsigned long long>(-(value + 1)) + 1ULL;
    buf[0] = '-';
    return 1 + format_uint(buf + 1, magnitude);
  }
  return format_uint(buf, static_cast<unsigned long long>(value));
}

}  // namespace

void EventWriter::flush_pending() {
  if (!frames_.empty()) {
    Frame& top = frames_.back();
    if (top.pending) {
      top.pending = false;
      out_.push_back('>');
    }
  }
}

EventWriter& EventWriter::start(const char* name) {
  return start(name, std::strlen(name));
}

EventWriter& EventWriter::start(const char* name, std::size_t len) {
  flush_pending();
  const std::size_t off = names_.size();
  names_.append(name, len);
  Frame frame;
  frame.name_off = off;
  frame.name_len = len;
  frame.pending = true;
  frames_.push_back(frame);

  out_.push_back('<');
  out_.append(name, len);
  return *this;
}

EventWriter& EventWriter::attr(const char* key, const char* value) {
  return attr(key, value, std::strlen(value));
}

EventWriter& EventWriter::attr(const char* key, const std::string& value) {
  return attr(key, value.data(), value.size());
}

EventWriter& EventWriter::attr(const char* key, const char* value, std::size_t len) {
  out_.push_back(' ');
  out_.append(key);
  out_.append("=\"", 2);
  out_.append(value, len);
  out_.push_back('"');
  return *this;
}

EventWriter& EventWriter::attr_int(const char* key, long long value) {
  char buf[24];
  const std::size_t len = format_int(buf, value);
  return attr(key, buf, len);
}

EventWriter& EventWriter::attr_uint(const char* key, unsigned long long value) {
  char buf[24];
  const std::size_t len = format_uint(buf, value);
  return attr(key, buf, len);
}

EventWriter& EventWriter::text(const char* value) {
  return text(value, std::strlen(value));
}

EventWriter& EventWriter::text(const std::string& value) {
  return text(value.data(), value.size());
}

EventWriter& EventWriter::text(const char* value, std::size_t len) {
  flush_pending();
  out_.append(value, len);
  return *this;
}

EventWriter& EventWriter::end() {
  if (frames_.empty()) {
    return *this;  // Unbalanced end tag: ignore instead of throwing.
  }
  const Frame frame = frames_.back();
  frames_.pop_back();

  if (frame.pending) {
    out_.append(" />", 3);
  } else {
    out_.append("</", 2);
    out_.append(names_.data() + frame.name_off, frame.name_len);
    out_.push_back('>');
  }
  names_.resize(frame.name_off);
  return *this;
}

std::string EventWriter::next_para_id() {
  std::uint32_t value = assign_para_ids_ ? next_para_id_++ : 0x12345678u;
  static const char kHex[] = "0123456789abcdef";
  char buffer[8];
  for (int i = 7; i >= 0; --i) {
    buffer[i] = kHex[value & 0xF];
    value >>= 4;
  }
  return std::string(buffer, sizeof(buffer));
}

EventWriter& EventWriter::declaration() {
  out_.append("<?xml version=\"1.0\" encoding=\"UTF-8\"?>");
  return *this;
}

EventWriter& EventWriter::declaration(bool standalone) {
  out_.append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"");
  out_.append(standalone ? "yes" : "no");
  out_.append("\"?>", 3);
  return *this;
}

}  // namespace xml
}  // namespace docx
