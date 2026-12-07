// Streaming XML writer, ported from docx-rs `src/xml/writer.rs`.
//
// The writer is deliberately tiny: it implements exactly the state machine
// docx-rs relies on, which quick-xml's `Writer` is normally used for:
//
//   * `start("w:p")`     emits "<w:p"      (the tag stays open)
//   * `attr(...)`        emits ' key="value"'
//   * `end()`            emits " />" when nothing was written inside,
//                        otherwise "</w:p>"
//   * `text(...)`        first closes the pending open tag with ">", then
//                        appends bytes verbatim
//
// Note that, exactly like docx-rs, values written through `text()` and
// `attr()` are NOT escaped here: escaping happens when the model is
// constructed (see docx/escape.h). This keeps output byte-identical to the
// Rust implementation while avoiding a second pass over every string.
#pragma once

#include <cstddef>
#include <string>
#include <utility>
#include <vector>

namespace docx {
namespace xml {

class EventWriter {
 public:
  EventWriter() = default;
  explicit EventWriter(std::size_t reserve) { out_.reserve(reserve); }

  EventWriter(EventWriter&&) = default;
  EventWriter& operator=(EventWriter&&) = default;
  EventWriter(const EventWriter&) = delete;
  EventWriter& operator=(const EventWriter&) = delete;

  /// Emit the opening of `name`; attributes may be appended until the tag is
  /// closed implicitly by `text()`/`start()` or explicitly by `end()`.
  EventWriter& start(const char* name);
  EventWriter& start(const char* name, std::size_t len);

  /// Append a raw (already escaped) attribute value.
  EventWriter& attr(const char* key, const char* value);
  EventWriter& attr(const char* key, const std::string& value);
  EventWriter& attr(const char* key, const char* value, std::size_t len);
  EventWriter& attr_int(const char* key, long long value);
  EventWriter& attr_uint(const char* key, unsigned long long value);
  EventWriter& attr_bool(const char* key, bool value) {
    return attr(key, value ? "true" : "false");
  }

  /// Append raw character data (already escaped).
  EventWriter& text(const char* value);
  EventWriter& text(const std::string& value);
  EventWriter& text(const char* value, std::size_t len);

  /// Close the most recently opened element.
  EventWriter& end();

  /// `<?xml version="1.0" encoding="UTF-8"?>`
  EventWriter& declaration();
  /// `<?xml version="1.0" encoding="UTF-8" standalone="yes|no"?>`
  EventWriter& declaration(bool standalone);

  std::string& buffer() { return out_; }
  const std::string& buffer() const { return out_; }

  std::string into_inner() { return std::move(out_); }

  /// True when every opened element has been closed.
  bool balanced() const { return frames_.empty(); }

 private:
  struct Frame {
    std::size_t name_off;
    std::size_t name_len;
    bool pending;
  };

  void flush_pending();

  std::string out_;
  std::string names_;
  std::vector<Frame> frames_;
};

}  // namespace xml
}  // namespace docx
