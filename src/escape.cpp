#include "docx/escape.h"

#include <cstddef>
#include <cstdint>

namespace docx {
namespace {

inline bool needs_escape(unsigned char c) {
  switch (c) {
    case '&':
    case '<':
    case '>':
    case '"':
    case '\'':
    case '\n':
    case '\r':
      return true;
    default:
      return false;
  }
}

void append_utf8(std::string& out, std::uint32_t codepoint) {
  if (codepoint < 0x80) {
    out.push_back(static_cast<char>(codepoint));
  } else if (codepoint < 0x800) {
    out.push_back(static_cast<char>(0xC0 | (codepoint >> 6)));
    out.push_back(static_cast<char>(0x80 | (codepoint & 0x3F)));
  } else if (codepoint < 0x10000) {
    out.push_back(static_cast<char>(0xE0 | (codepoint >> 12)));
    out.push_back(static_cast<char>(0x80 | ((codepoint >> 6) & 0x3F)));
    out.push_back(static_cast<char>(0x80 | (codepoint & 0x3F)));
  } else {
    out.push_back(static_cast<char>(0xF0 | (codepoint >> 18)));
    out.push_back(static_cast<char>(0x80 | ((codepoint >> 12) & 0x3F)));
    out.push_back(static_cast<char>(0x80 | ((codepoint >> 6) & 0x3F)));
    out.push_back(static_cast<char>(0x80 | (codepoint & 0x3F)));
  }
}

}  // namespace

std::string escape(const std::string& text) {
  std::string escaped;
  escaped.reserve(text.size() + text.size() / 8 + 8);

  for (std::size_t i = 0; i < text.size(); ++i) {
    const char ch = text[i];
    switch (ch) {
      case '&':
        escaped += "&amp;";
        break;
      case '<':
        escaped += "&lt;";
        break;
      case '>':
        escaped += "&gt;";
        break;
      case '"':
        escaped += "&quot;";
        break;
      case '\'':
        escaped += "&apos;";
        break;
      case '\n':
        escaped += "&#xA;";
        break;
      case '\r':
        // Escaping carriage returns causes errors in LibreOffice.
        break;
      default:
        escaped += ch;
        break;
    }
  }
  return escaped;
}

std::string escape_owned(std::string text) {
  bool dirty = false;
  for (std::size_t i = 0; i < text.size(); ++i) {
    if (needs_escape(static_cast<unsigned char>(text[i]))) {
      dirty = true;
      break;
    }
  }
  if (!dirty) {
    return text;
  }
  return escape(text);
}

std::string replace_escaped(const std::string& text) {
  std::string decoded;
  decoded.reserve(text.size());

  std::size_t i = 0;
  const std::size_t n = text.size();
  while (i < n) {
    if (text[i] != '&') {
      decoded += text[i];
      ++i;
      continue;
    }
    const std::size_t rest = n - i;
    // Numeric character references (`&#xA;`, `&#10;`, `&#x41;`, ...). The
    // writer emits `&#xA;` for newlines in `w:instrText`, so decoding only the
    // named entities would corrupt a round trip.
    if (rest >= 4 && text[i + 1] == '#') {
      std::size_t j = i + 2;
      int base = 10;
      if (j < n && (text[j] == 'x' || text[j] == 'X')) {
        base = 16;
        ++j;
      }
      std::uint32_t codepoint = 0;
      std::size_t digits = 0;
      while (j < n) {
        const char ch = text[j];
        int digit = -1;
        if (ch >= '0' && ch <= '9') {
          digit = ch - '0';
        } else if (base == 16 && ch >= 'a' && ch <= 'f') {
          digit = ch - 'a' + 10;
        } else if (base == 16 && ch >= 'A' && ch <= 'F') {
          digit = ch - 'A' + 10;
        }
        if (digit < 0 || digit >= base) {
          break;
        }
        codepoint = codepoint * static_cast<std::uint32_t>(base) +
                    static_cast<std::uint32_t>(digit);
        ++digits;
        ++j;
        if (j - i > 12) {
          break;
        }
      }
      if (digits != 0 && j < n && text[j] == ';' && codepoint != 0 &&
          codepoint <= 0x10FFFF && !(codepoint >= 0xD800 && codepoint <= 0xDFFF)) {
        append_utf8(decoded, codepoint);
        i = j + 1;
        continue;
      }
    }
    if (rest >= 4 && text.compare(i, 4, "&lt;") == 0) {
      decoded += '<';
      i += 4;
    } else if (rest >= 4 && text.compare(i, 4, "&gt;") == 0) {
      decoded += '>';
      i += 4;
    } else if (rest >= 5 && text.compare(i, 5, "&amp;") == 0) {
      decoded += '&';
      i += 5;
    } else if (rest >= 6 && text.compare(i, 6, "&quot;") == 0) {
      decoded += '"';
      i += 6;
    } else if (rest >= 5 && text.compare(i, 5, "&#39;") == 0) {
      decoded += '\'';
      i += 5;
    } else if (rest >= 6 && text.compare(i, 6, "&apos;") == 0) {
      decoded += '\'';
      i += 6;
    } else if (rest >= 6 && text.compare(i, 6, "&nbsp;") == 0) {
      decoded += ' ';
      i += 6;
    } else {
      decoded += '&';
      ++i;
    }
  }
  return decoded;
}

}  // namespace docx
