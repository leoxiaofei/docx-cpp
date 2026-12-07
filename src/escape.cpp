#include "docx/escape.h"

#include <cstddef>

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
