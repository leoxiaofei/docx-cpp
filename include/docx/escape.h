// XML escaping helpers, ported from docx-rs `src/escape/mod.rs`.
//
// docx-rs escapes *at construction time* (Text::new, Name::new, RunFonts, ...)
// and the XML writer emits the stored bytes verbatim. Keeping that split is
// what makes byte-for-byte output parity with the Rust crate possible, so the
// same convention is used here.
#pragma once

#include <string>

namespace docx {

/// Escape a value for use as XML character data.
///
/// `&` `<` `>` `"` `'` become entities, `\n` becomes `&#xA;` and `\r` is
/// dropped (a literal carriage return upsets LibreOffice, see docx-rs).
std::string escape(const std::string& text);

/// Same as escape(), returning the input untouched when nothing needs escaping.
std::string escape_owned(std::string text);

/// Decode the entities produced by escape() (used by the reader).
std::string replace_escaped(const std::string& text);

}  // namespace docx
