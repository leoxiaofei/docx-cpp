// Top-level document builder and package writer.
//
// Mirrors docx-rs `src/documents/mod.rs` (`Docx`, `XMLDocx`) and
// `src/zipper/mod.rs` (the archive layout).
#pragma once

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "docx/document.h"
#include "docx/numbering.h"
#include "docx/package_parts.h"
#include "docx/styles.h"
#include "docx/zipper.h"

namespace docx {

/// Every XML part of a .docx package, already serialized.
class XMLDocx {
 public:
  XMLDocx() = default;

  std::string content_type;
  std::string rels;
  std::string document;
  std::string styles;
  std::string settings;
  std::string font_table;
  std::string numberings;
  std::string core;
  std::string app;
  std::string custom;
  std::string document_rels;

  /// Header/footer parts, in part order (header1.xml, header2.xml, …).
  std::vector<std::string> headers;
  std::vector<std::string> footers;

  /// Write the package to `path`.
  void pack(const std::string& path) const;
  /// Write the package into an already-open archive writer.
  void pack_to(ZipWriter& zip) const;
  /// Serialize the whole package into memory.
  std::string pack_to_string() const;
};

/// Builder for a .docx document.
///
/// All mutators return `*this`, so calls can be chained:
/// @code
///   docx::Docx docx;
///   docx.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("Hi")))
///       .pack("out.docx");
/// @endcode
class Docx {
 public:
  Docx();

  Docx& document(const Document& d) {
    document_ = d;
    return *this;
  }
  const Document& document_ref() const { return document_; }
  Document& document_mut() { return document_; }

  Docx& add_paragraph(const Paragraph& p) {
    document_.add_paragraph(p);
    return *this;
  }
  Docx& add_paragraph(Paragraph&& p) {
    document_.add_paragraph(std::move(p));
    return *this;
  }
  Docx& add_table(const Table& t) {
    document_.add_table(t);
    return *this;
  }
  Docx& add_table(Table&& t) {
    document_.add_table(std::move(t));
    return *this;
  }
  Docx& add_bookmark_start(std::size_t id, const std::string& name) {
    document_.add_bookmark_start(id, name);
    return *this;
  }
  Docx& add_bookmark_end(std::size_t id) {
    document_.add_bookmark_end(id);
    return *this;
  }

  Docx& styles(const Styles& s) {
    styles_ = s;
    return *this;
  }
  Docx& add_style(const Style& s) {
    styles_.add_style(s);
    return *this;
  }
  Docx& numberings(const Numberings& n) {
    numberings_ = n;
    return *this;
  }
  Docx& add_abstract_numbering(const AbstractNumbering& n) {
    numberings_.add_abstract_numbering(n);
    return *this;
  }
  Docx& add_numbering(const Numbering& n) {
    numberings_.add_numbering(n);
    return *this;
  }
  Docx& settings(const Settings& s) {
    settings_ = s;
    return *this;
  }

  // Header / footer parts. Each call appends one part.
  Docx& header(const Header& h);
  Docx& first_header(const Header& h);
  Docx& even_header(const Header& h);
  Docx& footer(const Footer& f);
  Docx& first_footer(const Footer& f);
  Docx& even_footer(const Footer& f);

  // Section helpers, forwarded to the final section property.
  Docx& page_size(std::uint32_t w, std::uint32_t h);
  Docx& page_margin(const PageMargin& m);
  Docx& page_orient(PageOrientationType o);
  Docx& title_pg();

  // Document properties.
  Docx& created_at(const std::string& date);
  Docx& updated_at(const std::string& date);
  Docx& title(const std::string& value);
  Docx& creator(const std::string& value);
  Docx& custom_property(const std::string& name, const std::string& value);
  Docx& doc_id(const std::string& id);

  /// Serialize every part (no compression yet).
  ///
  /// Non-const like docx-rs `Docx::build(mut self)`: building resolves the
  /// header/footer relationships of the last section in place.
  XMLDocx build();

  /// Build and write `path` as a deflated .docx archive.
  void pack(const std::string& path);
  /// Build and return the archive bytes.
  std::string pack_to_string();

 private:
  Document document_;
  Styles styles_;
  Numberings numberings_;
  Settings settings_;
  CoreProps core_props_;
  DocPropsCustom custom_props_;

  std::string doc_id_;
  std::vector<Header> headers_;
  std::vector<Footer> footers_;
  // Reference type of each header/footer part, in the same order.
  std::vector<HeaderFooterType> header_types_;
  std::vector<HeaderFooterType> footer_types_;
};

}  // namespace docx
