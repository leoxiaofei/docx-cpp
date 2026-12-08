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

#include "docx/comments.h"
#include "docx/document.h"
#include "docx/footnotes.h"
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
  std::string comments;
  /// Empty when the document has no `word/commentsExtended.xml`.
  std::string comments_extended;
  std::string footnotes;

  /// `word/media/<name>` entries: (file name, raw bytes).
  std::vector<std::pair<std::string, std::string> > media;

  /// Parts this library does not model (charts, embedded objects, diagrams),
  /// carried through unchanged so a document that contains one still opens with
  /// it. `rel_id` is the relationship id `document.xml` refers to; a part with an
  /// empty `rel_id` is emitted without a relationship.
  struct ExtraPart {
    std::string name;          // "word/charts/chart1.xml"
    std::string content;       // raw bytes
    std::string rel_id;        // "rId7", may be empty
    std::string rel_type;      // relationship type URI
    std::string rel_target;    // "charts/chart1.xml"
    std::string content_type;  // Content_Types override value
  };
  std::vector<ExtraPart> extra_parts;

  /// Header/footer parts, in part order (header1.xml, header2.xml, …).
  std::vector<std::string> headers;
  std::vector<std::string> footers;

  /// Relationship parts for headers/footers, parallel to the vectors above.
  /// An empty string means "no rels part for this header/footer", matching
  /// docx-rs, which only writes the part when it has entries.
  std::vector<std::string> headers_rels;
  std::vector<std::string> footers_rels;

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
  /// `<w:sdt>` — a block content control wrapping paragraphs and tables.
  Docx& add_content_control(const StructuredDataTag& sdt) {
    document_.add_child(DocumentChild::of(sdt));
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

  /// `word/comments.xml`. Comments are anchored in the body with
  /// `Run::add_comment_range_start` / `add_comment_range_end`.
  Docx& comments(const Comments& c) {
    comments_ = c;
    return *this;
  }
  /// `word/commentsExtended.xml` — the modern-comments side table.
  Docx& comments_extended(const CommentsExtended& value) {
    comments_extended_ = value;
    return *this;
  }
  /// Parts carried through unchanged (charts, embedded objects, diagrams).
  Docx& extra_parts(std::vector<XMLDocx::ExtraPart> parts) {
    extra_parts_ = std::move(parts);
    return *this;
  }
  const std::vector<XMLDocx::ExtraPart>& extra_parts() const { return extra_parts_; }
  Docx& add_comment(const Comment& c) {
    comments_.add_comment(c);
    return *this;
  }

  /// `word/footnotes.xml`. Anchored with `Run::add_footnote_reference`.
  Docx& footnotes(const Footnotes& f) {
    footnotes_ = f;
    return *this;
  }
  Docx& add_footnote(const Footnote& f) {
    footnotes_.add_footnote(f);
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

  // Document properties. `core_props`/`custom_props` replace the whole part,
  // which is what the reader needs to preserve metadata it did not author.
  Docx& created_at(const std::string& date);
  Docx& updated_at(const std::string& date);
  Docx& title(const std::string& value);
  Docx& creator(const std::string& value);
  Docx& custom_property(const std::string& name, const std::string& value);
  Docx& doc_id(const std::string& id);

  Docx& core_props(const CoreProps& props) {
    core_props_ = props;
    return *this;
  }
  const CoreProps& core_props() const { return core_props_; }
  Docx& custom_props(const DocPropsCustom& props) {
    custom_props_ = props;
    return *this;
  }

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
  Comments comments_;
  CommentsExtended comments_extended_;
  std::vector<XMLDocx::ExtraPart> extra_parts_;
  Footnotes footnotes_;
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
