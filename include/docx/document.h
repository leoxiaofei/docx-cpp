// The document body: `<w:document>`, plus the `<w:hdr>` / `<w:ftr>` parts.
//
// Mirrors docx-rs `src/documents/{document,header,footer}.rs` and
// `src/xml_builder/{document,header,footer}.rs`.
#pragma once

#include <cstddef>
#include <memory>
#include <string>
#include <vector>

#include "docx/build_xml.h"
#include "docx/paragraph.h"
#include "docx/run.h"
#include "docx/section_property.h"
#include "docx/table.h"

namespace docx {

class Document;
class Header;
class Footer;

/// One block-level child of a document body.
///
/// Both paragraphs and tables are reference counted: a `Paragraph` is >1 KiB,
/// and inlining it here would make every `std::vector` reallocation copy that
/// much per element. The referenced objects are immutable once inserted, so
/// sharing keeps ordinary value semantics for users of `Document`.
class StructuredDataTag;

class DocumentChild {
 public:
  enum class Kind { Paragraph, Table, BookmarkStart, BookmarkEnd, Sdt };

  static DocumentChild of(const Paragraph& p) {
    DocumentChild c(Kind::Paragraph);
    c.paragraph_ = std::make_shared<const Paragraph>(p);
    return c;
  }
  /// Move overload: avoids a full Paragraph copy on the hot construction path.
  static DocumentChild of(Paragraph&& p) { return DocumentChild(std::move(p)); }
  static DocumentChild of(const Table& t) {
    DocumentChild c(Kind::Table);
    c.table_ = std::make_shared<const Table>(t);
    return c;
  }
  static DocumentChild of(Table&& t) {
    DocumentChild c(Kind::Table);
    c.table_ = std::make_shared<const Table>(std::move(t));
    return c;
  }
  static DocumentChild of(const BookmarkStart& b) {
    DocumentChild c(Kind::BookmarkStart);
    c.bookmark_id_ = b.id();
    c.bookmark_name_ = b.name();
    return c;
  }
  /// `<w:sdt>` wrapping block content.
  static DocumentChild of(const StructuredDataTag& sdt);
  static DocumentChild of(const BookmarkEnd& b) {
    DocumentChild c(Kind::BookmarkEnd);
    c.bookmark_id_ = b.id();
    return c;
  }

  Kind kind() const { return kind_; }
  const Paragraph& paragraph() const;
  /// The wrapped table; meaningful for `Kind::Table`.
  const Table& table() const;
  /// The wrapped content control; meaningful for `Kind::Sdt`.
  const StructuredDataTag& sdt() const;

  /// In-place construction from a paragraph: lets `Document` emplace children
  /// without an intermediate temporary.
  explicit DocumentChild(Paragraph&& p)
      : kind_(Kind::Paragraph),
        paragraph_(std::make_shared<const Paragraph>(std::move(p))) {}
  explicit DocumentChild(Table&& t)
      : kind_(Kind::Table),
        table_(std::make_shared<const Table>(std::move(t))) {}

  void build_to(xml::EventWriter& w) const;

 private:
  explicit DocumentChild(Kind kind) : kind_(kind) {}

  Kind kind_;
  std::shared_ptr<const Paragraph> paragraph_;
  std::shared_ptr<const Table> table_;
  std::shared_ptr<const StructuredDataTag> sdt_;
  std::size_t bookmark_id_ = 0;
  std::string bookmark_name_;
};

/// `<w:lock w:val="…" />` — whether a content control's content or the control
/// itself may be edited.
enum class SdtLockType { Unlocked, SdtLocked, ContentLocked, SdtContentLocked };

inline const char* to_string(SdtLockType v) {
  switch (v) {
    case SdtLockType::Unlocked: return "unlocked";
    case SdtLockType::SdtLocked: return "sdtLocked";
    case SdtLockType::ContentLocked: return "contentLocked";
    case SdtLockType::SdtContentLocked: return "sdtContentLocked";
  }
  return "unlocked";
}

/// `<w:sdtPr>` — the properties of a content control.
class SdtProperties {
 public:
  SdtProperties& alias(std::string value) {
    alias_ = std::move(value);
    return *this;
  }
  SdtProperties& tag(std::string value) {
    tag_ = std::move(value);
    return *this;
  }
  SdtProperties& id(int value) {
    id_ = value;
    return *this;
  }
  SdtProperties& lock(SdtLockType value) {
    lock_ = value;
    return *this;
  }

  const Maybe<std::string>& alias() const { return alias_; }
  const Maybe<std::string>& tag() const { return tag_; }
  const Maybe<int>& id() const { return id_; }
  const Maybe<SdtLockType>& lock() const { return lock_; }

  void build_to(xml::EventWriter& w) const;

 private:
  Maybe<std::string> alias_;
  Maybe<std::string> tag_;
  Maybe<int> id_;
  Maybe<SdtLockType> lock_;
};

/// `<w:sdt>` — a block content control wrapping paragraphs and tables.
class StructuredDataTag {
 public:
  StructuredDataTag& properties(const SdtProperties& value) {
    properties_ = value;
    return *this;
  }
  StructuredDataTag& add_paragraph(const Paragraph& paragraph) {
    children_.push_back(DocumentChild::of(paragraph));
    return *this;
  }
  StructuredDataTag& add_table(const Table& table) {
    children_.push_back(DocumentChild::of(table));
    return *this;
  }
  StructuredDataTag& add_child(const DocumentChild& child) {
    children_.push_back(child);
    return *this;
  }

  const SdtProperties& properties() const { return properties_; }
  const std::vector<DocumentChild>& children() const { return children_; }

  void build_to(xml::EventWriter& w) const;

 private:
  SdtProperties properties_;
  std::vector<DocumentChild> children_;
};

/// `<w:document …><w:body>…</w:body></w:document>` — the main part.
class Document : public BuildXML {
 public:
  Document() = default;

  Document& add_paragraph(const Paragraph& p) {
    children_.push_back(DocumentChild::of(p));
    return *this;
  }
  Document& add_paragraph(Paragraph&& p) {
    children_.emplace_back(std::move(p));
    return *this;
  }

  Document& add_table(const Table& t) {
    children_.push_back(DocumentChild::of(t));
    return *this;
  }
  Document& add_table(Table&& t) {
    children_.emplace_back(std::move(t));
    return *this;
  }
  Document& add_bookmark_start(std::size_t id, const std::string& name) {
    children_.push_back(DocumentChild::of(BookmarkStart(id, name)));
    return *this;
  }
  Document& add_bookmark_end(std::size_t id) {
    children_.push_back(DocumentChild::of(BookmarkEnd(id)));
    return *this;
  }
  Document& add_child(const DocumentChild& child) {
    children_.push_back(child);
    return *this;
  }

  SectionProperty& section_property() { return section_property_; }
  const SectionProperty& section_property() const { return section_property_; }

  std::size_t child_count() const { return children_.size(); }
  const std::vector<DocumentChild>& children() const { return children_; }

  /// Serializes the whole part including the XML declaration.
  void build_to(xml::EventWriter& w) const;

 private:
  std::vector<DocumentChild> children_;
  SectionProperty section_property_;
};

/// One block-level child of a header or footer part.
class HeaderChild {
 public:
  enum class Kind { Paragraph, Table };

  static HeaderChild of(const Paragraph& p) {
    HeaderChild c(Kind::Paragraph);
    c.paragraph_ = p;
    return c;
  }
  static HeaderChild of(const Table& t) {
    HeaderChild c(Kind::Table);
    c.table_ = std::make_shared<Table>(t);
    return c;
  }

  void build_to(xml::EventWriter& w) const;

 private:
  explicit HeaderChild(Kind kind) : kind_(kind), paragraph_() {}

 public:
  Kind kind() const { return kind_; }
  const Paragraph& paragraph() const { return paragraph_; }
  /// The wrapped table; meaningful for `Kind::Table`.
  const Table& table() const;

 private:
  Kind kind_;
  Paragraph paragraph_;
  std::shared_ptr<const Table> table_;
};

/// `<w:hdr …>` part.
class Header : public BuildXML {
 public:
  Header& add_paragraph(const Paragraph& p) {
    children_.push_back(HeaderChild::of(p));
    return *this;
  }
  Header& add_table(const Table& t) {
    children_.push_back(HeaderChild::of(t));
    return *this;
  }

  void build_to(xml::EventWriter& w) const;

  const std::vector<HeaderChild>& children() const { return children_; }

 private:
  std::vector<HeaderChild> children_;
};

/// `<w:ftr …>` part.
class Footer : public BuildXML {
 public:
  Footer& add_paragraph(const Paragraph& p) {
    children_.push_back(HeaderChild::of(p));
    return *this;
  }
  Footer& add_table(const Table& t) {
    children_.push_back(HeaderChild::of(t));
    return *this;
  }

  void build_to(xml::EventWriter& w) const;

  const std::vector<HeaderChild>& children() const { return children_; }

 private:
  std::vector<HeaderChild> children_;
};

}  // namespace docx
