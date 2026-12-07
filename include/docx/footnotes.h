// Footnotes (`word/footnotes.xml`) and the in-run reference marker.
//
// Mirrors docx-rs `src/documents/footnotes.rs` and
// `src/documents/elements/{footnote,footnote_reference}.rs`.
#pragma once

#include <cstddef>
#include <string>
#include <vector>

#include "docx/build_xml.h"
#include "docx/paragraph.h"

namespace docx {

/// `<w:footnote w:id="…">` — one footnote body.
class Footnote : public BuildXML {
 public:
  Footnote(std::size_t id, std::vector<Paragraph> children)
      : id_(id), children_(std::move(children)) {}

  std::size_t id() const { return id_; }
  const std::vector<Paragraph>& children() const { return children_; }

  void build_to(xml::EventWriter& w) const override;

 private:
  std::size_t id_;
  std::vector<Paragraph> children_;
};

/// `word/footnotes.xml`
class Footnotes : public BuildXML {
 public:
  Footnotes& add_footnote(const Footnote& f) {
    footnotes_.push_back(f);
    return *this;
  }

  std::size_t size() const { return footnotes_.size(); }
  const std::vector<Footnote>& items() const { return footnotes_; }

  void build_to(xml::EventWriter& w) const override;

 private:
  std::vector<Footnote> footnotes_;
};

/// `<w:footnoteReference w:id="…" />`
class FootnoteReference {
 public:
  explicit FootnoteReference(std::size_t id) : id_(id) {}
  std::size_t id() const { return id_; }
  void build_to(xml::EventWriter& w) const;

 private:
  std::size_t id_;
};

}  // namespace docx
