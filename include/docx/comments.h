// Comments (`word/comments.xml`) and the range markers that anchor them.
//
// Mirrors docx-rs `src/documents/{comments,comments_extended}.rs` and
// `src/documents/elements/{comment,comment_range_start,comment_range_end,
// comment_reference}.rs`.
#pragma once

#include <cstddef>
#include <string>
#include <vector>

#include "docx/build_xml.h"
#include "docx/paragraph.h"

namespace docx {

/// `<w:comment w:id="…" w:author="…" w:date="…">`
class Comment : public BuildXML {
 public:
  Comment(std::size_t id, std::string author, std::string date, std::string content);

  Comment& add_paragraph(const Paragraph& p) {
    children_.push_back(p);
    return *this;
  }

  std::size_t id() const { return id_; }
  const std::string& author() const { return author_; }
  const std::string& content() const { return content_; }
  const std::string& date() const { return date_; }

  void build_to(xml::EventWriter& w) const override;

 private:
  std::size_t id_;
  std::string author_;
  std::string date_;
  std::string content_;
  std::vector<Paragraph> children_;
};

/// `word/comments.xml`
class Comments : public BuildXML {
 public:
  Comments& add_comment(const Comment& c) {
    comments_.push_back(c);
    return *this;
  }

  std::size_t size() const { return comments_.size(); }

  void build_to(xml::EventWriter& w) const override;

 private:
  std::vector<Comment> comments_;
};

/// `<w:commentRangeStart w:id="…" />`
class CommentRangeStart {
 public:
  explicit CommentRangeStart(std::size_t id) : id_(id) {}
  std::size_t id() const { return id_; }
  void build_to(xml::EventWriter& w) const;

 private:
  std::size_t id_;
};

/// `<w:commentRangeEnd w:id="…" />`
class CommentRangeEnd {
 public:
  explicit CommentRangeEnd(std::size_t id) : id_(id) {}
  std::size_t id() const { return id_; }
  void build_to(xml::EventWriter& w) const;

 private:
  std::size_t id_;
};

/// `<w:commentReference w:id="…" />` — carried by the run that holds the mark.
class CommentReference {
 public:
  explicit CommentReference(std::size_t id) : id_(id) {}
  std::size_t id() const { return id_; }
  void build_to(xml::EventWriter& w) const;

 private:
  std::size_t id_;
};

}  // namespace docx
