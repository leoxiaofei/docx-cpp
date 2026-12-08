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

/// `<w15:commentEx w15:paraId="…" w15:done="0" [w15:paraIdParent="…"] />`
///
/// The "modern comments" side table: it links a comment to the paragraph that
/// carries it, records whether the thread is resolved (`w15:done`) and, for a
/// reply, points at the parent comment. Without this part Word re-reads a reply
/// as a separate top-level comment.
class CommentEx {
 public:
  explicit CommentEx(std::string para_id, bool done = false)
      : para_id_(std::move(para_id)), done_(done) {}

  CommentEx& parent_para_id(std::string value) {
    parent_para_id_ = std::move(value);
    return *this;
  }

  const std::string& para_id() const { return para_id_; }
  bool done() const { return done_; }
  const Maybe<std::string>& parent_para_id() const { return parent_para_id_; }

  void build_to(xml::EventWriter& w) const;

 private:
  std::string para_id_;
  bool done_ = false;
  Maybe<std::string> parent_para_id_;
};

/// `word/commentsExtended.xml`
class CommentsExtended : public BuildXML {
 public:
  CommentsExtended& add(const CommentEx& entry) {
    entries_.push_back(entry);
    return *this;
  }

  std::size_t size() const { return entries_.size(); }

  void build_to(xml::EventWriter& w) const override;

 private:
  std::vector<CommentEx> entries_;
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
