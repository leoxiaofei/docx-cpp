#include "docx/comments.h"

#include "docx/escape.h"

namespace docx {

Comment::Comment(std::size_t id, std::string author, std::string date, std::string content)
    : id_(id),
      author_(std::move(author)),
      date_(std::move(date)),
      content_(std::move(content)) {
  // docx-rs `Comment::new` seeds the body with a paragraph carrying the text;
  // further paragraphs can be appended with add_paragraph().
  children_.push_back(Paragraph().add_run(Run().add_text(content_)));
}

void Comment::build_to(xml::EventWriter& w) const {
  w.start("w:comment");
  w.attr_uint("w:id", id_);
  w.attr("w:author", escape_owned(author_));
  w.attr("w:date", escape_owned(date_));
  for (std::size_t i = 0; i < children_.size(); ++i) {
    children_[i].build_to(w);
  }
  w.end();
}

void CommentEx::build_to(xml::EventWriter& w) const {
  w.start("w15:commentEx");
  w.attr("w15:paraId", escape_owned(para_id_));
  if (parent_para_id_.has()) {
    w.attr("w15:paraIdParent", escape_owned(parent_para_id_.get()));
  }
  w.attr("w15:done", done_ ? "1" : "0");
  w.end();
}

void CommentsExtended::build_to(xml::EventWriter& w) const {
  w.declaration(true);
  w.start("w15:commentsEx");
  w.attr("xmlns:w15", "http://schemas.microsoft.com/office/word/2010/wordml");
  for (std::size_t i = 0; i < entries_.size(); ++i) {
    entries_[i].build_to(w);
  }
  w.end();
}
void Comments::build_to(xml::EventWriter& w) const {
  w.assign_para_ids();
  // Namespace set copied verbatim from docx-rs xml_builder/comments.rs.
  w.declaration(true);
  w.start("w:comments");
  w.attr("xmlns:o", "urn:schemas-microsoft-com:office:office");
  w.attr("xmlns:r",
         "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
  w.attr("xmlns:v", "urn:schemas-microsoft-com:vml");
  w.attr("xmlns:w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
  w.attr("xmlns:w10", "urn:schemas-microsoft-com:office:word");
  w.attr("xmlns:wp",
         "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing");
  w.attr("xmlns:wps",
         "http://schemas.microsoft.com/office/word/2010/wordprocessingShape");
  w.attr("xmlns:wpg",
         "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup");
  w.attr("xmlns:mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
  w.attr("xmlns:wp14",
         "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing");
  w.attr("xmlns:w14", "http://schemas.microsoft.com/office/word/2010/wordml");
  w.attr("mc:Ignorable", "w14 wp14");
  for (std::size_t i = 0; i < comments_.size(); ++i) {
    comments_[i].build_to(w);
  }
  w.end();
}

void CommentRangeStart::build_to(xml::EventWriter& w) const {
  w.start("w:commentRangeStart").attr_uint("w:id", id_).end();
}

void CommentRangeEnd::build_to(xml::EventWriter& w) const {
  w.start("w:commentRangeEnd").attr_uint("w:id", id_).end();
}

void CommentReference::build_to(xml::EventWriter& w) const {
  w.start("w:commentReference").attr_uint("w:id", id_).end();
}

}  // namespace docx
