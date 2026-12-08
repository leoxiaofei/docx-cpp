#include "docx/footnotes.h"

namespace docx {
namespace {

/// Namespace set copied verbatim from docx-rs xml_builder/footnotes.rs.
void write_footnotes_root(xml::EventWriter& w) {
  w.start("w:footnotes");
  w.attr("xmlns:wpc", "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas");
  w.attr("xmlns:cx", "http://schemas.microsoft.com/office/drawing/2014/chartex");
  w.attr("xmlns:cx1", "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex");
  w.attr("xmlns:cx2", "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex");
  w.attr("xmlns:cx3", "http://schemas.microsoft.com/office/drawing/2016/5/9/chartex");
  w.attr("xmlns:cx4", "http://schemas.microsoft.com/office/drawing/2016/5/10/chartex");
  w.attr("xmlns:cx5", "http://schemas.microsoft.com/office/drawing/2016/5/11/chartex");
  w.attr("xmlns:cx6", "http://schemas.microsoft.com/office/drawing/2016/5/12/chartex");
  w.attr("xmlns:cx7", "http://schemas.microsoft.com/office/drawing/2016/5/13/chartex");
  w.attr("xmlns:cx8", "http://schemas.microsoft.com/office/drawing/2016/5/14/chartex");
  w.attr("xmlns:mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
  w.attr("xmlns:aink", "http://schemas.microsoft.com/office/drawing/2016/ink");
  w.attr("xmlns:am3d", "http://schemas.microsoft.com/office/drawing/2017/model3d");
  w.attr("xmlns:o", "urn:schemas-microsoft-com:office:office");
  w.attr("xmlns:oel", "http://schemas.microsoft.com/office/2019/extlst");
  w.attr("xmlns:r",
         "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
  w.attr("xmlns:m", "http://schemas.openxmlformats.org/officeDocument/2006/math");
  w.attr("xmlns:v", "urn:schemas-microsoft-com:vml");
  w.attr("xmlns:wp14",
         "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing");
  w.attr("xmlns:wp",
         "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing");
  w.attr("xmlns:w10", "urn:schemas-microsoft-com:office:word");
  w.attr("xmlns:w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
  w.attr("xmlns:w14", "http://schemas.microsoft.com/office/word/2010/wordml");
  w.attr("xmlns:w15", "http://schemas.microsoft.com/office/word/2012/wordml");
  w.attr("xmlns:w16cex", "http://schemas.microsoft.com/office/word/2018/wordml/cex");
  w.attr("xmlns:w16cid", "http://schemas.microsoft.com/office/word/2016/wordml/cid");
  w.attr("xmlns:w16", "http://schemas.microsoft.com/office/word/2018/wordml");
  w.attr("xmlns:w16du",
         "http://schemas.microsoft.com/office/word/2023/wordml/word16du");
  w.attr("xmlns:w16sdtdh",
         "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash");
  w.attr("xmlns:w16se",
         "http://schemas.microsoft.com/office/word/2015/wordml/symex");
  w.attr("xmlns:wpg",
         "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup");
  w.attr("xmlns:wpi",
         "http://schemas.microsoft.com/office/word/2010/wordprocessingInk");
  w.attr("xmlns:wne", "http://schemas.microsoft.com/office/word/2006/wordml");
  w.attr("xmlns:wps",
         "http://schemas.microsoft.com/office/word/2010/wordprocessingShape");
  w.attr("mc:Ignorable", "w14 w15 w16se w16cid w16 w16cex w16sdtdh w16du wp14");
}

}  // namespace

void Footnote::build_to(xml::EventWriter& w) const {
  w.start("w:footnote").attr_uint("w:id", id_);
  for (std::size_t i = 0; i < children_.size(); ++i) {
    children_[i].build_to(w);
  }
  w.end();
}

void Footnotes::build_to(xml::EventWriter& w) const {
  w.assign_para_ids();
  w.declaration(true);
  write_footnotes_root(w);
  for (std::size_t i = 0; i < footnotes_.size(); ++i) {
    footnotes_[i].build_to(w);
  }
  w.end();
}

void FootnoteReference::build_to(xml::EventWriter& w) const {
  w.start("w:footnoteReference").attr_uint("w:id", id_).end();
}

}  // namespace docx
