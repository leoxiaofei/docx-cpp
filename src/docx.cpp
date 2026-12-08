#include "docx/docx.h"

#include <algorithm>
#include <functional>
#include <set>

#include "docx/build_xml.h"
#include "docx/escape.h"

namespace docx {
namespace {

const char* const kRelTypeBase =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const char* const kPackageRelBase =
    "http://schemas.openxmlformats.org/package/2006/relationships/";

const char* const kContentTypeMain =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
const char* const kContentTypeStyles =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";
const char* const kContentTypeSettings =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";
const char* const kContentTypeNumbering =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
const char* const kContentTypeFontTable =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml";
const char* const kContentTypeHeader =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
const char* const kContentTypeFooter =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";
const char* const kContentTypeCore =
    "application/vnd.openxmlformats-package.core-properties+xml";
const char* const kContentTypeApp =
    "application/vnd.openxmlformats-officedocument.extended-properties+xml";
const char* const kContentTypeCustom =
    "application/vnd.openxmlformats-officedocument.custom-properties+xml";
const char* const kRelTypeCommentsExtended =
    "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";
const char* const kContentTypeCommentsExtended =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml";
const char* const kContentTypeComments =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";
const char* const kContentTypeFootnotes =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml";

std::string number_suffix(std::size_t index) { return std::to_string(index + 1); }

/// Registers every external hyperlink reachable from `paragraph` as a
/// relationship, so `<w:hyperlink r:id="rIdHyperlinkN">` resolves instead of
/// dangling. Internal anchors address a bookmark and need no relationship.
std::size_t collect_hyperlinks(const Paragraph& paragraph, Rels& rels) {
  const std::vector<ParagraphChild>& children = paragraph.children();
  std::size_t added = 0;
  for (std::size_t i = 0; i < children.size(); ++i) {
    if (children[i].kind() != ParagraphChild::Kind::Hyperlink) {
      continue;
    }
    const Hyperlink& link = children[i].hyperlink();
    if (link.type() != HyperlinkType::External || link.rid().empty()) {
      continue;
    }
    // A reader preserves the original `r:id`, which in real Word documents is
    // often a numeric `rIdN`. Never emit the same Id twice.
    if (rels.has_id(link.rid())) {
      continue;
    }
    rels.add_relationship(Relationship(escape_owned(link.rid()),
                                       std::string(kRelTypeBase) + "hyperlink",
                                       link.link())
                              .target_mode("External"));
    ++added;
  }
  return added;
}

/// Reserve relationship ids that came from the source package and must not be
/// reused for parts generated here.
void collect_hyperlink_ids(const std::vector<ParagraphChild>& children,
                           std::set<std::string>& ids) {
  for (std::size_t i = 0; i < children.size(); ++i) {
    if (children[i].kind() != ParagraphChild::Kind::Hyperlink) {
      continue;
    }
    const Hyperlink& link = children[i].hyperlink();
    if (link.type() == HyperlinkType::External && !link.rid().empty()) {
      ids.insert(link.rid());
    }
    collect_hyperlink_ids(link.children(), ids);
  }
}

void collect_hyperlink_ids(const Paragraph& paragraph, std::set<std::string>& ids) {
  collect_hyperlink_ids(paragraph.children(), ids);
}

/// Visit every paragraph reachable from a document child.
///
/// Pictures and hyperlinks live in paragraphs, and paragraphs live in table
/// cells, nested tables and content controls as well as in the body. Walking
/// only the top-level paragraphs left `<w:drawing r:embed=...>` and
/// `<w:hyperlink r:id=...>` inside a table pointing at relationships that were
/// never created -- which is a broken picture and a dead link in Word.
template <class Visit>
void for_each_paragraph(const DocumentChild& child, Visit&& visit);

template <class Visit>
void for_each_paragraph(const HeaderChild& child, Visit&& visit);

template <class Visit>
void for_each_table_paragraph(const Table& table, Visit& visit);

template <class Visit>
void for_each_cell_paragraph(const TableCell& cell, Visit& visit) {
  const std::vector<TableCellContent> children = cell.children();
  for (std::size_t i = 0; i < children.size(); ++i) {
    if (children[i].kind() == TableCellContent::Kind::Paragraph) {
      visit(children[i].paragraph());
    } else {
      for_each_table_paragraph(children[i].table(), visit);
    }
  }
}

template <class Visit>
void for_each_table_paragraph(const Table& table, Visit& visit) {
  const std::vector<TableRow>& rows = table.rows();
  for (std::size_t r = 0; r < rows.size(); ++r) {
    const std::vector<TableCell>& cells = rows[r].cells();
    for (std::size_t c = 0; c < cells.size(); ++c) {
      for_each_cell_paragraph(cells[c], visit);
    }
  }
}

template <class Visit>
void for_each_paragraph(const DocumentChild& child, Visit&& visit) {
  switch (child.kind()) {
    case DocumentChild::Kind::Paragraph:
      visit(child.paragraph());
      break;
    case DocumentChild::Kind::Table:
      for_each_table_paragraph(child.table(), visit);
      break;
    case DocumentChild::Kind::Sdt:
      for (std::size_t i = 0; i < child.sdt().children().size(); ++i) {
        for_each_paragraph(child.sdt().children()[i], visit);
      }
      break;
    default:
      break;
  }
}

template <class Visit>
void for_each_paragraph(const HeaderChild& child, Visit&& visit) {
  if (child.kind() == HeaderChild::Kind::Paragraph) {
    visit(child.paragraph());
  } else {
    for_each_table_paragraph(child.table(), visit);
  }
}

/// Extension of an encoded image, decided by its magic bytes.
///
/// A `Pic` keeps the bytes only, and the reader hands back exactly what the
/// package contained — a JPEG just as readily as a PNG. Naming every media part
/// `.png` and declaring `image/png` makes the package lie about its own content.
const char* image_extension(const std::string& bytes) {
  if (bytes.size() >= 8 && bytes.compare(0, 8, "\x89PNG\r\n\x1a\n", 8) == 0) {
    return "png";
  }
  if (bytes.size() >= 3 && bytes.compare(0, 3, "\xFF\xD8\xFF", 3) == 0) {
    return "jpeg";
  }
  if (bytes.size() >= 6 && (bytes.compare(0, 6, "GIF87a", 6) == 0 ||
                            bytes.compare(0, 6, "GIF89a", 6) == 0)) {
    return "gif";
  }
  if (bytes.size() >= 2 && bytes.compare(0, 2, "BM", 2) == 0) {
    return "bmp";
  }
  if (bytes.size() >= 4 && (bytes.compare(0, 4, "II*\0", 4) == 0 ||
                            bytes.compare(0, 4, "MM\0*", 4) == 0)) {
    return "tiff";
  }
  return "png";  // the docx-rs default
}

const char* image_content_type(const char* extension) {
  const std::string name(extension);
  if (name == "jpeg") return "image/jpeg";
  if (name == "gif") return "image/gif";
  if (name == "bmp") return "image/bmp";
  if (name == "tiff") return "image/tiff";
  return "image/png";
}

/// `<w:fonts … />` — docx-rs writes an empty font table unless fonts are added.
std::string build_font_table() {
  std::string out;
  xml::EventWriter w(512);
  w.declaration(true);
  w.start("w:fonts");
  w.attr("xmlns:r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
  w.attr("xmlns:w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
  w.end();
  return w.into_inner();
}

void collect_paragraph_images(const Paragraph& paragraph,
                              std::vector<std::pair<std::string, std::string> >& out);

void collect_child_images(const ParagraphChild& child,
                          std::vector<std::pair<std::string, std::string> >& out) {
  if (child.kind() == ParagraphChild::Kind::Run) {
    const std::vector<RunChild>& children = child.run().children();
    for (std::size_t i = 0; i < children.size(); ++i) {
      if (children[i].kind() != RunChild::Kind::Drawing) {
        continue;
      }
      const Drawing* drawing = children[i].drawing();
      if (drawing != nullptr && !drawing->pic().data().empty()) {
        out.push_back(std::make_pair(drawing->pic().id(), drawing->pic().data()));
      }
    }
  } else if (child.kind() == ParagraphChild::Kind::Hyperlink) {
    const std::vector<ParagraphChild>& runs = child.hyperlink().children();
    for (std::size_t i = 0; i < runs.size(); ++i) {
      collect_child_images(runs[i], out);
    }
  }
}

void collect_paragraph_images(const Paragraph& paragraph,
                              std::vector<std::pair<std::string, std::string> >& out) {
  const std::vector<ParagraphChild>& children = paragraph.children();
  for (std::size_t i = 0; i < children.size(); ++i) {
    collect_child_images(children[i], out);
  }
}

}  // namespace

// ---------------------------------------------------------------------------
// XMLDocx
// ---------------------------------------------------------------------------
void XMLDocx::pack_to(ZipWriter& zip) const {
  zip.add_dir("word/");
  zip.add_dir("word/_rels");
  zip.add_dir("_rels/");
  zip.add_dir("docProps/");

  zip.add_file("[Content_Types].xml", content_type);
  zip.add_file("_rels/.rels", rels);
  zip.add_file("docProps/app.xml", app);
  zip.add_file("docProps/core.xml", core);
  zip.add_file("docProps/custom.xml", custom);
  zip.add_file("word/_rels/document.xml.rels", document_rels);
  zip.add_file("word/document.xml", document);
  zip.add_file("word/styles.xml", styles);
  zip.add_file("word/settings.xml", settings);
  zip.add_file("word/fontTable.xml", font_table);
  zip.add_file("word/numbering.xml", numberings);
  zip.add_file("word/comments.xml", comments);
  if (!comments_extended.empty()) {
    zip.add_file("word/commentsExtended.xml", comments_extended);
  }
  zip.add_file("word/footnotes.xml", footnotes);

  for (std::size_t i = 0; i < extra_parts.size(); ++i) {
    zip.add_file(extra_parts[i].name, extra_parts[i].content);
  }

  if (!media.empty()) {
    zip.add_dir("word/media/");
    for (std::size_t i = 0; i < media.size(); ++i) {
      zip.add_file("word/media/" + media[i].first, media[i].second);
    }
  }

  for (std::size_t i = 0; i < headers.size(); ++i) {
    zip.add_file("word/header" + number_suffix(i) + ".xml", headers[i]);
    if (i < headers_rels.size() && !headers_rels[i].empty()) {
      zip.add_file("word/_rels/header" + number_suffix(i) + ".xml.rels", headers_rels[i]);
    }
  }
  for (std::size_t i = 0; i < footers.size(); ++i) {
    zip.add_file("word/footer" + number_suffix(i) + ".xml", footers[i]);
    if (i < footers_rels.size() && !footers_rels[i].empty()) {
      zip.add_file("word/_rels/footer" + number_suffix(i) + ".xml.rels", footers_rels[i]);
    }
  }
}

void XMLDocx::pack(const std::string& path) const {
  ZipWriter zip = ZipWriter::create_file(path);
  pack_to(zip);
  zip.finish();
}

std::string XMLDocx::pack_to_string() const {
  ZipWriter zip = ZipWriter::create_memory();
  pack_to(zip);
  zip.finish();
  return zip.take_buffer();
}

// ---------------------------------------------------------------------------
// Docx
// ---------------------------------------------------------------------------
Docx::Docx() {
  core_props_.created = "2021-01-01T00:00:00Z";
  core_props_.updated = "2021-01-01T00:00:00Z";
  core_props_.creator = "docx-cpp";
  core_props_.last_modified_by = "docx-cpp";
  core_props_.revision = "1";
}

Docx& Docx::header(const Header& h) {
  headers_.push_back(h);
  header_types_.push_back(HeaderFooterType::Default);
  return *this;
}

Docx& Docx::first_header(const Header& h) {
  headers_.push_back(h);
  header_types_.push_back(HeaderFooterType::First);
  return *this;
}

Docx& Docx::even_header(const Header& h) {
  headers_.push_back(h);
  header_types_.push_back(HeaderFooterType::Even);
  return *this;
}

Docx& Docx::footer(const Footer& f) {
  footers_.push_back(f);
  footer_types_.push_back(HeaderFooterType::Default);
  return *this;
}

Docx& Docx::first_footer(const Footer& f) {
  footers_.push_back(f);
  footer_types_.push_back(HeaderFooterType::First);
  return *this;
}

Docx& Docx::even_footer(const Footer& f) {
  footers_.push_back(f);
  footer_types_.push_back(HeaderFooterType::Even);
  return *this;
}

Docx& Docx::page_size(std::uint32_t w, std::uint32_t h) {
  SectionProperty& sp = document_.section_property();
  sp.page_size(PageSize(w, h));
  return *this;
}

Docx& Docx::page_margin(const PageMargin& m) {
  document_.section_property().page_margin(m);
  return *this;
}

Docx& Docx::page_orient(PageOrientationType o) {
  PageSize size = document_.section_property().page_size();
  size.orientation(o);
  document_.section_property().page_size(size);
  return *this;
}

Docx& Docx::title_pg() {
  document_.section_property().title_pg();
  return *this;
}

Docx& Docx::created_at(const std::string& date) {
  core_props_.created = date;
  return *this;
}

Docx& Docx::updated_at(const std::string& date) {
  core_props_.updated = date;
  return *this;
}

Docx& Docx::title(const std::string& value) {
  core_props_.title = value;
  return *this;
}

Docx& Docx::creator(const std::string& value) {
  core_props_.creator = value;
  return *this;
}

Docx& Docx::custom_property(const std::string& name, const std::string& value) {
  custom_props_.add_property(name, value);
  return *this;
}

Docx& Docx::doc_id(const std::string& id) {
  // docx-rs stores this on the settings part (`<w15:docId>`), not on the body.
  settings_.doc_id(id);
  return *this;
}

XMLDocx Docx::build() {
  XMLDocx out;

  // Pictures are collected before any part relationship id is handed out: their
  // ids come from the model (the `a:blip r:embed` value a reader preserved), and
  // the ids invented here for package parts must not collide with them.
  std::vector<std::pair<std::string, std::string> > body_pictures;
  for (std::size_t i = 0; i < document_.children().size(); ++i) {
    for_each_paragraph(document_.children()[i],
                       [&body_pictures](const Paragraph& paragraph) {
                         collect_paragraph_images(paragraph, body_pictures);
                       });
  }
  std::set<std::string> taken_ids;
  for (std::size_t i = 0; i < body_pictures.size(); ++i) {
    taken_ids.insert(body_pictures[i].first);
  }
  for (std::size_t i = 0; i < document_.children().size(); ++i) {
    for_each_paragraph(document_.children()[i],
                       [&taken_ids](const Paragraph& paragraph) {
                         collect_hyperlink_ids(paragraph, taken_ids);
                       });
  }
  for (std::size_t i = 0; i < extra_parts_.size(); ++i) {
    if (!extra_parts_[i].rel_id.empty()) {
      taken_ids.insert(extra_parts_[i].rel_id);
    }
  }

  // --- relationships inside word/ -----------------------------------------
  DocumentRels document_rels;
  std::uint32_t next_rel = 1;
  const std::function<std::string()> alloc_rel_id = [&next_rel, &taken_ids]() -> std::string {
    for (;;) {
      const std::string candidate = "rId" + std::to_string(next_rel++);
      if (taken_ids.find(candidate) == taken_ids.end()) {
        return candidate;
      }
    }
  };

  document_rels.add_relationship(
      Relationship(alloc_rel_id(), std::string(kRelTypeBase) + "styles", "styles.xml"));
  document_rels.add_relationship(
      Relationship(alloc_rel_id(), std::string(kRelTypeBase) + "settings", "settings.xml"));
  document_rels.add_relationship(
      Relationship(alloc_rel_id(), std::string(kRelTypeBase) + "numbering", "numbering.xml"));
  document_rels.add_relationship(
      Relationship(alloc_rel_id(), std::string(kRelTypeBase) + "fontTable", "fontTable.xml"));

  // Header/footer parts get their ids from the section property.
  SectionProperty& section = document_.section_property();
  for (std::size_t i = 0; i < headers_.size(); ++i) {
    const std::string rel_id = alloc_rel_id();
    document_rels.add_relationship(
        Relationship(rel_id, std::string(kRelTypeBase) + "header",
                     "header" + number_suffix(i) + ".xml"));
    section.header_reference(header_types_[i], rel_id);
  }
  for (std::size_t i = 0; i < footers_.size(); ++i) {
    const std::string rel_id = alloc_rel_id();
    document_rels.add_relationship(
        Relationship(rel_id, std::string(kRelTypeBase) + "footer",
                     "footer" + number_suffix(i) + ".xml"));
    section.footer_reference(footer_types_[i], rel_id);
  }

  // External hyperlinks used in the body need relationship entries.
  for (std::size_t i = 0; i < document_.children().size(); ++i) {
    for_each_paragraph(document_.children()[i],
                       [&document_rels](const Paragraph& paragraph) {
                         collect_hyperlinks(paragraph, document_rels);
                       });
  }

  // Comments and footnotes are always present as parts, as in docx-rs.
  document_rels.add_relationship(Relationship(alloc_rel_id(),
                                              std::string(kRelTypeBase) + "comments",
                                              "comments.xml"));
  document_rels.add_relationship(Relationship(alloc_rel_id(),
                                              std::string(kRelTypeBase) + "footnotes",
                                              "footnotes.xml"));
  // Only written when the document actually has the part: docx-rs never emits
  // it, so adding it unconditionally would change every existing package.
  const bool has_comments_extended = comments_extended_.size() > 0;
  if (has_comments_extended) {
    document_rels.add_relationship(
        Relationship(alloc_rel_id(), kRelTypeCommentsExtended, "commentsExtended.xml"));
  }

  // Parts we do not model keep the relationship id the document already uses.
  for (std::size_t i = 0; i < extra_parts_.size(); ++i) {
    const XMLDocx::ExtraPart& part = extra_parts_[i];
    if (!part.rel_id.empty() && !document_rels.has_id(part.rel_id)) {
      document_rels.add_relationship(
          Relationship(escape_owned(part.rel_id), escape_owned(part.rel_type),
                       escape_owned(part.rel_target)));
    }
  }

  // Body pictures: named imageN.png in document order and registered under the
  // relationship id the drawing already references.
  std::vector<std::pair<std::string, std::string> > media;
  std::size_t media_index = 0;
  for (std::size_t i = 0; i < body_pictures.size(); ++i) {
    if (document_rels.has_id(body_pictures[i].first)) {
      continue;
    }
    const std::string file = "image" + number_suffix(media_index++) + "." +
                             image_extension(body_pictures[i].second);
    document_rels.add_relationship(Relationship(
        body_pictures[i].first, std::string(kRelTypeBase) + "image", "media/" + file));
    media.push_back(std::make_pair(file, body_pictures[i].second));
  }

  // --- package rels --------------------------------------------------------
  Rels package_rels;
  package_rels.add_relationship(Relationship(
      "rId1", std::string(kRelTypeBase) + "officeDocument", "word/document.xml"));
  package_rels.add_relationship(Relationship(
      "rId2", std::string(kPackageRelBase) + "metadata/core-properties",
      "docProps/core.xml"));
  package_rels.add_relationship(Relationship(
      "rId3", std::string(kRelTypeBase) + "extended-properties", "docProps/app.xml"));
  package_rels.add_relationship(Relationship(
      "rId4", std::string(kRelTypeBase) + "custom-properties", "docProps/custom.xml"));

  // --- content types -------------------------------------------------------
  ContentTypes content_types;
  content_types.add_default("rels",
                            "application/vnd.openxmlformats-package.relationships+xml");
  content_types.add_default("xml", "application/xml");
  content_types.add_default("png", "image/png");
  // Media defaults are added after the header/footer media walk below, so an
  // image that lives only in a header still gets its Content_Types entry.

  content_types.add_override("/word/document.xml", kContentTypeMain);
  content_types.add_override("/word/styles.xml", kContentTypeStyles);
  content_types.add_override("/word/settings.xml", kContentTypeSettings);
  content_types.add_override("/word/comments.xml", kContentTypeComments);
  if (has_comments_extended) {
    content_types.add_override("/word/commentsExtended.xml", kContentTypeCommentsExtended);
  }
  content_types.add_override("/word/footnotes.xml", kContentTypeFootnotes);
  content_types.add_override("/word/numbering.xml", kContentTypeNumbering);
  content_types.add_override("/word/fontTable.xml", kContentTypeFontTable);
  content_types.add_override("/docProps/core.xml", kContentTypeCore);
  content_types.add_override("/docProps/app.xml", kContentTypeApp);
  content_types.add_override("/docProps/custom.xml", kContentTypeCustom);
  for (std::size_t i = 0; i < headers_.size(); ++i) {
    content_types.add_override("/word/header" + number_suffix(i) + ".xml", kContentTypeHeader);
  }
  for (std::size_t i = 0; i < footers_.size(); ++i) {
    content_types.add_override("/word/footer" + number_suffix(i) + ".xml", kContentTypeFooter);
  }
  // Parts carried through unchanged keep an explicit content type.
  for (std::size_t i = 0; i < extra_parts_.size(); ++i) {
    content_types.add_override("/" + escape_owned(extra_parts_[i].name),
                               escape_owned(extra_parts_[i].content_type));
  }

  // --- parts ---------------------------------------------------------------
  out.document = document_.build();
  out.styles = styles_.build();
  out.settings = settings_.build();
  out.numberings = numberings_.build();
  out.font_table = build_font_table();
  out.comments = comments_.build();
  if (has_comments_extended) {
    out.comments_extended = comments_extended_.build();
  }
  out.footnotes = footnotes_.build();
  out.extra_parts = extra_parts_;
  out.rels = package_rels.build();
  out.document_rels = document_rels.build();
  out.core = DocPropsCore(core_props_).build();
  out.app = DocPropsApp().build();
  out.custom = custom_props_.build();

  out.headers.reserve(headers_.size());
  out.headers_rels.resize(headers_.size());
  for (std::size_t i = 0; i < headers_.size(); ++i) {
    out.headers.push_back(headers_[i].build());

    HeaderRels header_rels;
    std::size_t entries = 0;
    std::vector<std::pair<std::string, std::string> > pictures;
    for (std::size_t j = 0; j < headers_[i].children().size(); ++j) {
      for_each_paragraph(headers_[i].children()[j],
                         [&](const Paragraph& paragraph) {
                           entries += collect_hyperlinks(paragraph, header_rels);
                           collect_paragraph_images(paragraph, pictures);
                         });
    }
    for (std::size_t j = 0; j < pictures.size(); ++j) {
      const std::string file = "image" + number_suffix(media_index++) + "." +
                               image_extension(pictures[j].second);
      header_rels.add_relationship(Relationship(
          pictures[j].first, std::string(kRelTypeBase) + "image", "media/" + file));
      media.push_back(std::make_pair(file, pictures[j].second));
      ++entries;
    }
    if (entries > 0) {
      out.headers_rels[i] = header_rels.build();
    }
  }

  out.footers.reserve(footers_.size());
  out.footers_rels.resize(footers_.size());
  for (std::size_t i = 0; i < footers_.size(); ++i) {
    out.footers.push_back(footers_[i].build());

    FooterRels footer_rels;
    std::size_t entries = 0;
    std::vector<std::pair<std::string, std::string> > pictures;
    for (std::size_t j = 0; j < footers_[i].children().size(); ++j) {
      for_each_paragraph(footers_[i].children()[j],
                         [&](const Paragraph& paragraph) {
                           entries += collect_hyperlinks(paragraph, footer_rels);
                           collect_paragraph_images(paragraph, pictures);
                         });
    }
    for (std::size_t j = 0; j < pictures.size(); ++j) {
      const std::string file = "image" + number_suffix(media_index++) + "." +
                               image_extension(pictures[j].second);
      footer_rels.add_relationship(Relationship(
          pictures[j].first, std::string(kRelTypeBase) + "image", "media/" + file));
      media.push_back(std::make_pair(file, pictures[j].second));
      ++entries;
    }
    if (entries > 0) {
      out.footers_rels[i] = footer_rels.build();
    }
  }
  // Header and footer pictures were appended to `media` above. Declare their
  // extensions now, after every media part is known, and only then serialize
  // [Content_Types].xml.
  std::set<std::string> declared_extensions;
  declared_extensions.insert("png");
  for (std::size_t i = 0; i < media.size(); ++i) {
    const std::string& name = media[i].first;
    const std::size_t dot = name.find_last_of('.');
    if (dot == std::string::npos) {
      continue;
    }
    const std::string extension = name.substr(dot + 1);
    if (declared_extensions.insert(extension).second) {
      content_types.add_default(extension, image_content_type(extension.c_str()));
    }
  }
  out.content_type = content_types.build();
  out.media = media;
  return out;
}

void Docx::pack(const std::string& path) { build().pack(path); }

std::string Docx::pack_to_string() { return build().pack_to_string(); }

}  // namespace docx
