#include "docx/reader.h"

#include <pugixml.hpp>

#include <cstring>

namespace docx {
namespace {

/// docx-rs keeps text in its escaped form, so parsed character data (already
/// entity-decoded by the XML parser) is re-escaped when it enters the model.
std::string text_of(pugi::xml_node node) { return node.text().get(); }

const char* attr(pugi::xml_node node, const char* name) {
  const pugi::xml_attribute a = node.attribute(name);
  return a ? a.value() : nullptr;
}

bool has_child(pugi::xml_node node, const char* name) {
  for (pugi::xml_node child = node.first_child(); child; child = child.next_sibling()) {
    if (std::strcmp(child.name(), name) == 0) {
      return true;
    }
  }
  return false;
}

void parse_run_property(pugi::xml_node rpr, RunProperty& property) {
  for (pugi::xml_node el = rpr.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:b") == 0 && !has_child(el, "w:val")) {
      property.bold();
    } else if (std::strcmp(name, "w:i") == 0) {
      property.italic();
    } else if (std::strcmp(name, "w:u") == 0) {
      const char* val = attr(el, "w:val");
      property.underline(val != nullptr ? val : "single");
    } else if (std::strcmp(name, "w:strike") == 0) {
      property.strike();
    } else if (std::strcmp(name, "w:sz") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        property.size(static_cast<std::uint32_t>(std::atoi(val)));
      }
    } else if (std::strcmp(name, "w:color") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        property.color(val);
      }
    } else if (std::strcmp(name, "w:highlight") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        property.highlight(val);
      }
    } else if (std::strcmp(name, "w:rFonts") == 0) {
      RunFonts fonts;
      if (const char* v = attr(el, "w:ascii")) fonts.ascii(v);
      if (const char* v = attr(el, "w:hAnsi")) fonts.hi_ansi(v);
      if (const char* v = attr(el, "w:eastAsia")) fonts.east_asia(v);
      if (const char* v = attr(el, "w:cs")) fonts.cs(v);
      if (const char* v = attr(el, "w:hint")) fonts.hint(v);
      property.fonts(fonts);
    }
  }
}

void parse_run(pugi::xml_node rnode, Run& run) {
  RunProperty property;
  for (pugi::xml_node el = rnode.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:rPr") == 0) {
      parse_run_property(el, property);
    } else if (std::strcmp(name, "w:t") == 0) {
      run.add_text(Text(text_of(el)));
    } else if (std::strcmp(name, "w:br") == 0) {
      const char* type = attr(el, "w:type");
      if (type != nullptr && std::strcmp(type, "page") == 0) {
        run.add_break(BreakType::Page);
      } else if (type != nullptr && std::strcmp(type, "column") == 0) {
        run.add_break(BreakType::Column);
      } else {
        run.add_break(BreakType::TextWrapping);
      }
    } else if (std::strcmp(name, "w:tab") == 0) {
      run.add_tab(Tab());
    } else if (std::strcmp(name, "w:cr") == 0) {
      run.add_carriage_return();
    } else if (std::strcmp(name, "w:noBreakHyphen") == 0) {
      run.add_no_break_hyphen();
    } else if (std::strcmp(name, "w:softHyphen") == 0) {
      run.add_soft_hyphen();
    }
  }
  run.set_property(property);
}

void parse_paragraph_property(pugi::xml_node ppr, ParagraphProperty& property) {
  for (pugi::xml_node el = ppr.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:pStyle") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        property.style(val);
      }
    } else if (std::strcmp(name, "w:jc") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        if (std::strcmp(val, "center") == 0) property.alignment(AlignmentType::Center);
        else if (std::strcmp(val, "right") == 0) property.alignment(AlignmentType::Right);
        else if (std::strcmp(val, "both") == 0) property.alignment(AlignmentType::Both);
        else if (std::strcmp(val, "distribute") == 0) property.alignment(AlignmentType::Distribute);
        else property.alignment(AlignmentType::Left);
      }
    } else if (std::strcmp(name, "w:outlineLvl") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        property.outline_lvl(static_cast<std::size_t>(std::atoi(val)));
      }
    } else if (std::strcmp(name, "w:keepNext") == 0) {
      property.keep_next();
    } else if (std::strcmp(name, "w:keepLines") == 0) {
      property.keep_lines();
    } else if (std::strcmp(name, "w:pageBreakBefore") == 0) {
      property.page_break_before();
    }
  }
}

Paragraph parse_paragraph(pugi::xml_node pnode) {
  Paragraph paragraph;
  const char* para_id = attr(pnode, "w14:paraId");
  if (para_id != nullptr) {
    paragraph.id(para_id);
  }

  for (pugi::xml_node el = pnode.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:pPr") == 0) {
      ParagraphProperty property;
      parse_paragraph_property(el, property);
      paragraph.property() = property;
    } else if (std::strcmp(name, "w:r") == 0) {
      Run run;
      parse_run(el, run);
      paragraph.add_run(run);
    } else if (std::strcmp(name, "w:bookmarkStart") == 0) {
      const char* id = attr(el, "w:id");
      const char* id_name = attr(el, "w:name");
      if (id != nullptr) {
        paragraph.add_bookmark_start(static_cast<std::size_t>(std::atoi(id)),
                                     id_name != nullptr ? id_name : "");
      }
    } else if (std::strcmp(name, "w:bookmarkEnd") == 0) {
      const char* id = attr(el, "w:id");
      if (id != nullptr) {
        paragraph.add_bookmark_end(static_cast<std::size_t>(std::atoi(id)));
      }
    }
  }
  return paragraph;
}

void parse_section_property(pugi::xml_node sect, SectionProperty& section) {
  for (pugi::xml_node el = sect.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:pgSz") == 0) {
      const char* w = attr(el, "w:w");
      const char* h = attr(el, "w:h");
      if (w != nullptr && h != nullptr) {
        PageSize size(static_cast<std::uint32_t>(std::atoi(w)),
                      static_cast<std::uint32_t>(std::atoi(h)));
        if (const char* orient = attr(el, "w:orient")) {
          size.orientation(std::strcmp(orient, "landscape") == 0
                               ? PageOrientationType::Landscape
                               : PageOrientationType::Portrait);
        }
        section.page_size(size);
      }
    } else if (std::strcmp(name, "w:pgMar") == 0) {
      PageMargin margin;
      if (const char* v = attr(el, "w:top")) margin.top = std::atoi(v);
      if (const char* v = attr(el, "w:bottom")) margin.bottom = std::atoi(v);
      if (const char* v = attr(el, "w:left")) margin.left = std::atoi(v);
      if (const char* v = attr(el, "w:right")) margin.right = std::atoi(v);
      if (const char* v = attr(el, "w:header")) margin.header = std::atoi(v);
      if (const char* v = attr(el, "w:footer")) margin.footer = std::atoi(v);
      if (const char* v = attr(el, "w:gutter")) margin.gutter = std::atoi(v);
      section.page_margin(margin);
    } else if (std::strcmp(name, "w:titlePg") == 0) {
      section.title_pg();
    }
  }
}

/// Parse a whole `word/document.xml` into the builder model.
Docx parse_document_xml(const std::string& xml) {
  pugi::xml_document document;
  const pugi::xml_parse_result result = document.load_buffer(xml.data(), xml.size());
  if (!result) {
    throw ReadDocxError(std::string("cannot parse word/document.xml: ") + result.description());
  }

  pugi::xml_node root = document.document_element();
  if (std::strcmp(root.name(), "w:document") != 0) {
    throw ReadDocxError("unexpected root element in word/document.xml");
  }

  Docx builder;
  docx::Document built;

  for (pugi::xml_node body = root.first_child(); body; body = body.next_sibling()) {
    if (std::strcmp(body.name(), "w:body") != 0) {
      continue;
    }
    for (pugi::xml_node node = body.first_child(); node; node = node.next_sibling()) {
      const char* name = node.name();
      if (std::strcmp(name, "w:p") == 0) {
        built.add_paragraph(parse_paragraph(node));
      } else if (std::strcmp(name, "w:sectPr") == 0) {
        parse_section_property(node, built.section_property());
      }
    }
  }

  builder.document(built);
  return builder;
}

}  // namespace

Docx read_docx(const std::string& path) {
  ZipReader zip(path);
  if (!zip.has("word/document.xml")) {
    throw ReadDocxError("not a docx package (word/document.xml is missing): " + path);
  }
  return parse_document_xml(zip.read("word/document.xml"));
}

Docx read_docx(const std::vector<std::uint8_t>& bytes) {
  ZipReader zip(bytes);
  if (!zip.has("word/document.xml")) {
    throw ReadDocxError("not a docx package (word/document.xml is missing)");
  }
  return parse_document_xml(zip.read("word/document.xml"));
}

Docx read_docx(const void* data, std::size_t size) {
  if (data == nullptr || size == 0) {
    throw ReadDocxError("empty docx buffer");
  }
  const std::uint8_t* begin = static_cast<const std::uint8_t*>(data);
  return read_docx(std::vector<std::uint8_t>(begin, begin + size));
}

}  // namespace docx
