// Reading existing .docx packages back into the document model.
//
// Mirrors docx-rs `read_docx` (src/reader/read_docx.rs): the Rust crate parses
// a package and returns the same `Docx` builder type it writes, so a document
// can be read, modified and written again.
//
// Three rules shape this file:
//
//   * Every part is parsed on its own. A part that is not in the package is
//     skipped (a missing `word/styles.xml` is not an error), a relationship
//     that cannot be resolved degrades to plain content, and any element the
//     parser does not know is ignored.
//   * Only a broken package raises: `word/document.xml` missing, or a part that
//     is present but whose XML does not parse. The message always names the
//     part, e.g. "cannot parse word/styles.xml: ...".
//   * The model keeps text escaped (docx-rs escapes at construction and its
//     writer emits the stored bytes verbatim), so parsed character data - which
//     the XML parser has already entity-decoded - goes through the escaping
//     constructors again. That is what makes `&amp;` survive a round trip.
//
// Known limitations, all of them outside the scope of the current model: a
// table nested inside a table cell is skipped (`TableCell` stores paragraphs
// only), and so is a table wrapped in a block-level container (`w:sdt`,
// `w:ins`, `w:customXml`, `w:altChunk`, ...) because only direct body, header,
// footer and cell children are walked; a `w:hyperlink`'s relationship id is
// reallocated on read (the `Hyperlink` constructor owns the id and the model has
// no setter); and only the final body-level `<w:sectPr>` is modelled.
#include "docx/reader.h"

#include <pugixml.hpp>

#include <algorithm>
#include <cstdint>
#include <cstdlib>
#include <cstring>
#include <map>
#include <sstream>
#include <string>
#include <utility>
#include <vector>

#include "docx/comments.h"
#include "docx/document.h"
#include "docx/footnotes.h"
#include "docx/numbering.h"
#include "docx/paragraph.h"
#include "docx/section_property.h"
#include "docx/styles.h"
#include "docx/table.h"
#include "docx/types.h"
#include "docx/zipper.h"

namespace docx {
namespace {

const char* const kDocumentPart = "word/document.xml";
const char* const kDocumentRelsPart = "word/_rels/document.xml.rels";
const char* const kStylesPart = "word/styles.xml";
const char* const kNumberingPart = "word/numbering.xml";
const char* const kCommentsPart = "word/comments.xml";
const char* const kCommentsExtendedPart = "word/commentsExtended.xml";
const char* const kFootnotesPart = "word/footnotes.xml";

// ---------------------------------------------------------------------------
// XML helpers
// ---------------------------------------------------------------------------

/// Attribute value, or nullptr when the attribute is absent.
const char* attr(pugi::xml_node node, const char* name) {
  const pugi::xml_attribute attribute = node.attribute(name);
  return attribute ? attribute.value() : nullptr;
}

std::string attr_string(pugi::xml_node node, const char* name) {
  const char* value = attr(node, name);
  return value != nullptr ? std::string(value) : std::string();
}

int attr_int(pugi::xml_node node, const char* name, int fallback = 0) {
  const char* value = attr(node, name);
  return value != nullptr ? std::atoi(value) : fallback;
}

/// Non-negative integer value (`std::size_t` target, like docx-rs
/// `Option<usize>`). False for a negative or unparsable value: casting a
/// negative twip to `std::size_t` would wrap into a huge number and make the
/// package change every time it is read and written again.
bool parse_size(const char* text, std::size_t& out) {
  if (text == nullptr || *text == '\0' || *text == '-') {
    return false;
  }
  char* end = nullptr;
  const unsigned long long value = std::strtoull(text, &end, 10);
  if (end == text) {
    return false;
  }
  out = static_cast<std::size_t>(value);
  return true;
}

/// `<w:x w:val="1|true|on"/>` truthiness for an attribute value.
bool attribute_true(pugi::xml_node node, const char* name) {
  const char* value = attr(node, name);
  if (value == nullptr) {
    return false;
  }
  return std::strcmp(value, "0") != 0 && std::strcmp(value, "false") != 0 &&
         std::strcmp(value, "off") != 0;
}

/// `<w:b />` is on when it carries no `w:val`; `w:val="false"` turns it off.
/// This is the OOXML "on/off property with a toggle value" shape shared by
/// `w:b`, `w:i`, `w:strike`, `w:caps`, `w:semiHidden`, ...
bool toggle_value(pugi::xml_node node) {
  const char* value = attr(node, "w:val");
  if (value == nullptr) {
    return true;
  }
  return std::strcmp(value, "0") != 0 && std::strcmp(value, "false") != 0 &&
         std::strcmp(value, "off") != 0;
}

/// Same decoding for an attribute value that was already read out.
bool toggle_value_from(const char* value) {
  if (value == nullptr) {
    return true;
  }
  return std::strcmp(value, "0") != 0 && std::strcmp(value, "false") != 0 &&
         std::strcmp(value, "off") != 0;
}

/// Character data of an element. pugixml has already decoded the entities, and
/// the model constructors (`Text`, `Style::name`, ...) escape them again.
/// Serialize an element back to text, so a construct the model does not
/// represent can be re-emitted unchanged. `format_raw` keeps it on one line and
/// pugixml re-escapes text and attributes correctly.
std::string serialize_node(pugi::xml_node node) {
  std::ostringstream stream;
  node.print(stream, "", pugi::format_raw | pugi::format_no_declaration);
  return stream.str();
}
std::string text_of(pugi::xml_node node) { return node.text().get(); }

/// Parse a whole part, naming it in the error when the XML is broken.
void load_part(const std::string& xml, const char* part, pugi::xml_document& out) {
  const pugi::xml_parse_result result = out.load_buffer(xml.data(), xml.size());
  if (!result) {
    throw ReadDocxError(std::string("cannot parse ") + part + ": " + result.description());
  }
}

/// Document element, checked against the expected (prefixed) element name.
pugi::xml_node root_of(pugi::xml_document& document, const char* expected, const char* part) {
  pugi::xml_node root = document.document_element();
  if (std::strcmp(root.name(), expected) != 0) {
    throw ReadDocxError(std::string("unexpected root element in ") + part + ": " +
                        root.name());
  }
  return root;
}

/// Read one archive entry, naming the part when the archive refuses to yield it.
std::string read_part(ZipReader& zip, const std::string& name) {
  try {
    return zip.read(name);
  } catch (const std::exception& error) {
    throw ReadDocxError("cannot read " + name + ": " + error.what());
  }
}

// ---------------------------------------------------------------------------
// Enum decoding
// ---------------------------------------------------------------------------
//
// The writer emits exactly the strings `to_string()` produces, so every parser
// below accepts the full writer vocabulary and falls back to the value the
// corresponding C++ type defaults to.

AlignmentType alignment_from(const char* value) {
  if (value == nullptr) {
    return AlignmentType::Left;
  }
  if (std::strcmp(value, "center") == 0) return AlignmentType::Center;
  if (std::strcmp(value, "right") == 0) return AlignmentType::Right;
  if (std::strcmp(value, "both") == 0) return AlignmentType::Both;
  if (std::strcmp(value, "distribute") == 0) return AlignmentType::Distribute;
  if (std::strcmp(value, "start") == 0) return AlignmentType::Start;
  if (std::strcmp(value, "end") == 0) return AlignmentType::End;
  if (std::strcmp(value, "justified") == 0) return AlignmentType::Justified;
  return AlignmentType::Left;
}

StyleType style_type_from(const char* value) {
  if (value == nullptr) {
    return StyleType::Paragraph;
  }
  if (std::strcmp(value, "character") == 0) return StyleType::Character;
  if (std::strcmp(value, "numbering") == 0) return StyleType::Numbering;
  if (std::strcmp(value, "table") == 0) return StyleType::Table;
  return StyleType::Paragraph;
}

LevelSuffixType level_suffix_from(const char* value) {
  if (value == nullptr) {
    return LevelSuffixType::Tab;
  }
  if (std::strcmp(value, "nothing") == 0) return LevelSuffixType::Nothing;
  if (std::strcmp(value, "space") == 0) return LevelSuffixType::Space;
  return LevelSuffixType::Tab;
}

TabValueType tab_value_from(const char* value) {
  if (value == nullptr) {
    return TabValueType::Left;
  }
  if (std::strcmp(value, "bar") == 0) return TabValueType::Bar;
  if (std::strcmp(value, "center") == 0) return TabValueType::Center;
  if (std::strcmp(value, "clear") == 0) return TabValueType::Clear;
  if (std::strcmp(value, "decimal") == 0) return TabValueType::Decimal;
  if (std::strcmp(value, "end") == 0) return TabValueType::End;
  if (std::strcmp(value, "right") == 0) return TabValueType::Right;
  if (std::strcmp(value, "num") == 0) return TabValueType::Num;
  if (std::strcmp(value, "start") == 0) return TabValueType::Start;
  return TabValueType::Left;
}

TabLeaderType tab_leader_from(const char* value) {
  if (value == nullptr) {
    return TabLeaderType::None;
  }
  if (std::strcmp(value, "dot") == 0) return TabLeaderType::Dot;
  if (std::strcmp(value, "heavy") == 0) return TabLeaderType::Heavy;
  if (std::strcmp(value, "hyphen") == 0) return TabLeaderType::Hyphen;
  if (std::strcmp(value, "middleDot") == 0) return TabLeaderType::MiddleDot;
  if (std::strcmp(value, "underscore") == 0) return TabLeaderType::Underscore;
  return TabLeaderType::None;
}

LineSpacingType line_spacing_from(const char* value) {
  if (value == nullptr) {
    return LineSpacingType::Auto;
  }
  if (std::strcmp(value, "atLeast") == 0) return LineSpacingType::AtLeast;
  if (std::strcmp(value, "exact") == 0) return LineSpacingType::Exact;
  return LineSpacingType::Auto;
}

SectionType section_type_from(const char* value) {
  if (value == nullptr) {
    return SectionType::NextPage;
  }
  if (std::strcmp(value, "nextColumn") == 0) return SectionType::NextColumn;
  if (std::strcmp(value, "continuous") == 0) return SectionType::Continuous;
  if (std::strcmp(value, "evenPage") == 0) return SectionType::EvenPage;
  if (std::strcmp(value, "oddPage") == 0) return SectionType::OddPage;
  return SectionType::NextPage;
}

DocGridType doc_grid_type_from(const char* value) {
  if (value == nullptr) {
    return DocGridType::Default;
  }
  if (std::strcmp(value, "lines") == 0) return DocGridType::Lines;
  if (std::strcmp(value, "linesAndChars") == 0) return DocGridType::LinesAndChars;
  if (std::strcmp(value, "snapToChars") == 0) return DocGridType::SnapToChars;
  return DocGridType::Default;
}

TextDirectionType text_direction_from(const char* value) {
  if (value == nullptr) {
    return TextDirectionType::Lr;
  }
  if (std::strcmp(value, "lrV") == 0) return TextDirectionType::LrV;
  if (std::strcmp(value, "rl") == 0) return TextDirectionType::Rl;
  if (std::strcmp(value, "rlV") == 0) return TextDirectionType::RlV;
  if (std::strcmp(value, "tb") == 0) return TextDirectionType::Tb;
  if (std::strcmp(value, "tbV") == 0) return TextDirectionType::TbV;
  if (std::strcmp(value, "tbRlV") == 0) return TextDirectionType::TbRlV;
  if (std::strcmp(value, "tbRl") == 0) return TextDirectionType::TbRl;
  if (std::strcmp(value, "btLr") == 0) return TextDirectionType::BtLr;
  if (std::strcmp(value, "lrTbV") == 0) return TextDirectionType::LrTbV;
  return TextDirectionType::Lr;
}

VertAlignType vert_align_from(const char* value) {
  if (value == nullptr) {
    return VertAlignType::Baseline;
  }
  if (std::strcmp(value, "superscript") == 0) return VertAlignType::SuperScript;
  if (std::strcmp(value, "subscript") == 0) return VertAlignType::SubScript;
  return VertAlignType::Baseline;
}

HeaderFooterType header_footer_type_from(const char* value) {
  if (value == nullptr) {
    return HeaderFooterType::Default;
  }
  if (std::strcmp(value, "first") == 0) return HeaderFooterType::First;
  if (std::strcmp(value, "even") == 0) return HeaderFooterType::Even;
  return HeaderFooterType::Default;
}

// Table enums. Every one of them covers the full writer vocabulary; an
// attribute value the model cannot represent falls back to the value the
// corresponding type defaults to.

/// `w:val` of a border element (ST_Border).
BorderType border_type_from(const char* value) {
  if (value == nullptr) {
    return BorderType::Single;
  }
  if (std::strcmp(value, "nil") == 0) return BorderType::Nil;
  if (std::strcmp(value, "none") == 0) return BorderType::None;
  if (std::strcmp(value, "thick") == 0) return BorderType::Thick;
  if (std::strcmp(value, "double") == 0) return BorderType::Double;
  if (std::strcmp(value, "dotted") == 0) return BorderType::Dotted;
  if (std::strcmp(value, "dashed") == 0) return BorderType::Dashed;
  if (std::strcmp(value, "dotDash") == 0) return BorderType::DotDash;
  if (std::strcmp(value, "dotDotDash") == 0) return BorderType::DotDotDash;
  if (std::strcmp(value, "triple") == 0) return BorderType::Triple;
  if (std::strcmp(value, "thinThickSmallGap") == 0) {
    return BorderType::ThinThickSmallGap;
  }
  if (std::strcmp(value, "thickThinSmallGap") == 0) {
    return BorderType::ThickThinSmallGap;
  }
  if (std::strcmp(value, "thinThickThinSmallGap") == 0) {
    return BorderType::ThinThickThinSmallGap;
  }
  if (std::strcmp(value, "thinThickMediumGap") == 0) {
    return BorderType::ThinThickMediumGap;
  }
  if (std::strcmp(value, "thickThinMediumGap") == 0) {
    return BorderType::ThickThinMediumGap;
  }
  if (std::strcmp(value, "thinThickThinMediumGap") == 0) {
    return BorderType::ThinThickThinMediumGap;
  }
  if (std::strcmp(value, "thinThickLargeGap") == 0) {
    return BorderType::ThinThickLargeGap;
  }
  if (std::strcmp(value, "thickThinLargeGap") == 0) {
    return BorderType::ThickThinLargeGap;
  }
  if (std::strcmp(value, "thinThickThinLargeGap") == 0) {
    return BorderType::ThinThickThinLargeGap;
  }
  if (std::strcmp(value, "wave") == 0) return BorderType::Wave;
  if (std::strcmp(value, "doubleWave") == 0) return BorderType::DoubleWave;
  if (std::strcmp(value, "dashSmallGap") == 0) return BorderType::DashSmallGap;
  if (std::strcmp(value, "dashDotStroked") == 0) {
    return BorderType::DashDotStroked;
  }
  if (std::strcmp(value, "threeDEmboss") == 0) return BorderType::ThreeDEmboss;
  if (std::strcmp(value, "threeDEngrave") == 0) {
    return BorderType::ThreeDEngrave;
  }
  if (std::strcmp(value, "outset") == 0) return BorderType::Outset;
  if (std::strcmp(value, "inset") == 0) return BorderType::Inset;
  return BorderType::Single;
}

/// `w:type` of a width element. `fallback` is the model default of whatever
/// stores the result: a document that leaves the attribute out has to keep it.
/// (docx-rs falls back to `auto` everywhere, which is the `TableWidth` default
/// and therefore the same value for `w:tblW`.)
WidthType width_type_from(const char* value, WidthType fallback) {
  if (value == nullptr) {
    return fallback;
  }
  if (std::strcmp(value, "dxa") == 0) return WidthType::Dxa;
  if (std::strcmp(value, "auto") == 0) return WidthType::Auto;
  if (std::strcmp(value, "pct") == 0) return WidthType::Pct;
  if (std::strcmp(value, "nil") == 0) return WidthType::Nil;
  return fallback;
}

TableAlignmentType table_alignment_from(const char* value) {
  if (value == nullptr) {
    return TableAlignmentType::Left;
  }
  if (std::strcmp(value, "center") == 0) return TableAlignmentType::Center;
  if (std::strcmp(value, "right") == 0) return TableAlignmentType::Right;
  // Strict-OOXML spellings of the same two edges.
  if (std::strcmp(value, "start") == 0) return TableAlignmentType::Left;
  if (std::strcmp(value, "end") == 0) return TableAlignmentType::Right;
  return TableAlignmentType::Left;
}

TableLayoutType table_layout_from(const char* value) {
  if (value == nullptr) {
    return TableLayoutType::Fixed;
  }
  if (std::strcmp(value, "autofit") == 0) return TableLayoutType::Autofit;
  return TableLayoutType::Fixed;
}

HeightRule height_rule_from(const char* value) {
  if (value == nullptr) {
    // `TableRowProperty::build_to` falls back to `atLeast` for a row height
    // whose rule was never set, so an absent `w:hRule` means the same here.
    return HeightRule::AtLeast;
  }
  if (std::strcmp(value, "auto") == 0) return HeightRule::Auto;
  if (std::strcmp(value, "exact") == 0) return HeightRule::Exact;
  return HeightRule::AtLeast;
}

VAlignType v_align_from(const char* value) {
  if (value == nullptr) {
    return VAlignType::Top;
  }
  if (std::strcmp(value, "center") == 0) return VAlignType::Center;
  if (std::strcmp(value, "bottom") == 0) return VAlignType::Bottom;
  return VAlignType::Top;
}

VMergeType v_merge_from(const char* value) {
  // `<w:vMerge />` without a value is the "continue the cell above" form.
  if (value == nullptr) {
    return VMergeType::Continue;
  }
  if (std::strcmp(value, "restart") == 0) return VMergeType::Restart;
  return VMergeType::Continue;
}

// ---------------------------------------------------------------------------
// Relationships (`word/_rels/document.xml.rels`, `word/_rels/headerN.xml.rels`)
// ---------------------------------------------------------------------------

/// One `<Relationship>` entry: the pieces the reader consumes.
struct Relationship {
  Relationship() = default;
  Relationship(std::string id_, std::string type_, std::string target_)
      : id(std::move(id_)), type(std::move(type_)), target(std::move(target_)) {}

  std::string id;
  std::string type;
  std::string target;
};

/// Id -> relationship, preserving part order.
///
/// `word:hyperlink r:id` / `r:id` in a section reference resolve through this.
/// A later entry with the same id replaces the earlier one, like the OPC spec
/// requires ids to be unique.
class RelationshipMap {
 public:
  void add(const Relationship& relationship) {
    std::map<std::string, std::size_t>::iterator it = by_id_.find(relationship.id);
    if (it != by_id_.end()) {
      entries_[it->second] = relationship;
      return;
    }
    by_id_.insert(std::make_pair(relationship.id, entries_.size()));
    entries_.push_back(relationship);
  }

  /// Relationship for `id`, or nullptr when it does not exist.
  const Relationship* find(const std::string& id) const {
    std::map<std::string, std::size_t>::const_iterator it = by_id_.find(id);
    return it == by_id_.end() ? nullptr : &entries_[it->second];
  }

  const std::vector<Relationship>& entries() const { return entries_; }

 private:
  std::vector<Relationship> entries_;
  std::map<std::string, std::size_t> by_id_;
};

void parse_rels_xml(const std::string& xml, const char* part, RelationshipMap& out) {
  pugi::xml_document document;
  load_part(xml, part, document);
  pugi::xml_node root = document.document_element();
  if (std::strcmp(root.name(), "Relationships") != 0) {
    // Not a relationships part after all: skip it rather than fail the read.
    return;
  }
  for (pugi::xml_node el = root.first_child(); el; el = el.next_sibling()) {
    if (std::strcmp(el.name(), "Relationship") != 0) {
      continue;
    }
    Relationship relationship(attr_string(el, "Id"), attr_string(el, "Type"),
                              attr_string(el, "Target"));
    if (!relationship.id.empty()) {
      out.add(relationship);
    }
  }
}

// ---------------------------------------------------------------------------
// Media (inline pictures)
// ---------------------------------------------------------------------------

/// The archive plus the relationship map of the part being parsed, needed to
/// turn an `<a:blip r:embed="…"/>` back into image bytes.
///
/// Body content resolves its ids through `word/_rels/document.xml.rels`, a
/// header/footer through its own `word/_rels/headerN.xml.rels`.
struct MediaResolver {
  ZipReader* zip = nullptr;
  const RelationshipMap* rels = nullptr;
};

/// `media/image1.png` -> `word/media/image1.png`; an absolute OPC target
/// (`/word/media/image1.png`) is already package-rooted.
std::string media_part_name(const std::string& target) {
  if (target.empty()) {
    return target;
  }
  if (target[0] == '/') {
    return target.substr(1);
  }
  return "word/" + target;
}

/// Resolve `r:embed` to the encoded image bytes. False when the id, the
/// relationship or the media part behind it is missing.
bool read_media_bytes(const MediaResolver& media, const std::string& rid,
                      std::string& out) {
  if (media.zip == nullptr || media.rels == nullptr) {
    return false;
  }
  const Relationship* relationship = media.rels->find(rid);
  if (relationship == nullptr) {
    return false;
  }
  const std::string part = media_part_name(relationship->target);
  if (part.empty() || !media.zip->has(part)) {
    return false;
  }
  try {
    out = media.zip->read(part);
  } catch (const std::exception&) {
    return false;
  }
  return !out.empty();
}

/// First descendant with the given qualified name, depth first.
pugi::xml_node find_descendant(pugi::xml_node node, const char* name) {
  for (pugi::xml_node child = node.first_child(); child; child = child.next_sibling()) {
    if (std::strcmp(child.name(), name) == 0) {
      return child;
    }
    const pugi::xml_node found = find_descendant(child, name);
    if (found) {
      return found;
    }
  }
  return pugi::xml_node();
}

/// Everything a `<w:drawing>` yields that `Pic` can carry.
struct InlinePicture {
  bool valid = false;
  std::string rid;
  std::string data;
  std::uint32_t width = 0;
  std::uint32_t height = 0;
  bool has_rotation = false;
  int rotation = 0;
  /// Set when the drawing was written as `<wp:anchor>` (a floating picture).
  bool is_anchor = false;
  AnchorInfo anchor;
};

RelativeFrom relative_from_value(const char* value) {
  if (value == nullptr) return RelativeFrom::Column;
  const std::pair<const char*, RelativeFrom> table[] = {
      {"margin", RelativeFrom::Margin},   {"page", RelativeFrom::Page},
      {"column", RelativeFrom::Column},   {"paragraph", RelativeFrom::Paragraph},
      {"character", RelativeFrom::Character}, {"line", RelativeFrom::Line},
      {"text", RelativeFrom::Text},       {"topMargin", RelativeFrom::TopMargin},
      {"bottomMargin", RelativeFrom::BottomMargin},
      {"insideMargin", RelativeFrom::InsideMargin},
      {"outsideMargin", RelativeFrom::OutsideMargin},
  };
  for (const auto& entry : table) {
    if (std::strcmp(value, entry.first) == 0) return entry.second;
  }
  return RelativeFrom::Column;
}

/// `<wp:positionH>` / `<wp:positionV>`: `relativeFrom` plus `wp:posOffset` or
/// `wp:align`.
AnchorPosition parse_anchor_position(pugi::xml_node anchor, const char* name) {
  AnchorPosition position;
  const pugi::xml_node node = find_descendant(anchor, name);
  if (!node) {
    return position;
  }
  position.relative_from = relative_from_value(attr(node, "relativeFrom"));
  for (pugi::xml_node child = node.first_child(); child; child = child.next_sibling()) {
    const char* child_name = child.name();
    if (std::strcmp(child_name, "wp:posOffset") == 0) {
      position.offset = std::strtoll(child.text().get(), nullptr, 10);
    } else if (std::strcmp(child_name, "wp:align") == 0) {
      position.align = std::string(child.text().get());
    }
  }
  return position;
}

/// `<wp:anchor>` — the positional attributes, the wrap mode and the alt text.
AnchorInfo parse_anchor(pugi::xml_node anchor) {
  AnchorInfo info;
  info.dist_t = attr_int(anchor, "distT", 0);
  info.dist_b = attr_int(anchor, "distB", 0);
  info.dist_l = attr_int(anchor, "distL", 0);
  info.dist_r = attr_int(anchor, "distR", 0);
  info.simple_pos = attr(anchor, "simplePos") != nullptr
                        ? toggle_value_from(attr(anchor, "simplePos"))
                        : false;
  info.relative_height =
      static_cast<std::uint32_t>(attr_int(anchor, "relativeHeight", 0));
  info.behind_doc =
      attr(anchor, "behindDoc") != nullptr ? toggle_value_from(attr(anchor, "behindDoc")) : false;
  info.locked =
      attr(anchor, "locked") != nullptr ? toggle_value_from(attr(anchor, "locked")) : false;
  info.layout_in_cell = attr(anchor, "layoutInCell") != nullptr
                            ? toggle_value_from(attr(anchor, "layoutInCell"))
                            : true;
  info.allow_overlap = attr(anchor, "allowOverlap") != nullptr
                           ? toggle_value_from(attr(anchor, "allowOverlap"))
                           : true;
  if (const char* value = attr(anchor, "wp14:anchorId")) info.anchor_id = std::string(value);
  if (const char* value = attr(anchor, "wp14:editId")) info.edit_id = std::string(value);

  info.horizontal = parse_anchor_position(anchor, "wp:positionH");
  info.vertical = parse_anchor_position(anchor, "wp:positionV");

  const std::pair<const char*, WrapType> wraps[] = {
      {"wp:wrapNone", WrapType::None},
      {"wp:wrapSquare", WrapType::Square},
      {"wp:wrapTight", WrapType::Tight},
      {"wp:wrapThrough", WrapType::Through},
      {"wp:wrapTopAndBottom", WrapType::TopAndBottom},
  };
  for (const auto& entry : wraps) {
    const pugi::xml_node node = find_descendant(anchor, entry.first);
    if (!node) continue;
    info.wrap = entry.second;
    if (const char* text = attr(node, "wrapText")) info.wrap_text = std::string(text);
    break;
  }

  const pugi::xml_node doc_pr = find_descendant(anchor, "wp:docPr");
  if (doc_pr) {
    if (const char* value = attr(doc_pr, "id")) info.doc_pr_id = value;
    if (const char* value = attr(doc_pr, "name")) info.doc_pr_name = value;
    if (const char* value = attr(doc_pr, "descr")) info.doc_pr_description = std::string(value);
  }
  return info;
}

/// Whether this drawing *is* a picture.
///
/// Decided by the `a:graphicData` URI rather than by "does a `pic:pic` exist
/// somewhere below": a text box drawing contains further drawings (the pictures
/// inside the box), and mistaking one of those for the box's own picture puts it
/// in the wrong place and loses the box.
/// The `a:graphicData` that a `wp:inline`/`wp:anchor` owns.
///
/// Follows the schema path (`wp:*` -> `a:graphic` -> `a:graphicData`) instead of
/// searching descendants: a text box contains further drawings, and a plain
/// descendant search finds one of those instead of the box graphic itself.
pugi::xml_node graphic_data_of(pugi::xml_node container) {
  for (pugi::xml_node child = container.first_child(); child; child = child.next_sibling()) {
    if (std::strcmp(child.name(), "a:graphic") != 0) {
      continue;
    }
    for (pugi::xml_node node = child.first_child(); node; node = node.next_sibling()) {
      if (std::strcmp(node.name(), "a:graphicData") == 0) {
        return node;
      }
    }
  }
  return pugi::xml_node();
}

bool drawing_is_picture(pugi::xml_node container) {
  const pugi::xml_node graphic_data = graphic_data_of(container);
  if (!graphic_data) {
    return false;
  }
  const char* uri = attr(graphic_data, "uri");
  return uri != nullptr && std::strstr(uri, "/picture") != nullptr;
}

/// The `pic:pic` a picture drawing contains.
pugi::xml_node drawing_picture(pugi::xml_node container) {
  if (!drawing_is_picture(container)) {
    return pugi::xml_node();
  }
  const pugi::xml_node graphic_data = graphic_data_of(container);
  for (pugi::xml_node child = graphic_data.first_child(); child; child = child.next_sibling()) {
    if (std::strcmp(child.name(), "pic:pic") == 0) {
      return child;
    }
  }
  return pugi::xml_node();
}

/// The `wp:inline` or `wp:anchor` a `<w:drawing>` wraps.
pugi::xml_node drawing_container(pugi::xml_node drawing) {
  const pugi::xml_node inline_node = find_descendant(drawing, "wp:inline");
  if (inline_node) {
    return inline_node;
  }
  return find_descendant(drawing, "wp:anchor");
}

/// `<w:drawing>` -> picture. Handles both `<wp:inline>` and `<wp:anchor>`.
///
/// Everything unresolvable - no inline/anchor, no `pic:pic`, no `r:embed`, a
/// relationship that does not point at a media part, no geometry - also yields an
/// invalid picture and is skipped, never thrown.
InlinePicture parse_inline_picture(pugi::xml_node drawing, const MediaResolver& media) {
  InlinePicture picture;

  pugi::xml_node inline_node = find_descendant(drawing, "wp:inline");
  if (!inline_node) {
    inline_node = find_descendant(drawing, "wp:anchor");
    if (inline_node) {
      picture.is_anchor = true;
      picture.anchor = parse_anchor(inline_node);
    }
  }
  if (!inline_node) {
    return picture;
  }
  const pugi::xml_node picture_node = drawing_picture(inline_node);
  if (!picture_node) {
    return picture;
  }

  const pugi::xml_node blip = find_descendant(picture_node, "a:blip");
  const char* embed = blip ? attr(blip, "r:embed") : nullptr;
  if (embed == nullptr || *embed == '\0') {
    return picture;
  }

  std::string data;
  if (!read_media_bytes(media, embed, data)) {
    return picture;
  }

  // `wp:extent` is the display size in EMU (20.4.2.7). A few producers only
  // write the picture transform's `a:ext`, so fall back to that.
  pugi::xml_node extent = find_descendant(inline_node, "wp:extent");
  const pugi::xml_node shape = find_descendant(picture_node, "pic:spPr");
  if (!extent && shape) {
    extent = find_descendant(shape, "a:ext");
  }
  const char* cx = extent ? attr(extent, "cx") : nullptr;
  const char* cy = extent ? attr(extent, "cy") : nullptr;
  if (cx == nullptr || cy == nullptr) {
    return picture;
  }

  picture.valid = true;
  picture.rid = embed;
  picture.data = std::move(data);
  picture.width = static_cast<std::uint32_t>(std::strtoul(cx, nullptr, 10));
  picture.height = static_cast<std::uint32_t>(std::strtoul(cy, nullptr, 10));

  // Rotation is stored in 1/60000 of a degree, exactly like `Pic::rotation`.
  const pugi::xml_node transform =
      shape ? find_descendant(shape, "a:xfrm") : pugi::xml_node();
  if (const char* rotation = transform ? attr(transform, "rot") : nullptr) {
    picture.has_rotation = true;
    picture.rotation = std::atoi(rotation);
  }
  return picture;
}

// ---------------------------------------------------------------------------
// Run properties
// ---------------------------------------------------------------------------

/// Map `<w:rPr>` onto `RunProperty`.
///
/// Covers every element `RunProperty::build_to` can emit, so formatting written
/// by this library (or by docx-rs) survives a round trip. Anything else - `w:lang`,
/// `w:noProof`, ... - has no counterpart in the model and is skipped.
void parse_run_property(pugi::xml_node rpr, RunProperty& property) {
  for (pugi::xml_node el = rpr.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:b") == 0) {
      if (toggle_value(el)) {
        property.bold();
      } else {
        property.disable_bold();
      }
    } else if (std::strcmp(name, "w:i") == 0) {
      if (toggle_value(el)) {
        property.italic();
      } else {
        property.disable_italic();
      }
    } else if (std::strcmp(name, "w:u") == 0) {
      const char* val = attr(el, "w:val");
      property.underline(val != nullptr ? val : "single");
    } else if (std::strcmp(name, "w:strike") == 0) {
      if (toggle_value(el)) {
        property.strike();
      }
    } else if (std::strcmp(name, "w:dstrike") == 0) {
      if (toggle_value(el)) {
        property.dstrike();
      }
    } else if (std::strcmp(name, "w:caps") == 0) {
      if (toggle_value(el)) {
        property.caps();
      }
    } else if (std::strcmp(name, "w:vanish") == 0) {
      if (toggle_value(el)) {
        property.vanish();
      }
    } else if (std::strcmp(name, "w:specVanish") == 0) {
      if (toggle_value(el)) {
        property.spec_vanish();
      }
    } else if (std::strcmp(name, "w:sz") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        // `size()` sets both `w:sz` and `w:szCs`, matching docx-rs; a following
        // `w:szCs` overrides the complex-script half.
        property.size(static_cast<std::uint32_t>(std::atoi(val)));
      }
    } else if (std::strcmp(name, "w:szCs") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        property.size_cs(static_cast<std::uint32_t>(std::atoi(val)));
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
    } else if (std::strcmp(name, "w:rStyle") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        property.style(val);
      }
    } else if (std::strcmp(name, "w:vertAlign") == 0) {
      property.vert_align(vert_align_from(attr(el, "w:val")));
    } else if (std::strcmp(name, "w:spacing") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        property.spacing(std::atoi(val));
      }
    } else if (std::strcmp(name, "w:rFonts") == 0) {
      RunFonts fonts;
      if (const char* v = attr(el, "w:ascii")) fonts.ascii(v);
      if (const char* v = attr(el, "w:hAnsi")) fonts.hi_ansi(v);
      if (const char* v = attr(el, "w:eastAsia")) fonts.east_asia(v);
      if (const char* v = attr(el, "w:cs")) fonts.cs(v);
      if (const char* v = attr(el, "w:asciiTheme")) fonts.ascii_theme(v);
      if (const char* v = attr(el, "w:hAnsiTheme")) fonts.hi_ansi_theme(v);
      if (const char* v = attr(el, "w:eastAsiaTheme")) fonts.east_asia_theme(v);
      // docx-rs spells the complex-script theme slot `w:cstheme`.
      if (const char* v = attr(el, "w:cstheme")) fonts.cs_theme(v);
      if (const char* v = attr(el, "w:hint")) fonts.hint(v);
      property.fonts(fonts);
    } else if (std::strcmp(name, "w:shd") == 0) {
      Shading shading(attr_string(el, "w:val"), attr_string(el, "w:color"),
                      attr_string(el, "w:fill"));
      property.shading(shading);
    }
  }
}

/// Parse a run's inline children. `w:commentRangeStart`, `w:commentRangeEnd` and
/// `w:footnoteReference` live inside runs in this model (docx-rs puts them in
/// `RunChild`), which is where the writer emits them.
/// VML carries its size in a CSS-like `style` attribute
/// (`width:163pt;height:115pt`). Returns false when no usable size is present.
bool parse_vml_extent(pugi::xml_node pict, std::uint32_t& width, std::uint32_t& height) {
  const pugi::xml_node shape = find_descendant(pict, "v:shape");
  const char* style = shape ? attr(shape, "style") : nullptr;
  if (style == nullptr) {
    return false;
  }
  const std::string text(style);
  bool have_width = false;
  bool have_height = false;
  std::size_t at = text.find("width:");
  if (at != std::string::npos) {
    char* end = nullptr;
    const double points = std::strtod(text.c_str() + at + 6, &end);
    if (end != nullptr && (*end == 'p' || *end == 'P') && points > 0) {
      width = static_cast<std::uint32_t>(points * 12700.0);  // 1 pt = 12700 EMU
      have_width = true;
    }
  }
  at = text.find("height:");
  if (at != std::string::npos) {
    char* end = nullptr;
    const double points = std::strtod(text.c_str() + at + 7, &end);
    if (end != nullptr && (*end == 'p' || *end == 'P') && points > 0) {
      height = static_cast<std::uint32_t>(points * 12700.0);
      have_height = true;
    }
  }
  return have_width && have_height;
}

/// One child element of `<w:r>`.
///
/// Kept separate from `parse_run` so a branch that wraps another element
/// (`mc:AlternateContent`) can re-dispatch into it instead of duplicating the
/// whole chain.
void parse_run_element(pugi::xml_node el, const MediaResolver& media, Run& run,
                       RunProperty& property, bool& has_property) {
    const char* name = el.name();
    if (std::strcmp(name, "w:rPr") == 0) {
      parse_run_property(el, property);
      has_property = true;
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
      Tab tab;
      if (const char* val = attr(el, "w:val")) tab.val(tab_value_from(val));
      if (const char* leader = attr(el, "w:leader")) tab.leader(tab_leader_from(leader));
      if (const char* pos = attr(el, "w:pos")) {
        std::size_t value = 0;
        if (parse_size(pos, value)) tab.pos(value);
      }
      run.add_tab(tab);
    } else if (std::strcmp(name, "w:cr") == 0) {
      run.add_carriage_return();
    } else if (std::strcmp(name, "w:noBreakHyphen") == 0) {
      run.add_no_break_hyphen();
    } else if (std::strcmp(name, "w:softHyphen") == 0) {
      run.add_soft_hyphen();
    } else if (std::strcmp(name, "w:instrText") == 0) {
      run.add_instr_text(text_of(el));
    } else if (std::strcmp(name, "w:delText") == 0) {
      // Text of a run inside `<w:del>`; keeps the tracked deletion intact.
      run.add_delete_text(Text(text_of(el)));
    } else if (std::strcmp(name, "w:fldChar") == 0) {
      const char* type = attr(el, "w:fldCharType");
      const FieldCharType kind = (type != nullptr && std::strcmp(type, "separate") == 0)
                                     ? FieldCharType::Separate
                                     : (type != nullptr && std::strcmp(type, "end") == 0)
                                           ? FieldCharType::End
                                           : FieldCharType::Begin;
      run.add_field_char(kind, toggle_value_from(attr(el, "w:dirty")) &&
                                    attr(el, "w:dirty") != nullptr);
    } else if (std::strcmp(name, "w:drawing") == 0) {
      // `Run::add_image` is the only drawing form the model has; an inline
      // picture whose media part cannot be resolved is dropped, not an error.
      const InlinePicture picture = parse_inline_picture(el, media);
      if (picture.valid) {
        Pic pic(picture.rid, picture.data);
        pic.size(picture.width, picture.height);
        if (picture.has_rotation) {
          pic.rotation(picture.rotation);
        }
        if (picture.is_anchor) {
          pic.anchor(picture.anchor);
        }
        run.add_image(pic);
      } else if (!drawing_is_picture(drawing_container(el))) {
        // A DrawingML shape or text box (`wps:wsp`), not a picture: there is no
        // model for it, so the element is kept verbatim instead of dropped.
        run.add_raw(serialize_node(el));
      }
    } else if (std::strcmp(name, "w:pict") == 0) {
      // Legacy VML. A `<v:imagedata>` reference becomes a normal picture so the
      // image (and its media part) survives; anything else -- a text box, a
      // shape -- is kept verbatim, because VML has no model here.
      const pugi::xml_node imagedata = find_descendant(el, "v:imagedata");
      const char* vml_rid = imagedata ? attr(imagedata, "r:id") : nullptr;
      std::string vml_data;
      if (vml_rid != nullptr && read_media_bytes(media, vml_rid, vml_data)) {
        Pic pic(vml_rid, vml_data);
        std::uint32_t width = 0;
        std::uint32_t height = 0;
        if (parse_vml_extent(el, width, height)) {
          pic.size(width, height);
        } else {
          pic.size(9525, 9525);  // 1 px at 96 dpi when the style gives no size
        }
        run.add_image(pic);
      } else {
        run.add_raw(serialize_node(el));
      }
    } else if (std::strcmp(name, "mc:AlternateContent") == 0) {
      // The `Choice` branch is the modern form of the same content and the
      // `Fallback` is its legacy duplicate, so only the Choice is read. Turning
      // the fallback into a picture as well would draw everything twice.
      for (pugi::xml_node choice = el.first_child(); choice; choice = choice.next_sibling()) {
        if (std::strcmp(choice.name(), "mc:Choice") != 0) {
          continue;
        }
        for (pugi::xml_node child = choice.first_child(); child; child = child.next_sibling()) {
          parse_run_element(child, media, run, property, has_property);
        }
      }
    } else if (std::strcmp(name, "w:commentRangeStart") == 0) {
      run.add_comment_range_start(static_cast<std::size_t>(attr_int(el, "w:id")));
    } else if (std::strcmp(name, "w:commentRangeEnd") == 0) {
      run.add_comment_range_end(static_cast<std::size_t>(attr_int(el, "w:id")));
    } else if (std::strcmp(name, "w:footnoteReference") == 0) {
      const int id = attr_int(el, "w:id");
      if (id >= 0) {
        // Word's separator footnotes use negative ids; they are package
        // machinery and must not become run children.
        run.add_footnote_reference(static_cast<std::size_t>(id));
      }
    }
}

void parse_run(pugi::xml_node rnode, const MediaResolver& media, Run& run) {
  RunProperty property;
  bool has_property = false;
  for (pugi::xml_node el = rnode.first_child(); el; el = el.next_sibling()) {
    parse_run_element(el, media, run, property, has_property);
  }
  if (has_property) {
    run.set_property(property);
  }
}

// ---------------------------------------------------------------------------
// Paragraph properties
// ---------------------------------------------------------------------------

/// `<w:ind .../>` - every attribute `Indent::build_to` can emit.
Indent parse_indent(pugi::xml_node node) {
  Indent indent;
  if (const char* v = attr(node, "w:left")) indent.start(std::atoi(v));
  if (const char* v = attr(node, "w:right")) indent.end(std::atoi(v));
  if (const char* v = attr(node, "w:leftChars")) indent.start_chars(std::atoi(v));
  if (const char* v = attr(node, "w:rightChars")) indent.end_chars(std::atoi(v));
  if (const char* v = attr(node, "w:hangingChars")) indent.hanging_chars(std::atoi(v));
  if (const char* v = attr(node, "w:firstLineChars")) {
    indent.first_line_chars(std::atoi(v));
  }
  if (const char* hanging = attr(node, "w:hanging")) {
    indent.special_indent(SpecialIndentType::hanging(std::atoi(hanging)));
  } else if (const char* first_line = attr(node, "w:firstLine")) {
    indent.special_indent(SpecialIndentType::first_line(std::atoi(first_line)));
  }
  return indent;
}

/// `<w:spacing .../>` in its paragraph flavour (`LineSpacing`).
LineSpacing parse_line_spacing(pugi::xml_node node) {
  LineSpacing spacing;
  if (const char* v = attr(node, "w:before")) {
    spacing.before(static_cast<std::uint32_t>(std::atoi(v)));
  }
  if (const char* v = attr(node, "w:after")) {
    spacing.after(static_cast<std::uint32_t>(std::atoi(v)));
  }
  if (const char* v = attr(node, "w:beforeLines")) {
    spacing.before_lines(static_cast<std::uint32_t>(std::atoi(v)));
  }
  if (const char* v = attr(node, "w:afterLines")) {
    spacing.after_lines(static_cast<std::uint32_t>(std::atoi(v)));
  }
  if (const char* v = attr(node, "w:line")) spacing.line(std::atoi(v));
  if (const char* v = attr(node, "w:lineRule")) {
    spacing.line_rule(line_spacing_from(v));
  }
  return spacing;
}

/// `<w:numPr>`: `ilvl` + `numId` (the writer emits `numId` first, the reader
/// does not care about the order).
NumberingProperty parse_numbering_property(pugi::xml_node node) {
  std::size_t ilvl = 0;
  std::size_t num_id = 0;
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:ilvl") == 0) {
      ilvl = static_cast<std::size_t>(attr_int(el, "w:val"));
    } else if (std::strcmp(name, "w:numId") == 0) {
      num_id = static_cast<std::size_t>(attr_int(el, "w:val"));
    }
  }
  return NumberingProperty(ilvl, num_id);
}

/// `<w:tabs>` - the tab stop list of a paragraph.
std::vector<Tab> parse_tabs(pugi::xml_node node) {
  std::vector<Tab> tabs;
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    if (std::strcmp(el.name(), "w:tab") != 0) {
      continue;
    }
    Tab tab;
    if (const char* val = attr(el, "w:val")) tab.val(tab_value_from(val));
    if (const char* leader = attr(el, "w:leader")) tab.leader(tab_leader_from(leader));
    if (const char* pos = attr(el, "w:pos")) {
      // `Tab::pos` is unsigned; Word writes negative stops for some hanging
      // indents, and those cannot be represented, so the stop is dropped.
      std::size_t value = 0;
      if (!parse_size(pos, value)) {
        continue;
      }
      tab.pos(value);
    }
    tabs.push_back(tab);
  }
  return tabs;
}

/// Header/footer references discovered while parsing the body, plus the
/// package relationships needed to resolve them.
struct ParseState {
  RelationshipMap document_rels;
  // `r:id` -> `w:type` for `w:headerReference` / `w:footerReference`.
  std::map<std::string, HeaderFooterType> header_reference_types;
  std::map<std::string, HeaderFooterType> footer_reference_types;
};

/// Declared here because `parse_paragraph` (which runs before the definition)
/// needs it for a `<w:sectPr>` nested in `<w:pPr>`, i.e. a section break.
void parse_section_property(pugi::xml_node sect, SectionProperty& section,
                            ParseState* state);

/// Map `<w:pPr>` onto `ParagraphProperty`.
///
/// The `<w:sectPr>` child is a section break and is parsed by `parse_paragraph`
/// into the paragraph's own section property, so it is skipped here.
void parse_paragraph_property(pugi::xml_node ppr, ParagraphProperty& property) {
  for (pugi::xml_node el = ppr.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:pStyle") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        property.style(val);
      }
    } else if (std::strcmp(name, "w:jc") == 0) {
      property.alignment(alignment_from(attr(el, "w:val")));
    } else if (std::strcmp(name, "w:outlineLvl") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        property.outline_lvl(static_cast<std::size_t>(std::atoi(val)));
      }
    } else if (std::strcmp(name, "w:keepNext") == 0) {
      if (toggle_value(el)) property.keep_next();
    } else if (std::strcmp(name, "w:keepLines") == 0) {
      if (toggle_value(el)) property.keep_lines();
    } else if (std::strcmp(name, "w:pageBreakBefore") == 0) {
      if (toggle_value(el)) property.page_break_before();
    } else if (std::strcmp(name, "w:bidi") == 0) {
      if (toggle_value(el)) property.bidi();
    } else if (std::strcmp(name, "w:widowControl") == 0) {
      property.widow_control(toggle_value(el));
    } else if (std::strcmp(name, "w:numPr") == 0) {
      property.numbering_property(parse_numbering_property(el));
    } else if (std::strcmp(name, "w:ind") == 0) {
      property.indent(parse_indent(el));
    } else if (std::strcmp(name, "w:spacing") == 0) {
      property.line_spacing(parse_line_spacing(el));
    } else if (std::strcmp(name, "w:tabs") == 0) {
      const std::vector<Tab> tabs = parse_tabs(el);
      if (!tabs.empty()) {
        property.tabs(tabs);
      }
    } else if (std::strcmp(name, "w:rPr") == 0) {
      RunProperty run_property;
      parse_run_property(el, run_property);
      property.run_property(run_property);
    }
  }
}

// ---------------------------------------------------------------------------
// Hyperlinks
// ---------------------------------------------------------------------------

/// Build the run list of a `<w:hyperlink>` / paragraph child list.
void append_runs(pugi::xml_node node, const MediaResolver& media,
                 std::vector<Run>& runs) {
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    if (std::strcmp(el.name(), "w:r") == 0) {
      Run run;
      parse_run(el, media, run);
      runs.push_back(run);
    }
  }
}

/// `<w:hyperlink r:id="..." w:history="1">` (external) or
/// `<w:hyperlink w:anchor="...">` (internal bookmark).
///
/// The relationship id is resolved through `word/_rels/document.xml.rels` (or
/// the header/footer rels) to the target URL. `Hyperlink` allocates its own
/// relationship id, and `Docx::build()` regenerates `document.xml.rels` from the
/// model, so the rebuilt package stays consistent. When the id cannot be
/// resolved the runs are kept as plain paragraph content instead of dropping
/// the text.
void parse_hyperlink(pugi::xml_node node, const MediaResolver& media,
                     Paragraph& paragraph) {
  static const RelationshipMap kNoRelationships;
  const RelationshipMap& rels = media.rels != nullptr ? *media.rels : kNoRelationships;

  const char* anchor = attr(node, "w:anchor");
  if (anchor != nullptr) {
    Hyperlink link(anchor, HyperlinkType::Anchor);
    std::vector<Run> runs;
    append_runs(node, media, runs);
    for (std::size_t i = 0; i < runs.size(); ++i) {
      link.add_run(std::move(runs[i]));
    }
    paragraph.add_hyperlink(std::move(link));
    return;
  }

  const char* rid = attr(node, "r:id");
  const Relationship* relationship = rid != nullptr ? rels.find(rid) : nullptr;
  if (relationship == nullptr) {
    std::vector<Run> runs;
    append_runs(node, media, runs);
    for (std::size_t i = 0; i < runs.size(); ++i) {
      paragraph.add_run(std::move(runs[i]));
    }
    return;
  }

  Hyperlink link(relationship->target, HyperlinkType::External);
  // Keep the source relationship id: the rebuilt `document.xml.rels` must line up
  // with the `r:id` this paragraph now carries.
  link.rid(rid);
  std::vector<Run> runs;
  append_runs(node, media, runs);
  for (std::size_t i = 0; i < runs.size(); ++i) {
    link.add_run(std::move(runs[i]));
  }
  paragraph.add_hyperlink(std::move(link));
}

// ---------------------------------------------------------------------------
// Paragraphs
// ---------------------------------------------------------------------------

/// Runs inside a `<w:del>`: their text is `w:delText`, which `parse_run` maps to
/// `Run::add_delete_text`.
void parse_delete_runs(pugi::xml_node node, const MediaResolver& media, Delete& deletion) {
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    if (std::strcmp(el.name(), "w:r") == 0) {
      Run run;
      parse_run(el, media, run);
      deletion.add_run(run);
    }
  }
}

void parse_insert_children(pugi::xml_node node, const MediaResolver& media, Insert& insert);

/// Children of `<w:ins>`: runs, and the `<w:del>` that Word nests inside it when
/// text was inserted and then deleted before the change was accepted.
void parse_insert_children(pugi::xml_node node, const MediaResolver& media, Insert& insert) {
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:r") == 0) {
      Run run;
      parse_run(el, media, run);
      insert.add_run(run);
    } else if (std::strcmp(name, "w:del") == 0) {
      Delete deletion;
      if (const char* id = attr(el, "w:id")) deletion.id(id);
      if (const char* author = attr(el, "w:author")) deletion.author(author);
      if (const char* date = attr(el, "w:date")) deletion.date(date);
      parse_delete_runs(el, media, deletion);
      insert.add_delete(deletion);
    } else if (std::strcmp(name, "w:ins") == 0) {
      // `<w:ins>` inside `<w:ins>` has no model counterpart; flatten the inner
      // children into the outer insertion so no content is lost.
      Insert nested;
      parse_insert_children(el, media, nested);
      for (std::size_t i = 0; i < nested.children().size(); ++i) {
        insert.add_child(nested.children()[i]);
      }
    }
  }
}

Paragraph parse_paragraph(pugi::xml_node pnode, const MediaResolver& media);

/// True when `run` holds exactly one child and that child is a field character.
bool single_field_char(const Run& run, FieldCharType& type) {
  const std::vector<RunChild>& children = run.children();
  if (children.size() != 1 || children[0].kind() != RunChild::Kind::FieldChar) {
    return false;
  }
  type = children[0].field_char_type();
  return true;
}

/// Append the instruction text of `run` (a run holding `w:instrText`).
void append_instruction(const Run& run, std::string& out) {
  const std::vector<RunChild>& children = run.children();
  for (std::size_t i = 0; i < children.size(); ++i) {
    if (children[i].kind() == RunChild::Kind::InstrText) {
      // `instr_` is stored escaped, the model wants the raw instruction.
      out += replace_escaped(children[i].instr_text());
    }
  }
}

/// If `cursor` starts a complex field, consume the whole run sequence, append the
/// field to `paragraph` and advance `cursor` past it. Returns false (leaving
/// `cursor` untouched) when this is not a field, or when the sequence never
/// closes -- an unterminated field is left as plain runs rather than guessed at.
bool try_parse_complex_field(pugi::xml_node& cursor, const MediaResolver& media,
                             Paragraph& paragraph) {
  Run first;
  parse_run(cursor, media, first);
  FieldCharType type = FieldCharType::Begin;
  if (!single_field_char(first, type) || type != FieldCharType::Begin) {
    return false;
  }
  const std::vector<RunChild>& first_children = first.children();
  const bool dirty = first_children[0].field_char_dirty();

  std::string instruction;
  std::vector<Run> result;
  bool separated = false;
  pugi::xml_node node = cursor.next_sibling();
  while (node != nullptr) {
    if (std::strcmp(node.name(), "w:r") != 0) {
      return false;
    }
    Run run;
    parse_run(node, media, run);
    FieldCharType step = FieldCharType::Begin;
    if (single_field_char(run, step) && step == FieldCharType::End) {
      Field field = Field::complex(instruction);
      field.dirty(dirty);
      for (std::size_t i = 0; i < result.size(); ++i) {
        field.add_result_run(result[i]);
      }
      paragraph.add_field(field);
      cursor = node.next_sibling();
      return true;
    }
    if (single_field_char(run, step) && step == FieldCharType::Separate) {
      separated = true;
    } else if (separated) {
      result.push_back(run);
    } else {
      append_instruction(run, instruction);
    }
    node = node.next_sibling();
  }
  return false;
}

Paragraph parse_paragraph(pugi::xml_node pnode, const MediaResolver& media) {
  Paragraph paragraph;
  const char* para_id = attr(pnode, "w14:paraId");
  if (para_id != nullptr) {
    paragraph.id(para_id);
  }

  pugi::xml_node el = pnode.first_child();
  while (el != nullptr) {
    const char* name = el.name();
    if (std::strcmp(name, "w:pPr") == 0) {
      ParagraphProperty property;
      parse_paragraph_property(el, property);
      // A `<w:sectPr>` inside `<w:pPr>` ends a section: the paragraph carries
      // the property of the section it closes.
      for (pugi::xml_node child = el.first_child(); child; child = child.next_sibling()) {
        if (std::strcmp(child.name(), "w:sectPr") == 0) {
          SectionProperty section;
          parse_section_property(child, section, nullptr);
          property.section_property(section);
          break;
        }
      }
      paragraph.property() = property;
    } else if (std::strcmp(name, "w:r") == 0) {
      // A field is a run sequence, not a single run: fold it before falling
      // back to the plain-run path.
      if (try_parse_complex_field(el, media, paragraph)) {
        continue;
      }
      Run run;
      parse_run(el, media, run);
      paragraph.add_run(std::move(run));
    } else if (std::strcmp(name, "w:fldSimple") == 0) {
      Field field = Field::simple(attr(el, "w:instr") != nullptr ? attr(el, "w:instr") : "");
      for (pugi::xml_node child = el.first_child(); child; child = child.next_sibling()) {
        if (std::strcmp(child.name(), "w:r") == 0) {
          Run run;
          parse_run(child, media, run);
          field.add_result_run(run);
        }
      }
      paragraph.add_field(field);
    } else if (std::strcmp(name, "w:ins") == 0) {
      Insert insert;
      if (const char* id = attr(el, "w:id")) insert.id(id);
      if (const char* author = attr(el, "w:author")) insert.author(author);
      if (const char* date = attr(el, "w:date")) insert.date(date);
      parse_insert_children(el, media, insert);
      paragraph.add_insert(std::move(insert));
    } else if (std::strcmp(name, "w:del") == 0) {
      Delete deletion;
      if (const char* id = attr(el, "w:id")) deletion.id(id);
      if (const char* author = attr(el, "w:author")) deletion.author(author);
      if (const char* date = attr(el, "w:date")) deletion.date(date);
      parse_delete_runs(el, media, deletion);
      paragraph.add_delete(std::move(deletion));
    } else if (std::strcmp(name, "w:hyperlink") == 0) {
      parse_hyperlink(el, media, paragraph);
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
    } else if (std::strcmp(name, "w:commentRangeStart") == 0 ||
               std::strcmp(name, "w:commentRangeEnd") == 0 ||
               std::strcmp(name, "w:footnoteReference") == 0) {
      // Word emits the comment/footnote markers as paragraph-level siblings of
      // the runs; this model carries them inside a run, so wrap one.
      Run run;
      if (std::strcmp(name, "w:commentRangeStart") == 0) {
        run.add_comment_range_start(static_cast<std::size_t>(attr_int(el, "w:id")));
      } else if (std::strcmp(name, "w:commentRangeEnd") == 0) {
        run.add_comment_range_end(static_cast<std::size_t>(attr_int(el, "w:id")));
      } else {
        const int id = attr_int(el, "w:id");
        if (id < 0) {
          el = el.next_sibling();  // separator footnotes carry negative ids
          continue;
        }
        run.add_footnote_reference(static_cast<std::size_t>(id));
      }
      paragraph.add_run(std::move(run));
    }
    el = el.next_sibling();
  }
  return paragraph;
}

// ---------------------------------------------------------------------------
// Tables
// ---------------------------------------------------------------------------
//
// `<w:tbl>` reads into the same property values this model writes, so a table
// produced by this library round trips unchanged; a table produced by another
// application is re-emitted in the canonical child order of `src/table.cpp`.
// Every property element is optional - a missing `<w:tblPr>`, `<w:trPr>` or
// `<w:tcPr>` is not an error - and a child without a counterpart in the model
// is skipped.

/// `w:w` of a width or margin element as a non-negative count. False when the
/// attribute is absent or negative, which is when the model default is kept: a
/// negative twip would wrap in the `std::size_t` target.
bool read_width_value(pugi::xml_node node, std::size_t& out) {
  const char* value = attr(node, "w:w");
  return value != nullptr && parse_size(value, out);
}

/// One `<w:top w:w="55" w:type="dxa" />`-shaped cell margin.
CellMargin parse_cell_margin(pugi::xml_node node) {
  CellMargin margin;
  std::size_t width = 0;
  if (read_width_value(node, width)) {
    margin.width = width;
  }
  margin.type = width_type_from(attr(node, "w:type"), margin.type);
  return margin;
}

/// One side of `<w:tblBorders>` / `<w:tcBorders>`.
///
/// An attribute the element does not carry keeps the `TableBorder` default
/// (single / 2 / 0 / 000000), which is the value `TableBorder::new` starts
/// from. docx-rs `read_border` returns the same defaults except for `w:sz`,
/// where it uses 4; the model default is kept here so the rebuilt border is the
/// one the C++ type would have produced itself.
TableBorder parse_table_border(pugi::xml_node node) {
  TableBorder border;
  if (const char* val = attr(node, "w:val")) {
    border.border = border_type_from(val);
  }
  if (const char* sz = attr(node, "w:sz")) {
    std::size_t size = 0;
    if (parse_size(sz, size)) {
      border.size = size;
    }
  }
  if (const char* space = attr(node, "w:space")) {
    std::size_t value = 0;
    if (parse_size(space, value)) {
      border.space = value;
    }
  }
  if (const char* color = attr(node, "w:color")) {
    border.color = color;
  }
  return border;
}

/// `<w:tblBorders>`: only the sides the element carries are set, so an empty
/// `<w:tblBorders />` stays empty instead of growing the six default sides.
///
/// `w:start` / `w:end` are the Strict-OOXML spellings of left and right;
/// `TableBorders` has no separate slots for them, so they land in the left and
/// right side and are written back as `w:left` / `w:right`.
TableBorders parse_table_borders(pugi::xml_node node) {
  TableBorders borders = TableBorders::with_empty();
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:top") == 0) {
      borders.top(parse_table_border(el));
    } else if (std::strcmp(name, "w:left") == 0 ||
               std::strcmp(name, "w:start") == 0) {
      borders.left(parse_table_border(el));
    } else if (std::strcmp(name, "w:bottom") == 0) {
      borders.bottom(parse_table_border(el));
    } else if (std::strcmp(name, "w:right") == 0 ||
               std::strcmp(name, "w:end") == 0) {
      borders.right(parse_table_border(el));
    } else if (std::strcmp(name, "w:insideH") == 0) {
      borders.inside_h(parse_table_border(el));
    } else if (std::strcmp(name, "w:insideV") == 0) {
      borders.inside_v(parse_table_border(el));
    }
    // `<w:tblBorders>` has no diagonal sides; `w:tl2br` / `w:tr2bl` are not
    // part of `TableBorders` and are skipped.
  }
  return borders;
}

/// `<w:tcBorders>`: every side is optional. Unlike the table borders above, the
/// cell borders have their own `start` / `end` slots, so the Strict spellings
/// are kept instead of being rewritten as left and right.
TableCellBorders parse_table_cell_borders(pugi::xml_node node) {
  TableCellBorders borders = TableCellBorders::with_empty();
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:top") == 0) {
      borders.top(parse_table_border(el));
    } else if (std::strcmp(name, "w:start") == 0) {
      borders.start(parse_table_border(el));
    } else if (std::strcmp(name, "w:left") == 0) {
      borders.left(parse_table_border(el));
    } else if (std::strcmp(name, "w:bottom") == 0) {
      borders.bottom(parse_table_border(el));
    } else if (std::strcmp(name, "w:end") == 0) {
      borders.end(parse_table_border(el));
    } else if (std::strcmp(name, "w:right") == 0) {
      borders.right(parse_table_border(el));
    } else if (std::strcmp(name, "w:insideH") == 0) {
      borders.inside_h(parse_table_border(el));
    } else if (std::strcmp(name, "w:insideV") == 0) {
      borders.inside_v(parse_table_border(el));
    } else if (std::strcmp(name, "w:tl2br") == 0) {
      borders.tl2br(parse_table_border(el));
    } else if (std::strcmp(name, "w:tr2bl") == 0) {
      borders.tr2bl(parse_table_border(el));
    }
  }
  return borders;
}

/// `<w:tblCellMar>`: the table-wide cell margins.
///
/// `TableCellMargins` stores four required margins (top 0, left 55, bottom 0,
/// right 55 by default) and always writes all four, so a side the element does
/// not carry keeps the docx-rs default instead of disappearing.
TableCellMargins parse_table_cell_margins(pugi::xml_node node) {
  TableCellMargins margins;
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const CellMargin margin = parse_cell_margin(el);
    const char* name = el.name();
    if (std::strcmp(name, "w:top") == 0) {
      margins.top(margin.width, margin.type);
    } else if (std::strcmp(name, "w:start") == 0) {
      margins.start(margin.width, margin.type);
    } else if (std::strcmp(name, "w:left") == 0) {
      margins.left(margin.width, margin.type);
    } else if (std::strcmp(name, "w:bottom") == 0) {
      margins.bottom(margin.width, margin.type);
    } else if (std::strcmp(name, "w:end") == 0) {
      margins.end(margin.width, margin.type);
    } else if (std::strcmp(name, "w:right") == 0) {
      margins.right(margin.width, margin.type);
    }
  }
  return margins;
}

/// `<w:tcMar>`: per-cell margin overrides. `CellMargins` is all-optional, so
/// only the sides that are present are set and `<w:tcMar />` stays an empty
/// element.
CellMargins parse_cell_margins(pugi::xml_node node) {
  CellMargins margins;
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const CellMargin margin = parse_cell_margin(el);
    const char* name = el.name();
    if (std::strcmp(name, "w:top") == 0) {
      margins.top(margin.width, margin.type);
    } else if (std::strcmp(name, "w:start") == 0) {
      margins.start(margin.width, margin.type);
    } else if (std::strcmp(name, "w:left") == 0) {
      margins.left(margin.width, margin.type);
    } else if (std::strcmp(name, "w:bottom") == 0) {
      margins.bottom(margin.width, margin.type);
    } else if (std::strcmp(name, "w:end") == 0) {
      margins.end(margin.width, margin.type);
    } else if (std::strcmp(name, "w:right") == 0) {
      margins.right(margin.width, margin.type);
    }
  }
  return margins;
}

/// `<w:tblInd w:w="20" w:type="dxa" />`. The width type is kept even for `0`:
/// LibreOffice writes `<w:tblInd w:w="0" w:type="dxa" />` and the model can
/// carry it back unchanged (docx-rs drops a zero indent).
TableIndent parse_table_indent(pugi::xml_node node) {
  return TableIndent(attr_int(node, "w:w"),
                     width_type_from(attr(node, "w:type"), WidthType::Dxa));
}

/// `<w:tblpPr>`: floating-table positioning, one attribute per field.
TablePositionProperty parse_table_position(pugi::xml_node node) {
  TablePositionProperty position;
  if (const char* v = attr(node, "w:leftFromText")) {
    position.left_from_text(std::atoi(v));
  }
  if (const char* v = attr(node, "w:rightFromText")) {
    position.right_from_text(std::atoi(v));
  }
  if (const char* v = attr(node, "w:vertAnchor")) position.vertical_anchor(v);
  if (const char* v = attr(node, "w:horzAnchor")) position.horizontal_anchor(v);
  if (const char* v = attr(node, "w:tblpXSpec")) {
    position.position_x_alignment(v);
  }
  if (const char* v = attr(node, "w:tblpYSpec")) {
    position.position_y_alignment(v);
  }
  if (const char* v = attr(node, "w:tblpX")) position.position_x(std::atoi(v));
  if (const char* v = attr(node, "w:tblpY")) position.position_y(std::atoi(v));
  return position;
}

/// `<w:shd>`: docx-rs `Shading::default()` is `clear`/`auto`/`FFFFFF`, and the
/// writer always emits all three attributes, so an attribute the element does
/// not carry keeps that default.
Shading parse_table_shading(pugi::xml_node node) {
  const char* val = attr(node, "w:val");
  const char* color = attr(node, "w:color");
  const char* fill = attr(node, "w:fill");
  return Shading(val != nullptr ? val : "clear",
                 color != nullptr ? color : "auto",
                 fill != nullptr ? fill : "FFFFFF");
}

/// `<w:tblPr>`.
///
/// Starts from `without_borders()` like docx-rs `TableProperty::read`: the six
/// sides of `<w:tblBorders>` are opt-in, so a `<w:tblPr>` that never had them
/// must not gain the default 2pt grid of `TableProperty::default()` on the way
/// back out.
TableProperty parse_table_property(pugi::xml_node node) {
  TableProperty property = TableProperty::without_borders();
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:tblStyle") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        property.style(val);
      }
    } else if (std::strcmp(name, "w:tblW") == 0) {
      TableWidth width;
      if (const char* value = attr(el, "w:w")) {
        width.width = std::atoi(value);
      }
      width.type = width_type_from(attr(el, "w:type"), width.type);
      property.width(width);
    } else if (std::strcmp(name, "w:jc") == 0) {
      property.alignment(table_alignment_from(attr(el, "w:val")));
    } else if (std::strcmp(name, "w:tblBorders") == 0) {
      property.borders(parse_table_borders(el));
    } else if (std::strcmp(name, "w:tblCellMar") == 0) {
      property.cell_margins(parse_table_cell_margins(el));
    } else if (std::strcmp(name, "w:tblInd") == 0) {
      property.indent(parse_table_indent(el));
    } else if (std::strcmp(name, "w:tblLayout") == 0) {
      const char* type = attr(el, "w:type");
      if (type != nullptr) {
        property.layout(table_layout_from(type));
      }
    } else if (std::strcmp(name, "w:tblpPr") == 0) {
      property.position(parse_table_position(el));
    } else if (std::strcmp(name, "w:tblLook") == 0) {
      // Not modelled by docx-rs; carried so table banding survives a rewrite.
      TableLook look;
      if (const char* val = attr(el, "w:val")) look.val = std::string(val);
      if (const char* v = attr(el, "w:firstRow")) look.first_row = toggle_value_from(v);
      if (const char* v = attr(el, "w:lastRow")) look.last_row = toggle_value_from(v);
      if (const char* v = attr(el, "w:firstColumn")) {
        look.first_column = toggle_value_from(v);
      }
      if (const char* v = attr(el, "w:lastColumn")) {
        look.last_column = toggle_value_from(v);
      }
      if (const char* v = attr(el, "w:noHBand")) look.no_h_band = toggle_value_from(v);
      if (const char* v = attr(el, "w:noVBand")) look.no_v_band = toggle_value_from(v);
      property.look(look);
    }
    // `w:tblCaption`, `w:tblDescription`, `w:tblOverlap`,
    // `w:tblStyleRowBandSize`, `w:tblStyleColBandSize`, `w:shd` and
    // `w:tblPrChange` have no counterpart in `TableProperty` and are skipped.
  }
  return property;
}

/// `<w:trPr>`.
TableRowProperty parse_table_row_property(pugi::xml_node node) {
  TableRowProperty property;
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:cantSplit") == 0) {
      // `w:val="0|false|off"` explicitly turns the constraint off again.
      if (toggle_value(el)) {
        property.cant_split();
      }
    } else if (std::strcmp(name, "w:trHeight") == 0) {
      std::size_t height = 0;
      if (parse_size(attr(el, "w:val"), height)) {
        property.height(height, height_rule_from(attr(el, "w:hRule")));
      }
    } else if (std::strcmp(name, "w:tblHeader") == 0) {
      if (toggle_value(el)) {
        property.table_header();
      }
    } else if (std::strcmp(name, "w:jc") == 0) {
      property.alignment(alignment_from(attr(el, "w:val")));
    } else if (std::strcmp(name, "w:gridBefore") == 0) {
      std::size_t slots = 0;
      if (parse_size(attr(el, "w:val"), slots)) {
        property.grid_before(slots);
      }
    } else if (std::strcmp(name, "w:gridAfter") == 0) {
      std::size_t slots = 0;
      if (parse_size(attr(el, "w:val"), slots)) {
        property.grid_after(slots);
      }
    }
    // `w:wBefore`, `w:wAfter`, `w:divId`, `w:hidden`, `w:ins`, `w:del` and
    // `w:trPrChange` have no counterpart in `TableRowProperty` and are skipped.
  }
  return property;
}

/// `<w:tcPr>`.
TableCellProperty parse_table_cell_property(pugi::xml_node node) {
  TableCellProperty property;
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:tcW") == 0) {
      TableCellWidth width;
      if (const char* value = attr(el, "w:w")) {
        width.width = std::atoi(value);
      }
      width.type = width_type_from(attr(el, "w:type"), width.type);
      property.width(width);
    } else if (std::strcmp(name, "w:tcBorders") == 0) {
      property.borders(parse_table_cell_borders(el));
    } else if (std::strcmp(name, "w:tcMar") == 0) {
      property.margins(parse_cell_margins(el));
    } else if (std::strcmp(name, "w:gridSpan") == 0) {
      std::size_t span = 0;
      if (parse_size(attr(el, "w:val"), span)) {
        property.grid_span(span);
      }
    } else if (std::strcmp(name, "w:vMerge") == 0) {
      property.vertical_merge(v_merge_from(attr(el, "w:val")));
    } else if (std::strcmp(name, "w:vAlign") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        property.vertical_align(v_align_from(val));
      }
    } else if (std::strcmp(name, "w:textDirection") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        property.text_direction(text_direction_from(val));
      }
    } else if (std::strcmp(name, "w:shd") == 0) {
      property.shading(parse_table_shading(el));
    } else if (std::strcmp(name, "w:noWrap") == 0) {
      if (toggle_value(el)) {
        property.no_wrap();
      }
    } else if (std::strcmp(name, "w:tcFitText") == 0) {
      if (toggle_value(el)) {
        property.fit_text();
      }
    }
    // `w:hideMark`, `w:headers`, `w:cellIns`, `w:cellDel`, `w:cellMerge` and
    // `w:tcPrChange` have no counterpart in `TableCellProperty` and are skipped.
  }
  return property;
}

/// Forward declaration: `parse_table_cell` needs to recurse into a nested
/// `<w:tbl>`, and tables are parsed below.
Table parse_table(pugi::xml_node node, const MediaResolver& media);

/// Block children of a `<w:tc>`: paragraphs and nested tables, in document order,
/// descending into the wrappers Word puts around cell content (content controls
/// and tracked insertions). Deleted and moved-away content is skipped for the
/// same reason as in the body.
void append_cell_children(pugi::xml_node parent, const MediaResolver& media, TableCell& cell) {
  for (pugi::xml_node el = parent.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:p") == 0) {
      // The paragraph mapping is the body one, so runs, formatting, hyperlinks
      // and drawings inside a cell round trip exactly like body content.
      cell.add_paragraph(parse_paragraph(el, media));
    } else if (std::strcmp(name, "w:tbl") == 0) {
      cell.add_table(parse_table(el, media));
    } else if (std::strcmp(name, "w:sdt") == 0 || std::strcmp(name, "w:sdtContent") == 0 ||
               std::strcmp(name, "w:ins") == 0 || std::strcmp(name, "w:moveTo") == 0 ||
               std::strcmp(name, "w:customXml") == 0) {
      append_cell_children(el, media, cell);
    }
  }
}

/// `<w:tc>`: `<w:tcPr>` followed by the cell's block children.
TableCell parse_table_cell(pugi::xml_node node, const MediaResolver& media) {
  TableCell cell;
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    if (std::strcmp(el.name(), "w:tcPr") == 0) {
      cell.set_property(parse_table_cell_property(el));
    }
  }
  append_cell_children(node, media, cell);
  return cell;
}

/// `<w:tr>`: `<w:trPr>` followed by the cells.
TableRow parse_table_row(pugi::xml_node node, const MediaResolver& media) {
  TableRow row;
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:trPr") == 0) {
      row.set_property(parse_table_row_property(el));
    } else if (std::strcmp(name, "w:tc") == 0) {
      row.add_cell(parse_table_cell(el, media));
    }
    // `w:tblPrEx` (row-level property exceptions) and `w:customXml` are skipped.
  }
  return row;
}

/// `<w:tbl>`: `<w:tblPr>`, `<w:tblGrid>` / `<w:gridCol w:w>` and the rows, in
/// that order.
Table parse_table(pugi::xml_node node, const MediaResolver& media) {
  Table table;
  // docx-rs `Table::read` starts from `Table::without_borders()`: a table whose
  // `<w:tblPr>` is missing altogether has no border grid either.
  table.set_property(TableProperty::without_borders());

  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:tblPr") == 0) {
      table.set_property(parse_table_property(el));
    } else if (std::strcmp(name, "w:tblGrid") == 0) {
      for (pugi::xml_node col = el.first_child(); col; col = col.next_sibling()) {
        if (std::strcmp(col.name(), "w:gridCol") != 0) {
          continue;
        }
        // `Table::add_grid_column` always writes `w:type="dxa"`, so only the
        // width is carried over.
        table.add_grid_column(attr_int(col, "w:w"));
      }
    } else if (std::strcmp(name, "w:tr") == 0) {
      table.add_row(parse_table_row(el, media));
    }
    // `w:customXml`, `w:sdt` and bookmark markers are block-level wrappers that
    // `Table` cannot hold; they are skipped like any other unknown child.
  }
  return table;
}

// ---------------------------------------------------------------------------
// Section properties
// ---------------------------------------------------------------------------

/// Block-level children of a body-like container: paragraphs, tables and the
/// block wrappers Word puts around them.
///
/// `w:sdt`/`w:sdtContent` (content controls), `w:ins` and `w:moveTo` (tracked
/// changes) and `w:customXml` all wrap ordinary blocks, so their content is
/// parsed rather than dropped. `w:del`/`w:moveFrom` are deliberately *not*
/// descended into: their content is deleted or moved away, and re-emitting it as
/// live text would resurrect content the document removed.
/// `<w:lock w:val="…" />` of a content control.
SdtLockType sdt_lock_from(const char* value) {
  if (value == nullptr) {
    return SdtLockType::Unlocked;
  }
  if (std::strcmp(value, "sdtLocked") == 0) return SdtLockType::SdtLocked;
  if (std::strcmp(value, "contentLocked") == 0) return SdtLockType::ContentLocked;
  if (std::strcmp(value, "sdtContentLocked") == 0) return SdtLockType::SdtContentLocked;
  return SdtLockType::Unlocked;
}

void parse_block_children(pugi::xml_node parent, docx::Document& out,
                          const MediaResolver& media, ParseState& state) {
  for (pugi::xml_node node = parent.first_child(); node; node = node.next_sibling()) {
    const char* name = node.name();
    if (std::strcmp(name, "w:p") == 0) {
      out.add_paragraph(parse_paragraph(node, media));
    } else if (std::strcmp(name, "w:tbl") == 0) {
      out.add_table(parse_table(node, media));
    } else if (std::strcmp(name, "w:sectPr") == 0) {
      parse_section_property(node, out.section_property(), &state);
    } else if (std::strcmp(name, "w:bookmarkStart") == 0) {
      const char* id = attr(node, "w:id");
      const char* bookmark_name = attr(node, "w:name");
      if (id != nullptr) {
        out.add_bookmark_start(static_cast<std::size_t>(std::atoi(id)),
                               bookmark_name != nullptr ? bookmark_name : "");
      }
    } else if (std::strcmp(name, "w:bookmarkEnd") == 0) {
      const char* id = attr(node, "w:id");
      if (id != nullptr) {
        out.add_bookmark_end(static_cast<std::size_t>(std::atoi(id)));
      }
    } else if (std::strcmp(name, "w:sdt") == 0) {
      // A block content control: keep the properties and the content, so the
      // control survives a save instead of being flattened into its children.
      StructuredDataTag tag;
      for (pugi::xml_node child = node.first_child(); child; child = child.next_sibling()) {
        const char* child_name = child.name();
        if (std::strcmp(child_name, "w:sdtPr") == 0) {
          SdtProperties properties;
          for (pugi::xml_node el = child.first_child(); el; el = el.next_sibling()) {
            const char* el_name = el.name();
            if (std::strcmp(el_name, "w:alias") == 0) {
              if (const char* value = attr(el, "w:val")) properties.alias(value);
            } else if (std::strcmp(el_name, "w:tag") == 0) {
              if (const char* value = attr(el, "w:val")) properties.tag(value);
            } else if (std::strcmp(el_name, "w:id") == 0) {
              properties.id(static_cast<int>(attr_int(el, "w:val", 0)));
            } else if (std::strcmp(el_name, "w:lock") == 0) {
              properties.lock(sdt_lock_from(attr(el, "w:val")));
            }
          }
          tag.properties(properties);
        } else if (std::strcmp(child_name, "w:sdtContent") == 0) {
          Document inner;
          parse_block_children(child, inner, media, state);
          for (std::size_t i = 0; i < inner.children().size(); ++i) {
            tag.add_child(inner.children()[i]);
          }
        }
      }
      out.add_child(DocumentChild::of(tag));
    } else if (std::strcmp(name, "w:sdtContent") == 0 ||
               std::strcmp(name, "w:ins") == 0 || std::strcmp(name, "w:moveTo") == 0 ||
               std::strcmp(name, "w:customXml") == 0) {
      parse_block_children(node, out, media, state);
    }
    // `w:del`, `w:moveFrom`, `w:altChunk`: see the comment above.
  }
}

void parse_section_property(pugi::xml_node sect, SectionProperty& section,
                            ParseState* state) {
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
    } else if (std::strcmp(name, "w:cols") == 0) {
      section.columns(static_cast<std::uint32_t>(attr_int(el, "w:space", 425)),
                      static_cast<std::uint32_t>(attr_int(el, "w:num", 1)));
    } else if (std::strcmp(name, "w:docGrid") == 0) {
      DocGrid grid;
      grid.type = doc_grid_type_from(attr(el, "w:type"));
      grid.line_pitch = attr_int(el, "w:linePitch", 360);
      section.doc_grid(grid);
    } else if (std::strcmp(name, "w:textDirection") == 0) {
      section.text_direction(text_direction_from(attr(el, "w:val")));
    } else if (std::strcmp(name, "w:type") == 0) {
      section.section_type(section_type_from(attr(el, "w:val")));
    } else if (std::strcmp(name, "w:titlePg") == 0) {
      section.title_pg();
    } else if (std::strcmp(name, "w:headerReference") == 0) {
      const char* rel_id = attr(el, "r:id");
      if (rel_id != nullptr && state != nullptr) {
        state->header_reference_types[rel_id] = header_footer_type_from(attr(el, "w:type"));
      }
    } else if (std::strcmp(name, "w:footerReference") == 0) {
      const char* rel_id = attr(el, "r:id");
      if (rel_id != nullptr && state != nullptr) {
        state->footer_reference_types[rel_id] = header_footer_type_from(attr(el, "w:type"));
      }
    }
    // The section property regenerates its header/footer references from the
    // attached parts when the package is written again, so the `r:id` values
    // read above are only used to classify the parts (default/first/even).
  }
}

// ---------------------------------------------------------------------------
// Body
// ---------------------------------------------------------------------------

Docx parse_document_xml(ZipReader& zip, ParseState& state) {
  const std::string xml = read_part(zip, kDocumentPart);
  pugi::xml_document document;
  load_part(xml, kDocumentPart, document);
  pugi::xml_node root = root_of(document, "w:document", kDocumentPart);

  MediaResolver media;
  media.zip = &zip;
  media.rels = &state.document_rels;

  Docx builder;
  docx::Document built;

  for (pugi::xml_node body = root.first_child(); body; body = body.next_sibling()) {
    if (std::strcmp(body.name(), "w:body") != 0) {
      continue;
    }
    parse_block_children(body, built, media, state);
  }

  builder.document(built);
  return builder;
}

void parse_run_property_default(pugi::xml_node node, RunPropertyDefault& out) {
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    if (std::strcmp(el.name(), "w:rPr") != 0) {
      continue;
    }
    RunProperty property;
    parse_run_property(el, property);
    out.run_property(property);
  }
}

void parse_paragraph_property_default(pugi::xml_node node,
                                      ParagraphPropertyDefault& out) {
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    if (std::strcmp(el.name(), "w:pPr") != 0) {
      continue;
    }
    ParagraphProperty property;
    parse_paragraph_property(el, property);
    out.paragraph_property(property);
  }
}

void parse_doc_defaults(pugi::xml_node node, DocDefaults& out) {
  RunPropertyDefault run_default;
  ParagraphPropertyDefault paragraph_default;
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:rPrDefault") == 0) {
      parse_run_property_default(el, run_default);
    } else if (std::strcmp(name, "w:pPrDefault") == 0) {
      parse_paragraph_property_default(el, paragraph_default);
    }
  }
  out.run_property_default(run_default);
  out.paragraph_property_default(paragraph_default);
}

/// One `<w:style>`.
///
/// `w:qFormat` is the one flag that needs care: `Style` defaults it to on (the
/// docx-rs constructor does too), so an absent element means the caller set
/// `q_format(false)` and has to be reconstructed as such, or the rebuilt part
/// would grow a `w:qFormat` that was never there.
Style parse_style(pugi::xml_node node) {
  Style style(attr_string(node, "w:styleId"), style_type_from(attr(node, "w:type")));
  if (attribute_true(node, "w:default")) {
    style.default_style();
  }

  RunProperty run_property;
  ParagraphProperty paragraph_property;
  bool q_format = false;
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:name") == 0) {
      style.name(attr_string(el, "w:val"));
    } else if (std::strcmp(name, "w:basedOn") == 0) {
      style.based_on(attr_string(el, "w:val"));
    } else if (std::strcmp(name, "w:next") == 0) {
      style.next(attr_string(el, "w:val"));
    } else if (std::strcmp(name, "w:link") == 0) {
      style.link(attr_string(el, "w:val"));
    } else if (std::strcmp(name, "w:qFormat") == 0) {
      q_format = toggle_value(el);
    } else if (std::strcmp(name, "w:uiPriority") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        style.ui_priority(static_cast<std::size_t>(std::atoi(val)));
      }
    } else if (std::strcmp(name, "w:semiHidden") == 0) {
      if (toggle_value(el)) style.semi_hidden();
    } else if (std::strcmp(name, "w:unhideWhenUsed") == 0) {
      if (toggle_value(el)) style.unhide_when_used();
    } else if (std::strcmp(name, "w:rPr") == 0) {
      parse_run_property(el, run_property);
    } else if (std::strcmp(name, "w:pPr") == 0) {
      parse_paragraph_property(el, paragraph_property);
    }
    // `w:tcPr` / `w:tblPr` (table styles) and the `w:aliases` /
    // `w:autoRedefine` flags are outside the C++ `Style` contract.
  }
  style.q_format(q_format);
  style.run_property(run_property);
  style.paragraph_property(paragraph_property);
  return style;
}

Styles parse_styles_xml(const std::string& xml) {
  pugi::xml_document document;
  load_part(xml, kStylesPart, document);
  pugi::xml_node root = root_of(document, "w:styles", kStylesPart);

  Styles styles;
  for (pugi::xml_node el = root.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:docDefaults") == 0) {
      DocDefaults defaults;
      parse_doc_defaults(el, defaults);
      styles.doc_defaults(defaults);
    } else if (std::strcmp(name, "w:style") == 0) {
      styles.add_style(parse_style(el));
    }
    // `w:latentStyles` and `w:latentStylesException` are ignored.
  }
  return styles;
}

// ---------------------------------------------------------------------------
// Numbering
// ---------------------------------------------------------------------------

Level parse_level(pugi::xml_node node) {
  Level level(static_cast<std::size_t>(attr_int(node, "w:ilvl")));
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:start") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        level.start(static_cast<std::uint32_t>(std::atoi(val)));
      }
    } else if (std::strcmp(name, "w:numFmt") == 0) {
      level.format(attr_string(el, "w:val"));
    } else if (std::strcmp(name, "w:lvlText") == 0) {
      level.text(attr_string(el, "w:val"));
    } else if (std::strcmp(name, "w:lvlJc") == 0) {
      level.justification(alignment_from(attr(el, "w:val")));
    } else if (std::strcmp(name, "w:suff") == 0) {
      level.suffix(level_suffix_from(attr(el, "w:val")));
    } else if (std::strcmp(name, "w:lvlRestart") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        level.level_restart(static_cast<std::size_t>(std::atoi(val)));
      }
    } else if (std::strcmp(name, "w:pStyle") == 0) {
      level.paragraph_style(attr_string(el, "w:val"));
    } else if (std::strcmp(name, "w:pPr") == 0) {
      ParagraphProperty property;
      parse_paragraph_property(el, property);
      level.paragraph_property(property);
    } else if (std::strcmp(name, "w:rPr") == 0) {
      RunProperty property;
      parse_run_property(el, property);
      level.run_property(property);
    }
    // `w:isLgl` has no counterpart in the C++ `Level`.
  }
  return level;
}

LevelOverride parse_level_override(pugi::xml_node node) {
  LevelOverride level_override(static_cast<std::size_t>(attr_int(node, "w:ilvl")));
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:startOverride") == 0) {
      const char* val = attr(el, "w:val");
      if (val != nullptr) {
        level_override.start_override(static_cast<std::uint32_t>(std::atoi(val)));
      }
    } else if (std::strcmp(name, "w:lvl") == 0) {
      level_override.level(parse_level(el));
    }
  }
  return level_override;
}

AbstractNumbering parse_abstract_numbering(pugi::xml_node node) {
  AbstractNumbering numbering(static_cast<std::size_t>(attr_int(node, "w:abstractNumId")));
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:multiLevelType") == 0) {
      numbering.multi_level_type(attr_string(el, "w:val"));
    } else if (std::strcmp(name, "w:lvl") == 0) {
      numbering.add_level(parse_level(el));
    }
    // `w:numStyleLink` / `w:styleLink` (style-linked numbering) are skipped.
  }
  return numbering;
}

Numbering parse_numbering(pugi::xml_node node) {
  const std::size_t id = static_cast<std::size_t>(attr_int(node, "w:numId"));
  std::size_t abstract_id = 0;
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    if (std::strcmp(el.name(), "w:abstractNumId") == 0) {
      abstract_id = static_cast<std::size_t>(attr_int(el, "w:val"));
    }
  }

  Numbering numbering(id, abstract_id);
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    if (std::strcmp(el.name(), "w:lvlOverride") == 0) {
      numbering.add_level_override(parse_level_override(el));
    }
  }
  return numbering;
}

Numberings parse_numbering_xml(const std::string& xml) {
  pugi::xml_document document;
  load_part(xml, kNumberingPart, document);
  pugi::xml_node root = root_of(document, "w:numbering", kNumberingPart);

  Numberings numberings;
  for (pugi::xml_node el = root.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:abstractNum") == 0) {
      numberings.add_abstract_numbering(parse_abstract_numbering(el));
    } else if (std::strcmp(name, "w:num") == 0) {
      numberings.add_numbering(parse_numbering(el));
    }
    // `w:numPicBullet` is ignored: this model has no picture bullets.
  }
  return numberings;
}

// ---------------------------------------------------------------------------
// Comments and footnotes
// ---------------------------------------------------------------------------

/// Plain text of a paragraph, used to seed the `Comment` body (the model's
/// `Comment` constructor starts from a text and lets callers append further
/// paragraphs).
void collect_paragraph_text(pugi::xml_node node, std::string& out) {
  for (pugi::xml_node el = node.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:t") == 0) {
      out += text_of(el);
    } else if (std::strcmp(name, "w:tab") == 0) {
      out += '\t';
    } else if (std::strncmp(name, "w:", 2) == 0) {
      // Descend into runs, hyperlinks, smart tags, ... but not into `w:t`,
      // whose character data was handled above.
      collect_paragraph_text(el, out);
    }
  }
}

/// Parts under `word/charts/`, `word/embeddings/` and `word/diagrams/` are not
/// modelled. They are carried through unchanged, together with the relationship
/// the document uses to reach them, so a chart or an embedded object survives a
/// save instead of turning into a dangling reference.
/// Last path component of a part name or relationship target.
std::string file_name_of(const std::string& path) {
  const std::size_t slash = path.find_last_of('/');
  return slash == std::string::npos ? path : path.substr(slash + 1);
}

bool ends_with(const std::string& value, const char* suffix) {
  const std::size_t length = std::strlen(suffix);
  return value.size() >= length &&
         value.compare(value.size() - length, length, suffix) == 0;
}

std::string extra_part_content_type(const std::string& name) {
  if (name.compare(0, 12, "word/charts/") == 0 && ends_with(name, ".xml")) {
    return "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
  }
  if (ends_with(name, ".xlsx")) {
    return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  }
  if (ends_with(name, ".docx")) {
    return "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
  }
  return "application/octet-stream";
}

std::vector<XMLDocx::ExtraPart> collect_extra_parts(ZipReader& zip,
                                                    const RelationshipMap& document_rels) {
  std::vector<XMLDocx::ExtraPart> parts;
  const std::vector<std::string> names = zip.names();
  for (std::size_t i = 0; i < names.size(); ++i) {
    const std::string& name = names[i];
    const bool known_prefix = name.compare(0, 12, "word/charts/") == 0 ||
                              name.compare(0, 15, "word/embeddings/") == 0 ||
                              name.compare(0, 14, "word/diagrams/") == 0;
    if (!known_prefix || ends_with(name, ".rels")) {
      continue;
    }
    XMLDocx::ExtraPart part;
    part.name = name;
    part.content = zip.read(name);
    part.content_type = extra_part_content_type(name);
    const std::string file = file_name_of(name);
    const std::vector<Relationship>& relationships = document_rels.entries();
    for (std::size_t r = 0; r < relationships.size(); ++r) {
      if (file_name_of(relationships[r].target) == file) {
        part.rel_id = relationships[r].id;
        part.rel_type = relationships[r].type;
        part.rel_target = relationships[r].target;
        break;
      }
    }
    parts.push_back(part);
  }
  return parts;
}
/// `word/commentsExtended.xml` — the modern-comments side table.
CommentsExtended parse_comments_extended_xml(const std::string& xml) {
  pugi::xml_document document;
  load_part(xml, kCommentsExtendedPart, document);
  pugi::xml_node root = root_of(document, "w15:commentsEx", kCommentsExtendedPart);

  CommentsExtended extended;
  for (pugi::xml_node el = root.first_child(); el; el = el.next_sibling()) {
    if (std::strcmp(el.name(), "w15:commentEx") != 0) {
      continue;
    }
    const char* para_id = attr(el, "w15:paraId");
    if (para_id == nullptr) {
      continue;
    }
    CommentEx entry(para_id, toggle_value_from(attr(el, "w15:done")));
    if (const char* parent = attr(el, "w15:paraIdParent")) {
      entry.parent_para_id(parent);
    }
    extended.add(entry);
  }
  return extended;
}
Comments parse_comments_xml(const std::string& xml, const MediaResolver& media) {
  pugi::xml_document document;
  load_part(xml, kCommentsPart, document);
  pugi::xml_node root = root_of(document, "w:comments", kCommentsPart);

  Comments comments;
  for (pugi::xml_node el = root.first_child(); el; el = el.next_sibling()) {
    if (std::strcmp(el.name(), "w:comment") != 0) {
      continue;
    }
    const std::size_t id = static_cast<std::size_t>(attr_int(el, "w:id"));
    std::vector<Paragraph> paragraphs;
    for (pugi::xml_node child = el.first_child(); child; child = child.next_sibling()) {
      if (std::strcmp(child.name(), "w:p") == 0) {
        paragraphs.push_back(parse_paragraph(child, media));
      }
    }

    // `Comment::new` already appends one paragraph carrying `content`, so seed
    // it with the first paragraph's text and append the remaining paragraphs.
    // Formatting inside the first comment paragraph is flattened to text, which
    // is the best the `Comment` contract allows.
    std::string content;
    if (!paragraphs.empty()) {
      for (pugi::xml_node child = el.first_child(); child; child = child.next_sibling()) {
        if (std::strcmp(child.name(), "w:p") == 0) {
          collect_paragraph_text(child, content);
          break;
        }
      }
    }
    Comment comment(id, attr_string(el, "w:author"), attr_string(el, "w:date"), content);
    for (std::size_t i = 1; i < paragraphs.size(); ++i) {
      comment.add_paragraph(paragraphs[i]);
    }
    comments.add_comment(comment);
  }
  return comments;
}

Footnotes parse_footnotes_xml(const std::string& xml, const MediaResolver& media) {
  pugi::xml_document document;
  load_part(xml, kFootnotesPart, document);
  pugi::xml_node root = root_of(document, "w:footnotes", kFootnotesPart);

  Footnotes footnotes;
  for (pugi::xml_node el = root.first_child(); el; el = el.next_sibling()) {
    if (std::strcmp(el.name(), "w:footnote") != 0) {
      continue;
    }
    const char* id_value = attr(el, "w:id");
    if (id_value == nullptr || id_value[0] == '-') {
      // Word's separator (`-1`) and continuation-separator (`0`) footnotes are
      // package machinery, not user content; negative ids do not fit the
      // model's `std::size_t` anyway.
      continue;
    }
    std::vector<Paragraph> paragraphs;
    for (pugi::xml_node child = el.first_child(); child; child = child.next_sibling()) {
      if (std::strcmp(child.name(), "w:p") == 0) {
        paragraphs.push_back(parse_paragraph(child, media));
      }
    }
    footnotes.add_footnote(
        Footnote(static_cast<std::size_t>(std::atoi(id_value)), std::move(paragraphs)));
  }
  return footnotes;
}

// ---------------------------------------------------------------------------
// Header / footer parts
// ---------------------------------------------------------------------------

/// `"word/header12.xml"` -> index 12; `is_numbered_part` gates the shape.
struct NumberedPart {
  unsigned index = 0;
  std::string name;
};

bool is_numbered_part(const std::string& name, const std::string& prefix) {
  const std::size_t suffix = 4;  // ".xml"
  if (name.size() <= prefix.size() + suffix) {
    return false;
  }
  if (name.compare(0, prefix.size(), prefix) != 0) {
    return false;
  }
  if (name.compare(name.size() - suffix, suffix, ".xml") != 0) {
    return false;
  }
  const std::size_t digits_end = name.size() - suffix;
  for (std::size_t i = prefix.size(); i < digits_end; ++i) {
    if (name[i] < '0' || name[i] > '9') {
      return false;
    }
  }
  return true;
}

/// `word/header1.xml`, `word/header2.xml`, ... sorted by their number, so the
/// parts are attached in the same order `XMLDocx::pack_to` writes them.
std::vector<NumberedPart> numbered_parts(const std::vector<std::string>& names,
                                         const char* stem) {
  const std::string prefix = std::string("word/") + stem;
  std::vector<NumberedPart> parts;
  for (std::size_t i = 0; i < names.size(); ++i) {
    if (!is_numbered_part(names[i], prefix)) {
      continue;
    }
    NumberedPart part;
    part.name = names[i];
    const std::size_t digits_begin = prefix.size();
    const std::size_t digits_end = names[i].size() - 4;  // strip ".xml"
    part.index = static_cast<unsigned>(
        std::atoi(names[i].substr(digits_begin, digits_end - digits_begin).c_str()));
    parts.push_back(part);
  }
  std::sort(parts.begin(), parts.end(),
            [](const NumberedPart& a, const NumberedPart& b) { return a.index < b.index; });
  return parts;
}

std::string basename(const std::string& path) {
  const std::size_t slash = path.find_last_of('/');
  return slash == std::string::npos ? path : path.substr(slash + 1);
}

/// `word/header1.xml` -> `word/_rels/header1.xml.rels`.
std::string rels_part_name(const std::string& part) {
  const std::size_t slash = part.find_last_of('/');
  const std::string directory =
      slash == std::string::npos ? std::string() : part.substr(0, slash + 1);
  return directory + "_rels/" + basename(part) + ".rels";
}

/// Resolve which `w:type` a header/footer part is referenced as. A part that no
/// section references (or that has no relationship entry) is treated as the
/// default one, which is what Word assumes as well.
HeaderFooterType reference_type(const ParseState& state, bool header,
                                const std::string& target) {
  const std::map<std::string, HeaderFooterType>& refs =
      header ? state.header_reference_types : state.footer_reference_types;
  for (std::map<std::string, HeaderFooterType>::const_iterator it = refs.begin();
       it != refs.end(); ++it) {
    const Relationship* relationship = state.document_rels.find(it->first);
    if (relationship != nullptr && basename(relationship->target) == target) {
      return it->second;
    }
  }
  return HeaderFooterType::Default;
}

/// Block children of a header/footer part, descending into the same wrappers the
/// body walker handles (`w:sdt` around a page-number field is common).
template <class AddParagraph, class AddTable>
void parse_hf_blocks(pugi::xml_node parent, const MediaResolver& media,
                     AddParagraph& add_paragraph, AddTable& add_table) {
  for (pugi::xml_node el = parent.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:p") == 0) {
      add_paragraph(parse_paragraph(el, media));
    } else if (std::strcmp(name, "w:tbl") == 0) {
      add_table(parse_table(el, media));
    } else if (std::strcmp(name, "w:sdt") == 0 || std::strcmp(name, "w:sdtContent") == 0 ||
               std::strcmp(name, "w:ins") == 0 || std::strcmp(name, "w:moveTo") == 0 ||
               std::strcmp(name, "w:customXml") == 0) {
      parse_hf_blocks(el, media, add_paragraph, add_table);
    }
    // `w:del`/`w:moveFrom` are skipped for the same reason as in the body.
  }
}

/// Read `part` and hand over its contents; the part's own relationship part is
/// parsed first so hyperlinks inside a header/footer resolve.
template <class AddParagraph, class AddTable>
void parse_hf_xml(ZipReader& zip, const std::string& part, const char* root_name,
                  AddParagraph add_paragraph, AddTable add_table) {
  const std::string xml = read_part(zip, part);
  RelationshipMap rels;
  const std::string rels_part = rels_part_name(part);
  if (zip.has(rels_part)) {
    parse_rels_xml(read_part(zip, rels_part), rels_part.c_str(), rels);
  }

  // Pictures inside a header/footer resolve through that part's own rels.
  MediaResolver media;
  media.zip = &zip;
  media.rels = &rels;

  pugi::xml_document document;
  load_part(xml, part.c_str(), document);
  pugi::xml_node root = root_of(document, root_name, part.c_str());
  parse_hf_blocks(root, media, add_paragraph, add_table);
}

void attach_header_footer_parts(ZipReader& zip, const ParseState& state,
                                Docx& builder) {
  const std::vector<std::string> names = zip.names();

  const std::vector<NumberedPart> headers = numbered_parts(names, "header");
  for (std::size_t i = 0; i < headers.size(); ++i) {
    Header header;
    parse_hf_xml(zip, headers[i].name, "w:hdr",
                 [&header](const Paragraph& p) { header.add_paragraph(p); },
                 [&header](const Table& t) { header.add_table(t); });
    switch (reference_type(state, true, basename(headers[i].name))) {
      case HeaderFooterType::First:
        builder.first_header(header);
        break;
      case HeaderFooterType::Even:
        builder.even_header(header);
        break;
      case HeaderFooterType::Default:
        builder.header(header);
        break;
    }
  }

  const std::vector<NumberedPart> footers = numbered_parts(names, "footer");
  for (std::size_t i = 0; i < footers.size(); ++i) {
    Footer footer;
    parse_hf_xml(zip, footers[i].name, "w:ftr",
                 [&footer](const Paragraph& p) { footer.add_paragraph(p); },
                 [&footer](const Table& t) { footer.add_table(t); });
    switch (reference_type(state, false, basename(footers[i].name))) {
      case HeaderFooterType::First:
        builder.first_footer(footer);
        break;
      case HeaderFooterType::Even:
        builder.even_footer(footer);
        break;
      case HeaderFooterType::Default:
        builder.footer(footer);
        break;
    }
  }
}

// ---------------------------------------------------------------------------
// Document properties and settings
// ---------------------------------------------------------------------------

/// Strip the literal braces docx-rs puts around `<w15:docId w15:val>`.
std::string unbrace(const std::string& value) {
  if (value.size() >= 2 && value[0] == '{' && value[value.size() - 1] == '}') {
    return value.substr(1, value.size() - 2);
  }
  return value;
}

CharacterSpacingValues character_spacing_from(const char* value) {
  if (value != nullptr && std::strcmp(value, "compressPunctuation") == 0) {
    return CharacterSpacingValues::CompressPunctuation;
  }
  if (value != nullptr && std::strcmp(value, "compressPunctuationAndJapaneseKana") == 0) {
    return CharacterSpacingValues::CompressPunctuationAndJapaneseKana;
  }
  return CharacterSpacingValues::DoNotCompress;
}

/// Read the two compatibility settings the writer emits inside `<w:compat>`.
void parse_compat_settings(pugi::xml_node compat, Settings& out) {
  for (pugi::xml_node el = compat.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:characterSpacingControl") == 0) {
      out.character_spacing_control(character_spacing_from(attr(el, "w:val")));
    } else if (std::strcmp(name, "w:adjustLineHeightInTable") == 0) {
      out.adjust_line_height_in_table();
    }
  }
}

/// `word/settings.xml` → `Settings`. Only the values the writer can emit are
/// read back; anything else is left at its default.
void parse_settings_xml(const std::string& xml, Settings& out) {
  pugi::xml_document document;
  load_part(xml, "word/settings.xml", document);
  pugi::xml_node root = root_of(document, "w:settings", "word/settings.xml");

  for (pugi::xml_node el = root.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    if (std::strcmp(name, "w:defaultTabStop") == 0) {
      out.default_tab_stop(static_cast<std::uint32_t>(attr_int(el, "w:val", 840)));
    } else if (std::strcmp(name, "w15:docId") == 0) {
      const char* value = attr(el, "w15:val");
      if (value != nullptr) {
        out.doc_id(unbrace(value));
      }
    } else if (std::strcmp(name, "w:docVars") == 0) {
      for (pugi::xml_node var = el.first_child(); var; var = var.next_sibling()) {
        if (std::strcmp(var.name(), "w:docVar") != 0) {
          continue;
        }
        const char* var_name = attr(var, "w:name");
        const char* var_value = attr(var, "w:val");
        if (var_name != nullptr && var_value != nullptr) {
          out.add_doc_var(var_name, var_value);
        }
      }
    } else if (std::strcmp(name, "w:evenAndOddHeaders") == 0) {
      out.even_and_odd_headers();
    } else if (std::strcmp(name, "w:compat") == 0) {
      // The writer nests these two inside `<w:compat>`, which is where docx-rs
      // puts them.
      parse_compat_settings(el, out);
    } else if (std::strcmp(name, "w:footnotePr") == 0) {
      std::vector<int> ids;
      for (pugi::xml_node note = el.first_child(); note; note = note.next_sibling()) {
        if (std::strcmp(note.name(), "w:footnote") == 0) {
          ids.push_back(attr_int(note, "w:id", 0));
        }
      }
      out.footnote_ids(ids);
    } else if (std::strcmp(name, "w:endnotePr") == 0) {
      std::vector<int> ids;
      for (pugi::xml_node note = el.first_child(); note; note = note.next_sibling()) {
        if (std::strcmp(note.name(), "w:endnote") == 0) {
          ids.push_back(attr_int(note, "w:id", 0));
        }
      }
      out.endnote_ids(ids);
    }
  }
}

/// `docProps/core.xml` → `CoreProps`.
void parse_core_props_xml(const std::string& xml, CoreProps& out) {
  pugi::xml_document document;
  load_part(xml, "docProps/core.xml", document);
  pugi::xml_node root = root_of(document, "cp:coreProperties", "docProps/core.xml");

  for (pugi::xml_node el = root.first_child(); el; el = el.next_sibling()) {
    const char* name = el.name();
    const std::string text = el.text().get();
    if (std::strcmp(name, "dc:title") == 0) {
      out.title = text;
    } else if (std::strcmp(name, "dc:subject") == 0) {
      out.subject = text;
    } else if (std::strcmp(name, "dc:creator") == 0) {
      out.creator = text;
    } else if (std::strcmp(name, "dc:description") == 0) {
      out.description = text;
    } else if (std::strcmp(name, "dc:language") == 0) {
      out.language = text;
    } else if (std::strcmp(name, "cp:keywords") == 0) {
      out.keywords = text;
    } else if (std::strcmp(name, "cp:lastModifiedBy") == 0) {
      out.last_modified_by = text;
    } else if (std::strcmp(name, "cp:revision") == 0) {
      out.revision = text;
    } else if (std::strcmp(name, "dcterms:created") == 0) {
      out.created = text;
    } else if (std::strcmp(name, "dcterms:modified") == 0) {
      out.updated = text;
    }
  }
}

/// `docProps/custom.xml` → `DocPropsCustom`.
void parse_custom_props_xml(const std::string& xml, DocPropsCustom& out) {
  pugi::xml_document document;
  load_part(xml, "docProps/custom.xml", document);
  pugi::xml_node root = root_of(document, "Properties", "docProps/custom.xml");

  for (pugi::xml_node property = root.first_child(); property;
       property = property.next_sibling()) {
    if (std::strcmp(property.name(), "property") != 0) {
      continue;
    }
    const char* name = attr(property, "name");
    if (name == nullptr) {
      continue;
    }
    // The value lives in a `vt:*` child (`vt:lpwstr` for strings, but Word also
    // writes `vt:i4`, `vt:bool`, …); take whatever text the child carries so the
    // value survives even if the type is one we do not name.
    std::string value;
    for (pugi::xml_node child = property.first_child(); child; child = child.next_sibling()) {
      const std::string text = child.text().get();
      if (!text.empty()) {
        value = text;
        break;
      }
    }
    out.add_property(name, value);
  }
}

// ---------------------------------------------------------------------------
// Package assembly
// ---------------------------------------------------------------------------

/// Parse every part the package carries. Missing optional parts are not an
/// error: the rebuilt package simply contains the default part for them.
Docx parse_package(ZipReader& zip) {
  if (!zip.has(kDocumentPart)) {
    throw ReadDocxError(std::string("not a docx package (") + kDocumentPart + " is missing)");
  }

  // The main part's relationships are needed twice: to resolve body hyperlinks
  // and to classify header/footer parts.
  ParseState state;
  if (zip.has(kDocumentRelsPart)) {
    parse_rels_xml(read_part(zip, kDocumentRelsPart), kDocumentRelsPart,
                   state.document_rels);
  }

  Docx builder = parse_document_xml(zip, state);

  // Comments and footnotes resolve relationships against the main part's rels
  // in this model, so they share its resolver.
  MediaResolver media;
  media.zip = &zip;
  media.rels = &state.document_rels;

  if (zip.has(kStylesPart)) {
    builder.styles(parse_styles_xml(read_part(zip, kStylesPart)));
  }
  if (zip.has(kNumberingPart)) {
    builder.numberings(parse_numbering_xml(read_part(zip, kNumberingPart)));
  }
  if (zip.has(kCommentsPart)) {
    builder.comments(parse_comments_xml(read_part(zip, kCommentsPart), media));
  }
  builder.extra_parts(collect_extra_parts(zip, state.document_rels));
  if (zip.has(kCommentsExtendedPart)) {
    builder.comments_extended(parse_comments_extended_xml(read_part(zip, kCommentsExtendedPart)));
  }
  if (zip.has(kFootnotesPart)) {
    builder.footnotes(parse_footnotes_xml(read_part(zip, kFootnotesPart), media));
  }

  attach_header_footer_parts(zip, state, builder);

  // Document properties and settings, so a round trip does not silently reset
  // the author, dates and custom properties to this library's defaults.
  if (zip.has("word/settings.xml")) {
    Settings settings;
    parse_settings_xml(read_part(zip, "word/settings.xml"), settings);
    builder.settings(settings);
  }
  if (zip.has("docProps/core.xml")) {
    CoreProps props;
    parse_core_props_xml(read_part(zip, "docProps/core.xml"), props);
    builder.core_props(props);
  }
  if (zip.has("docProps/custom.xml")) {
    DocPropsCustom custom;
    parse_custom_props_xml(read_part(zip, "docProps/custom.xml"), custom);
    builder.custom_props(custom);
  }

  return builder;
}

}  // namespace

Docx read_docx(const std::string& path) {
  try {
    ZipReader zip(path);
    return parse_package(zip);
  } catch (const ReadDocxError&) {
    throw;
  } catch (const std::exception& error) {
    throw ReadDocxError("cannot read docx package " + path + ": " + error.what());
  }
}

Docx read_docx(const std::vector<std::uint8_t>& bytes) {
  try {
    ZipReader zip(bytes);
    return parse_package(zip);
  } catch (const ReadDocxError&) {
    throw;
  } catch (const std::exception& error) {
    throw ReadDocxError(std::string("cannot read docx package: ") + error.what());
  }
}

Docx read_docx(const void* data, std::size_t size) {
  if (data == nullptr || size == 0) {
    throw ReadDocxError("empty docx buffer");
  }
  const std::uint8_t* begin = static_cast<const std::uint8_t*>(data);
  return read_docx(std::vector<std::uint8_t>(begin, begin + size));
}

}  // namespace docx
