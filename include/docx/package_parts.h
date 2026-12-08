// Top-level package parts: `[Content_Types].xml`, the `*.rels` parts,
// `word/settings.xml` and the three `docProps/*` parts.
//
// Mirrors docx-rs:
//   src/documents/content_types.rs
//   src/documents/rels.rs (+ document_rels.rs, header_rels.rs, footer_rels.rs)
//   src/documents/settings.rs
//   src/documents/doc_props/{core,app,custom}.rs
//
// Every type below (except `Relationship`, which is a plain value object) is
// serialized as a whole file of the OPC package, so its `build_to()` writes the
// XML declaration first and the root element second - exactly like the Rust
// `build_to()` implementations, which all start with
// `XMLBuilder::declaration(...)`.
//
// Escaping: docx-rs escapes values while the model is built (`Text::new`,
// `Name::new`, ...) and its XML writer never escapes. None of these builders
// escape either: attribute and text values are written verbatim. That keeps
// the bytes identical to docx-rs and means callers must hand in pre-escaped
// strings when they need entity-safe output.
#pragma once

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "docx/build_xml.h"
#include "docx/optional.h"
#include "docx/types.h"

namespace docx {

// ---------------------------------------------------------------------------
// [Content_Types].xml
// ---------------------------------------------------------------------------

/// `[Content_Types].xml` - the package manifest of content types.
///
/// ```xml
/// <?xml version="1.0" encoding="UTF-8"?><Types xmlns="...content-types">...
/// ```
///
/// docx-rs keeps the overrides in a `BTreeMap<String, String>`, so it emits
/// them in lexicographic part-name order (and a repeated path overwrites the
/// earlier value). This builder keeps insertion order instead: to reproduce a
/// docx-rs `[Content_Types].xml` byte for byte, add the overrides sorted by
/// part name, e.g. `/_rels/.rels`, `/docProps/app.xml`, `/docProps/core.xml`,
/// `/docProps/custom.xml`, `/word/_rels/document.xml.rels`, ...
class ContentTypes : public BuildXML {
 public:
  ContentTypes() = default;

  /// `<Default ContentType="..." Extension="..." />`
  ///
  /// Note the writer's attribute order: docx-rs `XMLBuilder::add_default`
  /// receives `(name, extension)` but emits `ContentType` first and
  /// `Extension` second.
  ContentTypes& add_default(const std::string& extension, const std::string& content_type);

  /// `<Override PartName="..." ContentType="..." />`
  ContentTypes& add_override(const std::string& part_name, const std::string& content_type);

  void build_to(xml::EventWriter& writer) const override;

 private:
  // (extension, content type)
  std::vector<std::pair<std::string, std::string>> defaults_;
  // (part name, content type)
  std::vector<std::pair<std::string, std::string>> overrides_;
};

// ---------------------------------------------------------------------------
// *.rels
// ---------------------------------------------------------------------------

/// `<Relationship Id="..." Type="..." Target="..." [TargetMode="..."] />`
class Relationship {
 public:
  Relationship(std::string id, std::string type, std::string target);

  /// Add `TargetMode="..."` (docx-rs `relationship_with_mode`).
  Relationship& target_mode(std::string mode);

  const std::string& id() const { return id_; }
  const std::string& type() const { return type_; }
  const std::string& target() const { return target_; }

  bool has_target_mode() const { return target_mode_.has(); }
  /// Only meaningful when `has_target_mode()` is true.
  const std::string& target_mode() const { return target_mode_.get(); }

 private:
  std::string id_;
  std::string type_;
  std::string target_;
  Maybe<std::string> target_mode_;
};

/// A `*.rels` file: `<Relationships xmlns="...relationships">...</Relationships>`.
class Rels : public BuildXML {
 public:
  Rels() = default;

  /// Append one `<Relationship>`; relationships keep insertion order.
  Rels& add_relationship(const Relationship& relationship);

  /// True when an `Id` has already been registered.
  bool has_id(const std::string& id) const;

  void build_to(xml::EventWriter& writer) const override;

 private:
  std::vector<Relationship> relationships_;
};

/// `word/_rels/document.xml.rels`.
///
/// Same shape as `Rels`; the distinct type keeps the call sites self
/// documenting. docx-rs's `DocumentRels` also emits a fixed head of part
/// relationships (styles, fontTable, settings, commentsExtended, ...) before
/// the optional ones; here the owner of the part adds every relationship
/// explicitly, so the exact set and order stay visible at the call site.
class DocumentRels : public Rels {};

/// `word/_rels/headerN.xml.rels`.
class HeaderRels : public Rels {};

/// `word/_rels/footerN.xml.rels`.
class FooterRels : public Rels {};

// ---------------------------------------------------------------------------
// word/settings.xml
// ---------------------------------------------------------------------------

/// `word/settings.xml`.
///
/// Unlike the other parts this one is declared `standalone="yes"`. The output
/// layout follows docx-rs `Settings::build_to` exactly: `w:defaultTabStop`,
/// `w:zoom`, `w:compat` (whose six `w:compatSetting` entries are always
/// written), then the optional `w15:docId`, `w:docVars` and
/// `w:evenAndOddHeaders` children.
class Settings : public BuildXML {
 public:
  Settings() = default;

  /// `<w:defaultTabStop w:val="..." />` (docx-rs default: 840).
  Settings& default_tab_stop(std::uint32_t value);

  /// `<w15:docId w15:val="{...}" />` - docx-rs wraps the id in braces.
  Settings& doc_id(std::string id);

  /// Append `<w:docVar w:name="..." w:val="..." />` (docx-rs `add_doc_var`).
  Settings& add_doc_var(std::string name, std::string value);

  /// `<w:evenAndOddHeaders />`
  Settings& even_and_odd_headers();

  /// `<w:adjustLineHeightInTable />`
  Settings& adjust_line_height_in_table();

  /// `<w:characterSpacingControl w:val="..." />`
  Settings& character_spacing_control(CharacterSpacingValues value);

  /// `<w:footnotePr><w:footnote w:id="..." />…</w:footnotePr>` — the footnote
  /// separator/continuation ids (`-1` and `0` in a Word document). docx-rs does
  /// not model this element; it is carried for round-trip fidelity.
  Settings& footnote_ids(std::vector<int> ids);
  /// Same for `<w:endnotePr>`.
  Settings& endnote_ids(std::vector<int> ids);

  void build_to(xml::EventWriter& writer) const override;

 private:
  std::uint32_t default_tab_stop_ = 840;  // docx-rs `DefaultTabStop::new(840)`
  Maybe<std::string> doc_id_;
  std::vector<std::pair<std::string, std::string>> doc_vars_;  // (name, value)
  Maybe<CharacterSpacingValues> character_spacing_control_;
  std::vector<int> footnote_ids_;
  bool has_footnote_pr_ = false;
  std::vector<int> endnote_ids_;
  bool has_endnote_pr_ = false;
  bool even_and_odd_headers_ = false;
  bool adjust_line_height_in_table_ = false;
};

// ---------------------------------------------------------------------------
// docProps/core.xml
// ---------------------------------------------------------------------------

/// Values of `docProps/core.xml`, i.e. docx-rs `CorePropsConfig`.
///
/// An empty string means "not set" (`Option::None` in Rust). `created` and
/// `updated` are W3CDTF strings such as `"2021-01-01T00:00:00Z"`; when they are
/// empty docx-rs writes its `"1970-01-01T00:00:00Z"` fallback, and an empty
/// `creator` / `last_modified_by` becomes `"unknown"`.
///
/// Two remarks on the field list:
///   * `language` is kept because docx-rs emits `<dc:language>` for it;
///   * `keywords` has no counterpart in docx-rs's writer (it never writes
///     `<cp:keywords>`), so the field is carried for the reader round-trip
///     only and is not serialized.
struct CoreProps {
  std::string title;
  std::string subject;
  std::string creator;
  std::string keywords;  // carried only; docx-rs never writes <cp:keywords>
  std::string description;
  std::string language;
  std::string last_modified_by;
  std::string revision;  // decimal text; empty means the docx-rs default "1"
  std::string created;   // W3CDTF, e.g. "2021-01-01T00:00:00Z"
  std::string updated;   // W3CDTF, e.g. "2021-01-01T00:00:00Z"
};

/// `docProps/core.xml`.
///
/// Default-constructed output is docx-rs `CoreProps::new(CorePropsConfig::new())`:
/// every value falls back to `unknown` / `1` / `1970-01-01T00:00:00Z`.
class DocPropsCore : public BuildXML {
 public:
  DocPropsCore();
  DocPropsCore(const CoreProps& props);

  const CoreProps& props() const { return props_; }

  void build_to(xml::EventWriter& writer) const override;

 private:
  CoreProps props_;
};

// ---------------------------------------------------------------------------
// docProps/app.xml
// ---------------------------------------------------------------------------

/// `docProps/app.xml` - docx-rs `AppProps`, which carries no data at all:
/// `<Properties xmlns="..." xmlns:vt="..." />`.
class DocPropsApp : public BuildXML {
 public:
  DocPropsApp() = default;

  void build_to(xml::EventWriter& writer) const override;
};

// ---------------------------------------------------------------------------
// docProps/custom.xml
// ---------------------------------------------------------------------------

/// `docProps/custom.xml` - docx-rs `CustomProps`.
///
/// Each property becomes
/// `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="N" name="...">
///    <vt:lpwstr>...</vt:lpwstr>
///  </property>`
/// with `pid` starting at 2 (docx-rs: "It is invalid if pid starts from 1").
///
/// docx-rs stores the properties in a `HashMap`, whose iteration order is
/// unspecified; this builder keeps insertion order so that the output is
/// deterministic. A repeated name replaces the previous value, like
/// `HashMap::insert`.
class DocPropsCustom : public BuildXML {
 public:
  DocPropsCustom() = default;

  DocPropsCustom& add_property(const std::string& name, const std::string& value);

  void build_to(xml::EventWriter& writer) const override;

 private:
  std::vector<std::pair<std::string, std::string>> properties_;
};

}  // namespace docx
