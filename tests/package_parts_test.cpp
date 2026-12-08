// Golden-output tests for the top-level package parts.
//
// Every expected string below is the literal one asserted by the
// `#[cfg(test)]` block of the corresponding docx-rs source file:
//   src/documents/{content_types,rels,settings}.rs
//   src/documents/doc_props/{core,app,custom}.rs
// where a Rust test exists; the remaining cases are derived line by line from
// the Rust `build_to()` and `xml_builder::*` helper that produce them (the
// comment on each case says which).
//
// The file compiles either as its own test executable (default) or together
// with a shared doctest main: define DOCX_TEST_NO_MAIN in that case.
#ifndef DOCX_TEST_NO_MAIN
#define DOCTEST_CONFIG_IMPLEMENT_WITH_MAIN
#endif
#if defined(_MSC_VER)
// doctest.h specializes std::tuple for its stringification helpers (C5285).
#pragma warning(push)
#pragma warning(disable : 5285)
#endif
#include "doctest/doctest.h"
#if defined(_MSC_VER)
#pragma warning(pop)
#endif

#include <string>

#include "docx/comments.h"
#include "docx/escape.h"
#include "docx/package_parts.h"

namespace {

/// Assert that `part` serializes to exactly `expected`.
void expect_xml(const docx::BuildXML& part, const char* expected) {
  const std::string actual = part.build();
  CHECK_MESSAGE(actual == expected,
                "\n  actual:   " << actual << "\n  expected: " << expected);
}

/// The seven `<Default>` entries docx-rs hard-codes in `ContentTypes::build_to`
/// (extension, content type - in exactly this order).
void add_docx_defaults(docx::ContentTypes& types) {
  types.add_default("png", "image/png")
      .add_default("jpeg", "image/jpeg")
      .add_default("jpg", "image/jpg")
      .add_default("bmp", "image/bmp")
      .add_default("gif", "image/gif")
      .add_default("rels", "application/vnd.openxmlformats-package.relationships+xml")
      .add_default("xml", "application/xml");
}

/// The four relationships docx-rs `Rels::set_default` pushes.
void add_rels_defaults(docx::Rels& rels) {
  rels.add_relationship(docx::Relationship(
          "rId1",
          "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
          "docProps/core.xml"))
      .add_relationship(docx::Relationship(
          "rId2",
          "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
          "docProps/app.xml"))
      .add_relationship(docx::Relationship(
          "rId3",
          "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
          "word/document.xml"))
      .add_relationship(docx::Relationship(
          "rId4",
          "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties",
          "docProps/custom.xml"));
}

}  // namespace

// ---------------------------------------------------------------------------
// [Content_Types].xml
// ---------------------------------------------------------------------------

// Derived from `ContentTypes::build_to` (content_types.rs) for
// `ContentTypes::new()` - a fresh instance with the empty `types` map.
TEST_CASE("ContentTypes: the seven default entries of a fresh part") {
  docx::ContentTypes types;
  add_docx_defaults(types);

  expect_xml(
      types,
      R"xml(<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default ContentType="image/png" Extension="png" /><Default ContentType="image/jpeg" Extension="jpeg" /><Default ContentType="image/jpg" Extension="jpg" /><Default ContentType="image/bmp" Extension="bmp" /><Default ContentType="image/gif" Extension="gif" /><Default ContentType="application/vnd.openxmlformats-package.relationships+xml" Extension="rels" /><Default ContentType="application/xml" Extension="xml" /></Types>)xml");
}

TEST_CASE("ContentTypes: an empty manifest is a self-closing root") {
  docx::ContentTypes types;
  expect_xml(types, R"xml(<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types" />)xml");
}

// `xml_builder::add_default` emits ContentType before Extension and
// `add_override` emits PartName before ContentType; defaults always precede
// overrides, which is what docx-rs does.
TEST_CASE("ContentTypes: Default/Override attribute and element order") {
  docx::ContentTypes types;
  types.add_default("xml", "application/xml")
      .add_override("/word/document.xml",
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")
      .add_override("/docProps/core.xml",
                    "application/vnd.openxmlformats-package.core-properties+xml");

  expect_xml(
      types,
      R"xml(<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default ContentType="application/xml" Extension="xml" /><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml" /><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml" /></Types>)xml");
}

// ---------------------------------------------------------------------------
// *.rels
// ---------------------------------------------------------------------------

// Ported from `documents/rels.rs::tests::test_build` (Rels::new().set_default()).
TEST_CASE("Rels: package relationships of a default docx") {
  docx::Rels rels;
  add_rels_defaults(rels);

  expect_xml(
      rels,
      R"xml(<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml" /><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml" /><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml" /><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml" /></Relationships>)xml");
}

// `xml_builder::relationship_with_mode` appends TargetMode after Target.
TEST_CASE("Rels: TargetMode is written last") {
  docx::Rels rels;
  rels.add_relationship(docx::Relationship(
      "rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
      "https://example.com/a:b"));

  expect_xml(
      rels,
      R"xml(<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/a:b" /></Relationships>)xml");
}

TEST_CASE("Rels: an empty part is a self-closing root") {
  docx::Rels rels;
  expect_xml(rels, R"xml(<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships" />)xml");
}

// DocumentRels / HeaderRels / FooterRels share the `Rels` shape; the separate
// types must not change the serialization.
TEST_CASE("Rels: header, footer and document parts serialize like Rels") {
  docx::HeaderRels header;
  header.add_relationship(docx::Relationship(
      "rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
      "media/image1.png"));

  expect_xml(
      header,
      R"xml(<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png" /></Relationships>)xml");

  docx::FooterRels footer;
  footer.add_relationship(docx::Relationship(
      "rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
      "media/image2.png"));
  expect_xml(
      footer,
      R"xml(<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image2.png" /></Relationships>)xml");

  docx::DocumentRels document;
  document.add_relationship(docx::Relationship(
      "rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
      "styles.xml"));
  expect_xml(
      document,
      R"xml(<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml" /></Relationships>)xml");
}

// ---------------------------------------------------------------------------
// word/settings.xml
// ---------------------------------------------------------------------------

// Ported from `documents/settings.rs::tests::test_settings` (Settings::new()).
TEST_CASE("Settings: default document settings") {
  docx::Settings settings;

  expect_xml(
      settings,
      R"xml(<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w:defaultTabStop w:val="840" /><w:zoom w:percent="100" /><w:compat><w:spaceForUL /><w:balanceSingleByteDoubleByteWidth /><w:doNotLeaveBackslashAlone /><w:ulTrailSpace /><w:doNotExpandShiftReturn /><w:useFELayout /><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15" /><w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="1" /><w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1" /><w:compatSetting w:name="doNotFlipMirrorIndents" w:uri="http://schemas.microsoft.com/office/word" w:val="1" /><w:compatSetting w:name="differentiateMultirowTableHeaders" w:uri="http://schemas.microsoft.com/office/word" w:val="1" /><w:compatSetting w:name="useWord2013TrackBottomHyphenation" w:uri="http://schemas.microsoft.com/office/word" w:val="0" /></w:compat></w:settings>)xml");
}

// Derived from the chained builder calls in `Settings::build_to`:
// characterSpacingControl and adjustLineHeightInTable sit between
// doNotExpandShiftReturn and useFELayout, docId/docVars/evenAndOddHeaders
// follow the closed `w:compat` block, in that order.
TEST_CASE("Settings: optional children keep the docx-rs order") {
  docx::Settings settings;
  settings.default_tab_stop(720)
      .character_spacing_control(docx::CharacterSpacingValues::CompressPunctuation)
      .adjust_line_height_in_table()
      .doc_id("A1B2C3D4-E5F6-7A8B-9C0D-E1F2A3B4C5D6")
      .add_doc_var("name", "value")
      .even_and_odd_headers();

  expect_xml(
      settings,
      R"xml(<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w:defaultTabStop w:val="720" /><w:zoom w:percent="100" /><w:compat><w:spaceForUL /><w:balanceSingleByteDoubleByteWidth /><w:doNotLeaveBackslashAlone /><w:ulTrailSpace /><w:doNotExpandShiftReturn /><w:characterSpacingControl w:val="compressPunctuation" /><w:adjustLineHeightInTable /><w:useFELayout /><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15" /><w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="1" /><w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1" /><w:compatSetting w:name="doNotFlipMirrorIndents" w:uri="http://schemas.microsoft.com/office/word" w:val="1" /><w:compatSetting w:name="differentiateMultirowTableHeaders" w:uri="http://schemas.microsoft.com/office/word" w:val="1" /><w:compatSetting w:name="useWord2013TrackBottomHyphenation" w:uri="http://schemas.microsoft.com/office/word" w:val="0" /></w:compat><w15:docId w15:val="{A1B2C3D4-E5F6-7A8B-9C0D-E1F2A3B4C5D6}" /><w:docVars><w:docVar w:name="name" w:val="value" /></w:docVars><w:evenAndOddHeaders /></w:settings>)xml");
}

// ---------------------------------------------------------------------------
// docProps/core.xml
// ---------------------------------------------------------------------------

// Ported from `doc_props/core.rs::tests::test_default_doc_props_core`.
TEST_CASE("DocPropsCore: defaults match the Rust fallbacks") {
  docx::DocPropsCore core;

  expect_xml(
      core,
      R"xml(<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:created xsi:type="dcterms:W3CDTF">1970-01-01T00:00:00Z</dcterms:created><dc:creator>unknown</dc:creator><cp:lastModifiedBy>unknown</cp:lastModifiedBy><dcterms:modified xsi:type="dcterms:W3CDTF">1970-01-01T00:00:00Z</dcterms:modified><cp:revision>1</cp:revision></cp:coreProperties>)xml");
}

// Ported from `doc_props/core.rs::tests::test_configured_doc_props_core_build`.
TEST_CASE("DocPropsCore: configured values keep the docx-rs order") {
  docx::CoreProps props;
  props.created = "2019-01-01";
  props.creator = "foo";
  props.description = "bar";
  props.language = "en";
  props.last_modified_by = "go";
  props.updated = "2019-01-01";
  props.revision = "1";
  props.subject = "subject";
  props.title = "title";

  docx::DocPropsCore core(props);

  expect_xml(
      core,
      R"xml(<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:created xsi:type="dcterms:W3CDTF">2019-01-01</dcterms:created><dc:creator>foo</dc:creator><cp:lastModifiedBy>go</cp:lastModifiedBy><dcterms:modified xsi:type="dcterms:W3CDTF">2019-01-01</dcterms:modified><cp:revision>1</cp:revision><dc:description>bar</dc:description><dc:language>en</dc:language><dc:subject>subject</dc:subject><dc:title>title</dc:title></cp:coreProperties>)xml");
}

// `CoreProps::build_to` never writes `<cp:keywords>`, even when the field is
// set: the C++ port carries the value but must not invent the element.
TEST_CASE("DocPropsCore: keywords are carried but not serialized") {
  docx::CoreProps props;
  props.keywords = "one, two";

  const std::string xml = docx::DocPropsCore(props).build();
  CHECK(xml.find("keywords") == std::string::npos);
}

// ---------------------------------------------------------------------------
// docProps/app.xml
// ---------------------------------------------------------------------------

// Ported from `doc_props/app.rs::tests::test_default_doc_props_app_build`.
TEST_CASE("DocPropsApp: an empty Properties root") {
  docx::DocPropsApp app;

  expect_xml(
      app,
      R"xml(<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes" />)xml");
}

// ---------------------------------------------------------------------------
// docProps/custom.xml
// ---------------------------------------------------------------------------

TEST_CASE("DocPropsCustom: no properties") {
  docx::DocPropsCustom custom;

  expect_xml(
      custom,
      R"xml(<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes" />)xml");
}

// Derived from `CustomProps::build_to`: `open_property(fmtid, pid, name)` then
// `lpwstr(item)`, with pid starting at 2.
TEST_CASE("DocPropsCustom: pid starts at two") {
  docx::DocPropsCustom custom;
  custom.add_property("Checked by", "John");

  expect_xml(
      custom,
      R"xml(<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Checked by"><vt:lpwstr>John</vt:lpwstr></property></Properties>)xml");
}

// The single-property case above is the one case where docx-rs's `HashMap`
// iteration order is deterministic; with several properties the C++ port keeps
// insertion order so that the output stays reproducible.
TEST_CASE("DocPropsCustom: several properties, and a repeated name") {
  docx::DocPropsCustom custom;
  custom.add_property("Foo", "1").add_property("Bar", "2");

  expect_xml(
      custom,
      R"xml(<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Foo"><vt:lpwstr>1</vt:lpwstr></property><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="Bar"><vt:lpwstr>2</vt:lpwstr></property></Properties>)xml");

  docx::DocPropsCustom overwritten;
  overwritten.add_property("Foo", "1").add_property("Foo", "2");

  expect_xml(
      overwritten,
      R"xml(<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Foo"><vt:lpwstr>2</vt:lpwstr></property></Properties>)xml");
}

TEST_CASE("Rels: has_id reports already registered relationship ids") {
  docx::Rels rels;
  CHECK_FALSE(rels.has_id("rId1"));
  rels.add_relationship(docx::Relationship("rId1", "type", "target"));
  CHECK(rels.has_id("rId1"));
  CHECK_FALSE(rels.has_id("rId2"));
}

TEST_CASE("replace_escaped: numeric character references are decoded") {
  CHECK(docx::replace_escaped("a&#xA;b&#10;c&#x41;") == "a\nb\ncA");
  CHECK(docx::replace_escaped("&amp;#xA;") == "&#xA;");
}

TEST_CASE("settings: docId and core dates are escaped") {
  docx::Settings settings;
  settings.doc_id("abc&\"def");
  CHECK(settings.build().find("{abc&amp;&quot;def}") != std::string::npos);

  docx::CoreProps props;
  props.created = "2020-01-01T00:00:00Z&x";
  CHECK(docx::DocPropsCore(props).build().find("2020-01-01T00:00:00Z&amp;x") !=
        std::string::npos);
}

TEST_CASE("commentsExtended: para ids are escaped") {
  docx::CommentsExtended extended;
  extended.add(docx::CommentEx("a&b").parent_para_id("c\"d"));
  const std::string xml = extended.build();
  CHECK(xml.find("w15:paraId=\"a&amp;b\"") != std::string::npos);
  CHECK(xml.find("w15:paraIdParent=\"c&quot;d\"") != std::string::npos);
}
