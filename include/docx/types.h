// Enumerations and small value types shared by the whole document model.
//
// Every enum mirrors a Rust enum in docx-rs `src/types/` and serializes to the
// exact same string, which is what keeps the generated XML identical.
#pragma once

#include <cstdint>
#include <string>

namespace docx {

// ---------------------------------------------------------------------------
// Alignment
// ---------------------------------------------------------------------------
enum class AlignmentType {
  Center,
  Left,
  Distribute,
  Right,
  Start,
  End,
  Both,
  Justified,
};

inline const char* to_string(AlignmentType v) {
  switch (v) {
    case AlignmentType::Center: return "center";
    case AlignmentType::Left: return "left";
    case AlignmentType::Distribute: return "distribute";
    case AlignmentType::Right: return "right";
    case AlignmentType::Start: return "start";
    case AlignmentType::End: return "end";
    case AlignmentType::Both: return "both";
    case AlignmentType::Justified: return "justified";
  }
  return "left";
}

// ---------------------------------------------------------------------------
// Borders
// ---------------------------------------------------------------------------
enum class BorderType {
  Nil,
  None,
  Single,
  Thick,
  Double,
  Dotted,
  Dashed,
  DotDash,
  DotDotDash,
  Triple,
  ThinThickSmallGap,
  ThickThinSmallGap,
  ThinThickThinSmallGap,
  ThinThickMediumGap,
  ThickThinMediumGap,
  ThinThickThinMediumGap,
  ThinThickLargeGap,
  ThickThinLargeGap,
  ThinThickThinLargeGap,
  Wave,
  DoubleWave,
  DashSmallGap,
  DashDotStroked,
  ThreeDEmboss,
  ThreeDEngrave,
  Outset,
  Inset,
};

inline const char* to_string(BorderType v) {
  switch (v) {
    case BorderType::Nil: return "nil";
    case BorderType::None: return "none";
    case BorderType::Single: return "single";
    case BorderType::Thick: return "thick";
    case BorderType::Double: return "double";
    case BorderType::Dotted: return "dotted";
    case BorderType::Dashed: return "dashed";
    case BorderType::DotDash: return "dotDash";
    case BorderType::DotDotDash: return "dotDotDash";
    case BorderType::Triple: return "triple";
    case BorderType::ThinThickSmallGap: return "thinThickSmallGap";
    case BorderType::ThickThinSmallGap: return "thickThinSmallGap";
    case BorderType::ThinThickThinSmallGap: return "thinThickThinSmallGap";
    case BorderType::ThinThickMediumGap: return "thinThickMediumGap";
    case BorderType::ThickThinMediumGap: return "thickThinMediumGap";
    case BorderType::ThinThickThinMediumGap: return "thinThickThinMediumGap";
    case BorderType::ThinThickLargeGap: return "thinThickLargeGap";
    case BorderType::ThickThinLargeGap: return "thickThinLargeGap";
    case BorderType::ThinThickThinLargeGap: return "thinThickThinLargeGap";
    case BorderType::Wave: return "wave";
    case BorderType::DoubleWave: return "doubleWave";
    case BorderType::DashSmallGap: return "dashSmallGap";
    case BorderType::DashDotStroked: return "dashDotStroked";
    case BorderType::ThreeDEmboss: return "threeDEmboss";
    case BorderType::ThreeDEngrave: return "threeDEngrave";
    case BorderType::Outset: return "outset";
    case BorderType::Inset: return "inset";
  }
  return "single";
}

/// Position of a cell border inside `<w:tcBorders>`.
enum class BorderPosition { Top, Start, Left, Bottom, End, Right, InsideH, InsideV };

inline const char* to_string(BorderPosition v) {
  switch (v) {
    case BorderPosition::Top: return "top";
    case BorderPosition::Start: return "start";
    case BorderPosition::Left: return "left";
    case BorderPosition::Bottom: return "bottom";
    case BorderPosition::End: return "end";
    case BorderPosition::Right: return "right";
    case BorderPosition::InsideH: return "insideH";
    case BorderPosition::InsideV: return "insideV";
  }
  return "top";
}

// ---------------------------------------------------------------------------
// Breaks
// ---------------------------------------------------------------------------
enum class BreakType { Page, Column, TextWrapping };

inline const char* to_string(BreakType v) {
  switch (v) {
    case BreakType::Page: return "page";
    case BreakType::Column: return "column";
    case BreakType::TextWrapping: return "textWrapping";
  }
  return "page";
}

// ---------------------------------------------------------------------------
// Character spacing / grid
// ---------------------------------------------------------------------------
enum class CharacterSpacingValues {
  DoNotCompress,
  CompressPunctuation,
  CompressPunctuationAndJapaneseKana,
};

inline const char* to_string(CharacterSpacingValues v) {
  switch (v) {
    case CharacterSpacingValues::DoNotCompress: return "doNotCompress";
    case CharacterSpacingValues::CompressPunctuation: return "compressPunctuation";
    case CharacterSpacingValues::CompressPunctuationAndJapaneseKana:
      return "compressPunctuationAndJapaneseKana";
  }
  return "doNotCompress";
}

enum class DocGridType { Default, Lines, LinesAndChars, SnapToChars };

inline const char* to_string(DocGridType v) {
  switch (v) {
    case DocGridType::Default: return "default";
    case DocGridType::Lines: return "lines";
    case DocGridType::LinesAndChars: return "linesAndChars";
    case DocGridType::SnapToChars: return "snapToChars";
  }
  return "default";
}

enum class FontPitchType { Default, Fixed, Variable };

inline const char* to_string(FontPitchType v) {
  switch (v) {
    case FontPitchType::Default: return "default";
    case FontPitchType::Fixed: return "fixed";
    case FontPitchType::Variable: return "variable";
  }
  return "default";
}

// ---------------------------------------------------------------------------
// Table / cell
// ---------------------------------------------------------------------------
enum class HeightRule { Auto, AtLeast, Exact };

inline const char* to_string(HeightRule v) {
  switch (v) {
    case HeightRule::Auto: return "auto";
    case HeightRule::AtLeast: return "atLeast";
    case HeightRule::Exact: return "exact";
  }
  return "auto";
}

enum class TableAlignmentType { Center, Left, Right };

inline const char* to_string(TableAlignmentType v) {
  switch (v) {
    case TableAlignmentType::Center: return "center";
    case TableAlignmentType::Left: return "left";
    case TableAlignmentType::Right: return "right";
  }
  return "left";
}

enum class TableLayoutType { Fixed, Autofit };

inline const char* to_string(TableLayoutType v) {
  switch (v) {
    case TableLayoutType::Fixed: return "fixed";
    case TableLayoutType::Autofit: return "autofit";
  }
  return "fixed";
}

enum class VAlignType { Top, Center, Bottom };

inline const char* to_string(VAlignType v) {
  switch (v) {
    case VAlignType::Top: return "top";
    case VAlignType::Center: return "center";
    case VAlignType::Bottom: return "bottom";
  }
  return "top";
}

enum class VMergeType { Continue, Restart };

inline const char* to_string(VMergeType v) {
  switch (v) {
    case VMergeType::Continue: return "continue";
    case VMergeType::Restart: return "restart";
  }
  return "continue";
}

enum class WidthType { Dxa, Auto, Pct, Nil };

inline const char* to_string(WidthType v) {
  switch (v) {
    case WidthType::Dxa: return "dxa";
    case WidthType::Auto: return "auto";
    case WidthType::Pct: return "pct";
    case WidthType::Nil: return "nil";
  }
  return "dxa";
}

// ---------------------------------------------------------------------------
// Misc
// ---------------------------------------------------------------------------
enum class HyperlinkType { Anchor, External };

inline const char* to_string(HyperlinkType v) {
  switch (v) {
    case HyperlinkType::Anchor: return "anchor";
    case HyperlinkType::External: return "external";
  }
  return "external";
}

enum class LevelSuffixType { Nothing, Space, Tab };

inline const char* to_string(LevelSuffixType v) {
  switch (v) {
    case LevelSuffixType::Nothing: return "nothing";
    case LevelSuffixType::Space: return "space";
    case LevelSuffixType::Tab: return "tab";
  }
  return "tab";
}

enum class PageOrientationType { Landscape, Portrait };

inline const char* to_string(PageOrientationType v) {
  switch (v) {
    case PageOrientationType::Landscape: return "landscape";
    case PageOrientationType::Portrait: return "portrait";
  }
  return "portrait";
}

enum class SectionType { NextPage, NextColumn, Continuous, EvenPage, OddPage };

inline const char* to_string(SectionType v) {
  switch (v) {
    case SectionType::NextPage: return "nextPage";
    case SectionType::NextColumn: return "nextColumn";
    case SectionType::Continuous: return "continuous";
    case SectionType::EvenPage: return "evenPage";
    case SectionType::OddPage: return "oddPage";
  }
  return "nextPage";
}

enum class StyleType { Paragraph, Character, Numbering, Table };

/// `<w:spacing w:lineRule="…" />`
enum class LineSpacingType { Auto, AtLeast, Exact };
inline const char* to_string(LineSpacingType v) {
  switch (v) {
    case LineSpacingType::Auto: return "auto";
    case LineSpacingType::AtLeast: return "atLeast";
    case LineSpacingType::Exact: return "exact";
  }
  return "auto";
}

/// `<w:fldChar w:fldCharType="begin|separate|end" />`
enum class FieldCharType { Begin, Separate, End };

inline const char* to_string(FieldCharType v) {
  switch (v) {
    case FieldCharType::Begin: return "begin";
    case FieldCharType::Separate: return "separate";
    case FieldCharType::End: return "end";
  }
  return "begin";
}

inline const char* to_string(StyleType v) {
  switch (v) {
    case StyleType::Paragraph: return "paragraph";
    case StyleType::Character: return "character";
    case StyleType::Numbering: return "numbering";
    case StyleType::Table: return "table";
  }
  return "paragraph";
}

enum class TabLeaderType { Dot, Heavy, Hyphen, MiddleDot, None, Underscore };

inline const char* to_string(TabLeaderType v) {
  switch (v) {
    case TabLeaderType::Dot: return "dot";
    case TabLeaderType::Heavy: return "heavy";
    case TabLeaderType::Hyphen: return "hyphen";
    case TabLeaderType::MiddleDot: return "middleDot";
    case TabLeaderType::None: return "none";
    case TabLeaderType::Underscore: return "underscore";
  }
  return "none";
}

enum class TabValueType { Bar, Center, Clear, Decimal, End, Right, Num, Start, Left };

inline const char* to_string(TabValueType v) {
  switch (v) {
    case TabValueType::Bar: return "bar";
    case TabValueType::Center: return "center";
    case TabValueType::Clear: return "clear";
    case TabValueType::Decimal: return "decimal";
    case TabValueType::End: return "end";
    case TabValueType::Right: return "right";
    case TabValueType::Num: return "num";
    case TabValueType::Start: return "start";
    case TabValueType::Left: return "left";
  }
  return "left";
}

enum class TextAlignmentType { Auto, Baseline, Bottom, Center, Top };

inline const char* to_string(TextAlignmentType v) {
  switch (v) {
    case TextAlignmentType::Auto: return "auto";
    case TextAlignmentType::Baseline: return "baseline";
    case TextAlignmentType::Bottom: return "bottom";
    case TextAlignmentType::Center: return "center";
    case TextAlignmentType::Top: return "top";
  }
  return "auto";
}

enum class TextDirectionType { Lr, LrV, Rl, RlV, Tb, TbV, TbRlV, TbRl, BtLr, LrTbV };

inline const char* to_string(TextDirectionType v) {
  switch (v) {
    case TextDirectionType::Lr: return "lr";
    case TextDirectionType::LrV: return "lrV";
    case TextDirectionType::Rl: return "rl";
    case TextDirectionType::RlV: return "rlV";
    case TextDirectionType::Tb: return "tb";
    case TextDirectionType::TbV: return "tbV";
    case TextDirectionType::TbRlV: return "tbRlV";
    case TextDirectionType::TbRl: return "tbRl";
    case TextDirectionType::BtLr: return "btLr";
    case TextDirectionType::LrTbV: return "lrTbV";
  }
  return "lr";
}

enum class VertAlignType { SuperScript, SubScript, Baseline };

inline const char* to_string(VertAlignType v) {
  switch (v) {
    case VertAlignType::SuperScript: return "superscript";
    case VertAlignType::SubScript: return "subscript";
    case VertAlignType::Baseline: return "baseline";
  }
  return "baseline";
}

/// `<w:highlight w:val="..."/>`
enum class HighlightColor {
  Black,
  Blue,
  Cyan,
  Green,
  Magenta,
  Red,
  Yellow,
  White,
  DarkBlue,
  DarkCyan,
  DarkGreen,
  DarkMagenta,
  DarkRed,
  DarkYellow,
  DarkGray,
  LightGray,
  None,
};

inline const char* to_string(HighlightColor v) {
  switch (v) {
    case HighlightColor::Black: return "black";
    case HighlightColor::Blue: return "blue";
    case HighlightColor::Cyan: return "cyan";
    case HighlightColor::Green: return "green";
    case HighlightColor::Magenta: return "magenta";
    case HighlightColor::Red: return "red";
    case HighlightColor::Yellow: return "yellow";
    case HighlightColor::White: return "white";
    case HighlightColor::DarkBlue: return "darkBlue";
    case HighlightColor::DarkCyan: return "darkCyan";
    case HighlightColor::DarkGreen: return "darkGreen";
    case HighlightColor::DarkMagenta: return "darkMagenta";
    case HighlightColor::DarkRed: return "darkRed";
    case HighlightColor::DarkYellow: return "darkYellow";
    case HighlightColor::DarkGray: return "darkGray";
    case HighlightColor::LightGray: return "lightGray";
    case HighlightColor::None: return "none";
  }
  return "none";
}

// ---------------------------------------------------------------------------
// Value types
// ---------------------------------------------------------------------------

/// A hex colour such as "FF0000" (no leading '#').
class Color {
 public:
  Color() : value_("000000") {}
  explicit Color(std::string value) : value_(std::move(value)) {}
  explicit Color(const char* value) : value_(value) {}

  const std::string& value() const { return value_; }

 private:
  std::string value_;
};

/// `<w:pgMar>` values, in twips, matching docx-rs `types::PageMargin`
/// (the defaults are the ones docx-rs emits for a fresh A4 section).
struct PageMargin {
  PageMargin() = default;
  PageMargin(int top_, int bottom_, int left_, int right_, int header_, int footer_, int gutter_)
      : top(top_),
        bottom(bottom_),
        left(left_),
        right(right_),
        header(header_),
        footer(footer_),
        gutter(gutter_) {}

  int top = 1985;
  int bottom = 1701;
  int left = 1701;
  int right = 1701;
  int header = 851;
  int footer = 992;
  int gutter = 0;
};

/// EMU helpers (1 inch == 914400 EMU == 1440 twips).
constexpr std::int64_t kEmuPerInch = 914400;
constexpr std::int64_t kEmuPerTwip = 635;

inline std::int64_t inch_to_emu(double inch) {
  return static_cast<std::int64_t>(inch * static_cast<double>(kEmuPerInch));
}

}  // namespace docx
