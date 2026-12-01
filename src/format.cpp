/*
 * format - A library for creating Excel XLSX format files.
 *
 * Copyright 2026, Grégory Lerbret
 *
 * Xlsxwriter++ is a C++ port of libxlsxwriter (https://libxlsxwriter.github.io/).
 */

#include "xwpp/format.h"

#include "xwpp/exception.h"
#include "xwpp/xmlwriter.h"

#include <cassert>
#include <format>

namespace xwpp
{

namespace
{

[[nodiscard]] format_borders_t check_border(format_borders_t style)
{
  switch(style)
  {
    case format_borders_t::NONE:
    case format_borders_t::THIN:
    case format_borders_t::MEDIUM:
    case format_borders_t::DASHED:
    case format_borders_t::DOTTED:
    case format_borders_t::THICK:
    case format_borders_t::DOUBLE:
    case format_borders_t::HAIR:
    case format_borders_t::MEDIUM_DASHED:
    case format_borders_t::DASH_DOT:
    case format_borders_t::MEDIUM_DASH_DOT:
    case format_borders_t::DASH_DOT_DOT:
    case format_borders_t::MEDIUM_DASH_DOT_DOT:
    case format_borders_t::SLANT_DASH_DOT:
      return style;

    default:
      return format_borders_t::NONE;
  }
}

[[nodiscard]] std::string write_font_condense()
{
  return xml_empty_tag("condense", attributes_t{"val", "0"});
}

[[nodiscard]] std::string write_font_extend()
{
  return xml_empty_tag("extend", attributes_t{"val", "0"});
}

[[nodiscard]] std::string write_font_underline(format_underlines_t underline)
{
  switch(underline)
  {
    case format_underlines_t::SINGLE:
      return xml_empty_tag("u");

    case format_underlines_t::DOUBLE:
      return xml_empty_tag("u", attributes_t{"val", "double"});

    case format_underlines_t::SINGLE_ACCOUNTING:
      return xml_empty_tag("u", attributes_t{"val", "singleAccounting"});

    case format_underlines_t::DOUBLE_ACCOUNTING:
      return xml_empty_tag("u", attributes_t{"val", "doubleAccounting"});

    case format_underlines_t::NONE:
      return "";
  }

  return "";
}

[[nodiscard]] std::string write_font_vert_align(const std::string& align)
{
  return xml_empty_tag("vertAlign", attributes_t{"val", align});
}

[[nodiscard]] std::string write_font_color_theme(uint8_t theme)
{
  return xml_empty_tag("color", attributes_t{"theme", theme});
}

[[nodiscard]] std::string write_font_charset(uint8_t font_charset)
{
  return xml_empty_tag("charset", attributes_t{"val", font_charset});
}

[[nodiscard]] std::string write_font_scheme(const std::string& font_scheme)
{
  attributes_t attributes;
  if(!font_scheme.empty())
  {
    attributes.add_attribute("val", font_scheme);
  }
  else
  {
    attributes.add_attribute("val", "minor");
  }

  return xml_empty_tag("scheme", attributes);
}

[[nodiscard]] std::string convert_format_borders_style(format_borders_t style)
{
  switch(style)
  {
    case format_borders_t::THIN:
      return "thin";

    case format_borders_t::MEDIUM:
      return "medium";

    case format_borders_t::DASHED:
      return "dashed";

    case format_borders_t::DOTTED:
      return "dotted";

    case format_borders_t::THICK:
      return "thick";

    case format_borders_t::DOUBLE:
      return "double";

    case format_borders_t::HAIR:
      return "hair";

    case format_borders_t::MEDIUM_DASHED:
      return "mediumDashed";

    case format_borders_t::DASH_DOT:
      return "dashDot";

    case format_borders_t::MEDIUM_DASH_DOT:
      return "mediumDashDot";

    case format_borders_t::DASH_DOT_DOT:
      return "dashDotDot";

    case format_borders_t::MEDIUM_DASH_DOT_DOT:
      return "mediumDashDotDot";

    case format_borders_t::SLANT_DASH_DOT:
      return "slantDashDot";

    case format_borders_t::NONE:
      return "none";
  }

  return "none";
}

[[nodiscard]] std::string write_border_color(color_t color)
{
  attributes_t attributes;

  if(color)
  {
    attributes.add_attribute("rgb", color, true);
  }
  else
  {
    attributes.add_attribute("auto", "1");
  }

  return xml_empty_tag("color", attributes);
}

[[nodiscard]] std::string write_sub_border(const std::string& type, format_borders_t style, color_t color)
{
  if(style == format_borders_t::NONE)
  {
    return xml_empty_tag(type);
  }

  std::string xml_data = xml_start_tag(type, attributes_t{"style", convert_format_borders_style(style)});
  xml_data += write_border_color(color);
  xml_data += xml_end_tag(type);

  return xml_data;
}

[[nodiscard]] std::string convert_pattern(format_patterns_t pattern)
{
  switch(pattern)
  {
    case format_patterns_t::NONE:
      return "none";

    case format_patterns_t::SOLID:
      return "solid";

    case format_patterns_t::MEDIUM_GRAY:
      return "mediumGray";

    case format_patterns_t::DARK_GRAY:
      return "darkGray";

    case format_patterns_t::LIGHT_GRAY:
      return "lightGray";

    case format_patterns_t::DARK_HORIZONTAL:
      return "darkHorizontal";

    case format_patterns_t::DARK_VERTICAL:
      return "darkVertical";

    case format_patterns_t::DARK_DOWN:
      return "darkDown";

    case format_patterns_t::DARK_UP:
      return "darkUp";

    case format_patterns_t::DARK_GRID:
      return "darkGrid";

    case format_patterns_t::DARK_TRELLIS:
      return "darkTrellis";

    case format_patterns_t::LIGHT_HORIZONTAL:
      return "lightHorizontal";

    case format_patterns_t::LIGHT_VERTICAL:
      return "lightVertical";

    case format_patterns_t::LIGHT_DOWN:
      return "lightDown";

    case format_patterns_t::LIGHT_UP:
      return "lightUp";

    case format_patterns_t::LIGHT_GRID:
      return "lightGrid";

    case format_patterns_t::LIGHT_TRELLIS:
      return "lightTrellis";

    case format_patterns_t::GRAY_125:
      return "gray125";

    case format_patterns_t::GRAY_0625:
      return "gray0625";
  }

  return "";
}

[[nodiscard]] std::string write_fg_color(color_t color)
{
  return xml_empty_tag("fgColor", attributes_t{"rgb", color});
}

[[nodiscard]] std::string write_bg_color(color_t color, format_patterns_t pattern)
{
  if(!color)
  {
    if(pattern == format_patterns_t::SOLID || pattern == format_patterns_t::NONE)
    {
      return xml_empty_tag("bgColor", attributes_t{"indexed", "64"});
    }
  }
  else
  {
    return xml_empty_tag("bgColor", attributes_t{"rgb", color});
  }

  return "";
}

}

std::string write_font_size(double font_size)
{
  return xml_empty_tag("sz", attributes_t{"val", font_size});
}

std::string write_font_color_indexed(uint8_t index)
{
  return xml_empty_tag("color", attributes_t{"indexed", index});
}

std::string write_font_color_rgb(color_t rgb)
{
  return xml_empty_tag("color", attributes_t{"rgb", rgb});
}

std::string write_font_name(const std::string& font_name, bool is_rich_string)
{
  attributes_t attributes;

  if(!font_name.empty())
  {
    attributes.add_attribute("val", font_name);
  }
  else
  {
    attributes.add_attribute("val", format_t::DEFAULT_FONT_NAME);
  }

  if(is_rich_string)
  {
    return xml_empty_tag("rFont", attributes);
  }
  else
  {
    return xml_empty_tag("name", attributes);
  }
}

std::string write_font_family(uint8_t font_family)
{
  return xml_empty_tag("family", attributes_t{"val", font_family});
}

std::string write_default_fill(const std::string& pattern)
{
  std::string xml_data = xml_start_tag("fill");
  xml_data += xml_empty_tag("patternFill", attributes_t{"patternType", pattern});
  xml_data += xml_end_tag("fill");

  return xml_data;
}

format_t::format_t(std::function<int32_t(const format_t*)> get_xf_index,
                   std::function<int32_t(const format_t*)> get_dxf_index)
  : get_xf_index_{std::move(get_xf_index)}
  , get_dxf_index_{std::move(get_dxf_index)}
{
}

void format_t::set_num_format(std::string_view num_format)
{
  num_format_ = num_format;
}

void format_t::set_bold()
{
  bold_ = true;
}

void format_t::set_italic()
{
  italic_ = true;
}

void format_t::set_align(format_horizontal_alignments_t horizontal, format_vertical_alignments_t vertical)
{
  text_h_align_ = horizontal;
  text_v_align_ = vertical;
}

void format_t::set_align(format_horizontal_alignments_t horizontal)
{
  text_h_align_ = horizontal;
}

void format_t::set_align(format_vertical_alignments_t vertical)
{
  text_v_align_ = vertical;
}

void format_t::set_font_color(color_t color)
{
  font_color_ = color;
}

void format_t::set_fg_color(color_t color)
{
  fg_color_ = color;
}

void format_t::set_bg_color(color_t color)
{
  bg_color_ = color;
}

void format_t::set_underline(format_underlines_t style)
{
  underline_ = style;
}

void format_t::set_text_wrap()
{
  text_wrap_ = true;
}

void format_t::set_border(format_borders_t style)
{
  style = check_border(style);

  bottom_ = style;
  top_    = style;
  left_   = style;
  right_  = style;
}

void format_t::set_bottom(format_borders_t style)
{
  bottom_ = check_border(style);
}

void format_t::set_top(format_borders_t style)
{
  top_ = check_border(style);
}

void format_t::set_left(format_borders_t style)
{
  left_ = check_border(style);
}

void format_t::set_right(format_borders_t style)
{
  right_ = check_border(style);
}

void format_t::set_pattern(format_patterns_t pattern)
{
  pattern_ = pattern;
}

void format_t::set_border_color(color_t color)
{
  bottom_color_ = color;
  top_color_    = color;
  left_color_   = color;
  right_color_  = color;
}

void format_t::set_bottom_color(color_t color)
{
  bottom_color_ = color;
}

void format_t::set_top_color(color_t color)
{
  top_color_ = color;
}

void format_t::set_left_color(color_t color)
{
  left_color_ = color;
}

void format_t::set_right_color(color_t color)
{
  right_color_ = color;
}

void format_t::set_diag_type(format_diagonal_types_t type)
{
  diag_type_ = type;
}

void format_t::set_diag_color(color_t color)
{
  diag_color_ = color;
}

void format_t::set_diag_border(format_borders_t style)
{
  diag_border_ = style;
}

void format_t::set_num_format_index(uint8_t index)
{
  num_format_index_ = index;
}

void format_t::set_font_name(std::string_view font_name)
{
  font_name_ = font_name;
}

void format_t::set_font_size(double size)
{
  if(size >= MIN_FONT_SIZE && size <= MAX_FONT_SIZE)
  {
    font_size_ = size;
  }
}

void format_t::set_font_strikeout()
{
  font_strikeout_ = true;
}

void format_t::set_font_script(format_scripts_t style)
{
  font_script_ = style;
}

void format_t::set_font_family(uint8_t value)
{
  font_family_ = value;
}

void format_t::set_font_charset(uint8_t value)
{
  font_charset_ = value;
}

void format_t::set_font_scheme(std::string_view font_scheme)
{
  font_scheme_ = font_scheme;
}

void format_t::set_font_condense()
{
  font_condense_ = true;
}

void format_t::set_font_extend()
{
  font_extend_ = true;
}

void format_t::set_font_only()
{
  font_only_ = true;
}

void format_t::set_unlocked()
{
  locked_ = false;
}

void format_t::set_hidden()
{
  hidden_ = true;
}

void format_t::set_rotation(int16_t angle)
{
  assert(angle == 270 || (angle >= -90 && angle <= 90));

  // Convert user angle to Excel angle.
  if(angle == 270)
  {
    rotation_ = 255;
  }
  else if(angle >= -90 && angle <= 90)
  {
    if(angle < 0)
    {
      // NOLINTNEXTLINE(bugprone-narrowing-conversions,cppcoreguidelines-narrowing-conversions)
      angle = -angle + 90;
    }

    rotation_ = angle;
  }
}

void format_t::set_indent(uint8_t level)
{
  indent_ = level;
}

void format_t::set_shrink()
{
  shrink_ = true;
}

void format_t::set_theme(uint8_t value)
{
  theme_ = value;
}

void format_t::set_color_indexed(uint8_t value)
{
  color_indexed_ = value;
}

void format_t::set_quote_prefix()
{
  quote_prefix_ = true;
}

void format_t::set_hyperlink()
{
  hyperlink_ = true;
  xf_id_     = 1;
  underline_ = format_underlines_t::SINGLE;
  theme_     = 10;
}

bool operator==(const format_t& lhs, const format_t& rhs)
{
  return lhs.xf_id_ == rhs.xf_id_ && lhs.num_format_ == rhs.num_format_ && lhs.font_name_ == rhs.font_name_ &&
         lhs.font_scheme_ == rhs.font_scheme_ && lhs.num_format_index_ == rhs.num_format_index_ &&
         lhs.font_index_ == rhs.font_index_ && lhs.has_font_ == rhs.has_font_ &&
         lhs.has_dxf_font_ == rhs.has_dxf_font_ && lhs.font_size_ == rhs.font_size_ && lhs.bold_ == rhs.bold_ &&
         lhs.italic_ == rhs.italic_ && lhs.font_color_ == rhs.font_color_ && lhs.underline_ == rhs.underline_ &&
         lhs.font_strikeout_ == rhs.font_strikeout_ && lhs.font_script_ == rhs.font_script_ &&
         lhs.font_family_ == rhs.font_family_ && lhs.font_charset_ == rhs.font_charset_ &&
         lhs.font_condense_ == rhs.font_condense_ && lhs.font_extend_ == rhs.font_extend_ && lhs.theme_ == rhs.theme_ &&
         lhs.hyperlink_ == rhs.hyperlink_ && lhs.hidden_ == rhs.hidden_ && lhs.locked_ == rhs.locked_ &&
         lhs.text_h_align_ == rhs.text_h_align_ && lhs.text_wrap_ == rhs.text_wrap_ &&
         lhs.text_v_align_ == rhs.text_v_align_ && lhs.rotation_ == rhs.rotation_ && lhs.fg_color_ == rhs.fg_color_ &&
         lhs.bg_color_ == rhs.bg_color_ && lhs.dxf_fg_color_ == rhs.dxf_fg_color_ &&
         lhs.dxf_bg_color_ == rhs.dxf_bg_color_ && lhs.pattern_ == rhs.pattern_ && lhs.has_fill_ == rhs.has_fill_ &&
         lhs.has_dxf_fill_ == rhs.has_dxf_fill_ && lhs.fill_index_ == rhs.fill_index_ &&
         lhs.fill_count_ == rhs.fill_count_ && lhs.border_index_ == rhs.border_index_ &&
         lhs.has_border_ == rhs.has_border_ && lhs.has_dxf_border_ == rhs.has_dxf_border_ &&
         lhs.border_count_ == rhs.border_count_ && lhs.bottom_ == rhs.bottom_ && lhs.diag_border_ == rhs.diag_border_ &&
         lhs.diag_type_ == rhs.diag_type_ && lhs.left_ == rhs.left_ && lhs.right_ == rhs.right_ &&
         lhs.top_ == rhs.top_ && lhs.bottom_color_ == rhs.bottom_color_ && lhs.diag_color_ == rhs.diag_color_ &&
         lhs.left_color_ == rhs.left_color_ && lhs.right_color_ == rhs.right_color_ &&
         lhs.top_color_ == rhs.top_color_ && lhs.indent_ == rhs.indent_ && lhs.shrink_ == rhs.shrink_ &&
         lhs.merge_range_ == rhs.merge_range_ && lhs.just_distrib_ == rhs.just_distrib_ &&
         lhs.color_indexed_ == rhs.color_indexed_ && lhs.font_only_ == rhs.font_only_ &&
         lhs.quote_prefix_ == rhs.quote_prefix_;
}

int32_t format_t::get_xf_index() const
{
  if(xf_index_ != PROPERTY_UNSET)
  {
    return xf_index_;
  }

  return get_xf_index_(this);
}

int32_t format_t::get_dxf_index() const
{
  if(dxf_index_ != PROPERTY_UNSET)
  {
    return dxf_index_;
  }

  return get_dxf_index_(this);
}

std::string format_t::write_font(bool is_dxf, bool is_rich_string, bool& has_hyperlink,
                                 int32_t& hyperlink_font_id) const
{
  std::string xml_data;

  if(is_rich_string)
  {
    xml_data += xml_start_tag("rPr");
  }
  else
  {
    xml_data += xml_start_tag("font");
  }

  if(font_condense_)
  {
    xml_data += write_font_condense();
  }

  if(font_extend_)
  {
    xml_data += write_font_extend();
  }

  if(bold_)
  {
    xml_data += xml_empty_tag("b");
  }

  if(italic_)
  {
    xml_data += xml_empty_tag("i");
  }

  if(font_strikeout_)
  {
    xml_data += xml_empty_tag("strike");
  }

  if(underline_ != format_underlines_t::NONE)
  {
    xml_data += write_font_underline(underline_);
  }

  if(font_script_ == format_scripts_t::SUPERSCRIPT)
  {
    xml_data += write_font_vert_align("superscript");
  }

  if(font_script_ == format_scripts_t::SUBSCRIPT)
  {
    xml_data += write_font_vert_align("subscript");
  }

  if(!is_dxf && font_size_ > 0.0)
  {
    xml_data += write_font_size(font_size_);
  }

  if(theme_ != 0)
  {
    xml_data += write_font_color_theme(theme_);
  }
  else if(color_indexed_ != 0)
  {
    xml_data += write_font_color_indexed(color_indexed_);
  }
  else if(font_color_)
  {
    xml_data += write_font_color_rgb(font_color_);
  }
  else if(!is_dxf)
  {
    // Default font theme
    xml_data += write_font_color_theme(1);
  }

  if(!is_dxf)
  {
    xml_data += write_font_name(font_name_, is_rich_string);
    xml_data += write_font_family(font_family_);

    if(font_charset_ != 0)
    {
      xml_data += write_font_charset(font_charset_);
    }

    // Only write the scheme element for the default font type if it isn't a hyperlink.
    if((font_name_.empty() || font_name_ == format_t::DEFAULT_FONT_NAME) && !hyperlink_)
    {
      xml_data += write_font_scheme(font_scheme_);
    }
  }

  if(hyperlink_)
  {
    has_hyperlink = true;

    if(hyperlink_font_id == 0)
    {
      hyperlink_font_id = font_index_;
    }
  }

  if(is_rich_string)
  {
    xml_data += xml_end_tag("rPr");
  }
  else
  {
    xml_data += xml_end_tag("font");
  }

  return xml_data;
}

std::string format_t::write_font(bool is_dxf, bool is_rich_string) const
{
  bool dummy_has_hyperlink{false};
  int32_t dummy_hyperlink_font_id{0};

  return write_font(is_dxf, is_rich_string, dummy_has_hyperlink, dummy_hyperlink_font_id);
}

std::string format_t::write_rich_font() const
{
  return write_font(false, true);
}

std::string format_t::write_border(bool is_dxf) const
{
  attributes_t attributes;

  // Add attributes for diagonal borders.
  if(diag_type_ == format_diagonal_types_t::BORDER_UP)
  {
    attributes.add_attribute("diagonalUp", "1");
  }
  else if(diag_type_ == format_diagonal_types_t::BORDER_DOWN)
  {
    attributes.add_attribute("diagonalDown", "1");
  }
  else if(diag_type_ == format_diagonal_types_t::BORDER_UP_DOWN)
  {
    attributes.add_attribute("diagonalUp", "1");
    attributes.add_attribute("diagonalDown", "1");
  }

  // Ensure that a default diag border is set if the diag type is set.
  format_borders_t diag_border{diag_border_};
  if(diag_type_ != format_diagonal_types_t::NONE && diag_border == format_borders_t::NONE)
  {
    diag_border = format_borders_t::THIN;
  }

  std::string xml_data = xml_start_tag("border", attributes);
  xml_data += write_sub_border("left", left_, left_color_);
  xml_data += write_sub_border("right", right_, right_color_);
  xml_data += write_sub_border("top", top_, top_color_);
  xml_data += write_sub_border("bottom", bottom_, bottom_color_);

  if(is_dxf)
  {
    xml_data += write_sub_border("vertical", format_borders_t::NONE, color_t{});
    xml_data += write_sub_border("horizontal", format_borders_t::NONE, color_t{});
  }

  // Conditional DXF formats don't allow diagonal borders.
  if(!is_dxf)
  {
    xml_data += write_sub_border("diagonal", diag_border, diag_color_);
  }

  xml_data += xml_end_tag("border");

  return xml_data;
}

std::string format_t::write_alignment() const
{
  attributes_t attributes;
  format_horizontal_alignments_t text_h_align{text_h_align_};
  bool shrink{shrink_};
  bool just_distrib{just_distrib_};

  // Indent is only allowed for some alignment properties.
  // If it is defined for any other alignment or no alignment has been
  // set then default to left alignment.
  if(indent_ != 0 && text_h_align != format_horizontal_alignments_t::LEFT &&
     text_h_align != format_horizontal_alignments_t::RIGHT &&
     text_h_align != format_horizontal_alignments_t::DISTRIBUTED &&
     text_v_align_ != format_vertical_alignments_t::TOP && text_v_align_ != format_vertical_alignments_t::BOTTOM &&
     text_v_align_ != format_vertical_alignments_t::DISTRIBUTED)
  {
    text_h_align = format_horizontal_alignments_t::LEFT;
  }

  // Check for properties that are mutually exclusive.
  if(text_wrap_)
  {
    shrink = false;
  }

  if(text_h_align == format_horizontal_alignments_t::FILL)
  {
    shrink = false;
  }

  if(text_h_align == format_horizontal_alignments_t::JUSTIFY)
  {
    shrink = false;
  }

  if(text_h_align == format_horizontal_alignments_t::DISTRIBUTED)
  {
    shrink = false;
  }

  if(text_h_align != format_horizontal_alignments_t::DISTRIBUTED)
  {
    just_distrib = false;
  }

  if(indent_ != 0)
  {
    just_distrib = false;
  }

  if(text_h_align == format_horizontal_alignments_t::LEFT)
  {
    attributes.add_attribute("horizontal", "left");
  }

  if(text_h_align == format_horizontal_alignments_t::CENTER)
  {
    attributes.add_attribute("horizontal", "center");
  }

  if(text_h_align == format_horizontal_alignments_t::RIGHT)
  {
    attributes.add_attribute("horizontal", "right");
  }

  if(text_h_align == format_horizontal_alignments_t::FILL)
  {
    attributes.add_attribute("horizontal", "fill");
  }

  if(text_h_align == format_horizontal_alignments_t::JUSTIFY)
  {
    attributes.add_attribute("horizontal", "justify");
  }

  if(text_h_align == format_horizontal_alignments_t::CENTER_ACROSS)
  {
    attributes.add_attribute("horizontal", "centerContinuous");
  }

  if(text_h_align == format_horizontal_alignments_t::DISTRIBUTED)
  {
    attributes.add_attribute("horizontal", "distributed");
  }

  if(just_distrib)
  {
    attributes.add_attribute("justifyLastLine", "1");
  }

  if(text_v_align_ == format_vertical_alignments_t::TOP)
  {
    attributes.add_attribute("vertical", "top");
  }

  if(text_v_align_ == format_vertical_alignments_t::CENTER)
  {
    attributes.add_attribute("vertical", "center");
  }

  if(text_v_align_ == format_vertical_alignments_t::JUSTIFY)
  {
    attributes.add_attribute("vertical", "justify");
  }

  if(text_v_align_ == format_vertical_alignments_t::DISTRIBUTED)
  {
    attributes.add_attribute("vertical", "distributed");
  }

  // Map rotation to Excel values.
  if(rotation_ != 0)
  {
    attributes.add_attribute("textRotation", rotation_);
  }

  if(indent_ != 0)
  {
    attributes.add_attribute("indent", indent_);
  }

  if(text_wrap_)
  {
    attributes.add_attribute("wrapText", "1");
  }

  if(shrink)
  {
    attributes.add_attribute("shrinkToFit", "1");
  }

  if(!attributes.empty())
  {
    return xml_empty_tag("alignment", attributes);
  }
  else
  {
    return "";
  }
}

std::string format_t::write_protection() const
{
  attributes_t attributes;
  if(!locked_)
  {
    attributes.add_attribute("locked", "0");
  }

  if(hidden_)
  {
    attributes.add_attribute("hidden", "1");
  }

  return xml_empty_tag("protection", attributes);
}

std::string format_t::write_xf() const
{
  const bool has_protection = !locked_ || hidden_;

  attributes_t attributes{std::make_pair("numFmtId"s, num_format_index_), std::make_pair("fontId"s, font_index_),
                          std::make_pair("fillId"s, fill_index_), std::make_pair("borderId"s, border_index_),
                          std::make_pair("xfId"s, xf_id_)};

  if(quote_prefix_)
  {
    attributes.add_attribute("quotePrefix", "1");
  }

  if(num_format_index_ > 0)
  {
    attributes.add_attribute("applyNumberFormat", "1");
  }

  if(font_index_ > 0 && !hyperlink_)
  {
    attributes.add_attribute("applyFont", "1");
  }

  if(fill_index_ > 0)
  {
    attributes.add_attribute("applyFill", "1");
  }

  if(border_index_ > 0)
  {
    attributes.add_attribute("applyBorder", "1");
  }

  if(apply_alignment() || hyperlink_)
  {
    attributes.add_attribute("applyAlignment", "1");
  }

  if(has_protection || hyperlink_)
  {
    attributes.add_attribute("applyProtection", "1");
  }

  if(has_alignment() || has_protection)
  {
    std::string xml_data = xml_start_tag("xf", attributes);

    if(has_alignment())
    {
      xml_data += write_alignment();
    }

    if(has_protection)
    {
      xml_data += write_protection();
    }

    xml_data += xml_end_tag("xf");

    return xml_data;
  }
  else
  {
    return xml_empty_tag("xf", attributes);
  }
}

std::string format_t::write_fill(bool is_dxf) const
{
  attributes_t attributes;
  const format_patterns_t pattern{pattern_};
  color_t bg_color{bg_color_};
  color_t fg_color{fg_color_};

  if(is_dxf)
  {
    bg_color = dxf_bg_color_;
    fg_color = dxf_fg_color_;
  }

  // Special handling for pattern only case.
  if(!bg_color && !fg_color && pattern != format_patterns_t::NONE)
  {
    return write_default_fill(convert_pattern(pattern));
  }

  std::string xml_data = xml_start_tag("fill");

  // None/Solid patterns are handled differently for dxf formats.
  if(pattern != format_patterns_t::NONE &&
     (!is_dxf || static_cast<uint32_t>(pattern) > static_cast<uint32_t>(format_patterns_t::SOLID)))
  {
    attributes.add_attribute("patternType", convert_pattern(pattern));
  }

  xml_data += xml_start_tag("patternFill", attributes);

  if(fg_color)
  {
    xml_data += write_fg_color(fg_color);
  }

  xml_data += write_bg_color(bg_color, pattern);

  xml_data += xml_end_tag("patternFill");
  xml_data += xml_end_tag("fill");

  return xml_data;
}

bool format_t::apply_alignment() const
{
  return text_h_align_ != format_horizontal_alignments_t::NONE || text_v_align_ != format_vertical_alignments_t::NONE ||
         indent_ != 0 || rotation_ != 0 || text_wrap_ || shrink_;
}

bool format_t::has_alignment() const
{
  return text_h_align_ != format_horizontal_alignments_t::NONE ||
         (text_v_align_ != format_vertical_alignments_t::NONE &&
          text_v_align_ != format_vertical_alignments_t::BOTTOM) ||
         indent_ != 0 || rotation_ != 0 || text_wrap_ || shrink_;
}

uint16_t format_t::get_num_format_index() const
{
  return num_format_index_;
}

const std::string& format_t::get_num_format() const
{
  return num_format_;
}

bool format_t::has_font() const
{
  return has_font_;
}

bool format_t::has_fill() const
{
  return has_fill_;
}

bool format_t::has_border() const
{
  return has_border_;
}

bool format_t::is_font_only() const
{
  return font_only_;
}

bool format_t::has_dxf_font() const
{
  return has_dxf_font_;
}

bool format_t::has_dxf_fill() const
{
  return has_dxf_fill_;
}

bool format_t::has_dxf_border() const
{
  return has_dxf_border_;
}

const std::string format_t::DEFAULT_FONT_NAME{"Calibri"};

format_builder_t::format_builder_t(std::function<const format_t*(const format_t&)> insert_format)
  : insert_format_{std::move(insert_format)}
{
}

format_builder_t& format_builder_t::num_format(std::string_view num_format)
{
  current_.set_num_format(num_format);
  return *this;
}

format_builder_t& format_builder_t::bold()
{
  current_.set_bold();
  return *this;
}

format_builder_t& format_builder_t::italic()
{
  current_.set_italic();
  return *this;
}

format_builder_t& format_builder_t::align(format_horizontal_alignments_t horizontal,
                                          format_vertical_alignments_t vertical)
{
  current_.set_align(horizontal, vertical);
  return *this;
}

format_builder_t& format_builder_t::align(format_horizontal_alignments_t horizontal)
{
  current_.set_align(horizontal);
  return *this;
}

format_builder_t& format_builder_t::align(format_vertical_alignments_t vertical)
{
  current_.set_align(vertical);
  return *this;
}

format_builder_t& format_builder_t::font_color(color_t color)
{
  current_.set_font_color(color);
  return *this;
}

format_builder_t& format_builder_t::fg_color(color_t color)
{
  current_.set_fg_color(color);
  return *this;
}

format_builder_t& format_builder_t::bg_color(color_t color)
{
  current_.set_bg_color(color);
  return *this;
}

format_builder_t& format_builder_t::underline(format_underlines_t style)
{
  current_.set_underline(style);
  return *this;
}

format_builder_t& format_builder_t::text_wrap()
{
  current_.set_text_wrap();
  return *this;
}

format_builder_t& format_builder_t::border(format_borders_t style)
{
  current_.set_border(style);
  return *this;
}

format_builder_t& format_builder_t::bottom(format_borders_t style)
{
  current_.set_bottom(style);
  return *this;
}

format_builder_t& format_builder_t::top(format_borders_t style)
{
  current_.set_top(style);
  return *this;
}

format_builder_t& format_builder_t::left(format_borders_t style)
{
  current_.set_left(style);
  return *this;
}

format_builder_t& format_builder_t::right(format_borders_t style)
{
  current_.set_right(style);
  return *this;
}

format_builder_t& format_builder_t::pattern(format_patterns_t pattern)
{
  current_.set_pattern(pattern);
  return *this;
}

format_builder_t& format_builder_t::border_color(color_t color)
{
  current_.set_border_color(color);
  return *this;
}

format_builder_t& format_builder_t::bottom_color(color_t color)
{
  current_.set_bottom_color(color);
  return *this;
}

format_builder_t& format_builder_t::top_color(color_t color)
{
  current_.set_top_color(color);
  return *this;
}

format_builder_t& format_builder_t::left_color(color_t color)
{
  current_.set_left_color(color);
  return *this;
}

format_builder_t& format_builder_t::right_color(color_t color)
{
  current_.set_right_color(color);
  return *this;
}

format_builder_t& format_builder_t::diag_type(format_diagonal_types_t type)
{
  current_.set_diag_type(type);
  return *this;
}

format_builder_t& format_builder_t::diag_border(format_borders_t style)
{
  current_.set_diag_border(style);
  return *this;
}

format_builder_t& format_builder_t::diag_color(color_t color)
{
  current_.set_diag_color(color);
  return *this;
}

format_builder_t& format_builder_t::num_format_index(uint8_t index)
{
  current_.set_num_format_index(index);
  return *this;
}

format_builder_t& format_builder_t::font_name(std::string_view font_name)
{
  current_.set_font_name(font_name);
  return *this;
}

format_builder_t& format_builder_t::font_size(double size)
{
  current_.set_font_size(size);
  return *this;
}

format_builder_t& format_builder_t::font_strikeout()
{
  current_.set_font_strikeout();
  return *this;
}

format_builder_t& format_builder_t::font_script(format_scripts_t style)
{
  current_.set_font_script(style);
  return *this;
}

format_builder_t& format_builder_t::font_family(uint8_t value)
{
  current_.set_font_family(value);
  return *this;
}

format_builder_t& format_builder_t::font_charset(uint8_t value)
{
  current_.set_font_charset(value);
  return *this;
}

format_builder_t& format_builder_t::font_scheme(std::string_view font_scheme)
{
  current_.set_font_scheme(font_scheme);
  return *this;
}

format_builder_t& format_builder_t::font_condense()
{
  current_.set_font_condense();
  return *this;
}

format_builder_t& format_builder_t::font_extend()
{
  current_.set_font_extend();
  return *this;
}

format_builder_t& format_builder_t::font_only()
{
  current_.set_font_only();
  return *this;
}

format_builder_t& format_builder_t::unlocked()
{
  current_.set_unlocked();
  return *this;
}

format_builder_t& format_builder_t::hidden()
{
  current_.set_hidden();
  return *this;
}

format_builder_t& format_builder_t::rotation(int16_t angle)
{
  assert(angle >= -90 && angle <= 90);

  current_.set_rotation(angle);
  return *this;
}

format_builder_t& format_builder_t::vertical_text()
{
  current_.set_rotation(270);
  return *this;
}

format_builder_t& format_builder_t::indent(uint8_t level)
{
  current_.set_indent(level);
  return *this;
}

format_builder_t& format_builder_t::shrink()
{
  current_.set_shrink();
  return *this;
}

format_builder_t& format_builder_t::theme(uint8_t value)
{
  current_.set_theme(value);
  return *this;
}

format_builder_t& format_builder_t::color_indexed(uint8_t value)
{
  current_.set_color_indexed(value);
  return *this;
}

format_builder_t& format_builder_t::quote_prefix()
{
  current_.set_quote_prefix();
  return *this;
}

format_builder_t& format_builder_t::hyperlink()
{
  current_.set_hyperlink();
  return *this;
}

const format_t* format_builder_t::build()
{
  const format_t* format = insert_format_(current_);

  // Reset format
  current_ = format_t{};

  return format;
}

}
