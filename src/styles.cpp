/*
 * styles - A library for creating Excel XLSX styles files.
 *
 * Copyright 2026, Grégory Lerbret
 *
 * Xlsxwriter++ is a C++ port of libxlsxwriter (https://libxlsxwriter.github.io/).
 */

#include "xwpp/styles.h"

#include "xwpp/format.h"
#include "xwpp/utility.h"
#include "xwpp/xmlwriter.h"

#include <format>
#include <string>

namespace xwpp
{

namespace
{

[[nodiscard]] std::string write_style_sheet()
{
  return xml_start_tag("styleSheet",
                       attributes_t{"xmlns", "http://schemas.openxmlformats.org/spreadsheetml/2006/main"});
}

[[nodiscard]] std::string write_num_fmt(uint16_t num_fmt_id, const std::string& format_code)
{
  attributes_t attributes{"numFmtId", num_fmt_id};

  if(num_fmt_id < 50)
  {
    const std::vector<std::string> format_codes{"General",
                                                "0",
                                                "0.00",
                                                "#,##0",
                                                "#,##0.00",
                                                "($#,##0_);($#,##0)",
                                                "($#,##0_);[Red]($#,##0)",
                                                "($#,##0.00_);($#,##0.00)",
                                                "($#,##0.00_);[Red]($#,##0.00)",
                                                "0%",
                                                "0.00%",
                                                "0.00E+00",
                                                "# ?/?",
                                                "# ?\?/?\?", /* Split string to avoid unintentional trigraph. */
                                                "m/d/yy",
                                                "d-mmm-yy",
                                                "d-mmm",
                                                "mmm-yy",
                                                "h:mm AM/PM",
                                                "h:mm:ss AM/PM",
                                                "h:mm",
                                                "h:mm:ss",
                                                "m/d/yy h:mm",
                                                "General",
                                                "General",
                                                "General",
                                                "General",
                                                "General",
                                                "General",
                                                "General",
                                                "General",
                                                "General",
                                                "General",
                                                "General",
                                                "General",
                                                "General",
                                                "General",
                                                "(#,##0_);(#,##0)",
                                                "(#,##0_);[Red](#,##0)",
                                                "(#,##0.00_);(#,##0.00)",
                                                "(#,##0.00_);[Red](#,##0.00)",
                                                "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)",
                                                "_($* #,##0_);_($* (#,##0);_($* \"-\"_);_(@_)",
                                                "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)",
                                                "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)",
                                                "mm:ss",
                                                "[h]:mm:ss",
                                                "mm:ss.0",
                                                "##0.0E+0",
                                                "@"};

    attributes.add_attribute("formatCode", format_codes[num_fmt_id]);
  }
  else if(num_fmt_id < FIRST_CUSTOM_FORMAT)
  {
    attributes.add_attribute("formatCode", "General");
  }
  else
  {
    attributes.add_attribute("formatCode", format_code);
  }

  return xml_empty_tag("numFmt", attributes);
}

[[nodiscard]] std::string write_cell_style(const std::string& name, uint8_t xf_id, uint8_t builtin_id)
{
  return xml_empty_tag("cellStyle", attributes_t{std::make_pair("name"s, name), std::make_pair("xfId"s, xf_id),
                                                 std::make_pair("builtinId"s, builtin_id)});
}

[[nodiscard]] std::string write_table_styles()
{
  return xml_empty_tag("tableStyles", attributes_t{std::make_pair("count"s, "0"),
                                                   std::make_pair("defaultTableStyle"s, "TableStyleMedium9"),
                                                   std::make_pair("defaultPivotStyle"s, "PivotStyleLight16")});
}

[[nodiscard]] std::string write_hyperlink_alignment()
{
  return xml_empty_tag("alignment", attributes_t{"vertical", "top"});
}

[[nodiscard]] std::string write_hyperlink_protection()
{
  return xml_empty_tag("protection", attributes_t{"locked", "0"});
}

[[nodiscard]] std::string write_comment_font()
{
  std::string xml_data = xml_start_tag("font");
  xml_data += write_font_size(8);
  xml_data += write_font_color_indexed(81);
  xml_data += write_font_name("Tahoma", false);
  xml_data += write_font_family(2);
  xml_data += xml_end_tag("font");

  return xml_data;
}

[[nodiscard]] std::string write_style_xf(bool has_hyperlink, int32_t font_id)
{
  attributes_t attributes{std::make_pair("numFmtId"s, "0"), std::make_pair("fontId"s, font_id),
                          std::make_pair("fillId"s, "0"), std::make_pair("borderId"s, "0")};

  if(has_hyperlink)
  {
    attributes.add_attribute("applyNumberFormat", "0");
    attributes.add_attribute("applyFill", "0");
    attributes.add_attribute("applyBorder", "0");
    attributes.add_attribute("applyAlignment", "0");
    attributes.add_attribute("applyProtection", "0");

    std::string xml_data = xml_start_tag("xf", attributes);
    xml_data += write_hyperlink_alignment();
    xml_data += write_hyperlink_protection();
    xml_data += xml_end_tag("xf");
    return xml_data;
  }
  else
  {
    return xml_empty_tag("xf", attributes);
  }
}

}

style_t::style_t(uint32_t font_count, uint32_t fill_count, uint32_t border_count, uint32_t num_format_count,
                 bool has_comments, const std::vector<format_t*>& xf_formats, const std::vector<format_t*>& dxf_formats)
  : font_count_{font_count}
  , num_format_count_{num_format_count}
  , border_count_{border_count}
  , fill_count_{fill_count}
  , xf_formats_{xf_formats}
  , dxf_formats_{dxf_formats}
  , has_comments_{has_comments}
{
}

std::string style_t::assemble_xml_file() const
{
  std::string xml_data = xml_declaration();
  xml_data += write_style_sheet();
  xml_data += write_num_fmts();
  xml_data += write_fonts();
  xml_data += write_fills();
  xml_data += write_borders();
  xml_data += write_cell_style_xfs();
  xml_data += write_cell_xfs();
  xml_data += write_cell_styles();
  xml_data += write_dxfs();
  xml_data += write_table_styles();
  xml_data += xml_end_tag("styleSheet");

  return xml_data;
}

std::string style_t::write_string_fragment(const std::string& str)
{
  attributes_t attributes;

  // Add attribute to preserve leading or trailing whitespace.
  if((std::isspace(static_cast<unsigned char>(str[0])) != 0) ||
     (std::isspace(static_cast<unsigned char>(str.back())) != 0))
  {
    attributes.add_attribute("xml:space", "preserve");
  }

  return xml_data_element("t", str, attributes);
}

std::string style_t::write_num_fmts() const
{
  if(num_format_count_ == 0)
  {
    return "";
  }

  std::string xml_data = xml_start_tag("numFmts", attributes_t{"count", num_format_count_});

  for(uint16_t last_format_index{0}; const auto* format: xf_formats_)
  {
    // Ignore built-in number formats.
    if(format->get_num_format_index() < FIRST_CUSTOM_FORMAT)
    {
      continue;
    }

    // Ignore duplicates which have an already used index.
    if(format->get_num_format_index() <= last_format_index)
    {
      continue;
    }

    xml_data += write_num_fmt(format->get_num_format_index(), format->get_num_format());
    last_format_index = format->get_num_format_index();
  }

  xml_data += xml_end_tag("numFmts");

  return xml_data;
}

std::string style_t::write_fonts() const
{
  uint32_t count{font_count_};
  if(has_comments_)
  {
    count++;
  }

  std::string xml_data = xml_start_tag("fonts", attributes_t{"count", count});

  for(const auto* format: xf_formats_)
  {
    if(format->has_font())
    {
      xml_data += format->write_font(false, false, has_hyperlink_, hyperlink_font_id_);
    }
  }

  if(has_comments_)
  {
    xml_data += write_comment_font();
  }

  xml_data += xml_end_tag("fonts");

  return xml_data;
}

std::string style_t::write_fills() const
{
  std::string xml_data = xml_start_tag("fills", attributes_t{"count", fill_count_});

  // Write the default fills.
  xml_data += write_default_fill("none");
  xml_data += write_default_fill("gray125");

  for(const auto* format: xf_formats_)
  {
    if(format->has_fill())
    {
      xml_data += format->write_fill(false);
    }
  }

  xml_data += xml_end_tag("fills");

  return xml_data;
}

std::string style_t::write_borders() const
{
  std::string xml_data = xml_start_tag("borders", attributes_t{"count", border_count_});

  for(const auto* format: xf_formats_)
  {
    if(format->has_border())
    {
      xml_data += format->write_border(false);
    }
  }

  xml_data += xml_end_tag("borders");

  return xml_data;
}

std::string style_t::write_cell_style_xfs() const
{
  attributes_t attributes;

  if(has_hyperlink_)
  {
    attributes.add_attribute("count", "2");
  }
  else
  {
    attributes.add_attribute("count", "1");
  }

  std::string xml_data = xml_start_tag("cellStyleXfs", attributes);
  xml_data += write_style_xf(false, 0);

  if(has_hyperlink_)
  {
    xml_data += write_style_xf(has_hyperlink_, hyperlink_font_id_);
  }

  xml_data += xml_end_tag("cellStyleXfs");

  return xml_data;
}

std::string style_t::write_cell_xfs() const
{
  size_t count{xf_formats_.size()};
  // If the last format is "font_only" it is for the comment font and
  // shouldn't be counted.
  if(xf_formats_.back()->is_font_only())
  {
    count--;
  }

  std::string xml_data = xml_start_tag("cellXfs", attributes_t{"count", count});
  for(const auto* format: xf_formats_)
  {
    if(!format->is_font_only())
    {
      xml_data += format->write_xf();
    }
  }
  xml_data += xml_end_tag("cellXfs");

  return xml_data;
}

std::string style_t::write_cell_styles() const
{
  attributes_t attributes;

  if(has_hyperlink_)
  {
    attributes.add_attribute("count", "2");
  }
  else
  {
    attributes.add_attribute("count", "1");
  }

  std::string xml_data = xml_start_tag("cellStyles", attributes);

  if(has_hyperlink_)
  {
    xml_data += write_cell_style("Hyperlink", 1, 8);
  }

  xml_data += write_cell_style("Normal", 0, 0);
  xml_data += xml_end_tag("cellStyles");

  return xml_data;
}

std::string style_t::write_dxfs() const
{
  attributes_t attributes;
  attributes.add_attribute("count", dxf_formats_.size());

  if(!dxf_formats_.empty())
  {
    std::string xml_data = xml_start_tag("dxfs", attributes);

    for(const auto* format: dxf_formats_)
    {
      xml_data += xml_start_tag("dxf");
      if(format->has_dxf_font())
      {
        xml_data += format->write_font(true, false, has_hyperlink_, hyperlink_font_id_);
      }

      if(format->get_num_format_index() != 0)
      {
        xml_data += write_num_fmt(format->get_num_format_index(), format->get_num_format());
      }

      if(format->has_dxf_fill())
      {
        xml_data += format->write_fill(true);
      }

      if(format->has_dxf_border())
      {
        xml_data += format->write_border(true);
      }

      xml_data += xml_end_tag("dxf");
    }
    xml_data += xml_end_tag("dxfs");

    return xml_data;
  }
  else
  {
    return xml_empty_tag("dxfs", attributes);
  }
}

}
