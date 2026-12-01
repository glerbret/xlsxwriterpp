/*
 * rich_value - A library for creating Excel XLSX rich_value files.
 *
 * Copyright 2026, Grégory Lerbret
 *
 * Xlsxwriter++ is a C++ port of libxlsxwriter (https://libxlsxwriter.github.io/).
 */

#include "xwpp/rich_value.h"

#include "xwpp/xmlwriter.h"

namespace xwpp
{

namespace
{

[[nodiscard]] std::string write_rv()
{
  return xml_start_tag("rv", attributes_t{"s", "0"});
}

[[nodiscard]] std::string write_v(const std::string& value)
{
  return xml_data_element("v", value);
}

}

rich_value_t::rich_value_t(uint32_t num_embedded_images, const std::vector<object_properties_t>& object_props_list)
  : num_embedded_images_{num_embedded_images}
  , object_props_list_{object_props_list}
{
}

std::string rich_value_t::assemble_xml_file() const
{
  std::string xml_data = xml_declaration();
  xml_data += write_rv_data();
  xml_data += write_images();
  xml_data += xml_end_tag("rvData");

  return xml_data;
}

std::string rich_value_t::write_rv_data() const
{
  return xml_start_tag(
    "rvData", attributes_t{std::make_pair("xmlns"s, "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"),
                           std::make_pair("count"s, num_embedded_images_)});
}

std::string rich_value_t::write_images() const
{
  uint32_t index{0};
  uint8_t type{5};

  std::string xml_data;
  for(const auto& object_props: object_props_list_)
  {
    if(!object_props.is_duplicate)
    {
      if(object_props.decorative)
      {
        type = 6;
      }

      xml_data += write_rv();
      xml_data += write_v(std::to_string(index));
      xml_data += write_v(std::to_string(type));
      if(!object_props.description.empty())
      {
        xml_data += write_v(object_props.description);
      }
      xml_data += xml_end_tag("rv");

      index++;
    }
  }

  return xml_data;
}

}
