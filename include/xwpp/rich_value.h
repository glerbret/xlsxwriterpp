/*
 * rich_value - A Xlsxwriter++ library for creating Excel XLSX rich_value files.
 *
 * Copyright 2026, Grégory Lerbret
 *
 * Xlsxwriter++ is a C++ port of libxlsxwriter (https://libxlsxwriter.github.io/).
 */

#ifndef XWPP_RICH_VALUE_H
#define XWPP_RICH_VALUE_H

#include "xwpp/common.h"
#include "xwpp/workbook.h"

#include <cstddef>

namespace xwpp
{

class rich_value_t
{
public:
  rich_value_t(uint32_t num_embedded_images, const std::vector<object_properties_t>& object_props_list);

  [[nodiscard]] std::string assemble_xml_file() const;

private:
  [[nodiscard]] std::string write_rv_data() const;
  [[nodiscard]] std::string write_images() const;

  uint32_t num_embedded_images_{0};
  std::vector<object_properties_t> object_props_list_;
};

}

#endif
