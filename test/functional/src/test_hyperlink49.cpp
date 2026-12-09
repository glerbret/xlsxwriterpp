/*
 * Copyright 2026, Grégory Lerbret
 *
 * Xlsxwriter++ is a C++ port of libxlsxwriter (https://libxlsxwriter.github.io/).
 */

#include "xlsxwriterpp.h"

int main()
{
  xwpp::workbook_t workbook;
  xwpp::worksheet_t& worksheet = workbook.add_worksheet();

  const xwpp::image_options_t options{.url = "https://github.com/jmcnamara"};

  worksheet.write_url("A1", "https://github.com/jmcnamara");

  worksheet.insert_image("E9", "images.d/red.png", options);

  workbook.save("test_hyperlink49.xlsx");
}
