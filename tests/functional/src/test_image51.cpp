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

  const xwpp::image_options_t options1{.url = "https://duckduckgo.com/?q=1"};
  const xwpp::image_options_t options2{.url = "https://duckduckgo.com/?q=2"};

  worksheet.insert_image("E9", "images.d/red.png", options1);
  worksheet.insert_image("E13", "images.d/red2.png", options2);

  workbook.save("test_image51.xlsx");
}
