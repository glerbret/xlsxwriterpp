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

  const xwpp::image_options_t options1{.url = "https://github.com/foo"};
  const xwpp::image_options_t options2{.url = "https://github.com/bar"};
  const xwpp::image_options_t options3{.url = "https://github.com/baz"};
  const xwpp::image_options_t options4{.url = "https://github.com/boo"};

  worksheet.insert_image("A1", "images.d/blue.png", options1);
  worksheet.insert_image("B3", "images.d/red.jpg", options2);
  worksheet.insert_image("D5", "images.d/yellow.jpg", options3);
  worksheet.insert_image("F9", "images.d/grey.png", options4);

  workbook.save("test_hyperlink35.xlsx");
}
