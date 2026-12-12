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

  worksheet.insert_image("E9", "images.d/red.png");

  const xwpp::header_footer_options_t header_options1{
    .image_left = "images.d/red.jpg", .image_center = "images.d/blue.jpg", .image_right = "images.d/red.jpg"};

  const xwpp::header_footer_options_t header_options2{
    .image_left = "images.d/blue.jpg", .image_center = "images.d/red.jpg", .image_right = "images.d/blue.jpg"};

  worksheet.set_header("&L&G&C&G&R&G", header_options1);
  worksheet.set_footer("&L&G&C&G&R&G", header_options2);

  workbook.save("test_header_image18.xlsx");
}
