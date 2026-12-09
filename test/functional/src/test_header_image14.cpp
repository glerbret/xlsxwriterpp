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

  const xwpp::header_footer_options_t header_options{
    .image_left   = "images.d/black_72e.png",
    .image_center = "images.d/black_150e.png",
    .image_right  = "images.d/black_300e.png",
  };

  worksheet.set_header("&L&G&C&G&R&G", header_options);

  workbook.save("test_header_image14.xlsx");
}
