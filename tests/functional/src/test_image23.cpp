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

  worksheet.insert_image("B2", "images.d/black_72.jpg");
  worksheet.insert_image("B8", "images.d/black_96.jpg");
  worksheet.insert_image("B13", "images.d/black_150.jpg");
  worksheet.insert_image("B17", "images.d/black_300.jpg");

  workbook.save("test_image23.xlsx");
}
