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

  worksheet.insert_image("B2", "images.d/black_72.png");
  worksheet.insert_image("B8", "images.d/black_96.png");
  worksheet.insert_image("B13", "images.d/black_150.png");
  worksheet.insert_image("B17", "images.d/black_300.png");

  workbook.save("test_image26.xlsx");
}
