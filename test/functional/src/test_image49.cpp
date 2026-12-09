/*
 * Copyright 2026, Grégory Lerbret
 *
 * Xlsxwriter++ is a C++ port of libxlsxwriter (https://libxlsxwriter.github.io/).
 */

#include "xlsxwriterpp.h"

int main()
{
  xwpp::workbook_t workbook;
  xwpp::worksheet_t& worksheet1 = workbook.add_worksheet();
  xwpp::worksheet_t& worksheet2 = workbook.add_worksheet();
  xwpp::worksheet_t& worksheet3 = workbook.add_worksheet();

  worksheet1.insert_image("A1", "images.d/blue.png");
  worksheet1.insert_image("B3", "images.d/red.jpg");
  worksheet1.insert_image("D5", "images.d/yellow.jpg");
  worksheet1.insert_image("F9", "images.d/grey.png");

  worksheet2.insert_image("A1", "images.d/blue.png");
  worksheet2.insert_image("B3", "images.d/red.jpg");
  worksheet2.insert_image("D5", "images.d/yellow.jpg");
  worksheet2.insert_image("F9", "images.d/grey.png");

  worksheet3.insert_image("A1", "images.d/blue.png");
  worksheet3.insert_image("B3", "images.d/red.jpg");
  worksheet3.insert_image("D5", "images.d/yellow.jpg");
  worksheet3.insert_image("F9", "images.d/grey.png");

  workbook.save("test_image49.xlsx");
}
