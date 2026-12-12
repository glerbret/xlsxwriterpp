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

  worksheet1.embed_image(0, 0, "images.d/red.png");
  worksheet1.embed_image(2, 0, "images.d/blue.png");
  worksheet1.embed_image(4, 0, "images.d/yellow.png");

  xwpp::worksheet_t& worksheet2 = workbook.add_worksheet();

  worksheet2.embed_image(0, 0, "images.d/yellow.png");
  worksheet2.embed_image(2, 0, "images.d/red.png");
  worksheet2.embed_image(4, 0, "images.d/blue.png");

  xwpp::worksheet_t& worksheet3 = workbook.add_worksheet();

  worksheet3.embed_image(0, 0, "images.d/blue.png");
  worksheet3.embed_image(2, 0, "images.d/yellow.png");
  worksheet3.embed_image(4, 0, "images.d/red.png");

  workbook.save("test_embed_image13.xlsx");
}
