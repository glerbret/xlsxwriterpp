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

  const xwpp::image_options_t image_options{.y_offset        = 4,
                                            .object_position = xwpp::object_position_t::MOVE_AND_SIZE_AFTER};
  worksheet.insert_image("E9", "images.d/red.png", image_options);

  const xwpp::row_col_options_t row_options{.hidden = true};
  worksheet.set_row(8, 30, nullptr, row_options);

  workbook.save("test_image46.xlsx");
}
