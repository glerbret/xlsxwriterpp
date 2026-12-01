/*
 * styles - A Xlsxwriter++ library for creating Excel XLSX styles files.
 *
 * Copyright 2026, Grégory Lerbret
 *
 * Xlsxwriter++ is a C++ port of libxlsxwriter (https://libxlsxwriter.github.io/).
 */

#ifndef XWPP_STYLES_H
#define XWPP_STYLES_H

#include "xwpp/format.h"

#include <string>
#include <vector>

namespace xwpp
{

class style_t
{
public:
  style_t() = default;
  style_t(uint32_t font_count, uint32_t fill_count, uint32_t border_count, uint32_t num_format_count, bool has_comments,
          const std::vector<format_t*>& xf_formats, const std::vector<format_t*>& dxf_formats);

  [[nodiscard]] std::string assemble_xml_file() const;
  [[nodiscard]] static std::string write_string_fragment(const std::string& str);

private:
  [[nodiscard]] std::string write_num_fmts() const;
  [[nodiscard]] std::string write_fonts() const;
  [[nodiscard]] std::string write_fills() const;
  [[nodiscard]] std::string write_borders() const;
  [[nodiscard]] std::string write_cell_style_xfs() const;
  [[nodiscard]] std::string write_cell_xfs() const;
  [[nodiscard]] std::string write_cell_styles() const;
  [[nodiscard]] std::string write_dxfs() const;

  uint32_t font_count_{0};
  uint32_t num_format_count_{0};
  uint32_t border_count_{0};
  uint32_t fill_count_{0};
  std::vector<format_t*> xf_formats_;
  std::vector<format_t*> dxf_formats_;
  mutable bool has_hyperlink_{false};
  mutable int32_t hyperlink_font_id_{0};
  bool has_comments_{false};
};

}

#endif
