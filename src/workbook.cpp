/*
 * workbook - A library for creating Excel XLSX workbook files.
 *
 * Copyright 2026, Grégory Lerbret
 *
 * Xlsxwriter++ is a C++ port of libxlsxwriter (https://libxlsxwriter.github.io/).
 */

#include "xwpp/workbook.h"

#include "xwpp/app.h"
#include "xwpp/content_types.h"
#include "xwpp/core.h"
#include "xwpp/custom.h"
#include "xwpp/exception.h"
#include "xwpp/metadata.h"
#include "xwpp/packager.h"
#include "xwpp/relationships.h"
#include "xwpp/rich_value.h"
#include "xwpp/rich_value_rel.h"
#include "xwpp/rich_value_structure.h"
#include "xwpp/rich_value_types.h"
#include "xwpp/styles.h"
#include "xwpp/table.h"
#include "xwpp/theme.h"
#include "xwpp/utility.h"
#include "xwpp/vml.h"
#include "xwpp/xmlwriter.h"

#include <algorithm>
#include <cassert>
#include <cctype>
#include <chrono>
#include <format>
#include <fstream>
#include <functional>
#include <numeric>
#include <ranges>
#include <string>
#include <utility>

using namespace std::literals::chrono_literals;

namespace xwpp
{

namespace
{

[[nodiscard]] std::string write_workbook()
{
  return xml_start_tag(
    "workbook",
    attributes_t{std::make_pair("xmlns"s, "http://schemas.openxmlformats.org/spreadsheetml/2006/main"),
                 std::make_pair("xmlns:r"s, "http://schemas.openxmlformats.org/officeDocument/2006/relationships")});
}

[[nodiscard]] std::string write_sheet(std::string_view name, size_t sheet_id, bool hidden)
{
  attributes_t attributes{std::make_pair("name"s, name), std::make_pair("sheetId"s, sheet_id)};

  if(hidden)
  {
    attributes.add_attribute("state", "hidden");
  }
  attributes.add_attribute("r:id", std::format("rId{}", sheet_id));

  return xml_empty_tag("sheet", attributes);
}

[[nodiscard]] std::string write_calc_pr()
{
  return xml_empty_tag("calcPr",
                       attributes_t{std::make_pair("calcId"s, "124519"), std::make_pair("fullCalcOnLoad"s, "1")});
}

}

workbook_t::workbook_t(bool use_1904_epoch, bool use_zip64)
  // clang-format off
  : use_1904_epoch_{use_1904_epoch}
  , default_format_{format_builder().build()}
  // NOLINTNEXTLINE(cppcoreguidelines-pro-type-const-cast)
  , default_url_format_{format_builder().hyperlink().build()}
  , use_zip64_{use_zip64}
// clang-format on
{
  // Initialize index of default cell format.
  get_xf_index(default_format_);
}

void workbook_t::save(const std::filesystem::path& filename)
{
  // Add a default worksheet if none have been added.
  if(sheets_.empty())
  {
    add_worksheet();
  }

  // Ensure that at least one worksheet has been selected.
  if(active_sheet_ == 0)
  {
    auto* sheet = sheets_.front();
    if(!sheet->is_chartsheet())
    {
      dynamic_cast<worksheet_t*>(sheet)->select();
    }
  }

  // Check if a metadata file is needed.
  for(const auto& worksheet: worksheets_)
  {
    if(worksheet.has_dynamic_functions_)
    {
      has_metadata_          = true;
      has_dynamic_functions_ = true;
    }

    if(worksheet.has_embedded_image())
    {
      has_metadata_        = true;
      has_embedded_images_ = true;
    }
  }

  // Set workbook and worksheet VBA codenames if a macro has been added.
  if(!vba_project_.empty())
  {
    if(vba_codename_.empty())
    {
      set_vba_name("ThisWorkbook");
    }

    for(auto& worksheet: worksheets_)
    {
      if(worksheet.get_vba_name().empty())
      {
        worksheet.set_vba_name(std::format("Sheet{}", worksheet.get_sheet_index() + 1));
      }
    }
  }

  // Prepare the element to package.
  prepare_vml();
  prepare_defined_names();
  prepare_drawings();
  add_chart_cache_data();
  prepare_tables();

  // Create a packager object to assemble sub-elements into a zip file.
  packager_t pkg(filename);

  // TODO a decouper en petite fonction

  pkg.add_buffer_to_zip(write_content_types_file(), "[Content_Types].xml");
  pkg.add_buffer_to_zip(write_root_rels_file(), "_rels/.rels");
  pkg.add_buffer_to_zip(write_workbook_rels_file(), "xl/_rels/workbook.xml.rels");
  // Use ref to modify worksheet (add relations in external_hyperlinks_)
  for(size_t index{1}; auto& worksheet: worksheets_)
  {
    pkg.add_buffer_to_zip(worksheet.assemble_xml_file(), std::format("xl/worksheets/sheet{}.xml", index));
    index++;
  }

  for(size_t index{1}; auto& chartsheet: chartsheets_)
  {
    pkg.add_buffer_to_zip(chartsheet.assemble_xml_file(), std::format("xl/chartsheets/sheet{}.xml", index));
    index++;
  }
  pkg.add_buffer_to_zip(assemble_xml_file(), "xl/workbook.xml");
  for(uint32_t index{1}; const auto& chart: ordered_charts_)
  {
    pkg.add_buffer_to_zip(chart->assemble_xml_file(), std::format("xl/charts/chart{}.xml", index));
    index++;
  }
  for(size_t index{1}; const auto* sheet: sheets_)
  {
    if(sheet->drawing_.has_value())
    {
      pkg.add_buffer_to_zip(sheet->drawing_->assemble_xml_file(), std::format("xl/drawings/drawing{}.xml", index));
      index++;
    }
  }

  // TODO mutualiser le parcours et mettre les write dans worksheet_t
  for(uint32_t index{1}; const auto& worksheet: worksheets_)
  {
    if(!worksheet.has_vml_ && !worksheet.has_header_vml())
    {
      continue;
    }

    if(worksheet.has_vml_)
    {
      vml_t vml{worksheet.vml_data_id_str_, worksheet.comment_objs_, worksheet.button_objs_, worksheet.vml_shape_id_,
                worksheet.comment_display_default_};
      pkg.add_buffer_to_zip(vml.assemble_xml_file(), std::format("xl/drawings/vmlDrawing{}.vml", index));
      index++;
    }

    if(worksheet.has_header_vml())
    {
      // TODO write_vml_drawing_rels_file dans worksheet_t (et a tester en TU)
      pkg.add_buffer_to_zip(write_vml_drawing_rels_file(worksheet),
                            std::format("xl/drawings/_rels/vmlDrawing{}.vml.rels", index));

      vml_t vml{worksheet.vml_header_id_str_, worksheet.header_image_objs_, worksheet.vml_header_id_ * 1024};
      pkg.add_buffer_to_zip(vml.assemble_xml_file(), std::format("xl/drawings/vmlDrawing{}.vml", index));
      index++;
    }
  }

  for(uint32_t index{1}; const auto& worksheet: worksheets_)
  {
    if(!worksheet.has_comments_)
    {
      continue;
    }

    comment_t comment{worksheet.comment_objs_, worksheet.comment_author_};
    pkg.add_buffer_to_zip(comment.assemble_xml_file(), std::format("xl/comments{}.xml", index));
    index++;
  }

  for(uint32_t index{1}; const auto& worksheet: worksheets_)
  {
    if(!worksheet.table_objs_.empty())
    {
      for(const auto& table_obj: worksheet.table_objs_)
      {
        const table_t table{table_obj};

        pkg.add_buffer_to_zip(table.assemble_xml_file(), std::format("xl/tables/table{}.xml", index));
        index++;
      }
    }
  }

  // Skip the sharedStrings file if there are no shared strings.
  if(sst_.has_string())
  {
    pkg.add_buffer_to_zip(sst_.assemble_xml_file(), "xl/sharedStrings.xml");
  }

  if(!custom_properties_.empty())
  {
    const custom_t custom(custom_properties_);
    pkg.add_buffer_to_zip(custom.assemble_xml_file(), "docProps/custom.xml");
  }

  pkg.add_buffer_to_zip(theme_t::assemble_xml_file(), "xl/theme/theme1.xml");

  style_t styles{font_count_,   fill_count_,      border_count_,    num_format_count_,
                 has_comments_, used_xf_formats_, used_dxf_formats_};
  pkg.add_buffer_to_zip(styles.assemble_xml_file(), "xl/styles.xml");

  for(uint32_t index{1}; const auto& worksheet: worksheets_)
  {
    if(!worksheet.external_hyperlinks_.empty() || !worksheet.external_drawing_links_.empty() ||
       !worksheet.external_table_links_.empty() || worksheet.external_vml_header_link_.has_value() ||
       worksheet.external_vml_comment_link_.has_value() || worksheet.external_background_link_.has_value() ||
       worksheet.external_comment_link_.has_value())
    {
      pkg.add_buffer_to_zip(write_worksheet_rels_file(worksheet),
                            std::format("xl/worksheets/_rels/sheet{}.xml.rels", index));
    }
    index++;
  }

  for(size_t index{1}; const auto& chartsheet: chartsheets_)
  {
    if(!chartsheet.external_drawing_links_.empty())
    {
      pkg.add_buffer_to_zip(write_chartsheet_rels_file(chartsheet),
                            std::format("xl/chartsheets/_rels/sheet{}.xml.rels", index));
    }
    index++;
  }

  for(size_t index{1}; const auto* sheet: sheets_)
  {
    if(!sheet->drawing_links_.empty())
    {
      pkg.add_buffer_to_zip(write_drawing_rels_file(sheet), std::format("xl/drawings/_rels/drawing{}.xml.rels", index));
      index++;
    }
  }

  for(size_t index{1}; const auto& worksheet: worksheets_)
  {
    if(!worksheet.image_props_.empty() || worksheet.has_embedded_image())
    {
      for(const auto& object_props: worksheet.get_embedded_image_properties())
      {
        if(!object_props.is_duplicate)
        {
          if(object_props.image_buffer.empty())
          {
            // Read image.
            std::ifstream image_stream{object_props.filename, std::ios::binary};
            const std::vector<unsigned char> buffer{std::istreambuf_iterator<char>(image_stream), {}};
            pkg.add_buffer_to_zip(buffer, std::format("xl/media/image{}.{}", index, object_props.extension));
          }
          else
          {
            pkg.add_buffer_to_zip(object_props.image_buffer,
                              std::format("xl/media/image{}.{}", index, object_props.extension));
          }
          index++;
        }
      }

      for(const auto& object_props: worksheet.image_props_)
      {
        if(!object_props.is_duplicate)
        {
          if(object_props.image_buffer.empty())
          {
            // Read image.
            std::ifstream image_stream{object_props.filename, std::ios::binary};
            const std::vector<unsigned char> buffer{std::istreambuf_iterator<char>(image_stream), {}};
            pkg.add_buffer_to_zip(buffer, std::format("xl/media/image{}.{}", index, object_props.extension));
          }
          else
          {
            pkg.add_buffer_to_zip(object_props.image_buffer,
                              std::format("xl/media/image{}.{}", index, object_props.extension));
          }
          index++;
        }
      }
    }
  }

  if(!vba_project_.empty())
  {
    std::ifstream vba_stream{vba_project_, std::ios::binary};
    const std::vector<unsigned char> buffer{std::istreambuf_iterator<char>(vba_stream), {}};
    pkg.add_buffer_to_zip(buffer, "xl/vbaProject.bin");
  }

  if(!vba_project_signature_.empty())
  {
    // Check that the image file exists and can be opened.
    std::ifstream vba_signature_stream{vba_project_signature_, std::ios::binary};
    const std::vector<unsigned char> buffer{std::istreambuf_iterator<char>(vba_signature_stream), {}};
    pkg.add_buffer_to_zip(buffer, "xl/vbaProjectSignature.bin");
  }

  if(!vba_project_signature_.empty())
  {
    // TODO Contructor ?
    relationships_t relationships;
    relationships.add_ms_package("/vbaProjectSignature", "vbaProjectSignature.bin");

    pkg.add_buffer_to_zip(relationships.assemble_xml_file(), "xl/_rels/vbaProject.bin.rels");
  }

  const core_t core{properties_};
  pkg.add_buffer_to_zip(core.assemble_xml_file(), "docProps/core.xml");

  if(has_metadata_)
  {
    const metadata_t metadata{has_dynamic_functions_, has_embedded_images_,
                              num_embedded_images_};
    pkg.add_buffer_to_zip(metadata.assemble_xml_file(), "xl/metadata.xml");
  }

  if(has_embedded_images_)
  {
    // TODO Constuire rich_value_t avec les bonnes valurs
    const rich_value_t rich_value;
    pkg.add_buffer_to_zip(rich_value.assemble_xml_file(*this), "xl/richData/rdrichvalue.xml");
  }

  if(has_embedded_images_)
  {
    const rich_value_rel_t rich_value_rel{num_embedded_images_};
    pkg.add_buffer_to_zip(rich_value_rel.assemble_xml_file(), "xl/richData/richValueRel.xml");
  }

  if(has_embedded_images_)
  {
    pkg.add_buffer_to_zip(rich_value_types_t::assemble_xml_file(), "xl/richData/rdRichValueTypes.xml");
  }

  if(has_embedded_images_)
  {
    const rich_value_structure_t rich_value_structure{has_embedded_image_descriptions_};
    pkg.add_buffer_to_zip(rich_value_structure.assemble_xml_file(), "xl/richData/rdrichvaluestructure.xml");
  }

  if(has_embedded_images_)
  {
    relationships_t relationships;

    for(size_t index{1}; const auto& worksheet: worksheets_)
    {
      if(worksheet.has_embedded_image())
      {
        for(const auto& object_props: worksheet.get_embedded_image_properties())
        {
          if(!object_props.is_duplicate)
          {
            relationships.add_document("/image", std::format("../media/image{}.{}", index, object_props.extension));
            index++;
          }
        }
      }
    }

    pkg.add_buffer_to_zip(relationships.assemble_xml_file(), "xl/richData/_rels/richValueRel.xml.rels");
  }

  pkg.add_buffer_to_zip(write_app_file(), "docProps/app.xml");
}

void workbook_t::set_properties(const doc_properties_t& properties)
{
  properties_ = properties;
}

void workbook_t::set_custom_property(std::string_view name, std::string_view value)
{
  assert(!name.empty());
  assert(utf8_len(name) <= 255);
  assert(utf8_len(value) <= 255);

  custom_properties_.emplace_back(custom_property_types_t::STRING, std::string(name), std::string(value));
}

void workbook_t::set_custom_property(std::string_view name, const char* value)
{
  set_custom_property(name, std::string(value));
}

void workbook_t::set_custom_property(std::string_view name, int32_t value)
{
  assert(!name.empty());
  assert(utf8_len(name) <= 255);

  custom_properties_.emplace_back(custom_property_types_t::INTEGER, std::string(name), value);
}

void workbook_t::set_custom_property(std::string_view name, double value)
{
  assert(!name.empty());
  assert(utf8_len(name) <= 255);

  custom_properties_.emplace_back(custom_property_types_t::DOUBLE, std::string(name), value);
}

void workbook_t::set_custom_property(std::string_view name, bool value)
{
  assert(!name.empty());
  assert(utf8_len(name) <= 255);

  custom_properties_.emplace_back(custom_property_types_t::BOOLEAN, std::string(name), value);
}

void workbook_t::set_custom_property(std::string_view name, const std::chrono::system_clock::time_point& value)
{
  assert(!name.empty());
  assert(utf8_len(name) <= 255);
  assert(value.time_since_epoch().count() != 0);

  custom_properties_.emplace_back(custom_property_types_t::DATETIME, std::string(name), to_datetime(value));
}

void workbook_t::set_custom_property(std::string_view name, const datetime_t& value)
{
  assert(!name.empty());
  assert(utf8_len(name) <= 255);
  assert(datetime_validate(value));

  custom_properties_.emplace_back(custom_property_types_t::DATETIME, std::string(name), value);
}

void workbook_t::set_custom_property(std::string_view name, const std::chrono::year_month_day& value)
{
  set_custom_property(name, std::chrono::sys_days{value} + 0h + 0min + 0s + 0ms);
}

void workbook_t::set_custom_property(std::string_view name, const tm& value)
{
  set_custom_property(name, to_datetime(value));
}

void workbook_t::read_only_recommended()
{
  read_only_ = 2;
}

void workbook_t::set_size(uint16_t width, uint16_t height)
{
  // Convert the width/height to twips at 96 dpi.
  if(width != 0)
  {
    window_width_ = width * 1440 / 96;
  }

  if(height != 0)
  {
    window_height_ = height * 1440 / 96;
  }
}

worksheet_t& workbook_t::add_worksheet(std::string_view sheetname)
{
  assert(validate_sheetname(sheetname));

  const sheet_init_data_t init_data{
    .index              = sheets_.size(),
    .hidden             = false,
    .active_sheet       = &active_sheet_,
    .first_sheet        = &first_sheet_,
    .sst                = &sst_,
    .name               = std::string{sheetname},
    .quoted_name        = quote_sheetname(sheetname),
    .default_format     = default_format_,
    .default_url_format = default_url_format_,
    .use_1904_epoch     = use_1904_epoch_,
  };

  worksheets_.emplace_back(init_data);
  worksheet_names_[to_lower(init_data.name)] = &worksheets_.back();
  sheets_.push_back(&worksheets_.back());

  return worksheets_.back();
}

worksheet_t& workbook_t::add_worksheet()
{
  const std::string sheetname = std::format("Sheet{}", worksheets_.size() + 1);
  return add_worksheet(sheetname);
}

chartsheet_t& workbook_t::add_chartsheet(std::string_view sheetname)
{
  assert(validate_sheetname(sheetname));

  const sheet_init_data_t init_data{
    .index              = sheets_.size(),
    .hidden             = false,
    .active_sheet       = &active_sheet_,
    .first_sheet        = &first_sheet_,
    .sst                = &sst_,
    .name               = std::string{sheetname},
    .quoted_name        = quote_sheetname(sheetname),
    .default_url_format = default_url_format_,
    .use_1904_epoch     = use_1904_epoch_,
  };

  chartsheets_.emplace_back(init_data);
  chartsheet_names_[to_lower(init_data.name)] = &chartsheets_.back();
  sheets_.push_back(&chartsheets_.back());

  return chartsheets_.back();
}

chartsheet_t& workbook_t::add_chartsheet()
{
  const std::string sheetname = std::format("Chart{}", chartsheets_.size() + 1);
  return add_chartsheet(sheetname);
}

const worksheet_t& workbook_t::get_worksheet_by_name(std::string_view name) const
{
  if(!name.empty())
  {
    if(const auto it = worksheet_names_.find(to_lower(std::string{name})); it != std::end(worksheet_names_))
    {
      return *(it->second);
    }
  }

  throw xwpp_exception_t(std::format("workbook_t::get_worksheet_by_name(): sheet named '{}' does not exist.", name));
}

worksheet_t& workbook_t::get_worksheet_by_name(std::string_view name)
{
  if(!name.empty())
  {
    if(auto it = worksheet_names_.find(to_lower(std::string{name})); it != std::end(worksheet_names_))
    {
      return *(it->second);
    }
  }

  throw xwpp_exception_t(std::format("workbook_t::get_worksheet_by_name(): sheet named '{}' does not exist.", name));
}

bool workbook_t::is_worksheet_present(std::string_view name) const
{
  if(name.empty())
  {
    return false;
  }

  const auto it = worksheet_names_.find(to_lower(std::string{name}));
  return it != std::end(worksheet_names_);
}

const chartsheet_t& workbook_t::get_chartsheet_by_name(std::string_view name) const
{
  if(!name.empty())
  {
    if(const auto it = chartsheet_names_.find(to_lower(std::string{name})); it != std::end(chartsheet_names_))
    {
      return *(it->second);
    }
  }

  throw xwpp_exception_t(std::format("workbook_t::get_chartsheet_by_name(): sheet named '{}' does not exist.", name));
}

chartsheet_t& workbook_t::get_chartsheet_by_name(std::string_view name)
{
  if(!name.empty())
  {
    if(auto it = chartsheet_names_.find(to_lower(std::string{name})); it != std::end(chartsheet_names_))
    {
      return *(it->second);
    }
  }

  throw xwpp_exception_t(std::format("workbook_t::get_chartsheet_by_name(): sheet named '{}' does not exist.", name));
}

bool workbook_t::is_chartsheet_present(std::string_view name) const
{
  if(name.empty())
  {
    return false;
  }

  const auto it = chartsheet_names_.find(to_lower(std::string{name}));
  return it != std::end(chartsheet_names_);
}

bool workbook_t::validate_sheetname(std::string_view sheetname) const
{
  // Check for empty worksheet name.
  if(sheetname.empty())
  {
    return false;
  }

  // Check the length of the worksheet name.
  if(utf8_len(sheetname) > XWPP_SHEETNAME_MAX)
  {
    return false;
  }

  // Check that the worksheet name doesn't contain invalid characters.
  if(sheetname.find_first_of("[]:*?/\\") != std::string::npos)
  {
    return false;
  }

  // Check that the worksheet doesn't start or end with an apostrophe.
  if(sheetname[0] == '\'' || sheetname[sheetname.size() - 1] == '\'')
  {
    return false;
  }

  // Check if the worksheet name is already in use.
  if(is_worksheet_present(sheetname))
  {
    return false;
  }

  // Check if the chartsheet name is already in use.
  if(is_chartsheet_present(sheetname))
  {
    return false;
  }

  return true;
}

const format_t* workbook_t::insert_format(const format_t& format)
{
  format_t format_cp       = format;
  format_cp.get_xf_index_  = std::bind_front(&workbook_t::get_xf_index, this);
  format_cp.get_dxf_index_ = std::bind_front(&workbook_t::get_dxf_index, this);

  if(auto it = std::ranges::find_if(formats_, [&format_cp](const auto& fmt) { return fmt == format_cp; });
     it != std::end(formats_))
  {
    return &(*it);
  }

  formats_.push_back(format_cp);
  return &formats_.back();
}

format_builder_t workbook_t::format_builder()
{
  return format_builder_t{std::bind_front(&workbook_t::insert_format, this)};
}

const format_t* workbook_t::get_default_url_format() const
{
  return default_url_format_;
}

void workbook_t::unset_default_url_format()
{
  default_url_format_ = default_format_;
}

void workbook_t::add_vba_project(const std::filesystem::path& filename)
{
  assert(!filename.empty());

  // Check that the VBA file exists and can be opened.
  {
    const std::ifstream vba_stream{filename};
    if(!vba_stream)
    {
      throw xwpp_exception_t(std::format(
        "workbook_t::add_vba_project(): project file '{}' doesn't exist or cannot be opened.", filename.string()));
    }
  }

  vba_project_ = filename.string();
}

void workbook_t::add_signed_vba_project(const std::filesystem::path& vba_project,
                                        const std::filesystem::path& signature)
{
  assert(!vba_project.empty());
  assert(!signature.empty());

  add_vba_project(vba_project);

  // Check that the vbaProjectSignature file exists and can be opened.
  {
    const std::ifstream signature_file{signature};
    if(!signature_file)
    {
      throw xwpp_exception_t(
        std::format("workbook_t::add_signed_vba_project(): signature file {} doesn't exist or can't be opened.",
                    signature.string()));
    }
  }

  vba_project_signature_ = signature.string();
}

void workbook_t::set_vba_name(std::string_view name)
{
  assert(!name.empty());

  vba_codename_ = name;
}

void workbook_t::define_name(const std::string& name, const std::string& formula)
{
  store_defined_name(name, "", formula, std::numeric_limits<size_t>::max(), false);
}

void workbook_t::set_default_xf_indices()
{
  for(int32_t index{0}; auto& format: formats_)
  {
    // Skip the hyperlink format.
    if(index != 1)
    {
      get_xf_index(&format);
    }

    index++;
  }
}

std::string workbook_t::assemble_xml_file()
{
  // Prepare workbook and sub-objects for writing.
  prepare_workbook();

  std::string xml_data = xml_declaration();
  xml_data += write_workbook();
  xml_data += write_file_version();
  xml_data += write_file_sharing();
  xml_data += write_workbook_pr();
  xml_data += write_book_views();
  xml_data += write_sheets();
  xml_data += write_defined_names();
  xml_data += write_calc_pr();
  xml_data += xml_end_tag("workbook");

  return xml_data;
}

int32_t workbook_t::get_xf_index(const format_t* format)
{
  // Format already has an index number so return it.
  if(format->xf_index_ != format_t::PROPERTY_UNSET)
  {
    return format->xf_index_;
  }

  // NOLINTNEXTLINE(cppcoreguidelines-pro-type-const-cast)
  auto* format_mut      = const_cast<format_t*>(format);
  format_mut->xf_index_ = static_cast<int32_t>(used_xf_formats_.size());
  used_xf_formats_.push_back(format_mut);

  return format_mut->xf_index_;
}

int32_t workbook_t::get_dxf_index(const format_t* format)
{
  // Format already has an index number so return it.
  if(format->dxf_index_ != format_t::PROPERTY_UNSET)
  {
    return format->dxf_index_;
  }

  if(auto it = std::ranges::find_if(used_dxf_formats_, [=](const auto* fmt) { return *fmt == *format; });
     it != std::end(used_dxf_formats_))
  {
    return (*it)->dxf_index_;
  }

  // NOLINTNEXTLINE(cppcoreguidelines-pro-type-const-cast)
  auto* format_mut       = const_cast<format_t*>(format);
  format_mut->dxf_index_ = static_cast<int32_t>(used_dxf_formats_.size());
  used_dxf_formats_.push_back(format_mut);

  return format_mut->dxf_index_;
}

void workbook_t::prepare_fonts()
{
  std::vector<const format_t*> fonts;

  for(auto* format: used_xf_formats_)
  {
    if(auto it = std::ranges::find_if(
         fonts,
         [=](const auto* font) {
           return format->font_name_ == font->font_name_ && format->font_size_ == font->font_size_ &&
                  format->bold_ == font->bold_ && format->italic_ == font->italic_ &&
                  format->underline_ == font->underline_ && format->theme_ == font->theme_ &&
                  format->font_color_ == font->font_color_ && format->font_strikeout_ == font->font_strikeout_ &&
                  format->font_script_ == font->font_script_ && format->font_family_ == font->font_family_ &&
                  format->font_charset_ == font->font_charset_ && format->font_condense_ == font->font_condense_ &&
                  format->font_extend_ == font->font_extend_;
         });
       it != std::end(fonts))
    {
      // Font has already been used.
      format->font_index_ = (*it)->font_index_;
      format->has_font_   = false;
    }
    else
    {
      format->font_index_ = static_cast<int32_t>(fonts.size());
      format->has_font_   = true;
      fonts.push_back(format);
    }
  }

  // For DXF formats we only need to check if the properties have changed.
  for(auto* format: used_dxf_formats_)
  {
    // The only font properties that can change for a DXF format are:
    // color, bold, italic, underline and strikethrough.
    if(format->font_color_ || format->bold_ || format->italic_ || format->underline_ != format_underlines_t::NONE ||
       format->font_strikeout_)
    {
      format->has_dxf_font_ = true;
    }
  }

  font_count_ = static_cast<uint16_t>(fonts.size());
}

void workbook_t::prepare_num_formats()
{
  std::vector<const format_t*> num_formats;

  for(auto* format: used_xf_formats_)
  {
    // Format already has a number format index.
    if(format->num_format_index_ != 0)
    {
      continue;
    }

    // Check if there is a user defined number format string.
    if(!format->num_format_.empty())
    {
      if(auto it = std::ranges::find_if(
           num_formats, [=](const auto* num_format) { return format->num_format_ == num_format->num_format_; });
         it != std::end(num_formats))
      {
        // Format number has already been used.
        format->num_format_index_ = (*it)->num_format_index_;
      }
      else
      {
        format->num_format_index_ = static_cast<uint16_t>(num_formats.size()) + FIRST_CUSTOM_FORMAT;
        num_formats.push_back(format);
      }
    }
  }

  // Don't update num_format_count for DXF formats.
  num_format_count_ = static_cast<uint16_t>(num_formats.size());

  for(auto* format: used_dxf_formats_)
  {
    // Format already has a number format index.
    if(format->num_format_index_ != 0)
    {
      continue;
    }

    // Check if there is a user defined number format string.
    if(!format->num_format_.empty())
    {
      for(const auto* num_format: num_formats)
      {
        if(format->num_format_ == num_format->num_format_)
        {
          // Format number has already been used.
          format->num_format_index_ = num_format->num_format_index_;
        }
      }

      if(format->num_format_index_ == 0)
      {
        format->num_format_index_ = static_cast<uint16_t>(num_formats.size()) + FIRST_CUSTOM_FORMAT;
        num_formats.push_back(format);
      }
    }
  }
}

void workbook_t::prepare_borders()
{
  std::vector<const format_t*> borders;

  for(auto* format: used_xf_formats_)
  {
    if(auto it = std::ranges::find_if(borders,
                                      [=](const auto* border) {
                                        return format->bottom_ == border->bottom_ && format->left_ == border->left_ &&
                                               format->right_ == border->right_ && format->top_ == border->top_ &&
                                               format->diag_border_ == border->diag_border_ &&
                                               format->diag_type_ == border->diag_type_ &&
                                               format->bottom_color_ == border->bottom_color_ &&
                                               format->left_color_ == border->left_color_ &&
                                               format->right_color_ == border->right_color_ &&
                                               format->top_color_ == border->top_color_ &&
                                               format->diag_color_ == border->diag_color_;
                                      });
       it != std::end(borders))
    {
      // Font has already been used.
      format->border_index_ = (*it)->border_index_;
      format->has_border_   = false;
    }
    else
    {
      format->border_index_ = static_cast<int32_t>(borders.size());
      format->has_border_   = true;
      borders.push_back(format);
    }
  }

  // For DXF formats we only need to check if the properties have changed.
  for(auto* format: used_dxf_formats_)
  {
    if(format->left_ != format_borders_t::NONE || format->right_ != format_borders_t::NONE ||
       format->top_ != format_borders_t::NONE || format->bottom_ != format_borders_t::NONE)
    {
      format->has_dxf_border_ = true;
    }
  }

  border_count_ = static_cast<uint16_t>(borders.size());
}

void workbook_t::prepare_vml()
{
  uint32_t comment_id{0};
  uint32_t vml_drawing_id{0};
  uint32_t vml_data_id{1};
  uint32_t vml_header_id{0};
  uint32_t vml_shape_id{1024};
  uint32_t comment_count{0};

  for(auto& worksheet: worksheets_)
  {
    if(!worksheet.has_vml_ && !worksheet.has_header_vml())
    {
      continue;
    }

    if(worksheet.has_vml_)
    {
      has_vml_ = true;
      if(worksheet.has_comments_)
      {
        comment_count_++;
        comment_id++;
        has_comments_ = true;
      }

      vml_drawing_id++;

      comment_count = worksheet.prepare_vml_objects(vml_data_id, vml_shape_id, vml_drawing_id, comment_id);

      // Each VML should start with a shape id incremented by 1024.
      vml_data_id += 1 * ((1024 + comment_count) / 1024);
      vml_shape_id += 1024 * ((1024 + comment_count) / 1024);
    }

    if(worksheet.has_header_vml())
    {
      has_vml_ = true;
      vml_drawing_id++;
      vml_header_id++;
      worksheet.prepare_header_vml_objects(vml_header_id, vml_drawing_id);
    }
  }
}

// Process and store the defined names. The defined names are stored with
// the Workbook.xml but also with the App.xml if they refer to a sheet
// range like "Sheet1!:A1". The defined names are store in sorted
// order for consistency with Excel. The names need to be normalized before
// sorting.
void workbook_t::store_defined_name(std::string_view name, std::string_view app_name, std::string_view formula,
                                    size_t index, bool hidden)
{
  assert(!name.empty());
  assert(!formula.empty());
  assert(utf8_len(name) <= 128);
  assert(utf8_len(formula) <= 128);

  defined_name_t defined_name;

  // Set the worksheet index or -1 for a global defined name.
  defined_name.index  = index;
  defined_name.hidden = hidden;

  // Check for local defined names like like "Sheet1!name".
  size_t found_string = name.find('!');
  if(found_string == std::string::npos)
  {
    // The name is global. We just store the defined name string.
    defined_name.name = name;
  }
  else
  {
    // The name is worksheet local. We need to extract the sheet name
    // and map it to a sheet index.
    auto worksheet_name = std::string{name.substr(0, found_string)};
    const auto tmp_str  = name.substr(found_string + 1);

    assert(!tmp_str.empty());
    assert(!worksheet_name.empty());

    // Remove any worksheet quoting.
    if(worksheet_name.front() == '\'')
    {
      worksheet_name = worksheet_name.substr(1);
    }
    if(worksheet_name.back() == '\'')
    {
      worksheet_name.pop_back();
    }

    // Search for worksheet name to get the equivalent worksheet index.
    for(const auto& worksheet: worksheets_)
    {
      if(worksheet_name == worksheet.name_)
      {
        defined_name.index                = static_cast<int16_t>(worksheet.index_);
        defined_name.normalised_sheetname = worksheet_name;
      }
    }

    // If we didn't find the worksheet name we exit.
    assert(defined_name.index != std::numeric_limits<size_t>::max());

    defined_name.name = tmp_str;
  }

  // Print titles and repeat title pass in the name used for App.xml.
  if(!app_name.empty())
  {
    defined_name.app_name             = app_name;
    defined_name.normalised_sheetname = app_name;
  }
  else
  {
    defined_name.app_name = name;
  }

  // We need to normalize the defined names for sorting. This involves
  // removing any _xlnm namespace  and converting it to lowercase.
  found_string = defined_name.name.find("_xlnm.");
  if(found_string == std::string::npos)
  {
    defined_name.normalised_name = defined_name.name;
  }
  else
  {
    defined_name.normalised_name = defined_name.name.substr(found_string + 6);
  }

  std::ranges::transform(defined_name.normalised_name, std::begin(defined_name.normalised_name),
                         [](char c) { return std::tolower(c); });
  std::ranges::transform(defined_name.normalised_sheetname, std::begin(defined_name.normalised_sheetname),
                         [](char c) { return std::tolower(c); });

  // Strip leading "=" from the formula.
  if(formula[0] == '=')
  {
    defined_name.formula = formula.substr(1);
  }
  else
  {
    defined_name.formula = formula;
  }

  // We add the defined name to the list in sorted order.
  for(auto it = std::cbegin(defined_names_); it != std::cend(defined_names_); ++it)
  {
    if(defined_name.normalised_name == it->normalised_name &&
       defined_name.normalised_sheetname == it->normalised_sheetname)
    {
      // The entry already exists. We exit and don't overwrite.
      return;
    }
    else if(defined_name.normalised_name < it->normalised_name ||
            (defined_name.normalised_name == it->normalised_name &&
             defined_name.normalised_sheetname < it->normalised_sheetname))
    {
      // New defined name is inserted in sorted order before other entries.
      defined_names_.insert(it, defined_name);
      return;
    }
  }

  // Insert at the end otherwise.
  defined_names_.push_back(defined_name);
}

void workbook_t::prepare_defined_names()
{
  for(auto& worksheet: worksheets_)
  {
    // Check for autofilter settings and store them.
    if(worksheet.autofilter_.in_use)
    {
      std::string area = rowcol_to_range_abs(worksheet.autofilter_.first_row, worksheet.autofilter_.first_col,
                                             worksheet.autofilter_.last_row, worksheet.autofilter_.last_col);

      // Autofilters are the only defined name to set the hidden flag.
      store_defined_name("_xlnm._FilterDatabase", std::format("{}!_FilterDatabase", worksheet.quoted_name_),
                         std::format("{}!{}", worksheet.quoted_name_, area), worksheet.index_, true);
    }

    // Check for Print Area settings and store them.
    if(worksheet.print_area_.in_use)
    {
      std::string area;

      // Check for print area that is the max row range.
      if(worksheet.print_area_.first_row == 0 && worksheet.print_area_.last_row == worksheet_t::ROW_MAX - 1)
      {
        const std::string first_col = col_to_name(worksheet.print_area_.first_col, false);
        const std::string last_col  = col_to_name(worksheet.print_area_.last_col, false);
        area                        = std::format("${}:${}", first_col, last_col);
      }
      // Check for print area that is the max column range.
      else if(worksheet.print_area_.first_col == 0 &&
              std::cmp_equal(worksheet.print_area_.last_col, worksheet_t::COL_MAX - 1))
      {
        area = std::format("${}:${}", worksheet.print_area_.first_row + 1, worksheet.print_area_.last_row + 1);
      }
      else
      {
        area = rowcol_to_range_abs(worksheet.print_area_.first_row, worksheet.print_area_.first_col,
                                   worksheet.print_area_.last_row, worksheet.print_area_.last_col);
      }

      const std::string app_name = std::format("{}!Print_Area", worksheet.quoted_name_);
      const std::string range    = std::format("{}!{}", worksheet.quoted_name_, area);
      store_defined_name("_xlnm.Print_Area", app_name, range, static_cast<int16_t>(worksheet.index_), false);
    }

    // Check for repeat rows/cols. aka, Print Titles and store them.
    if(worksheet.repeat_rows_.in_use || worksheet.repeat_cols_.in_use)
    {
      if(worksheet.repeat_rows_.in_use && worksheet.repeat_cols_.in_use)
      {
        const std::string app_name  = std::format("{}!Print_Titles", worksheet.quoted_name_);
        const std::string first_col = col_to_name(worksheet.repeat_cols_.first_col, false);
        const std::string last_col  = col_to_name(worksheet.repeat_cols_.last_col, false);
        const std::string range =
          std::format("{}!${}:${},{}!${}:${}", worksheet.quoted_name_, first_col, last_col, worksheet.quoted_name_,
                      worksheet.repeat_rows_.first_row + 1, worksheet.repeat_rows_.last_row + 1);
        store_defined_name("_xlnm.Print_Titles", app_name, range, worksheet.index_, false);
      }
      else if(worksheet.repeat_rows_.in_use)
      {
        const std::string app_name = std::format("{}!Print_Titles", worksheet.quoted_name_);
        const std::string range =
          std::format("{}!${}:${}", worksheet.quoted_name_, worksheet.repeat_rows_.first_row + 1,
                      worksheet.repeat_rows_.last_row + 1);
        store_defined_name("_xlnm.Print_Titles", app_name, range, worksheet.index_, false);
      }
      else if(worksheet.repeat_cols_.in_use)
      {
        const std::string app_name  = std::format("{}!Print_Titles", worksheet.quoted_name_);
        const std::string first_col = col_to_name(worksheet.repeat_cols_.first_col, false);
        const std::string last_col  = col_to_name(worksheet.repeat_cols_.last_col, false);
        const std::string range     = std::format("{}!${}:${}", worksheet.quoted_name_, first_col, last_col);
        store_defined_name("_xlnm.Print_Titles", app_name, range, worksheet.index_, false);
      }
    }
  }
}

void workbook_t::store_image_type(image_types_t image_type)
{
  if(image_type == image_types_t::PNG)
  {
    has_png_ = true;
  }

  if(image_type == image_types_t::JPEG)
  {
    has_jpeg_ = true;
  }

  if(image_type == image_types_t::BMP)
  {
    has_bmp_ = true;
  }

  if(image_type == image_types_t::GIF)
  {
    has_gif_ = true;
  }
}

void workbook_t::prepare_drawings()
{
  uint32_t chart_ref_id{0};
  uint32_t image_ref_id{0};
  uint32_t drawing_id{0};

  for(auto* sheet: sheets_)
  {
    if(sheet->image_props_.empty() && !sheet->has_embedded_image() && sheet->chart_data_.empty() &&
       !sheet->has_header_vml() && !sheet->has_background_image())
    {
      continue;
    }

    drawing_id++;

    // Prepare embedded worksheet images.
    if(sheet->has_embedded_image())
    {
      for(auto& object_props: sheet->get_embedded_image_properties())
      {
        store_image_type(object_props.image_type);

        // Check for images with alt-text.
        if(!object_props.description.empty())
        {
          has_embedded_image_descriptions_ = true;
        }

        // Check for duplicate images and only store the first instance.
        uint32_t ref_id{0};
        if(const auto it = embedded_image_md5_.find(object_props.md5); it != std::end(embedded_image_md5_))
        {
          ref_id                    = it->second;
          object_props.is_duplicate = true;
        }
        else
        {
          image_ref_id++;
          ref_id = image_ref_id;
          num_embedded_images_++;
          embedded_image_md5_[object_props.md5] = ref_id;
        }

        sheet->set_error_cell(object_props, ref_id);
      }
    }

    // Prepare background images.
    if(sheet->has_background_image())
    {
      auto object_props = sheet->get_background_image();
      store_image_type(object_props.image_type);

      uint32_t ref_id{0};
      if(const auto it = background_md5_.find(object_props.md5); it != std::end(background_md5_))
      {
        ref_id                    = it->second;
        object_props.is_duplicate = true;
      }
      else
      {
        image_ref_id++;
        ref_id                            = image_ref_id;
        background_md5_[object_props.md5] = ref_id;
      }

      sheet->prepare_background(ref_id, object_props);
    }

    // Prepare worksheet images.
    for(auto& object_props: sheet->image_props_)
    {
      // Ignore background image added above.
      if(object_props.is_background)
      {
        continue;
      }

      store_image_type(object_props.image_type);

      // Check for duplicate images and only store the first instance.
      uint32_t ref_id{0};
      if(const auto it = image_md5_.find(object_props.md5); it != std::end(image_md5_))
      {
        ref_id                    = it->second;
        object_props.is_duplicate = true;
      }
      else
      {
        image_ref_id++;
        ref_id                       = image_ref_id;
        image_md5_[object_props.md5] = ref_id;
      }

      sheet->prepare_image(ref_id, drawing_id, object_props);
    }

    // Prepare worksheet charts.
    for(auto& object_props: sheet->chart_data_)
    {
      chart_ref_id++;
      sheet->prepare_chart(chart_ref_id, drawing_id, object_props);
      if(object_props.chart.has_value())
      {
        ordered_charts_.push_back(std::addressof(object_props.chart.value()));
      }
    }

    // Prepare worksheet header/footer images.
    for(auto& object_props: sheet->header_footer_objs_)
    {
      if(object_props)
      {
        store_image_type(object_props->image_type);

        // Check for duplicate images and only store the first instance.
        uint32_t ref_id{0};
        if(const auto it = header_image_md5_.find(object_props->md5); it != std::end(header_image_md5_))
        {
          ref_id                     = it->second;
          object_props->is_duplicate = true;
        }
        else
        {
          image_ref_id++;
          ref_id                               = image_ref_id;
          header_image_md5_[object_props->md5] = ref_id;
        }

        sheet->prepare_header_image(ref_id, *object_props);
      }
    }
  }

  drawing_count_ = static_cast<uint16_t>(drawing_id);
}

// Convert a chart range such as Sheet1!$A$1:$A$5 to a sheet name and row-col
// dimensions, or vice-versa. This gives us the dimensions to read data back
// from the worksheet.
void workbook_t::populate_range_dimensions(series_range_t& range) const
{
  // If neither the range formula or sheetname is defined then this probably
  // isn't a valid range.
  if(range.formula.empty() && range.sheetname.empty())
  {
    range.ignore_cache = true;
    return;
  }

  // If the sheetname is already defined it was already set via
  // ranges.
  if(!range.sheetname.empty())
  {
    return;
  }

  // Ignore non-contiguous range like (Sheet1!$A$1:$A$2,Sheet1!$A$4:$A$5).
  if(range.formula[0] == '(')
  {
    range.ignore_cache = true;
    return;
  }

  // Create a copy of the formula to modify and parse into parts.
  const std::string formula = range.formula;

  // Check for valid formula. Note, This needs stronger validation.
  const size_t found_string = formula.find('!');
  if(found_string == std::string::npos)
  {
    range.ignore_cache = true;
    return;
  }
  else
  {
    // Split the formulas into sheetname and row-col data.
    std::string sheetname     = formula.substr(0, found_string);
    const std::string tmp_str = formula.substr(found_string + 1);

    if(tmp_str.empty() || sheetname.empty())
    {
      range.ignore_cache = true;
      return;
    }

    // Remove any worksheet quoting.
    if(sheetname.front() == '\'')
    {
      sheetname = sheetname.substr(1);
    }
    if(sheetname.back() == '\'')
    {
      sheetname.pop_back();
    }

    // Check that the sheetname exists.
    assert(is_worksheet_present(sheetname));

    range.sheetname = sheetname;

    const auto [first_row, first_col, last_row, last_col] = range_from_name(tmp_str);
    range.first_row                                       = first_row;
    range.first_col                                       = first_col;
    range.last_row                                        = last_row;
    range.last_col                                        = last_col;
  }
}

// Populate the data cache of a chart data series by reading the data from the
// relevant worksheet and adding it to the cached in the range object as a
// list of points.
//
// Note, the data cache isn't strictly required by Excel but it helps if the
// chart is embedded in another application such as PowerPoint and it also
// helps with comparison testing.
void workbook_t::populate_range_data_cache(series_range_t& range) const
{
  // If ignore_cache is set then don't try to populate the cache. This flag
  // may be set manually, for testing, or due to a case where the cache can't be calculated.
  if(range.ignore_cache)
  {
    return;
  }

  // Currently we only handle 2D ranges so ensure either the rows or cols are the same.
  if(range.first_row != range.last_row && range.first_col != range.last_col)
  {
    range.ignore_cache = true;
    return;
  }

  // Iterate through the worksheet data and populate the range cache.
  assert(is_worksheet_present(range.sheetname));

  uint16_t num_data_points{0};
  const worksheet_t& worksheet = get_worksheet_by_name(range.sheetname);

  for(row_num_t row_num = range.first_row; row_num <= range.last_row; row_num++)
  {
    const row_t* row_obj = worksheet.find_row(row_num);
    for(col_num_t col_num = range.first_col; col_num <= range.last_col; col_num++)
    {
      series_data_point_t data_point;
      if(const cell_t* cell_obj = worksheet.find_cell_in_row(row_obj, col_num); cell_obj)
      {
        if(cell_obj->type == cell_types_t::NUMBER_CELL)
        {
          data_point.number = std::get<double>(cell_obj->data);
        }

        if(cell_obj->type == cell_types_t::STRING_CELL)
        {
          data_point.str         = cell_obj->sst_string;
          data_point.is_string   = true;
          range.has_string_cache = true;
        }
      }
      else
      {
        data_point.no_data = true;
      }

      range.data_cache.push_back(data_point);
      num_data_points++;
    }
  }
  range.num_data_points = num_data_points;
}

void workbook_t::populate_range(series_range_t& range) const
{
  populate_range_dimensions(range);
  populate_range_data_cache(range);
}

void workbook_t::add_chart_cache_data() const
{
  for(auto* chart: ordered_charts_)
  {
    populate_range(chart->title_.range);
    populate_range(chart->x_axis_.title_.range);
    populate_range(chart->y_axis_.title_.range);

    for(auto& series: chart->series_list_)
    {
      populate_range(series.categories_);
      populate_range(series.values_);
      populate_range(series.title_.range);
      for(auto& data_label: series.data_labels_)
      {
        if(data_label.range)
        {
          populate_range(*data_label.range);
        }
      }
    }
  }
}

void workbook_t::prepare_tables()
{
  for(uint32_t table_id{0}; auto& worksheet: worksheets_)
  {
    if(!worksheet.table_objs_.empty())
    {
      worksheet.prepare_tables(table_id + 1);
      table_id += static_cast<uint32_t>(worksheet.table_objs_.size());
    }
  }
}

void workbook_t::prepare_fills()
{
  std::vector<const format_t*> fills;

  // Add the default fills.
  // NOLINTNEXTLINE(modernize-avoid-bind)
  format_t default_fill_1(std::bind_front(&workbook_t::get_xf_index, this),
                          std::bind_front(&workbook_t::get_dxf_index, this));
  default_fill_1.fg_color_   = color_t{};
  default_fill_1.bg_color_   = color_t{};
  default_fill_1.pattern_    = format_patterns_t::NONE;
  default_fill_1.fill_index_ = 0;
  fills.push_back(&default_fill_1);
  // NOLINTNEXTLINE(modernize-avoid-bind)
  format_t default_fill_2(std::bind_front(&workbook_t::get_xf_index, this),
                          std::bind_front(&workbook_t::get_dxf_index, this));
  default_fill_2.fg_color_   = color_t{};
  default_fill_2.bg_color_   = color_t{};
  default_fill_2.pattern_    = format_patterns_t::GRAY_125;
  default_fill_2.fill_index_ = 1;
  fills.push_back(&default_fill_2);

  // For DXF formats we only need to check if the properties have changed.
  for(auto* format: used_dxf_formats_)
  {
    if(format->pattern_ != format_patterns_t::NONE || format->bg_color_ || format->fg_color_)
    {
      format->has_dxf_fill_ = true;
      format->dxf_bg_color_ = format->bg_color_;
      format->dxf_fg_color_ = format->fg_color_;
    }
  }

  for(auto* format: used_xf_formats_)
  {
    // The following logical statements jointly take care of special
    // cases in relation to cell colors and patterns:
    // 1. For a solid fill (pattern == 1) Excel reverses the role of
    //    foreground and background colors, and
    // 2. If the user specifies a foreground or background color
    //    without a pattern they probably wanted a solid fill, so
    //    we fill in the defaults.
    if(format->pattern_ == format_patterns_t::SOLID && format->bg_color_ && format->fg_color_)
    {
      std::swap(format->bg_color_, format->fg_color_);
    }
    else if((format->pattern_ == format_patterns_t::SOLID || format->pattern_ == format_patterns_t::NONE) &&
            format->bg_color_ && !format->fg_color_)
    {
      std::swap(format->bg_color_, format->fg_color_);
      format->pattern_ = format_patterns_t::SOLID;
    }
    else if((format->pattern_ == format_patterns_t::SOLID || format->pattern_ == format_patterns_t::NONE) &&
            !format->bg_color_ && format->fg_color_)
    {
      format->pattern_ = format_patterns_t::SOLID;
    }

    if(auto it = std::ranges::find_if(fills,
                                      [=](const auto* fill) {
                                        return format->bg_color_ == fill->bg_color_ &&
                                               format->fg_color_ == fill->fg_color_ &&
                                               format->pattern_ == fill->pattern_;
                                      });
       it != std::end(fills))
    {
      // Fill has already been used.
      format->fill_index_ = (*it)->fill_index_;
      format->has_fill_   = false;
    }
    else
    {
      format->fill_index_ = static_cast<int32_t>(fills.size());
      format->has_fill_   = true;
      fills.push_back(format);
    }
  }

  fill_count_ = static_cast<uint16_t>(fills.size());
}

void workbook_t::prepare_workbook()
{
  prepare_fonts();
  prepare_num_formats();
  prepare_borders();
  prepare_fills();
}

std::string workbook_t::write_file_version() const
{
  attributes_t attributes{std::make_pair("appName"s, "xl"), std::make_pair("lastEdited"s, "4"),
                          std::make_pair("lowestEdited"s, "4"), std::make_pair("rupBuild"s, "4505")};

  if(!vba_project_.empty())
  {
    attributes.add_attribute("codeName", "{37E998C4-C9E5-D4B9-71C8-EB1FF731991C}");
  }

  return xml_empty_tag("fileVersion", attributes);
}

std::string workbook_t::write_file_sharing() const
{
  if(read_only_ == 0)
  {
    return "";
  }

  return xml_empty_tag("fileSharing", attributes_t{"readOnlyRecommended", "1"});
}

std::string workbook_t::write_workbook_pr() const
{
  attributes_t attributes;

  if(!vba_codename_.empty())
  {
    attributes.add_attribute("codeName", vba_codename_);
  }

  if(use_1904_epoch_)
  {
    attributes.add_attribute("date1904", "1");
  }

  attributes.add_attribute("defaultThemeVersion", "124226");

  return xml_empty_tag("workbookPr", attributes);
}

std::string workbook_t::write_workbook_view() const
{
  attributes_t attributes{std::make_pair("xWindow"s, "240"), std::make_pair("yWindow"s, "15"),
                          std::make_pair("windowWidth"s, window_width_),
                          std::make_pair("windowHeight"s, window_height_)};

  if(first_sheet_ != 0)
  {
    attributes.add_attribute("firstSheet", first_sheet_);
  }

  if(active_sheet_ != 0)
  {
    attributes.add_attribute("activeTab", active_sheet_);
  }

  return xml_empty_tag("workbookView", attributes);
}

std::string workbook_t::write_book_views() const
{
  std::string xml_data = xml_start_tag("bookViews");
  xml_data += write_workbook_view();
  xml_data += xml_end_tag("bookViews");

  return xml_data;
}

std::string workbook_t::write_sheets() const
{
  std::string xml_data = xml_start_tag("sheets");
  for(const auto* sheet: sheets_)
  {
    xml_data += write_sheet(sheet->get_sheet_name(), sheet->get_sheet_index() + 1, sheet->is_hidden());
  }
  xml_data += xml_end_tag("sheets");

  return xml_data;
}

std::string workbook_t::write_defined_name(const defined_name_t& defined_name)
{
  attributes_t attributes{"name", defined_name.name};

  if(defined_name.index != std::numeric_limits<size_t>::max())
  {
    attributes.add_attribute("localSheetId", defined_name.index);
  }

  if(defined_name.hidden)
  {
    attributes.add_attribute("hidden", "1");
  }

  return xml_data_element("definedName", defined_name.formula, attributes);
}

std::string workbook_t::write_defined_names() const
{
  if(defined_names_.empty())
  {
    return "";
  }

  std::string xml_data = xml_start_tag("definedNames");
  for(const auto& defined_name: defined_names_)
  {
    xml_data += write_defined_name(defined_name);
  }
  xml_data += xml_end_tag("definedNames");

  return xml_data;
}

size_t workbook_t::get_drawing_count() const
{
  return static_cast<size_t>(
    std::ranges::count_if(sheets_, [](const sheet_t* sheet) { return sheet->drawing_.has_value(); }));
}

size_t workbook_t::get_table_count() const
{
  return std::accumulate(std::begin(sheets_), std::end(sheets_), size_t{0},
                         [](size_t count, const sheet_t* sheet) { return count + sheet->get_table_count(); });
}

std::string workbook_t::write_content_types_file() const
{
  content_types_t content_types;
  uint32_t worksheet_index{1};
  uint32_t chartsheet_index{1};
  const size_t drawing_count = get_drawing_count();
  const size_t table_count   = get_table_count();

  if(has_png_)
  {
    content_types.add_default("png", "image/png");
  }

  if(has_jpeg_)
  {
    content_types.add_default("jpeg", "image/jpeg");
  }

  if(has_bmp_)
  {
    content_types.add_default("bmp", "image/bmp");
  }

  if(has_gif_)
  {
    content_types.add_default("gif", "image/gif");
  }

  if(!vba_project_.empty())
  {
    content_types.add_default("bin", "application/vnd.ms-office.vbaProject");
    content_types.add_override("/xl/workbook.xml", content_types_t::APP_MSEXCEL + "sheet.macroEnabled.main+xml");
  }
  else
  {
    content_types.add_override("/xl/workbook.xml", content_types_t::APP_DOCUMENT + "spreadsheetml.sheet.main+xml");
  }

  if(!vba_project_signature_.empty())
  {
    content_types.add_override("/xl/vbaProjectSignature.bin", "application/vnd.ms-office.vbaProjectSignature");
  }

  for(const auto* sheet: sheets_)
  {
    if(sheet->is_chartsheet())
    {
      content_types.add_chartsheet_name(std::format("/xl/chartsheets/sheet{}.xml", chartsheet_index));
      chartsheet_index++;
    }
    else
    {
      content_types.add_worksheet_name(std::format("/xl/worksheets/sheet{}.xml", worksheet_index));
      worksheet_index++;
    }
  }

  for(size_t index{1}; index <= ordered_charts_.size(); index++)
  {
    content_types.add_chart_name(std::format("/xl/charts/chart{}.xml", index));
  }

  for(size_t index{1}; index <= drawing_count; index++)
  {
    content_types.add_drawing_name(std::format("/xl/drawings/drawing{}.xml", index));
  }

  for(size_t index{1}; index <= table_count; index++)
  {
    content_types.add_table_name(std::format("/xl/tables/table{}.xml", index));
  }

  if(has_vml_)
  {
    content_types.add_vml_name();
  }

  for(size_t index{1}; index <= comment_count_; index++)
  {
    content_types.add_comment_name(std::format("/xl/comments{}.xml", index));
  }

  if(sst_.has_string())
  {
    content_types.add_shared_strings();
  }

  if(!custom_properties_.empty())
  {
    content_types.add_custom_properties();
  }

  if(has_metadata_)
  {
    content_types.add_metadata();
  }

  if(has_embedded_images_)
  {
    content_types.add_rich_value();
  }

  return content_types.assemble_xml_file();
}

std::string workbook_t::write_root_rels_file() const
{
  relationships_t relationships;
  relationships.add_document("/officeDocument", "xl/workbook.xml");
  relationships.add_package("/metadata/core-properties", "docProps/core.xml");
  relationships.add_document("/extended-properties", "docProps/app.xml");
  if(!custom_properties_.empty())
  {
    relationships.add_document("/custom-properties", "docProps/custom.xml");
  }

  return relationships.assemble_xml_file();
}

std::string workbook_t::write_workbook_rels_file() const
{
  relationships_t relationships;
  uint32_t worksheet_index{1};
  uint32_t chartsheet_index{1};

  for(const auto* sheet: sheets_)
  {
    if(sheet->is_chartsheet())
    {
      relationships.add_document("/chartsheet", std::format("chartsheets/sheet{}.xml", chartsheet_index));
      chartsheet_index++;
    }
    else
    {
      relationships.add_document("/worksheet", std::format("worksheets/sheet{}.xml", worksheet_index));
      worksheet_index++;
    }
  }

  relationships.add_document("/theme", "theme/theme1.xml");
  relationships.add_document("/styles", "styles.xml");

  if(sst_.has_string())
  {
    relationships.add_document("/sharedStrings", "sharedStrings.xml");
  }

  if(!vba_project_.empty())
  {
    relationships.add_ms_package("/vbaProject", "vbaProject.bin");
  }

  if(has_metadata_)
  {
    relationships.add_document("/sheetMetadata", "metadata.xml");
  }

  if(has_embedded_images_)
  {
    relationships.add_rich_value();
  }

  return relationships.assemble_xml_file();
}

std::string workbook_t::write_vml_drawing_rels_file(const worksheet_t& worksheet) const
{
  relationships_t relationships;

  for(const auto& [type, target, target_mode]: worksheet.vml_drawing_links_)
  {
    relationships.add_worksheet(type, target, target_mode);
  }

  return relationships.assemble_xml_file();
}

std::string workbook_t::write_worksheet_rels_file(const worksheet_t& worksheet) const
{
  relationships_t relationships;

  for(const auto& [type, target, target_mode]: worksheet.external_hyperlinks_)
  {
    relationships.add_worksheet(type, target, target_mode);
  }

  for(const auto& [type, target, target_mode]: worksheet.external_drawing_links_)
  {
    relationships.add_worksheet(type, target, target_mode);
  }

  if(worksheet.external_vml_comment_link_.has_value())
  {
    // NOLINTNEXTLINE(bugprone-unchecked-optional-access)
    const auto [type, target, target_mode] = worksheet.external_vml_comment_link_.value();
    relationships.add_worksheet(type, target, target_mode);
  }

  if(worksheet.external_vml_header_link_.has_value())
  {
    // NOLINTNEXTLINE(bugprone-unchecked-optional-access)
    const auto [type, target, target_mode] = worksheet.external_vml_header_link_.value();
    relationships.add_worksheet(type, target, target_mode);
  }

  if(worksheet.external_background_link_.has_value())
  {
    // NOLINTNEXTLINE(bugprone-unchecked-optional-access)
    const auto [type, target, target_mode] = worksheet.external_background_link_.value();
    relationships.add_worksheet(type, target, target_mode);
  }

  for(const auto& [type, target, target_mode]: worksheet.external_table_links_)
  {
    relationships.add_worksheet(type, target, target_mode);
  }

  if(worksheet.external_comment_link_.has_value())
  {
    // NOLINTNEXTLINE(bugprone-unchecked-optional-access)
    const auto [type, target, target_mode] = worksheet.external_comment_link_.value();
    relationships.add_worksheet(type, target, target_mode);
  }

  return relationships.assemble_xml_file();
}

std::string workbook_t::write_chartsheet_rels_file(const chartsheet_t& chartsheet) const
{
  relationships_t relationships;

  for(const auto& [type, target, target_mode]: chartsheet.external_drawing_links_)
  {
    relationships.add_worksheet(type, target, target_mode);
  }

  return relationships.assemble_xml_file();
}

std::string workbook_t::write_drawing_rels_file(const sheet_t* sheet) const
{
  relationships_t relationships;
  for(const auto& [type, target, target_mode]: sheet->drawing_links_)
  {
    relationships.add_worksheet(type, target, target_mode);
  }

  return relationships.assemble_xml_file();
}

std::string workbook_t::write_app_file() const
{
  app_t app;

  if(!worksheets_.empty())
  {
    app.add_heading_pair("Worksheets", std::to_string(worksheets_.size()));
  }

  if(!chartsheets_.empty())
  {
    app.add_heading_pair("Charts", std::to_string(chartsheets_.size()));
  }

  // Two passes to have the same order of Excel: first worksheet and then chartsheet
  for(const auto& worksheet: worksheets_)
  {
    app.add_part_name(worksheet.get_sheet_name());
  }

  for(const auto& chartsheet: chartsheets_)
  {
    app.add_part_name(chartsheet.get_sheet_name());
  }

  // Add the Named Ranges parts.
  uint32_t named_range_count{0};
  for(const auto& defined_name: defined_names_)
  {
    const bool has_range  = defined_name.formula.find('!') != std::string::npos;
    const bool autofilter = defined_name.app_name.find("_FilterDatabase") != std::string::npos;

    // Only store defined names with ranges (except for autofilters).
    if(has_range && !autofilter)
    {
      app.add_part_name(defined_name.app_name);
      named_range_count++;
    }
  }

  // Add the Named Range heading pairs.
  if(named_range_count != 0)
  {
    app.add_heading_pair("Named Ranges", std::to_string(named_range_count));
  }

  // Set the app/doc properties.
  app.set_properties(properties_);

  app.set_doc_security(read_only_);

  return app.assemble_xml_file();
}

}
