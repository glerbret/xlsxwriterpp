/*
 * packager - A library for assembling xml files into an Excel XLSX file.
 *
 * A class for writing the Excel XLSX Packager file.
 *
 * From Wikipedia: The Open Packaging Conventions (OPC) is a
 * container-file technology initially created by Microsoft to store
 * a combination of XML and non-XML files that together form a single
 * entity such as an Open XML Paper Specification (OpenXPS)
 * document. http://en.wikipedia.org/wiki/Open_Packaging_Conventions.
 *
 * At its simplest an Excel XLSX file contains the following elements::
 *
 *      ____ [Content_Types].xml
 *     |
 *     |____ docProps
 *     | |____ app.xml
 *     | |____ core.xml
 *     |
 *     |____ xl
 *     | |____ workbook.xml
 *     | |____ worksheets
 *     | | |____ sheet1.xml
 *     | |
 *     | |____ styles.xml
 *     | |
 *     | |____ theme
 *     | | |____ theme1.xml
 *     | |
 *     | |_____rels
 *     |   |____ workbook.xml.rels
 *     |
 *     |_____rels
 *       |____ .rels
 *
 * The packager class coordinates the classes that represent the
 * elements of the package and writes them into the XLSX file.
 *
 * Copyright 2026, Grégory Lerbret
 *
 * Xlsxwriter++ is a C++ port of libxlsxwriter (https://libxlsxwriter.github.io/).
 */

#include "xwpp/packager.h"

#include "xwpp/exception.h"
#include "xwpp/xmlwriter.h"

#include <algorithm>
#include <format>
#include <fstream>
#include <numeric>
#include <string>

namespace xwpp
{

packager_t::packager_t(std::filesystem::path filename, bool use_zip64)
    // Initialize the zip_fileinfo struct to Jan 1 1980 like Excel.
    : zip_fileinfo_{
        .tmz_date =
            {
                .tm_sec = 0,
                .tm_min = 0,
                .tm_hour = 0,
                .tm_mday = 1,
                .tm_mon = 0,
                .tm_year = 1980,
            },
        .dosDate = 0,
        .internal_fa = 0,
        .external_fa = 0,

    }
    , filename_{std::move(filename)}
    , use_zip64_{use_zip64}
{
  zipfile_ = zipOpen(filename_.string().c_str(), 0);
}

packager_t::~packager_t()
{
  zipClose(zipfile_, nullptr);
}

void packager_t::add_buffer_to_zip(std::string_view buffer, const std::string& filename)
{
  if(zipOpenNewFileInZip4_64(zipfile_, filename.c_str(), &zip_fileinfo_, nullptr, 0, nullptr, 0, nullptr, Z_DEFLATED,
                             Z_DEFAULT_COMPRESSION, 0, -MAX_WBITS, DEF_MEM_LEVEL, Z_DEFAULT_STRATEGY, nullptr, 0, 0, 0,
                             static_cast<int>(use_zip64_)) != ZIP_OK)
  {
    throw xwpp_exception_t(std::format("packager_t::add_buffer_to_zip(): error adding '{}' to zipfile", filename));
  }

  if(zipWriteInFileInZip(zipfile_, buffer.data(), static_cast<unsigned int>(buffer.size())) < 0)
  {
    throw xwpp_exception_t(
      std::format("packager_t::add_buffer_to_zip(): error in writing member '{}' to zipfile", filename));
  }

  if(zipCloseFileInZip(zipfile_) != ZIP_OK)
  {
    throw xwpp_exception_t(
      std::format("packager_t::add_buffer_to_zip(): error in closing member '{}' to zipfile", filename));
  }
}

void packager_t::add_buffer_to_zip(const std::vector<unsigned char>& buffer, const std::string& filename)
{
  if(zipOpenNewFileInZip4_64(zipfile_, filename.c_str(), &zip_fileinfo_, nullptr, 0, nullptr, 0, nullptr, Z_DEFLATED,
                             Z_DEFAULT_COMPRESSION, 0, -MAX_WBITS, DEF_MEM_LEVEL, Z_DEFAULT_STRATEGY, nullptr, 0, 0, 0,
                             static_cast<int>(use_zip64_)) != ZIP_OK)
  {
    throw xwpp_exception_t(
      std::format("packager_t::add_buffer_to_zip(): error adding member '{}' to zipfile", filename));
  }

  if(zipWriteInFileInZip(zipfile_, buffer.data(), static_cast<unsigned int>(buffer.size())) < 0)
  {
    throw xwpp_exception_t(
      std::format("packager_t::add_buffer_to_zip(): error in writing member '{}' to zipfile", filename));
  }

  if(zipCloseFileInZip(zipfile_) != ZIP_OK)
  {
    throw xwpp_exception_t(
      std::format("packager_t::add_buffer_to_zip(): error in closing member '{}' to zipfile", filename));
  }
}

}
