/*
 * packager - A Xlsxwriter++ library for creating Excel XLSX packager files.
 *
 * Copyright 2026, Grégory Lerbret
 *
 * Xlsxwriter++ is a C++ port of libxlsxwriter (https://libxlsxwriter.github.io/).
 */

#ifndef XWPP_PACKAGER_H
#define XWPP_PACKAGER_H

#include <filesystem>
#include <string_view>

// cppcheck-suppress-begin missingInclude
#ifdef USE_SYSTEM_MINIZIP
#ifdef __GNUC__
#pragma GCC system_header
#endif
#include "minizip/zip.h"
#else
#include "third_party/zip.h"
#endif
// cppcheck-suppress-end missingInclude

#include "workbook.h"

namespace xwpp
{

class packager_t
{
public:
  explicit packager_t(std::filesystem::path filename, bool use_zip64 = false);
  ~packager_t();

  packager_t(const packager_t&)            = delete;
  packager_t& operator=(const packager_t&) = delete;
  packager_t(packager_t&&)                 = delete;
  packager_t& operator=(packager_t&&)      = delete;

  void add_buffer_to_zip(std::string_view buffer, const std::string& filename);
  void add_buffer_to_zip(const std::vector<unsigned char>& buffer, const std::string& filename);

private:
  zipFile zipfile_{nullptr};
  zip_fileinfo zip_fileinfo_;
  std::filesystem::path filename_;
  bool use_zip64_{false};
};

}

#endif
