cmake_minimum_required(VERSION 3.16)

set(CMAKE_CXX_STANDARD 23)
set(CMAKE_CXX_EXTENSIONS OFF)
set(CMAKE_CXX_STANDARD_REQUIRED True)
set(CMAKE_WINDOWS_EXPORT_ALL_SYMBOLS ON)

project(PackageTest CXX)

find_package(xlsxwriterpp CONFIG REQUIRED)

add_executable(example src/example.cpp)
target_link_libraries(example xlsxwriterpp::xlsxwriterpp)
