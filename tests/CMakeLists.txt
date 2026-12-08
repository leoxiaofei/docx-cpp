# Unit tests. doctest is header-only, so only the include directory is needed.
set(DOCX_TEST_SOURCES
  run_test.cpp
  paragraph_test.cpp
  table_test.cpp
  styles_test.cpp
  numbering_test.cpp
  package_parts_test.cpp
  drawing_test.cpp
  docx_test.cpp
  reader_test.cpp
  kitchen_sink_test.cpp)

add_executable(docx_tests ${DOCX_TEST_SOURCES})

# doctest is header-only; the include root must be third_party/doctest so that
# `#include <doctest/doctest.h>` resolves to third_party/doctest/doctest/doctest.h
target_include_directories(docx_tests PRIVATE
  "${PROJECT_SOURCE_DIR}/third_party/doctest"
  "${PROJECT_SOURCE_DIR}/third_party/doctest/doctest")

target_link_libraries(docx_tests PRIVATE docx)

if(MSVC)
  target_compile_options(docx_tests PRIVATE /W4 /permissive- /Zc:__cplusplus)
  target_compile_definitions(docx_tests PRIVATE _CRT_SECURE_NO_WARNINGS NOMINMAX)
else()
  target_compile_options(docx_tests PRIVATE -Wall -Wextra)
endif()

add_test(NAME docx_tests COMMAND docx_tests)

# The golden-file test writes its documents next to the binary; give it a home.
file(MAKE_DIRECTORY "${CMAKE_CURRENT_BINARY_DIR}/output")
