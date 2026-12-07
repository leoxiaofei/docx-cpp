add_executable(docx_bench write_bench.cpp)
target_link_libraries(docx_bench PRIVATE docx)

if(MSVC)
  target_compile_options(docx_bench PRIVATE /W4 /permissive- /O2)
else()
  target_compile_options(docx_bench PRIVATE -O2 -Wall -Wextra)
endif()

# The Rust reference harness lives in bench/rust and is driven by
# tools/run_benchmarks.ps1; it is not part of the CMake build.
