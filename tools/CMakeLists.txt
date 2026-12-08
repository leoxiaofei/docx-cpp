add_executable(docx_roundtrip docx_roundtrip.cpp)
target_link_libraries(docx_roundtrip PRIVATE docx)

if(MSVC)
  target_compile_options(docx_roundtrip PRIVATE /W4 /permissive- /Zc:__cplusplus)
else()
  target_compile_options(docx_roundtrip PRIVATE -Wall -Wextra)
endif()
