add_executable(hello hello.cpp)
target_link_libraries(hello PRIVATE docx)

add_executable(features features.cpp)
target_link_libraries(features PRIVATE docx)

add_executable(read_docx read_docx.cpp)
target_link_libraries(read_docx PRIVATE docx)
