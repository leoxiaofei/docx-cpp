// Minimal example: write "Hello, world!" into a .docx file.
//
// Mirrors docx-rs `docx-core/examples/hello.rs`:
//   Docx::new()
//     .add_paragraph(Paragraph::new().add_run(Run::new().add_text("Hello, World!")))
//     .pack("hello.docx")

#include <iostream>

#include "docx/docx.h"

int main(int argc, char** argv) {
  const std::string path = argc > 1 ? argv[1] : "hello.docx";

  docx::Docx builder;
  builder.add_paragraph(docx::Paragraph().add_run(docx::Run().add_text("Hello, World!")));

  try {
    builder.pack(path);
  } catch (const std::exception& e) {
    std::cerr << "failed to write " << path << ": " << e.what() << "\n";
    return 1;
  }

  std::cout << "wrote " << path << "\n";
  return 0;
}
