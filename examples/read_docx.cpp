// Read an existing .docx, then write it back out (round trip).

#include <iostream>

#include "docx/docx.h"
#include "docx/reader.h"

int main(int argc, char** argv) {
  if (argc < 2) {
    std::cerr << "usage: read_docx <input.docx> [output.docx]\n";
    return 2;
  }
  const std::string input = argv[1];
  const std::string output = argc > 2 ? argv[2] : "";

  try {
    docx::Docx doc = docx::read_docx(input);
    std::cout << "paragraphs: " << doc.document_ref().child_count() << "\n";
    if (!output.empty()) {
      doc.pack(output);
      std::cout << "wrote " << output << "\n";
    }
  } catch (const std::exception& e) {
    std::cerr << "failed: " << e.what() << "\n";
    return 1;
  }
  return 0;
}
