// Round-trip helper: read a .docx and write it back out unchanged.
//
// `tools/fixture_audit.py` drives this over the docx-rs fixture corpus to check
// that re-saving a document does not drop content. Keeping the helper a tiny
// CLI (rather than teaching the audit script the model) means the audit measures
// exactly the code path a user takes: read_docx(...).pack(...).
#include <cstdio>
#include <exception>
#include <string>

#include "docx/docx.h"
#include "docx/reader.h"

int main(int argc, char** argv) {
  if (argc != 3) {
    std::fprintf(stderr, "usage: docx_roundtrip <in.docx> <out.docx>\n");
    return 2;
  }

  try {
    docx::Docx document = docx::read_docx(std::string(argv[1]));
    document.pack(std::string(argv[2]));
  } catch (const std::exception& error) {
    std::fprintf(stderr, "%s: %s\n", argv[1], error.what());
    return 1;
  }
  return 0;
}
