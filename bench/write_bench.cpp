// Write-path benchmark, the same workload as docx-rs
// `docx-core/benches/write_docx.rs` so the two implementations are directly
// comparable:
//
//   template  = 200 paragraphs x 5 runs of "paragraph-{p} run-{r} lorem ipsum…"
//   construct = build that model in memory
//   build     = serialize every XML part
//   pack      = build + deflate into a .docx archive
//
// Results are printed as one `name<TAB>ms_per_iteration` line each, which is
// what tools/run_benchmarks.ps1 parses.

#include <algorithm>
#include <chrono>
#include <cstdio>
#include <string>
#include <vector>

#include "docx/docx.h"

namespace {

using Clock = std::chrono::steady_clock;

struct Result {
  std::string name;
  double ms;
};

double median_ms(std::vector<double> samples) {
  std::sort(samples.begin(), samples.end());
  const std::size_t mid = samples.size() / 2;
  if (samples.size() % 2 == 0) {
    return 0.5 * (samples[mid - 1] + samples[mid]);
  }
  return samples[mid];
}

template <class Fn>
double measure_ms(Fn fn, int iterations) {
  std::vector<double> samples;
  samples.reserve(static_cast<std::size_t>(iterations));
  for (int i = 0; i < iterations; ++i) {
    const Clock::time_point begin = Clock::now();
    fn();
    const Clock::time_point end = Clock::now();
    samples.push_back(std::chrono::duration<double, std::milli>(end - begin).count());
  }
  return median_ms(samples);
}

docx::Docx create_template(int paragraph_count, int runs_per_paragraph) {
  docx::Docx builder;
  for (int p = 0; p < paragraph_count; ++p) {
    docx::Paragraph paragraph;
    for (int r = 0; r < runs_per_paragraph; ++r) {
      // Built locally then moved, exactly like docx-rs consumes `Run`/`Paragraph`
      // by value. Using `add_run(Run&&)`/`add_paragraph(Paragraph&&)` keeps the
      // comparison apples-to-apples instead of benchmarking extra C++ copies.
      docx::Run run;
      run.add_text("paragraph-" + std::to_string(p) + " run-" + std::to_string(r) +
                   " lorem ipsum dolor sit amet");
      paragraph.add_run(std::move(run));
    }
    builder.add_paragraph(std::move(paragraph));
  }
  return builder;
}

}  // namespace

int main(int argc, char** argv) {
  int iterations = argc > 1 ? std::atoi(argv[1]) : 20;
  if (iterations < 1) {
    iterations = 1;
  }
  const int paragraph_count = 200;
  const int runs_per_paragraph = 5;

  std::vector<Result> results;

  results.push_back(Result{"write_docx_construct",
                           measure_ms(
                               [&]() {
                                 docx::Docx d = create_template(paragraph_count, runs_per_paragraph);
                                 (void)d;
                               },
                               iterations)});

  docx::Docx template_doc = create_template(paragraph_count, runs_per_paragraph);

  results.push_back(Result{"write_docx_build",
                           measure_ms(
                               [&]() {
                                 const docx::XMLDocx xml = template_doc.build();
                                 (void)xml;
                               },
                               iterations)});

  const docx::XMLDocx built = template_doc.build();

  results.push_back(Result{"write_docx_pack",
                           measure_ms(
                               [&]() {
                                 const std::string bytes = built.pack_to_string();
                                 (void)bytes;
                               },
                               iterations)});

  results.push_back(Result{"write_docx_build_pack",
                           measure_ms(
                               [&]() {
                                 const std::string bytes = template_doc.pack_to_string();
                                 (void)bytes;
                               },
                               iterations)});

  std::printf("iterations\t%d\n", iterations);
  for (std::size_t i = 0; i < results.size(); ++i) {
    std::printf("%s\t%.3f\n", results[i].name.c_str(), results[i].ms);
  }
  return 0;
}
