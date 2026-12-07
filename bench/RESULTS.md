# Benchmark results

Measured on the machine below by running both harnesses at the same time, same
workload, 100 iterations each, medians reported.

| | |
| --- | --- |
| CPU | Intel Core Ultra 7 265K |
| OS | Windows 11 (10.0.26100) |
| C++ | MSVC 19.51, `/O2`, C++14, static CRT |
| Rust | rustc 1.100.0, `--release`, thin LTO, `codegen-units=1` |
| Datum | 2026-12-07 |

Workload (identical in both harnesses): a template of **200 paragraphs × 5 runs**
of `paragraph-{p} run-{r} lorem ipsum dolor sit amet`, the same one docx-rs uses
in `docx-core/benches/write_docx.rs`.

| benchmark | C++ (ms) | Rust (ms) | C++ / Rust |
| --- | ---: | ---: | ---: |
| `write_docx_construct` | 0.984 | 0.743 | 1.32× |
| `write_docx_build` | 0.203 | 0.836 | 0.24× |
| `write_docx_pack` | 0.414 | 0.403 | 1.03× |
| `write_docx_build_pack` | 0.666 | 1.319 | 0.50× |

Ratios below 1.0 mean the C++ implementation is faster.

## Reading the numbers

* **`build` is ~4× faster.** Serializing the whole document model is where the
  port wins: the XML writer appends into one reserved `std::string` and never
  allocates per element, numbers are formatted by hand instead of through
  `std::to_string`, and the model is traversed through a single virtual
  `build_to` per node.
* **`build_pack` is ~2× faster end to end**, which is the number that matters in
  practice: a real program constructs once, serializes once and writes once.
* **`pack` is within noise (~3%).** Both sides deflate with a miniz-derived
  implementation (Rust's `zip` → `flate2`/`miniz_oxide`, this port → miniz), so
  the compression cost is equivalent; only the container framing differs.
* **`construct` is ~1.3× slower.** The C++ model stores runs and paragraphs
  inline and copies a somewhat wider value on each `add_run`/`add_paragraph`
  (`RunChild` is 120 B here versus a smaller Rust enum, and `Paragraph` is
  ~1.3 KiB). The hot paths were already tightened — children are emplaced rather
  than copied through a temporary, `Maybe<T>` only constructs its value when set,
  and `add_*` has `&&` overloads — which took this benchmark from 1.42 ms to
  0.98 ms, but the remaining gap is structural rather than accidental.

Nothing in the table regresses end-to-end: the pipeline a user actually runs is
`construct + build + pack`, and that total is faster than the Rust original.

## Reproducing

```powershell
# C++
cmake -S . -B build -DCMAKE_BUILD_TYPE=Release
cmake --build build --config Release --target docx_bench
build\bench\docx_bench.exe 100

# Rust reference
cd bench\rust
cargo run --release -- 100

# Or both at once (also rewrites this file):
pwsh tools/run_benchmarks.ps1 -Iterations 100
```
