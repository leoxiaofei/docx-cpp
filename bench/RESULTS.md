# Benchmark results

Measured on the machine below by running both harnesses alternately on an
otherwise idle machine, 200 iterations each, medians of three runs.

| | |
| --- | --- |
| CPU | Intel Core Ultra 7 265K |
| OS | Windows 11 (10.0.26100) |
| C++ | MSVC 19.51, `/O2`, C++14, static CRT |
| Rust | rustc 1.100.0, `--release`, thin LTO, `codegen-units=1` |
| Date | 2026-12-07 |

Workload (identical in both harnesses): a template of **200 paragraphs × 5 runs**
of `paragraph-{p} run-{r} lorem ipsum dolor sit amet`, the same one docx-rs uses
in `docx-core/benches/write_docx.rs`.

| benchmark | C++ (ms) | Rust (ms) | C++ / Rust |
| --- | ---: | ---: | ---: |
| `write_docx_construct` | 0.557 | 0.717 | **0.78×** |
| `write_docx_build` | 0.214 | 0.432 | **0.50×** |
| `write_docx_pack` | 0.405 | 0.351 | 1.15× |
| `write_docx_build_pack` | 0.687 | 0.824 | **0.83×** |

Ratios below 1.0 mean the C++ implementation is faster.

## Methodology notes

* Rust's `Docx::build(self)` **consumes** the builder and `XMLDocx::pack(self)`
  consumes the part set, so a repeated measurement needs a fresh input every
  iteration. Both harnesses therefore pre-build their inputs outside the timed
  region (what criterion's `iter_batched` does) and time the operation alone.
  An earlier version of the Rust harness cloned inside the timed region, which
  inflated its `build` number by roughly the cost of a `Docx` clone.
* Run both binaries alternately. Running one implementation while a compile or
  another process competes for the CPU shifts these numbers by 30% or more.
* Single-run variance on this machine is around ±15% for `construct`
  (0.55–0.75 ms); the medians above are stable across repeats.

## Reading the numbers

* **`build` is ~2× faster.** Serializing the whole document model is where the
  port wins: the XML writer appends into one reserved buffer and never allocates
  per element, integers are formatted by hand instead of through
  `std::to_string`, and the model is traversed with one virtual `build_to` per
  node.
* **`construct` is ~22% faster.** Two changes got it there:
  `Maybe<T>` now only constructs its value when set (like Rust's `Option`), and
  `DocumentChild` holds its paragraph by reference count instead of inline, so
  vector growth no longer moves more than a kilobyte per element.
* **`build` + `pack` is ~13% faster end to end**, which is the number that
  matters in practice.
* **`pack` is ~14% slower.** Both sides compress with a miniz derivative
  (Rust's `zip` → `flate2`/`miniz_oxide`, this port → miniz), but the Rust
  backend is somewhat quicker per byte. Choosing miniz's deflate level 4 rather
  than the level 6 the `zip` crate defaults to closed most of the gap: on a
  109 KiB document part level 4 produces an equal-or-smaller archive 19% faster.

No benchmark is worse than the Rust original by more than the pack step, and the
pipeline a user actually runs — construct, serialize, write — is faster.

## Reproducing

```powershell
# C++
cmake -S . -B build -DCMAKE_BUILD_TYPE=Release
cmake --build build --config Release --target docx_bench
build\bench\docx_bench.exe 200

# Rust reference
cd bench\rust
cargo run --release -- 200

# Or both at once (also rewrites this file):
pwsh tools/run_benchmarks.ps1 -Iterations 200
```
