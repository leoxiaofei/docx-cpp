// Reference benchmark for the Rust implementation, mirroring
// `docx-core/benches/write_docx.rs` so its numbers are directly comparable
// with the C++ harness in ../write_bench.cpp.
//
// Usage: cargo run --release [iterations]
// Output: one `name<TAB>ms_per_iteration` line per benchmark.

use std::hint::black_box;
use std::io::Cursor;
use std::time::Instant;

use docx_rs::*;

fn create_template(paragraph_count: usize, runs_per_paragraph: usize) -> Docx {
    let mut docx = Docx::new();
    for p in 0..paragraph_count {
        let mut paragraph = Paragraph::new();
        for r in 0..runs_per_paragraph {
            paragraph = paragraph.add_run(
                Run::new().add_text(format!("paragraph-{p} run-{r} lorem ipsum dolor sit amet")),
            );
        }
        docx = docx.add_paragraph(paragraph);
    }
    docx
}

fn median_ms(mut samples: Vec<f64>) -> f64 {
    samples.sort_by(|a, b| a.partial_cmp(b).unwrap());
    let mid = samples.len() / 2;
    if samples.len() % 2 == 0 {
        0.5 * (samples[mid - 1] + samples[mid])
    } else {
        samples[mid]
    }
}

fn measure<F: FnMut()>(mut f: F, iterations: usize) -> f64 {
    let mut samples = Vec::with_capacity(iterations);
    for _ in 0..iterations {
        let begin = Instant::now();
        f();
        samples.push(begin.elapsed().as_secs_f64() * 1000.0);
    }
    median_ms(samples)
}

fn main() {
    let iterations: usize = std::env::args()
        .nth(1)
        .and_then(|v| v.parse().ok())
        .unwrap_or(20)
        .max(1);

    let paragraph_count = 200usize;
    let runs_per_paragraph = 5usize;

    let construct = measure(
        || {
            black_box(create_template(paragraph_count, runs_per_paragraph));
        },
        iterations,
    );

    let template = create_template(paragraph_count, runs_per_paragraph);

    // `Docx::build(self)` consumes the builder and `XMLDocx::pack(self)`
    // consumes the part set, so both need an input per iteration. Pre-build the
    // inputs outside the timed region (what criterion's `iter_batched` does) so
    // each benchmark measures the operation itself and nothing else — the same
    // thing the C++ harness measures.
    let mut build_pool: Vec<Docx> = (0..iterations).map(|_| template.clone()).collect();

    let build = measure(
        || {
            let docx = build_pool.pop().expect("pre-cloned Docx");
            black_box(docx.build());
        },
        iterations,
    );

    let mut built_pool: Vec<XMLDocx> =
        (0..iterations).map(|_| template.clone().build()).collect();

    let pack = measure(
        || {
            let xml = built_pool.pop().expect("prebuilt XMLDocx");
            let mut cursor = Cursor::new(Vec::with_capacity(64 * 1024));
            xml.pack(&mut cursor).expect("pack");
            black_box(cursor.into_inner());
        },
        iterations,
    );

    let mut build_pack_pool: Vec<Docx> = (0..iterations).map(|_| template.clone()).collect();

    let build_pack = measure(
        || {
            let docx = build_pack_pool.pop().expect("pre-cloned Docx");
            let mut cursor = Cursor::new(Vec::with_capacity(64 * 1024));
            docx.build().pack(&mut cursor).expect("build+pack");
            black_box(cursor.into_inner());
        },
        iterations,
    );

    println!("iterations\t{}", iterations);
    println!("write_docx_construct\t{:.3}", construct);
    println!("write_docx_build\t{:.3}", build);
    println!("write_docx_pack\t{:.3}", pack);
    println!("write_docx_build_pack\t{:.3}", build_pack);
}
