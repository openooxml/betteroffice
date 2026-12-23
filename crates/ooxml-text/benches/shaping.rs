//! Cost of shaping one Latin text run at 11pt through rustybuzz, both with the
//! shape cache warm (the repeated draw) and miss (a freshly edited run).

use std::hint::black_box;

use criterion::{Criterion, criterion_group, criterion_main};
use ooxml_text::{FontStore, shape};

const LIBERATION: &[u8] = include_bytes!("../tests/fonts/LiberationSans-Regular.ttf");
const TEXT: &str = "The quick brown fox jumps over the lazy dog; WAVE report FY2026 0123456789.";

fn shaping(c: &mut Criterion) {
    let mut store = FontStore::new();
    let font = store
        .register(LIBERATION.to_vec())
        .expect("fixture registers");
    c.bench_function("ooxml-text/shape 11pt latin run (warm cache)", |b| {
        b.iter(|| shape(black_box(&store), font, black_box(TEXT), 11.0, &[]).expect("shapes"));
    });
    let mut counter = 0u32;
    c.bench_function("ooxml-text/shape 11pt latin run (cold cache)", |b| {
        b.iter(|| {
            counter += 1;
            let text = format!("{TEXT} {counter}");
            shape(black_box(&store), font, black_box(&text), 11.0, &[]).expect("shapes")
        });
    });
}

criterion_group!(benches, shaping);
criterion_main!(benches);
