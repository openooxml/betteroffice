//! Cost of encoding a laid-out document into a display-list frame: the JSON
//! the editor receives after every keystroke.

use std::hint::black_box;

use criterion::{Criterion, criterion_group, criterion_main};
use docx_layout::build_display_list_json_str;

const INPUT: &str = include_str!("../tests/fixtures/multi-page-paragraph-overflow.input.json");

fn frame(c: &mut Criterion) {
    c.bench_function(
        "docx-layout/build_display_list_json_str overflow fixture",
        |b| {
            b.iter(|| build_display_list_json_str(black_box(INPUT)).expect("frame encodes"));
        },
    );
}

criterion_group!(benches, frame);
criterion_main!(benches);
