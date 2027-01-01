#![no_main]

#[path = "../../crates/ooxml-text/tests/font_fuzz/mod.rs"]
mod font_fuzz;

use libfuzzer_sys::fuzz_target;

fuzz_target!(|data: &[u8]| {
    font_fuzz::run(data);
});
