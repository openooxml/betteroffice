#![deny(clippy::all)]

#[cfg(feature = "mimalloc")]
#[global_allocator]
static GLOBAL: mimalloc::MiMalloc = mimalloc::MiMalloc;

pub mod engine;
#[path = "../../python-common/src/host_font.rs"]
mod host_font;
