#![deny(clippy::all)]

use betteroffice_fonts as fonts;

#[cfg(feature = "mimalloc")]
#[global_allocator]
static GLOBAL: mimalloc::MiMalloc = mimalloc::MiMalloc;

pub mod engine;
#[path = "../../host_font.rs"]
mod host_font;
