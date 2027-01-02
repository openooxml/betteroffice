//! Shared DrawingML models and resolution.

#[doc(hidden)]
pub mod camera;
#[cfg(feature = "chart")]
pub mod chart;
mod color;
#[cfg(feature = "messages")]
#[doc(hidden)]
pub mod digits;
mod emit;
mod fmath;
mod geometry;
#[doc(hidden)]
pub mod json;
#[cfg(feature = "tiff")]
pub mod media;
#[doc(hidden)]
pub mod page_whole;
mod picture;
#[cfg(feature = "png")]
pub mod png_encode;
#[doc(hidden)]
pub mod scene;
mod shape;
mod style;
pub mod symbol_font;
mod table_grid;
mod table_style;
mod theme;
#[cfg(feature = "tape")]
#[doc(hidden)]
pub mod transcode;

pub use color::*;
pub use emit::*;
#[doc(hidden)]
pub use fmath::correctly_rounded_hypot;
pub use geometry::*;
pub use picture::*;
pub use shape::*;
pub use style::*;
pub use symbol_font::SymbolFont;
pub use table_grid::*;
pub use table_style::*;
pub use theme::*;
