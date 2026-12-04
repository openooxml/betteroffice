//! Typed native facade for opening, editing, rendering, and saving PPTX files.

/// The font pack decoder shared by every engine.
pub use betteroffice_fonts as fonts;
#[cfg(feature = "fonts")]
pub use fonts::OpenOptions;
#[cfg(not(feature = "fonts"))]
pub use open_options::OpenOptions;

#[cfg(feature = "raster")]
mod around;
mod error;
#[cfg(feature = "raster")]
mod labels;
mod presentation;
#[cfg(feature = "raster")]
mod render;
mod types;

#[cfg(feature = "raster")]
pub use around::{Anchor, Margin, Rect, RenderAround, RenderedArea, SlideRect};
pub use error::Error;
#[cfg(feature = "raster")]
pub use labels::{Bounds, LabelLevel, LabelOptions, Region};
#[cfg(feature = "raster")]
pub use ooxml_raster::LabelStyle;
pub use pptx_edit::engine::{parse_pptx_json, parse_pptx_json_without_media};
pub use presentation::{
    Presentation, export_pptx_markdown, export_pptx_structured, render_pptx_markdown,
};
#[cfg(feature = "raster")]
pub use render::{
    Background, MAX_IMAGE_BYTES, MAX_IMAGE_PIXELS, MAX_SLIDE_DIM, MAX_SLIDE_PIXELS, PngTarget,
    RenderOptions, RenderedPng,
};
pub use types::*;

/// Largest collaboration update or state vector the engine will decode.
pub const MAX_COLLABORATION_BYTES: usize = pptx_edit::MAX_UPDATE_BYTES;
/// Largest collaboration client ID the engine accepts; 0 is rejected too.
pub const MAX_COLLABORATION_CLIENT_ID: u64 = pptx_edit::MAX_SAFE_CLIENT_ID;

pub type Result<T> = std::result::Result<T, Error>;

#[cfg(not(feature = "fonts"))]
mod open_options;
