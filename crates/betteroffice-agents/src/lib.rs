//! Agent-facing document tools, the Rust counterpart of `@betteroffice/agents`.
//! Not published yet: names and shapes may still change.

mod attribution;
#[cfg(feature = "raster")]
mod canvas;
#[cfg(feature = "raster")]
mod check;
mod checkpoint;
mod comments;
mod compare;
#[cfg(feature = "raster")]
mod crop;
pub mod docx;
mod dry_run;
mod error;
mod geometry;
mod handles;
#[cfg(feature = "raster")]
mod labels;
mod order;
pub mod pptx;
mod proposals;
mod reading;
#[cfg(feature = "raster")]
mod render;
#[cfg(feature = "raster")]
mod render_change;
mod schema;
mod verify;
pub mod xlsx;

#[cfg(feature = "raster")]
pub use check::*;
pub use checkpoint::*;
pub use comments::*;
pub use compare::*;
pub use docx::{DocxAgentDocument, attach_docx, open_docx};
pub use dry_run::*;
pub use error::{DocumentToolError, Result};
pub use geometry::{PageRect, Rect};
#[cfg(feature = "raster")]
pub use labels::*;
pub use pptx::{PptxAgentPresentation, attach_pptx, open_pptx};
pub use reading::*;
#[cfg(feature = "raster")]
pub use render::{Margin, RenderAround, RenderedArea};
#[cfg(feature = "raster")]
pub use render_change::*;
pub use schema::*;
pub use verify::*;
pub use xlsx::{XlsxAgentWorkbook, attach_xlsx, open_xlsx};
