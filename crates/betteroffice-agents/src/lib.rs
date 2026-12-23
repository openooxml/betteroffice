//! Agent-facing document tools, the Rust counterpart of `@betteroffice/agents`.
//! Not published yet: names and shapes may still change.

#[cfg(feature = "raster")]
mod crop;
pub mod docx;
mod error;
pub mod pptx;
mod proposals;
#[cfg(feature = "raster")]
mod render;
pub mod xlsx;

pub use docx::{DocxAgentDocument, attach_docx, open_docx};
pub use error::{DocumentToolError, Result};
pub use pptx::{PptxAgentPresentation, attach_pptx, open_pptx};
#[cfg(feature = "raster")]
pub use render::{Margin, PageRect, Rect, RenderAround, RenderedArea};
pub use xlsx::{XlsxAgentWorkbook, attach_xlsx, open_xlsx};
