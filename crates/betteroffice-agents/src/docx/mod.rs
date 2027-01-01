use betteroffice_docx::Document;

use crate::Result;
use crate::checkpoint::Checkpoints;

mod anchor;
mod changes;
#[cfg(feature = "raster")]
mod check;
mod checkpoint;
mod comments;
mod dry_run;
#[cfg(feature = "raster")]
mod labels;
#[cfg(feature = "raster")]
mod names;
mod proposals;
mod reading;
#[cfg(feature = "raster")]
mod render_around;
#[cfg(feature = "raster")]
mod render_change;

pub use anchor::Anchor;
pub use comments::CommentPlace;
pub use dry_run::DryRun;
#[cfg(feature = "raster")]
pub use labels::*;
pub use proposals::*;
pub use reading::*;

pub struct DocxAgentDocument {
    checkpoints: Checkpoints<checkpoint::State>,
    document: Document,
    proposals: proposals::Store,
    reading: std::sync::Mutex<reading::Cache>,
}

pub fn open_docx(bytes: &[u8]) -> Result<DocxAgentDocument> {
    Ok(attach_docx(Document::open(bytes)?))
}

pub fn attach_docx(document: Document) -> DocxAgentDocument {
    DocxAgentDocument {
        checkpoints: Default::default(),
        document,
        proposals: proposals::Store::default(),
        reading: Default::default(),
    }
}

impl DocxAgentDocument {
    pub fn document(&self) -> &Document {
        &self.document
    }

    pub fn document_mut(&mut self) -> &mut Document {
        self.reading = Default::default();
        &mut self.document
    }

    pub fn into_document(self) -> Document {
        self.document
    }
}
