use betteroffice_docx::Document;

use crate::Result;
use crate::checkpoint::Checkpoints;
use crate::handles::Handles;

mod anchor;
mod changes;
#[cfg(feature = "raster")]
mod check;
mod checkpoint;
mod comments;
mod dry_run;
mod edits;
#[cfg(feature = "raster")]
mod labels;
mod list;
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
pub use edits::*;
#[cfg(feature = "raster")]
pub use labels::*;
pub use list::*;
pub use proposals::*;
pub use reading::*;

pub struct DocxAgentDocument {
    checkpoints: Checkpoints<checkpoint::State>,
    document: Document,
    matches: Handles<edits::Found>,
    proposals: proposals::Store,
    reading: std::sync::Mutex<reading::Cache>,
    revisions: std::sync::Mutex<edits::Revisions>,
}

pub fn open_docx(bytes: &[u8]) -> Result<DocxAgentDocument> {
    Ok(attach_docx(Document::open(bytes)?))
}

pub fn attach_docx(document: Document) -> DocxAgentDocument {
    DocxAgentDocument {
        checkpoints: Default::default(),
        document,
        matches: Handles::of_one_document("match"),
        proposals: proposals::Store::default(),
        reading: Default::default(),
        revisions: Default::default(),
    }
}

impl DocxAgentDocument {
    pub fn document(&self) -> &Document {
        &self.document
    }

    pub fn document_mut(&mut self) -> &mut Document {
        self.reading = Default::default();
        let revisions = self.revisions.get_mut();
        revisions
            .unwrap_or_else(std::sync::PoisonError::into_inner)
            .forget_version();
        &mut self.document
    }

    pub fn into_document(self) -> Document {
        self.document
    }
}
