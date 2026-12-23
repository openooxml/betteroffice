use betteroffice_docx::Document;

use crate::Result;

#[cfg(feature = "raster")]
mod render_around;

#[cfg(feature = "raster")]
pub use render_around::Anchor;

pub struct DocxAgentDocument {
    document: Document,
}

pub fn open_docx(bytes: &[u8]) -> Result<DocxAgentDocument> {
    Ok(attach_docx(Document::open(bytes)?))
}

pub fn attach_docx(document: Document) -> DocxAgentDocument {
    DocxAgentDocument { document }
}

impl DocxAgentDocument {
    pub fn document(&self) -> &Document {
        &self.document
    }

    pub fn document_mut(&mut self) -> &mut Document {
        &mut self.document
    }

    pub fn into_document(self) -> Document {
        self.document
    }
}
