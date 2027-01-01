use std::cell::Cell;
use std::fmt;

use crate::page::{Document, Font, FontId, ImageId};

mod content;
mod document;
mod gradient;
mod image;
mod navigation;
mod structure;
mod validate;

/// Resource limits for writing a PDF.
#[non_exhaustive]
#[derive(Debug, Clone, PartialEq, Default)]
pub struct WriteOptions {
    /// The optional maximum PDF output size in bytes.
    pub max_bytes: Option<u64>,
    /// The optional budget in bytes for the PDF output buffer so far, the current page's
    /// uncompressed streams (including nested groups), their compressed copies, image buffers,
    /// and metadata strings. The compressor's workspace is not counted.
    pub max_memory: Option<u64>,
}

impl WriteOptions {
    /// Sets the maximum PDF output size in bytes.
    pub fn max_bytes(mut self, n: u64) -> Self {
        self.max_bytes = Some(n);
        self
    }

    /// Sets the maximum writer memory use in bytes.
    pub fn max_memory(mut self, n: u64) -> Self {
        self.max_memory = Some(n);
        self
    }
}

/// Serializes a document to PDF.
pub fn write(doc: &Document, opts: &WriteOptions) -> Result<PdfOutput, PdfError> {
    let creation_date = validate::document(doc)?;
    document::serialize(doc, opts, creation_date)
}

fn canonical_number<T: From<u8> + PartialEq>(value: T) -> T {
    let zero = T::from(0);
    if value == zero { zero } else { value }
}

struct MemoryBudget {
    retained: Cell<u64>,
    limit: Option<u64>,
}

impl MemoryBudget {
    fn new(limit: Option<u64>) -> Self {
        Self {
            retained: Cell::new(0),
            limit,
        }
    }

    fn check(&self, additional: u64) -> Result<u64, PdfError> {
        let total = self.retained.get().saturating_add(additional);
        if let Some(limit) = self.limit
            && total > limit
        {
            return Err(PdfError::MemoryBudgetExceeded { limit });
        }
        Ok(total)
    }

    fn charge(&self, additional: u64) -> Result<(), PdfError> {
        self.retained.set(self.check(additional)?);
        Ok(())
    }

    fn release(&self, bytes: u64) {
        self.retained.set(self.retained.get() - bytes);
    }

    fn reserve(&self, bytes: u64) -> Result<MemoryReservation<'_>, PdfError> {
        self.charge(bytes)?;
        Ok(MemoryReservation {
            budget: self,
            bytes,
        })
    }

    fn remaining(&self) -> u64 {
        self.limit
            .map_or(u64::MAX, |limit| limit - self.retained.get())
    }

    fn exceeded(&self) -> PdfError {
        PdfError::MemoryBudgetExceeded {
            limit: self.limit.expect("the memory budget rejected a write"),
        }
    }
}

struct MemoryReservation<'a> {
    budget: &'a MemoryBudget,
    bytes: u64,
}

impl Drop for MemoryReservation<'_> {
    fn drop(&mut self) {
        self.budget.release(self.bytes);
    }
}

/// The bytes and warnings from a successful PDF write.
#[derive(Debug, Clone, PartialEq)]
pub struct PdfOutput {
    /// The encoded PDF bytes.
    pub bytes: Vec<u8>,
    /// Warnings produced while writing the document.
    pub warnings: Vec<Warning>,
}

/// A recoverable issue encountered while writing a PDF.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Warning {
    /// The affected page index, when the issue is page-specific.
    pub page: Option<u32>,
    /// The kind of issue encountered.
    pub kind: WarningKind,
}

/// A recoverable condition reported by the writer.
#[non_exhaustive]
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum WarningKind {
    /// The font collection index was ignored.
    FontCollectionIndexIgnored {
        /// The affected font.
        font: FontId,
    },
    /// The font's variation coordinates were ignored.
    FontVariationIgnored {
        /// The affected font.
        font: FontId,
    },
    /// Image decoding failed and a gray placeholder was drawn.
    ImageUndecodable {
        /// The affected image.
        image: ImageId,
    },
    /// A link used an unsupported URI scheme.
    LinkSchemeRejected,
    /// A referenced named destination was missing.
    DestinationMissing {
        /// The name of the missing destination.
        name: String,
    },
    /// A font was embedded in full.
    FontEmbeddedWhole {
        /// The affected font.
        font: FontId,
    },
    /// Vertical text could not be written.
    VerticalTextUnsupported,
    /// A drawing operation could not be written.
    OpUnsupported,
}

/// An error that prevents writing a PDF.
#[non_exhaustive]
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum PdfError {
    /// The PDF exceeded the configured output size limit.
    MaxBytesExceeded {
        /// The output size limit in bytes.
        limit: u64,
    },
    /// The writer exceeded the configured memory budget.
    MemoryBudgetExceeded {
        /// The memory budget in bytes.
        limit: u64,
    },
    /// The font's permissions prevent embedding its outlines.
    FontNotEmbeddable {
        /// The affected font.
        font: FontId,
    },
    /// The font data could not be read.
    MalformedFont {
        /// The affected font.
        font: FontId,
    },
    /// The document could not be written for the given reason.
    InvalidDocument(String),
}

impl fmt::Display for PdfError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::MaxBytesExceeded { limit } => {
                write!(f, "PDF exceeds the output limit of {limit} bytes")
            }
            Self::MemoryBudgetExceeded { limit } => {
                write!(f, "PDF writer exceeds the memory budget of {limit} bytes")
            }
            Self::FontNotEmbeddable { font } => write!(f, "font {} cannot be embedded", font.0),
            Self::MalformedFont { font } => write!(f, "font {} is malformed", font.0),
            Self::InvalidDocument(reason) => write!(f, "invalid document ({reason})"),
        }
    }
}

impl std::error::Error for PdfError {}

/// Reports how a font can be embedded before writing.
pub fn font_embedding(font: &Font) -> Result<Embedding, PdfError> {
    crate::font::embedding(font)
}

/// The permitted embedding mode for a font.
#[non_exhaustive]
#[derive(Debug, Clone, PartialEq)]
pub enum Embedding {
    /// The font may be embedded as a subset.
    Subset,
    /// The font may only be embedded in full.
    Full,
    /// The font may not be embedded.
    Forbidden,
}
