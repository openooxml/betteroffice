use std::collections::BTreeSet;

use ooxml_pdf::{Metadata, WarningKind, WriteOptions};

#[non_exhaustive]
#[derive(Debug, Clone, Default)]
pub struct PdfOptions {
    pages: Option<BTreeSet<u32>>,
    title: Option<String>,
    author: Option<String>,
    max_bytes: Option<u64>,
}

impl PdfOptions {
    /// Selects pages by zero-based index (as `PngTarget::page`); duplicates are collapsed and pages are exported in document order whatever the given order.
    /// An empty selection or an index at or past the page count makes `export_pdf` fail with `ExportFailureCode::InvalidOptions`. The default exports every page.
    pub fn pages(mut self, pages: impl IntoIterator<Item = u32>) -> Self {
        self.pages = Some(pages.into_iter().collect());
        self
    }

    pub fn title(mut self, title: impl Into<String>) -> Self {
        self.title = Some(title.into());
        self
    }

    pub fn author(mut self, author: impl Into<String>) -> Self {
        self.author = Some(author.into());
        self
    }

    pub fn max_bytes(mut self, max_bytes: u64) -> Self {
        self.max_bytes = Some(max_bytes);
        self
    }

    pub(super) fn validate_selection(&self) -> crate::Result<()> {
        if self.pages.as_ref().is_some_and(BTreeSet::is_empty) {
            return Err(crate::structured::ExportFailure {
                code: crate::structured::ExportFailureCode::InvalidOptions,
                target: None,
                message: "PDF page selection must contain at least one page".into(),
            }
            .into());
        }
        Ok(())
    }

    pub(super) fn selects(&self, index: usize) -> bool {
        self.pages
            .as_ref()
            .is_none_or(|pages| pages.contains(&(index as u32)))
    }

    pub(super) fn validate(&self, count: usize) -> crate::Result<()> {
        self.validate_selection()?;
        if let Some(page) = self.pages.as_ref().and_then(BTreeSet::last)
            && *page as usize >= count
        {
            return Err(crate::structured::ExportFailure {
                code: crate::structured::ExportFailureCode::InvalidOptions,
                target: None,
                message: format!("page {page} is out of range for {count} pages"),
            }
            .into());
        }
        Ok(())
    }

    pub(super) fn metadata(&self) -> Option<Metadata> {
        (self.title.is_some() || self.author.is_some()).then(|| Metadata {
            title: self.title.clone(),
            author: self.author.clone(),
            subject: None,
            keywords: None,
            creator: None,
            creation_date: None,
        })
    }

    pub(super) fn write_options(&self) -> WriteOptions {
        let options = WriteOptions::default().max_memory(super::budget::MAX_WRITER_MEMORY);
        match self.max_bytes {
            Some(limit) => options.max_bytes(limit),
            None => options,
        }
    }
}

#[non_exhaustive]
#[derive(Debug, Clone)]
pub struct PdfExport {
    pub bytes: Vec<u8>,
    pub warnings: Vec<PdfWarning>,
}

#[non_exhaustive]
#[derive(Debug, Clone, PartialEq)]
pub struct PdfWarning {
    pub page: Option<u32>,
    pub kind: PdfWarningKind,
}

#[non_exhaustive]
#[derive(Debug, Clone, PartialEq)]
pub enum PdfWarningKind {
    /// A text shadow was dropped.
    TextShadowDropped,
    /// A visual effect was dropped.
    EffectDropped,
    /// A picture was rasterized.
    PictureRasterized,
    /// Image decoding failed and a gray placeholder was drawn.
    ImageUndecodable,
    /// A font was substituted.
    FontSubstituted,
    /// The font collection index was ignored.
    FontCollectionIndexIgnored,
    /// The font's variation coordinates were ignored.
    FontVariationIgnored,
    /// A font was embedded in full.
    FontEmbeddedWhole,
    /// A link used an unsupported URI scheme.
    LinkSchemeRejected,
    /// A referenced named destination was missing.
    DestinationMissing { name: String },
    /// Vertical text could not be written.
    VerticalTextUnsupported,
    /// A drawing operation could not be written.
    OpUnsupported,
    /// Text of a run could not be mapped.
    TextUnmapped,
    /// Another recoverable issue was reported.
    Other,
}

impl PdfWarningKind {
    pub(super) fn from_writer(kind: WarningKind) -> Self {
        match kind {
            WarningKind::FontCollectionIndexIgnored { .. } => Self::FontCollectionIndexIgnored,
            WarningKind::FontVariationIgnored { .. } => Self::FontVariationIgnored,
            WarningKind::ImageUndecodable { .. } => Self::ImageUndecodable,
            WarningKind::LinkSchemeRejected => Self::LinkSchemeRejected,
            WarningKind::DestinationMissing { name } => Self::DestinationMissing { name },
            WarningKind::FontEmbeddedWhole { .. } => Self::FontEmbeddedWhole,
            WarningKind::VerticalTextUnsupported => Self::VerticalTextUnsupported,
            WarningKind::OpUnsupported => Self::OpUnsupported,
            _ => Self::Other,
        }
    }
}
