mod adapter;
mod budget;
mod geometry;
mod navigation;
mod pictures;
mod shapes;
#[cfg(all(test, feature = "base-latin"))]
mod split_page_tests;
mod split_rows;
mod tags;
mod text;

#[cfg(test)]
mod tests;

use std::borrow::Cow;
use std::collections::HashMap;
use std::fmt;

use ooxml_pdf::WarningKind;
use ooxml_text::FontStore;

use crate::display_list::DisplayPage;
use crate::text_placement::FontChains;

use adapter::Resources;

pub(super) type Result<T> = std::result::Result<T, PdfAdapterError>;

#[doc(hidden)]
pub use adapter::AgreementRun;
#[doc(hidden)]
pub use budget::{
    MAX_DATA_URL_BYTES, MAX_IMAGE_BYTES, MAX_IMAGE_CACHE_BYTES, MAX_IMAGE_PIXELS, MAX_PAGE_GLYPHS,
    MAX_PAGE_IMAGE_BYTES, MAX_PAGE_IMAGE_PIXELS, MAX_PAGE_PIXELS, MAX_PAGE_SCRATCH_BYTES_PER_PIXEL,
    MAX_PAGE_SVG_WORK, MAX_WRITER_MEMORY, MIN_PAGE_SCRATCH_BYTES, PATH_SEGMENT_BYTES,
};
#[doc(hidden)]
pub use navigation::Navigation;
#[doc(hidden)]
#[cfg(any(test, feature = "test-support"))]
pub use split_rows::with_doubled_lines;

#[derive(Debug, Clone, PartialEq)]
pub enum PdfAdapterError {
    Render(String),
    ResourceLimit(String),
    Font(String),
}

impl fmt::Display for PdfAdapterError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Render(message) | Self::ResourceLimit(message) | Self::Font(message) => {
                formatter.write_str(message)
            }
        }
    }
}

impl std::error::Error for PdfAdapterError {}

#[non_exhaustive]
#[derive(Debug, Clone, PartialEq)]
pub struct PdfWarning {
    pub page: Option<u32>,
    pub kind: PdfWarningKind,
}

#[doc(hidden)]
pub fn warning(page: Option<u32>, kind: PdfWarningKind) -> PdfWarning {
    PdfWarning { page, kind }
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
    /// A picture has no alternative text; reported once for each picture.
    AltTextMissing,
    /// Another recoverable issue was reported.
    Other,
}

#[doc(hidden)]
pub const PDF_WARNING_KIND_NAMES: [&str; 15] = [
    "text_shadow_dropped",
    "effect_dropped",
    "picture_rasterized",
    "image_undecodable",
    "font_substituted",
    "font_collection_index_ignored",
    "font_variation_ignored",
    "font_embedded_whole",
    "link_scheme_rejected",
    "destination_missing",
    "vertical_text_unsupported",
    "op_unsupported",
    "text_unmapped",
    "alt_text_missing",
    "other",
];

#[doc(hidden)]
pub fn pdf_warning_kind_name(kind: &PdfWarningKind) -> &'static str {
    match kind {
        PdfWarningKind::TextShadowDropped => "text_shadow_dropped",
        PdfWarningKind::EffectDropped => "effect_dropped",
        PdfWarningKind::PictureRasterized => "picture_rasterized",
        PdfWarningKind::ImageUndecodable => "image_undecodable",
        PdfWarningKind::FontSubstituted => "font_substituted",
        PdfWarningKind::FontCollectionIndexIgnored => "font_collection_index_ignored",
        PdfWarningKind::FontVariationIgnored => "font_variation_ignored",
        PdfWarningKind::FontEmbeddedWhole => "font_embedded_whole",
        PdfWarningKind::LinkSchemeRejected => "link_scheme_rejected",
        PdfWarningKind::DestinationMissing { name: _ } => "destination_missing",
        PdfWarningKind::VerticalTextUnsupported => "vertical_text_unsupported",
        PdfWarningKind::OpUnsupported => "op_unsupported",
        PdfWarningKind::TextUnmapped => "text_unmapped",
        PdfWarningKind::AltTextMissing => "alt_text_missing",
        PdfWarningKind::Other => "other",
    }
}

impl PdfWarningKind {
    #[doc(hidden)]
    pub fn from_writer(kind: WarningKind) -> Self {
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

pub trait PictureRaster {
    fn begin_page(&mut self);
    fn is_placeholder_svg(&mut self, bytes: &[u8]) -> bool;
    fn is_vector(&mut self, bytes: &[u8]) -> bool;
    fn png_with_end<'a>(&mut self, bytes: &'a [u8]) -> Cow<'a, [u8]>;
    fn prepare_reduced_picture(
        &mut self,
        bytes: &[u8],
        width: u32,
        height: u32,
        max_pixels: u64,
        max_bytes: u64,
    ) -> Option<(u64, u64)>;
    fn decode_reduced_picture(
        &mut self,
        bytes: &[u8],
        max_pixels: u64,
    ) -> Option<ooxml_pdf::ImageSource>;
    fn prepare_raster_picture(
        &mut self,
        bytes: &[u8],
        fonts: &FontStore,
        pixels: u64,
        work: u64,
    ) -> Option<(u64, u64, u64)>;
    fn render_raster_picture(&mut self) -> Option<ooxml_pdf::ImageSource>;
}

pub struct PdfPainter<'a> {
    resources: Resources<'a>,
}

impl<'a> PdfPainter<'a> {
    pub fn new(
        lang: Option<String>,
        images: Option<&'a HashMap<String, Vec<u8>>>,
        raster: Option<&'a mut dyn PictureRaster>,
    ) -> Self {
        Self {
            resources: Resources::new(lang, images, raster),
        }
    }

    /// Leaves the structure of the document out.
    pub fn untagged(mut self) -> Self {
        self.resources.tree = None;
        self
    }

    pub fn paint_page(
        &mut self,
        page: &DisplayPage,
        index: u32,
        fonts: &FontStore,
        chains: &FontChains,
    ) -> Result<()> {
        let (painted, held) =
            match adapter::paint_held(page, index, fonts, chains, &mut self.resources) {
                Ok(painted) => painted,
                Err(error) => {
                    #[cfg(any(test, feature = "test-support"))]
                    {
                        self.resources.next_picture_spent = None;
                    }
                    return Err(error);
                }
            };
        self.resources.navigation.painted(index);
        self.resources.document.pages.push(painted);
        self.resources.hold(held);
        Ok(())
    }

    #[doc(hidden)]
    pub fn set_navigation(&mut self, navigation: Navigation) {
        self.resources.navigation = navigation;
    }

    pub fn finish(self) -> (ooxml_pdf::Document, Vec<PdfWarning>) {
        let mut resources = self.resources;
        resources.release();
        let links = resources
            .navigation
            .finish(&mut resources.document, &mut resources.warnings);
        resources.document.structure = resources.tree.map(|tree| tree.finish(&links));
        (resources.document, resources.warnings)
    }

    #[doc(hidden)]
    pub fn collect_agreement(&mut self) {
        self.resources.collect_agreement = true;
    }

    #[doc(hidden)]
    pub fn add_warning(&mut self, warning: PdfWarning) {
        self.resources.warnings.push(warning);
    }

    #[doc(hidden)]
    pub fn agreement(&self) -> &[Vec<AgreementRun>] {
        &self.resources.agreement
    }

    #[doc(hidden)]
    pub fn text_counts(&self) -> &[[usize; 4]] {
        &self.resources.text_counts
    }

    #[doc(hidden)]
    pub fn unmapped_runs(&self) -> usize {
        self.resources.unmapped_runs
    }

    #[doc(hidden)]
    pub fn unmapped_pages(&self) -> usize {
        self.resources.unmapped_pages.len()
    }

    #[cfg(any(test, feature = "test-support"))]
    #[doc(hidden)]
    pub fn set_next_picture_spent(&mut self, pixels: u64, bytes: u64, work: u64) {
        self.resources.next_picture_spent = Some((pixels, bytes, work));
    }

    #[cfg(any(test, feature = "test-support"))]
    #[doc(hidden)]
    pub fn picture_spent(&self) -> (u64, u64, u64) {
        self.resources.last_picture_spent
    }
}

pub(super) fn pdf_error(error: ooxml_pdf::PdfError) -> PdfAdapterError {
    match error {
        ooxml_pdf::PdfError::MaxBytesExceeded { .. }
        | ooxml_pdf::PdfError::MemoryBudgetExceeded { .. } => {
            PdfAdapterError::ResourceLimit(error.to_string())
        }
        ooxml_pdf::PdfError::FontNotEmbeddable { .. }
        | ooxml_pdf::PdfError::MalformedFont { .. } => PdfAdapterError::Font(error.to_string()),
        _ => PdfAdapterError::Render(error.to_string()),
    }
}
