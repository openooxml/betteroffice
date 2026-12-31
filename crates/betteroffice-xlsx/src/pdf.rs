use std::collections::{BTreeSet, HashSet};

use ooxml_pdf::{Document, Metadata, Op, OutlineItem, Point, Warning, WarningKind, WriteOptions};
use xlsx_parse::SheetPageSetup;
use xlsx_raster::pdf::{PageGeometry, SheetPdfPainter};

use crate::{Error, Result, SheetId, Workbook};

pub use xlsx_raster::pdf::{PdfWarning, PdfWarningKind, pdf_warning_kind_name};

const MAX_WRITER_MEMORY: u64 = 1024 * 1024 * 1024;
const MAX_PAGES: usize = 5_000;

#[non_exhaustive]
#[derive(Clone, Debug, Default)]
pub struct PdfOptions {
    pub(crate) sheets: Option<BTreeSet<SheetId>>,
    pub(crate) include_hidden: bool,
    pub(crate) file_name: String,
    pub(crate) date: String,
    pub(crate) time: String,
    title: Option<String>,
    author: Option<String>,
    max_bytes: Option<u64>,
    max_pages: Option<usize>,
}

impl PdfOptions {
    /// Selects zero-based sheet IDs once each, in workbook order.
    pub fn sheets(mut self, sheets: impl IntoIterator<Item = SheetId>) -> Self {
        self.sheets = Some(sheets.into_iter().collect());
        self
    }

    /// Includes hidden worksheets, even when selecting by ID.
    pub fn include_hidden(mut self, include_hidden: bool) -> Self {
        self.include_hidden = include_hidden;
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

    pub fn file_name(mut self, file_name: impl Into<String>) -> Self {
        self.file_name = file_name.into();
        self
    }

    pub fn date(mut self, date: impl Into<String>) -> Self {
        self.date = date.into();
        self
    }

    pub fn time(mut self, time: impl Into<String>) -> Self {
        self.time = time.into();
        self
    }

    pub fn max_bytes(mut self, max_bytes: u64) -> Self {
        self.max_bytes = Some(max_bytes);
        self
    }

    /// Lowers the workbook limit of 5,000 pages.
    pub fn max_pages(mut self, max_pages: usize) -> Self {
        self.max_pages = Some(max_pages);
        self
    }

    pub(crate) fn page_limit(&self) -> usize {
        self.max_pages.unwrap_or(MAX_PAGES).min(MAX_PAGES)
    }
}

#[non_exhaustive]
#[derive(Clone, Debug)]
pub struct PdfExport {
    pub bytes: Vec<u8>,
    /// Warning pages are zero-based indexes into `page_sources`.
    pub warnings: Vec<PdfWarning>,
    /// Worksheet and zero-based page within that worksheet, in PDF order.
    pub page_sources: Vec<(SheetId, usize)>,
}

impl Workbook {
    /// Prints visible worksheets with content by default.
    pub fn export_pdf(&self, options: &PdfOptions) -> Result<PdfExport> {
        let fields = [
            Some(&options.file_name),
            Some(&options.date),
            Some(&options.time),
            options.title.as_ref(),
            options.author.as_ref(),
        ];
        if fields.into_iter().flatten().any(|text| text.len() > 65_536) {
            return Err(Error::InvalidRequest(
                "PDF field exceeds 65,536 bytes".into(),
            ));
        }
        let mut painter = SheetPdfPainter::default();
        let mut page_sources = Vec::new();
        self.print_frames(72, options, |page, fonts, setup| {
            painter.set_spill_edges(page.spill_edges);
            if page.index == 0 {
                warn_setup(&mut painter, setup);
                if page.headings_omitted {
                    painter.warn(PdfWarningKind::OpUnsupported);
                }
            }
            if !fonts.substitutions().is_empty() {
                painter.warn(PdfWarningKind::FontSubstituted);
            }
            let images = self.print_images(&page.frame)?;
            painter
                .paint_print_page(
                    &page.frame,
                    PageGeometry {
                        width_pt: page.paper.width_pt as f32,
                        height_pt: page.paper.height_pt as f32,
                        px_per_pt: 1.0,
                        black_and_white: setup.black_and_white,
                    },
                    &page.links,
                    page.header_footer,
                    fonts.fonts(),
                    &images,
                )
                .map_err(Error::Raster)?;
            page_sources.push((page.sheet, page.index));
            Ok(())
        })?;
        let (mut document, mut warnings) = painter.finish();
        if options.title.is_some() || options.author.is_some() {
            document.metadata = Some(Metadata {
                title: options.title.clone(),
                author: options.author.clone(),
                ..Metadata::default()
            });
        }
        for (index, &(sheet, page)) in page_sources.iter().enumerate() {
            if page != 0 {
                continue;
            }
            let dest = format!("sheet-{index}");
            document.pages[index].ops.push(Op::Dest {
                name: dest.clone(),
                point: Point { x: 0.0, y: 0.0 },
            });
            document.outline.push(OutlineItem {
                title: self.sheet(sheet)?.name.clone(),
                dest,
                children: Vec::new(),
            });
        }
        let mut writer = WriteOptions::default().max_memory(MAX_WRITER_MEMORY);
        if let Some(bytes) = options.max_bytes {
            writer = writer.max_bytes(bytes);
        }
        let write = |document: &Document| {
            ooxml_pdf::write(document, &writer).map_err(|error| Error::Pdf(error.to_string()))
        };
        let mut output = write(&document)?;
        if hide_unread_pictures(&mut document, &output.warnings) {
            drop(std::mem::take(&mut output.bytes));
            output.bytes = write(&document)?.bytes;
        }
        warnings.extend(output.warnings.into_iter().map(PdfWarning::from));
        Ok(PdfExport {
            bytes: output.bytes,
            warnings,
            page_sources,
        })
    }
}

/// Hides the pictures that the writer could not read: it paints a gray box over the cells in their
/// place. Returns whether there were any.
fn hide_unread_pictures(document: &mut Document, warnings: &[Warning]) -> bool {
    let unread = warnings.iter().filter_map(|warning| match warning.kind {
        WarningKind::ImageUndecodable { image } => Some(image),
        _ => None,
    });
    let unread: HashSet<_> = unread.collect();
    for op in document.pages.iter_mut().flat_map(|page| &mut page.ops) {
        if let Op::Image { image, opacity, .. } = op
            && unread.contains(image)
        {
            *opacity = 0.0;
        }
    }
    !unread.is_empty()
}

fn warn_setup(painter: &mut SheetPdfPainter, setup: &SheetPageSetup) {
    if setup.cell_comments.as_deref().is_some_and(|v| v != "none") {
        painter.warn(PdfWarningKind::CellCommentsUnsupported);
    }
    if let Some(value) = setup.errors.as_deref()
        && !matches!(value, "displayed" | "blank" | "dash" | "NA")
    {
        painter.warn(PdfWarningKind::PrintErrorsUnsupported);
    }
}
