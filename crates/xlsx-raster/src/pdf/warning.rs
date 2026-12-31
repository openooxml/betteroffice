#[non_exhaustive]
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PdfWarning {
    pub page: Option<u32>,
    pub kind: PdfWarningKind,
}

#[non_exhaustive]
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum PdfWarningKind {
    ImageUndecodable,
    FontSubstituted,
    FontCollectionIndexIgnored,
    FontVariationIgnored,
    FontEmbeddedWhole,
    LinkSchemeRejected,
    DestinationMissing { name: String },
    VerticalTextUnsupported,
    OpUnsupported,
    BlackAndWhiteUnsupported,
    DraftUnsupported,
    HeadingsUnsupported,
    CellCommentsUnsupported,
    PrintErrorsUnsupported,
    Other,
}

pub fn pdf_warning_kind_name(kind: &PdfWarningKind) -> &'static str {
    match kind {
        PdfWarningKind::ImageUndecodable => "image_undecodable",
        PdfWarningKind::FontSubstituted => "font_substituted",
        PdfWarningKind::FontCollectionIndexIgnored => "font_collection_index_ignored",
        PdfWarningKind::FontVariationIgnored => "font_variation_ignored",
        PdfWarningKind::FontEmbeddedWhole => "font_embedded_whole",
        PdfWarningKind::LinkSchemeRejected => "link_scheme_rejected",
        PdfWarningKind::DestinationMissing { .. } => "destination_missing",
        PdfWarningKind::VerticalTextUnsupported => "vertical_text_unsupported",
        PdfWarningKind::OpUnsupported => "op_unsupported",
        PdfWarningKind::BlackAndWhiteUnsupported => "black_and_white_unsupported",
        PdfWarningKind::DraftUnsupported => "draft_unsupported",
        PdfWarningKind::HeadingsUnsupported => "headings_unsupported",
        PdfWarningKind::CellCommentsUnsupported => "cell_comments_unsupported",
        PdfWarningKind::PrintErrorsUnsupported => "print_errors_unsupported",
        PdfWarningKind::Other => "other",
    }
}

impl From<ooxml_pdf::Warning> for PdfWarning {
    fn from(warning: ooxml_pdf::Warning) -> Self {
        use ooxml_pdf::WarningKind;
        let kind = match warning.kind {
            WarningKind::FontCollectionIndexIgnored { .. } => {
                PdfWarningKind::FontCollectionIndexIgnored
            }
            WarningKind::FontVariationIgnored { .. } => PdfWarningKind::FontVariationIgnored,
            WarningKind::ImageUndecodable { .. } => PdfWarningKind::ImageUndecodable,
            WarningKind::LinkSchemeRejected => PdfWarningKind::LinkSchemeRejected,
            WarningKind::DestinationMissing { name } => PdfWarningKind::DestinationMissing { name },
            WarningKind::FontEmbeddedWhole { .. } => PdfWarningKind::FontEmbeddedWhole,
            WarningKind::VerticalTextUnsupported => PdfWarningKind::VerticalTextUnsupported,
            WarningKind::OpUnsupported => PdfWarningKind::OpUnsupported,
            _ => PdfWarningKind::Other,
        };
        Self {
            page: warning.page,
            kind,
        }
    }
}
