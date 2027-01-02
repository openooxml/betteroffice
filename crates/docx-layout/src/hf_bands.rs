//! Header/footer band composition for the display list.
//!
//! A page gains `header` / `footer` regions only when the build envelope
//! carries a `headersFooters` payload. Band content reuses the body paragraph
//! and table emitters, so runs, decorations and PAGE/NUMPAGES fields behave the
//! same as in the body — but the `docStart` / `docEnd` on those primitives
//! address the header/footer document named by the region's `rId`, never the
//! body document. Hit testing and selection must therefore scope by region.
//!
//! # Envelope
//!
//! The payload carries the section flags `titlePg` (`w:titlePg`) and
//! `evenAndOddHeaders` (`w:evenAndOddHeaders`), each optionally narrowed to
//! individual sections via `titlePageSections` / `evenAndOddSections`; optional
//! `headerDistance` / `footerDistance` overrides (`w:pgMar` `w:header` /
//! `w:footer`); an optional watermark; and one `variants` entry per part in
//! play. A variant names its `rId`, `kind`, `type`, optional `sectionIndex`,
//! its own `measured` blocks in the body schema, its heights, and optional
//! per-page `fieldWidths`.
//!
//! # Variant selection
//!
//! A page's own `headerFooterRefs` wins when present: the relationship id for
//! the selected type resolves the variant directly, and a `first` selection
//! that names no relationship leaves the band blank. Otherwise, by 1-based page
//! number:
//!
//! 1. the section's first page (`sectionPageIndex == 0`) under `titlePg`
//!    selects `first`. An absent `first` variant means a deliberately blank
//!    band; it must not fall through to `default`.
//! 2. an even page number under `evenAndOddHeaders` selects `even` when that
//!    variant exists;
//! 3. otherwise `default`.
//!
//! Where several variants match a (kind, type, section), the last one wins.
//!
//! # Band geometry
//!
//! The distance resolves as the envelope override, then the page's
//! `margins.header` / `margins.footer`, then `DEFAULT_HF_DISTANCE_PX`. Both
//! kinds take the interactive height `max(flowHeight - min(0, visualTop), 24)`.
//! A header band sits at `distance + visualTop` and flows content from
//! `distance`. A footer band is bottom-anchored: it sits at
//! `pageHeight - distance - bandHeight`, flows content from
//! `pageHeight - distance - max(flowHeight, 24)`, and anchors floating
//! tables against `pageHeight - distance - flowHeight`. Content
//! starts at `margins.left` horizontally in both cases.
//!
//! # Stacking inside a band
//!
//! A band-local cursor starts at zero. A paragraph paints at
//! `cursor + spacing.before` as a single unsplit fragment and advances the
//! cursor by its measured total height, which already accounts for its own
//! spacing. An inline table paints whole at the cursor and advances by its
//! total height; a `w:tblpPr` floating table paints at its resolved anchor and
//! does not advance. An image paints at the cursor and advances by its measured
//! height. Anchored shapes paint at their page coordinates without advancing
//! the cursor; inline shapes advance by their height.

use serde::Deserialize;

use crate::display_list::{
    BlockIn, BlockRef, FieldWidthEntry, FieldWidthMap, FloatingTablePositionIn, HfKind, HfParts,
    HfRegion, MeasureIn, MeasuredBlockIn, PageIn, ParagraphFragmentIn, Primitive, RenderCtx,
    ShapeFonts, TableFragmentIn, WatermarkIn, capped_alt_text, capped_relationship_id,
    emit_hf_shape, emit_paragraph_fragment, emit_table_fragment, px, rotation_degrees,
    sanitized_href, table_total_width,
};
use crate::display_list::{Crop, ImagePrimitive, PageHeaderFooterRefsIn};
use crate::header_footer::{HeaderFooterKind, HeaderFooterType};
use crate::mark_style::MarkStyles;

/// Word's default header/footer distance: 0.5 inches at 96 DPI.
const DEFAULT_HF_DISTANCE_PX: f64 = 48.0;

/// Minimum interactive band height, so a near-empty band stays clickable.
const MIN_BAND_HEIGHT_PX: f64 = 24.0;

/// The optional `headersFooters` envelope field.
#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct HeadersFootersIn {
    #[serde(default)]
    title_pg: Option<bool>,
    #[serde(default)]
    even_and_odd_headers: Option<bool>,
    #[serde(default)]
    title_page_sections: Vec<usize>,
    #[serde(default)]
    even_and_odd_sections: Vec<usize>,
    #[serde(default)]
    header_distance: Option<f64>,
    #[serde(default)]
    footer_distance: Option<f64>,
    #[serde(default, deserialize_with = "crate::display_list::optional_object")]
    pub(crate) watermark: Option<WatermarkIn>,
    #[serde(default)]
    header_watermarks: bool,
    #[serde(default)]
    variants: Vec<HfVariantIn>,
}

/// One header/footer part, with the four heights the band geometry needs.
/// `visualTop` and `visualBottom` describe the painted extent, which may sit
/// outside the in-flow stack when content is negatively offset.
#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct HfVariantIn {
    r_id: String,
    kind: HfKind,
    #[serde(rename = "type", default)]
    hf_type: HfType,
    #[serde(default)]
    section_index: Option<usize>,
    #[serde(default)]
    measured: Vec<MeasuredBlockIn>,
    /// HeaderFooterContent.height (total in-flow stack)
    #[serde(default)]
    height: Option<f64>,
    /// HeaderFooterContent.flowHeight (in-flow band height, excludes floats)
    #[serde(default)]
    flow_height: Option<f64>,
    #[serde(default)]
    visual_top: Option<f64>,
    /// Per-page resolved PAGE/NUMPAGES field widths.
    #[serde(default)]
    field_widths: Vec<FieldWidthsIn>,
    #[serde(default, deserialize_with = "crate::display_list::optional_object")]
    watermark: Option<WatermarkIn>,
}

/// Per-field-run header/footer widths.
#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct FieldWidthsIn {
    /// field run's document position in this HF doc — the key the builder matches
    pm_start: i64,
    /// width the measure baked into `line.width` (the field's fallback text)
    fallback_width: f64,
    /// resolved-text width per layout page index
    #[serde(default)]
    per_page: Vec<f64>,
}

#[derive(Deserialize, Default, Clone, Copy, PartialEq, Eq)]
enum HfType {
    #[serde(rename = "default")]
    #[default]
    Default,
    #[serde(rename = "first")]
    First,
    #[serde(rename = "even")]
    Even,
}

/// The section flags that select a band variant.
pub(crate) struct BandSettings<'a> {
    pub title_pg: bool,
    pub even_and_odd_headers: bool,
    pub title_page_sections: &'a [usize],
    pub even_and_odd_sections: &'a [usize],
}

/// The page facts that select a band variant.
pub(crate) struct BandPage {
    pub section_index: Option<usize>,
    pub section_page_index: Option<u64>,
    /// The layout's own 1-based page number.
    pub page_number: u64,
    /// The number the page displays, after section restarts; its parity
    /// selects the even band.
    pub displayed_number: u64,
    /// Whether the page carries its section's header/footer relationships.
    pub has_refs: bool,
}

/// Selects the header or footer variant a page shows, with the role it shows it in: a part one
/// section references as both its default and first-page band is shown in whichever role the page
/// selected. `describe` names a variant's kind, type, relationship id and section; `page_ref` is
/// the page's relationship for a kind and type.
pub(crate) fn select_band_variant<'a, V>(
    variants: &'a [V],
    describe: impl Fn(&V) -> (HeaderFooterKind, HeaderFooterType, &str, Option<usize>),
    settings: &BandSettings<'_>,
    page: &BandPage,
    page_ref: impl Fn(HeaderFooterKind, HeaderFooterType) -> Option<&'a str>,
    kind: HeaderFooterKind,
) -> Option<(&'a V, HeaderFooterType)> {
    let section_index = page.section_index;
    let in_section = |section: Option<usize>| section.is_none() || section == section_index;
    // Later variants take precedence.
    let get = |wanted: HeaderFooterType| {
        variants.iter().rfind(|variant| {
            let (variant_kind, variant_type, _, section) = describe(variant);
            variant_kind == kind && variant_type == wanted && in_section(section)
        })
    };
    let title_page = section_index
        .is_some_and(|index| settings.title_page_sections.contains(&index))
        || settings.title_pg;
    let even_and_odd = section_index
        .is_some_and(|index| settings.even_and_odd_sections.contains(&index))
        || settings.even_and_odd_headers;
    let first_page = page
        .section_page_index
        .unwrap_or(page.page_number.saturating_sub(1))
        == 0;
    let even_page = even_and_odd && page.displayed_number.is_multiple_of(2);
    let selected_type = if first_page && title_page {
        HeaderFooterType::First
    } else if even_page {
        HeaderFooterType::Even
    } else {
        HeaderFooterType::Default
    };
    if page.has_refs {
        if let Some(r_id) = page_ref(kind, selected_type)
            && let Some(variant) = variants.iter().rfind(|variant| {
                let (variant_kind, _, variant_r_id, section) = describe(variant);
                variant_kind == kind && variant_r_id == r_id && in_section(section)
            })
        {
            return Some((variant, selected_type));
        }
        if selected_type != HeaderFooterType::Default {
            return None;
        }
    }
    // `titlePg` and `evenAndOddHeaders` select distinct stories. Word treats
    // an absent first-page or even-page story as an intentionally blank band
    // rather than repeating the default one.
    if selected_type != HeaderFooterType::Default {
        return get(selected_type).map(|variant| (variant, selected_type));
    }
    get(HeaderFooterType::Default).map(|variant| (variant, HeaderFooterType::Default))
}

/// The relationship id `refs` names for one band kind and type.
pub(crate) fn band_ref(
    refs: &PageHeaderFooterRefsIn,
    kind: HeaderFooterKind,
    hf_type: HeaderFooterType,
) -> Option<&str> {
    match (kind, hf_type) {
        (HeaderFooterKind::Header, HeaderFooterType::Default) => refs.header_default.as_deref(),
        (HeaderFooterKind::Header, HeaderFooterType::First) => refs.header_first.as_deref(),
        (HeaderFooterKind::Header, HeaderFooterType::Even) => refs.header_even.as_deref(),
        (HeaderFooterKind::Footer, HeaderFooterType::Default) => refs.footer_default.as_deref(),
        (HeaderFooterKind::Footer, HeaderFooterType::First) => refs.footer_first.as_deref(),
        (HeaderFooterKind::Footer, HeaderFooterType::Even) => refs.footer_even.as_deref(),
    }
}

fn typed_kind(kind: HfKind) -> HeaderFooterKind {
    match kind {
        HfKind::Header => HeaderFooterKind::Header,
        HfKind::Footer => HeaderFooterKind::Footer,
    }
}

fn typed_type(hf_type: HfType) -> HeaderFooterType {
    match hf_type {
        HfType::Default => HeaderFooterType::Default,
        HfType::First => HeaderFooterType::First,
        HfType::Even => HeaderFooterType::Even,
    }
}

/// Selects the header or footer variant for a 1-based page number.
fn resolve_variant<'a>(
    hf: &'a HeadersFootersIn,
    page: &'a PageIn,
    kind: HfKind,
    page_number: u64,
) -> Option<&'a HfVariantIn> {
    select_band_variant(
        &hf.variants,
        |variant| {
            (
                typed_kind(variant.kind),
                typed_type(variant.hf_type),
                variant.r_id.as_str(),
                variant.section_index,
            )
        },
        &BandSettings {
            title_pg: hf.title_pg == Some(true),
            even_and_odd_headers: hf.even_and_odd_headers == Some(true),
            title_page_sections: &hf.title_page_sections,
            even_and_odd_sections: &hf.even_and_odd_sections,
        },
        &BandPage {
            section_index: page.section_index.map(|value| value as usize),
            section_page_index: page.section_page_index,
            page_number,
            displayed_number: page.section_page_number.unwrap_or(page_number),
            has_refs: page.header_footer_refs.is_some(),
        },
        |kind, hf_type| {
            page.header_footer_refs
                .as_ref()
                .and_then(|refs| band_ref(refs, kind, hf_type))
        },
        typed_kind(kind),
    )
    .map(|(variant, _)| variant)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// A program reads the retained headers and footers as it reads any JSON.
    #[test]
    fn any_reader_takes_a_watermark_and_measured_blocks() {
        let json = serde_json::json!({
            "watermark": {"text": "DRAFT", "fontSize": 48.0, "kind": "text"},
            "variants": [{
                "rId": "rId1", "kind": "header", "watermark": {"kind": "picture", "relId": "rId2"},
                "measured": [{
                    "block": {"kind": "paragraph", "id": 1, "runs": [
                        {"kind": "text", "text": "Page ", "bold": true}, {"kind": "tab", "width": 4.5},
                        {"kind": "field", "fieldType": "PAGE", "italic": true}, {"kind": "later"}
                    ]},
                    "measure": {"kind": "paragraph", "totalHeight": 16, "lines": []}
                }]
            }]
        });
        let text = json.to_string();
        let read = [
            serde_json::from_value::<HeadersFootersIn>(json).unwrap(),
            serde_json::from_str(&text).unwrap(),
            serde_json::from_reader(text.as_bytes()).unwrap(),
        ];
        for headers in read {
            assert!(matches!(headers.watermark, Some(WatermarkIn::Text(_))));
            let [variant] = headers.variants.as_slice() else {
                panic!("one variant");
            };
            assert!(matches!(variant.watermark, Some(WatermarkIn::Picture(_))));
            assert_eq!(variant.measured.len(), 1);
        }
    }

    fn variant(kind: HfKind, hf_type: HfType, r_id: &str) -> HfVariantIn {
        HfVariantIn {
            r_id: r_id.to_owned(),
            kind,
            hf_type,
            section_index: None,
            measured: Vec::new(),
            height: None,
            flow_height: None,
            visual_top: None,
            field_widths: Vec::new(),
            watermark: None,
        }
    }

    fn envelope(title_pg: bool, variants: Vec<HfVariantIn>) -> HeadersFootersIn {
        HeadersFootersIn {
            title_pg: Some(title_pg),
            even_and_odd_headers: None,
            title_page_sections: Vec::new(),
            even_and_odd_sections: Vec::new(),
            header_distance: None,
            footer_distance: None,
            watermark: None,
            header_watermarks: false,
            variants,
        }
    }

    #[test]
    fn title_page_without_first_variant_is_blank() {
        let hf = envelope(
            true,
            vec![variant(HfKind::Header, HfType::Default, "default-header")],
        );

        let page = PageIn::default();
        assert!(resolve_variant(&hf, &page, HfKind::Header, 1).is_none());
        assert_eq!(
            resolve_variant(&hf, &page, HfKind::Header, 2).map(|v| v.r_id.as_str()),
            Some("default-header")
        );
    }

    #[test]
    fn title_page_uses_first_variant_when_present() {
        let hf = envelope(
            true,
            vec![
                variant(HfKind::Header, HfType::Default, "default-header"),
                variant(HfKind::Header, HfType::First, "first-header"),
            ],
        );

        assert_eq!(
            resolve_variant(&hf, &PageIn::default(), HfKind::Header, 1).map(|v| v.r_id.as_str()),
            Some("first-header")
        );
    }

    #[test]
    fn page_relationship_selects_the_matching_section_variant() {
        let mut first = variant(HfKind::Header, HfType::Default, "section-zero");
        first.section_index = Some(0);
        let mut second = variant(HfKind::Header, HfType::Default, "section-one");
        second.section_index = Some(1);
        let hf = envelope(false, vec![first, second]);
        let mut page = PageIn::default();
        page.section_index = Some(1);
        page.header_footer_refs = Some(crate::display_list::PageHeaderFooterRefsIn {
            header_default: Some("section-one".to_owned()),
            ..Default::default()
        });

        assert_eq!(
            resolve_variant(&hf, &page, HfKind::Header, 2).map(|value| value.r_id.as_str()),
            Some("section-one")
        );
    }

    #[test]
    fn the_displayed_number_selects_the_even_band_and_a_missing_one_is_blank() {
        let settings = BandSettings {
            title_pg: false,
            even_and_odd_headers: true,
            title_page_sections: &[],
            even_and_odd_sections: &[],
        };
        let role = |variants: &[(HeaderFooterType, &'static str)],
                    page_number: u64,
                    displayed_number: u64,
                    has_refs: bool| {
            select_band_variant(
                variants,
                |(hf_type, r_id)| (HeaderFooterKind::Header, *hf_type, *r_id, None),
                &settings,
                &BandPage {
                    section_index: Some(0),
                    section_page_index: Some(page_number - 1),
                    page_number,
                    displayed_number,
                    has_refs,
                },
                |_, hf_type| {
                    variants
                        .iter()
                        .find(|(variant_type, _)| *variant_type == hf_type)
                        .map(|(_, r_id)| *r_id)
                },
                HeaderFooterKind::Header,
            )
            .map(|(_, role)| role)
        };
        let both = [
            (HeaderFooterType::Default, "default"),
            (HeaderFooterType::Even, "even"),
        ];
        let default_only = [(HeaderFooterType::Default, "default")];

        assert_eq!(role(&both, 1, 2, true), Some(HeaderFooterType::Even));
        assert_eq!(role(&both, 2, 3, true), Some(HeaderFooterType::Default));
        assert_eq!(role(&default_only, 2, 2, true), None);
        assert_eq!(role(&default_only, 2, 2, false), None);
        assert_eq!(
            role(&default_only, 1, 1, true),
            Some(HeaderFooterType::Default)
        );
    }

    #[test]
    fn a_shared_relationship_is_shown_in_the_role_the_page_selects() {
        let variants = [
            (HeaderFooterType::Default, "shared"),
            (HeaderFooterType::First, "shared"),
        ];
        let settings = BandSettings {
            title_pg: true,
            even_and_odd_headers: false,
            title_page_sections: &[],
            even_and_odd_sections: &[],
        };
        let role = |page_number: u64| {
            select_band_variant(
                &variants,
                |(hf_type, r_id)| (HeaderFooterKind::Header, *hf_type, *r_id, None),
                &settings,
                &BandPage {
                    section_index: Some(0),
                    section_page_index: Some(page_number - 1),
                    page_number,
                    displayed_number: page_number,
                    has_refs: true,
                },
                |_, _| Some("shared"),
                HeaderFooterKind::Header,
            )
            .map(|(_, role)| role)
        };

        assert_eq!(role(1), Some(HeaderFooterType::First));
        assert_eq!(role(2), Some(HeaderFooterType::Default));
    }
}

/// Computes stacked in-flow height when the payload omits it.
fn stacked_height(measured: &[MeasuredBlockIn]) -> f64 {
    measured
        .iter()
        .map(|mb| match &mb.measure {
            MeasureIn::Paragraph(p) => p.total_height,
            MeasureIn::Table(t) => t.total_height,
            MeasureIn::Image(i) => i.height,
            MeasureIn::TextBox(t) => t.height,
            MeasureIn::Shape(s) => s.height,
            MeasureIn::Chart(c) => c.height,
            MeasureIn::Unsupported => 0.0,
        })
        .sum()
}

/// The header and footer variants a page paints; automatic parity fillers paint none.
fn page_variants<'a>(
    hf: &'a HeadersFootersIn,
    page: &'a PageIn,
    page_number: u64,
) -> (Option<&'a HfVariantIn>, Option<&'a HfVariantIn>) {
    if page.parity_filler == Some(true) {
        return (None, None);
    }
    (
        resolve_variant(hf, page, HfKind::Header, page_number),
        resolve_variant(hf, page, HfKind::Footer, page_number),
    )
}

/// The watermark a page paints: its header's own text watermark when any header
/// carries one, else the envelope's.
pub(crate) fn page_watermark<'a>(
    hf: &'a HeadersFootersIn,
    page: &'a PageIn,
    page_index: usize,
) -> Option<&'a WatermarkIn> {
    let text = WatermarkIn::is_text;
    let per_header = hf.header_watermarks
        || hf
            .variants
            .iter()
            .any(|variant| variant.watermark.as_ref().is_some_and(text));
    if page.parity_filler == Some(true) || !per_header {
        return hf.watermark.as_ref();
    }
    let (header, _) = page_variants(hf, page, page.number.unwrap_or(page_index as u64 + 1));
    header
        .and_then(|variant| variant.watermark.as_ref())
        .filter(|wm| text(wm))
        .or_else(|| hf.watermark.as_ref().filter(|wm| !text(wm)))
}

/// The header and footer parts [`compose_page_regions`] paints on a page.
pub(crate) fn page_parts(hf: &HeadersFootersIn, page: &PageIn, page_index: usize) -> HfParts {
    let (header, footer) = page_variants(hf, page, page.number.unwrap_or(page_index as u64 + 1));
    HfParts {
        header: header.map(|variant| variant.r_id.clone()),
        footer: footer.map(|variant| variant.r_id.clone()),
    }
}

/// Resolves both bands for one page. Automatic parity fillers stay blank.
///
/// `page_number` is the layout's own 1-based `Page.number` (falling back to
/// `page_index + 1`) and drives variant selection; PAGE field text resolves
/// from the page's `pageLabel` with that number as fallback.
pub(crate) fn compose_page_regions<'a>(
    hf: &HeadersFootersIn,
    page: &PageIn,
    page_index: usize,
    total_pages: u64,
    cached_page_totals: bool,
    shape: Option<&'a ShapeFonts<'a>>,
    change_bar_x: Option<f64>,
    mark_styles: &'static MarkStyles,
) -> (Option<HfRegion>, Option<HfRegion>) {
    let page_number = page.number.unwrap_or(page_index as u64 + 1);
    let (header, footer) = page_variants(hf, page, page_number);
    let header = header.map(|v| {
        compose_region(
            v,
            HfKind::Header,
            hf,
            page,
            page_index,
            page_number,
            total_pages,
            cached_page_totals,
            shape,
            change_bar_x,
            mark_styles,
        )
    });
    let footer = footer.map(|v| {
        compose_region(
            v,
            HfKind::Footer,
            hf,
            page,
            page_index,
            page_number,
            total_pages,
            cached_page_totals,
            shape,
            change_bar_x,
            mark_styles,
        )
    });
    (header, footer)
}

/// Returns per-page PAGE/NUMPAGES widths when supplied.
fn field_width_map(v: &HfVariantIn) -> Option<FieldWidthMap> {
    if v.field_widths.is_empty() {
        return None;
    }
    Some(
        v.field_widths
            .iter()
            .map(|fw| {
                (
                    fw.pm_start,
                    FieldWidthEntry {
                        fallback: fw.fallback_width,
                        per_page: fw.per_page.clone(),
                    },
                )
            })
            .collect(),
    )
}

/// Resolves a `w:tblpPr` anchor into offsets from the band's flow origin.
///
/// `page` and `margin` anchors are expressed against the page or the body
/// margin box, so both are rebased onto the band; any other anchor is already
/// band-relative. The caller adds the returned offsets to the region origin.
fn resolve_hf_floating_table_position(
    floating: &FloatingTablePositionIn,
    page: &PageIn,
    flow_top: f64,
    flow_left: f64,
) -> (f64, f64) {
    let mut top = floating.tblp_y.unwrap_or(0.0);
    match floating.vert_anchor.as_deref() {
        Some("page") => top -= flow_top,
        Some("margin") => top += page.margins.top - flow_top,
        _ => {}
    }

    let mut left = floating.tblp_x.unwrap_or(0.0);
    match floating.horz_anchor.as_deref() {
        Some("page") => left -= flow_left,
        Some("margin") => left += page.margins.left - flow_left,
        _ => {}
    }

    (left, top)
}

/// Builds one band: geometry first, then the block stack, per the module rules.
#[allow(clippy::too_many_arguments)]
fn compose_region(
    v: &HfVariantIn,
    kind: HfKind,
    hf: &HeadersFootersIn,
    page: &PageIn,
    page_index: usize,
    page_number: u64,
    total_pages: u64,
    cached_page_totals: bool,
    shape: Option<&ShapeFonts<'_>>,
    change_bar_x: Option<f64>,
    mark_styles: &'static MarkStyles,
) -> HfRegion {
    // Field widths are scoped to one header/footer variant.
    let field_widths = field_width_map(v);
    let ctx = RenderCtx {
        page_number,
        page_label: page.page_label.clone(),
        page_index,
        total_pages,
        cached_page_totals,
        shape,
        field_widths: field_widths.as_ref(),
        reservations: None,
        gridlines: None,
        change_bar_x,
        mark_styles,
    };
    let ctx = &ctx;
    let content_width = page.size.w - page.margins.left - page.margins.right;
    let height = v.height.unwrap_or_else(|| stacked_height(&v.measured));
    let visual_top = v.visual_top.unwrap_or(0.0);
    let flow_height = v.flow_height.unwrap_or(height);
    let interactive = (flow_height - visual_top.min(0.0)).max(MIN_BAND_HEIGHT_PX);

    let (band_y, band_h, origin_y, flow_top) = match kind {
        HfKind::Header => {
            let distance = hf
                .header_distance
                .or(page.margins.header)
                .unwrap_or(DEFAULT_HF_DISTANCE_PX);
            (distance + visual_top, interactive, distance, distance)
        }
        HfKind::Footer => {
            let distance = hf
                .footer_distance
                .or(page.margins.footer)
                .unwrap_or(DEFAULT_HF_DISTANCE_PX);
            let actual = flow_height.max(MIN_BAND_HEIGHT_PX);
            let band_y = page.size.h - distance - interactive;
            let origin_y = page.size.h - distance - actual;
            let flow_top = page.size.h - distance - flow_height;
            (band_y, interactive, origin_y, flow_top)
        }
    };

    let mut prims: Vec<Primitive> = Vec::new();
    let origin_x = page.margins.left;
    let mut cursor = 0.0_f64;

    for mb in &v.measured {
        match (&mb.block, &mb.measure) {
            (BlockIn::Paragraph(block), MeasureIn::Paragraph(measure)) => {
                let spacing_before = block
                    .attrs
                    .as_ref()
                    .and_then(|a| a.spacing)
                    .and_then(|s| s.before)
                    .unwrap_or(0.0);
                let frag = ParagraphFragmentIn {
                    horizontal_frame: None,
                    block_id: block.id.clone(),
                    x: origin_x,
                    y: origin_y + cursor + spacing_before,
                    width: content_width,
                    height: measure.total_height,
                    from_line: 0,
                    to_line: measure.lines.len(),
                    pm_start: block.pm_start,
                    pm_end: block.pm_end,
                    carried_from_prev: None,
                    carried_to_next: None,
                };
                emit_paragraph_fragment(
                    // HF paragraphs surface as mirror paragraph wrappers inside
                    // the header/footer region — stamp the line range
                    &mut prims,
                    &frag,
                    block,
                    measure,
                    ctx,
                    frag.x,
                    frag.y,
                    None,
                    None,
                    true,
                    true,
                    &[],
                );
                cursor += measure.total_height;
            }
            (BlockIn::Table(block), MeasureIn::Table(measure)) => {
                let (x, y, advance_cursor) = if let Some(floating) = block.floating.as_ref() {
                    let (left, top) =
                        resolve_hf_floating_table_position(floating, page, flow_top, origin_x);
                    (origin_x + left, origin_y + top, false)
                } else {
                    (origin_x, origin_y + cursor, true)
                };
                let frag = TableFragmentIn {
                    block_id: block.id.clone(),
                    x,
                    y,
                    width: table_total_width(measure),
                    height: measure.total_height,
                    row_start: 0,
                    row_end: block.rows.len(),
                    clip_top: None,
                    clip_bottom: None,
                    cell_clips: None,
                    header_row_count: None,
                    carried_from_prev: None,
                    carried_to_next: None,
                };
                emit_table_fragment(&mut prims, &frag, block, measure, ctx);
                if advance_cursor {
                    cursor += measure.total_height;
                }
            }
            (BlockIn::Reserved(_), MeasureIn::Image(measure)) => cursor += measure.height,
            (BlockIn::Image(block), MeasureIn::Image(measure)) => {
                let rot = rotation_degrees(block.transform.as_deref());
                let mut attrs = BlockRef::of(&block.id).attrs();
                attrs.doc_start = block.pm_start;
                attrs.doc_end = block.pm_end;
                attrs.href = sanitized_href(block.hlink_href.as_deref());
                attrs.sdt =
                    crate::display_list::sdt_attrs_from_groups(&block.sdt_groups).map(Box::new);
                prims.push(Primitive::Image(ImagePrimitive {
                    rel_id: block.src.clone(),
                    x: px(origin_x),
                    y: px(origin_y + cursor),
                    w: px(measure.width),
                    h: px(measure.height),
                    rotation_deg: if rot != 0.0 { Some(px(rot)) } else { None },
                    opacity: None,
                    filter: None,
                    decorative: false,
                    crop: None::<Crop>,
                    alt_text: capped_alt_text(block.alt.as_deref()),
                    relationship_id: capped_relationship_id(block.relationship_id.as_deref()),
                    attrs,
                }));
                cursor += measure.height;
            }
            (BlockIn::Shape(block), MeasureIn::Shape(measure)) => {
                emit_hf_shape(&mut prims, block, measure, ctx, page, origin_y + cursor);
                if block.position.is_none() {
                    cursor += measure.height;
                }
            }
            _ => {}
        }
    }

    HfRegion {
        r_id: v.r_id.clone(),
        kind,
        y: px(band_y),
        height: px(band_h),
        primitives: prims,
    }
}
