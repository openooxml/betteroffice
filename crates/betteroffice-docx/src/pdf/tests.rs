use docx_layout::display_list::Primitive;
use docx_layout::text_placement::{
    FontSpecCache, PlacementEvent, PreparedGlyphRun, PreparedText, place_glyph_run, place_text,
};
use ooxml_pdf::{ArtifactKind, GlyphRun, LinkTarget, Op};
use serde_json::json;

use super::adapter::{Resources, paint_page};
use super::geometry::PT;
use super::{Document, PdfOptions};
use crate::{DisplayList, Error};

const TEXT: &str = "Latin text";
const LINK: &str = "https://example.com/docx";

fn document(with_header_and_link: bool, two_pages: bool) -> Document {
    let run = format!("<w:r><w:t>{TEXT}</w:t></w:r>");
    let (body, header) = if with_header_and_link {
        (
            format!(r#"<w:p><w:hyperlink r:id="link">{run}</w:hyperlink></w:p>"#),
            r#"<w:headerReference w:type="default" r:id="head"/>"#,
        )
    } else {
        (format!("<w:p>{run}</w:p>"), "")
    };
    let second = if two_pages {
        r#"<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Second page</w:t></w:r></w:p>"#
    } else {
        ""
    };
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned()),
        ("word/_rels/document.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="link" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{LINK}" TargetMode="External"/><Relationship Id="head" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>"#)),
        ("word/document.xml", format!(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>{body}{second}<w:sectPr>{header}<w:pgSz w:w="10080" w:h="12960"/><w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="1080" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr></w:body></w:document>"#)),
        ("word/header1.xml", r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Header text</w:t></w:r></w:p></w:hdr>"#.to_owned()),
    ];
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let options = crate::OpenOptions::default();
    #[cfg(feature = "fonts")]
    let options = crate::OpenOptions {
        font_source: crate::fonts::FontSource::Backstop,
        ..options
    };
    let mut document = Document::open_with_options(&bytes, &options).unwrap();
    document
        .register_font(
            "Calibri",
            false,
            false,
            ooxml_text::base_latin_face(false, false),
        )
        .unwrap();
    document
}

fn model(document: &Document, options: &PdfOptions) -> ooxml_pdf::Document {
    document
        .with_pdf_display_list(options, |list, aliases, report| {
            document
                .pdf_model(list, options, aliases, report)
                .map(|(model, _)| model)
        })
        .unwrap()
}

fn runs(ops: &[Op]) -> impl Iterator<Item = &GlyphRun> {
    ops.iter().filter_map(|op| match op {
        Op::GlyphRun(run) => Some(run),
        _ => None,
    })
}

#[cfg(feature = "raster")]
#[test]
fn page_count_and_dimensions_match_png() {
    let document = document(false, true);
    let model = model(&document, &PdfOptions::default());
    let options = crate::RenderOptions::default();
    assert_eq!(model.pages.len(), 2);
    for (index, page) in model.pages.iter().enumerate() {
        let png = document
            .render_png(crate::PngTarget { page: index }, &options)
            .unwrap();
        let width = u32::from_be_bytes(png.bytes[16..20].try_into().unwrap());
        let height = u32::from_be_bytes(png.bytes[20..24].try_into().unwrap());
        assert_eq!(
            (page.width, page.height),
            (width as f32 * PT, height as f32 * PT)
        );
    }
    assert!(matches!(
        document.render_png(crate::PngTarget { page: 2 }, &options),
        Err(Error::Render(error)) if error == "page ordinal 2 is out of range"
    ));
}

#[test]
fn latin_text_preserves_glyph_positions_and_reading_order() {
    let document = document(false, false);
    let options = PdfOptions::default();
    document
        .with_pdf_display_list(&options, |list, mut aliases, _| {
            let mut registry = document.fonts.lock().unwrap();
            document.prepare_display_fonts(
                &mut registry,
                list,
                0,
                Default::default(),
                false,
                &mut aliases,
            )?;
            let chains = crate::render_layout::display_font_chains(&registry.chains, aliases);
            let mut page = list.pages[0].clone();
            let mut resources = Resources::new(None, None, None);
            let produced = paint_page(&page, 0, &registry.store, &chains, &mut resources)?;
            let mut ordered: Vec<_> = runs(&produced.ops).collect();
            ordered.sort_by_key(|run| run.reading_index);
            assert_eq!(
                ordered
                    .iter()
                    .map(|run| run.text.as_str())
                    .collect::<String>(),
                TEXT
            );
            assert_positions(&page.primitives, &produced.ops, &registry.store, &chains);

            for primitive in &mut page.primitives {
                if let Primitive::GlyphRun(run) = primitive {
                    let first = &run.glyphs[0];
                    *primitive = serde_json::from_value(json!({
                    "kind": "text", "text": run.text, "color": run.color,
                    "x": first.x, "baselineY": first.y, "font": format!("{}px Calibri", run.size),
                    "width": run.glyphs.iter().map(|glyph| glyph.advance).sum::<f64>(),
                })).unwrap();
                }
            }
            assert!(
                page.primitives
                    .iter()
                    .any(|primitive| matches!(primitive, Primitive::Text(_)))
            );
            let produced = paint_page(&page, 0, &registry.store, &chains, &mut resources)?;
            assert_positions(&page.primitives, &produced.ops, &registry.store, &chains);
            Ok(())
        })
        .unwrap();
}

fn assert_positions(
    primitives: &[Primitive],
    ops: &[Op],
    fonts: &ooxml_text::FontStore,
    chains: &docx_layout::text_placement::FontChains,
) {
    let mut expected = Vec::new();
    let mut specs = FontSpecCache::default();
    for primitive in primitives {
        let mut collect = |event: PlacementEvent<'_>| {
            if let PlacementEvent::Glyph(glyph) = event {
                expected.push((glyph.id, glyph.x * PT, glyph.y * PT));
            }
            Ok(())
        };
        match primitive {
            Primitive::Text(run) => {
                let font = specs.font(&run.font).unwrap();
                let prepared = PreparedText::new(run, &font, |_| Ok(())).unwrap();
                place_text(&prepared, fonts, chains, &mut collect).unwrap();
            }
            Primitive::GlyphRun(run) => {
                let prepared = PreparedGlyphRun::new(run, |_| Ok(())).unwrap().unwrap();
                place_glyph_run(&prepared, &mut collect).unwrap();
            }
            _ => {}
        }
    }
    let actual: Vec<_> = runs(ops)
        .flat_map(|run| {
            run.glyphs.iter().map(|glyph| {
                (
                    u32::from(glyph.id),
                    run.origin.x + glyph.x,
                    run.origin.y + glyph.y,
                )
            })
        })
        .collect();
    assert_eq!(actual.len(), expected.len());
    assert!(!actual.is_empty());
    for ((id, x, y), (expected_id, expected_x, expected_y)) in actual.into_iter().zip(expected) {
        assert_eq!(id, expected_id);
        assert!((x - expected_x).abs() < 0.0001);
        assert!((y - expected_y).abs() < 0.0001);
    }
}

#[test]
fn hyperlink_has_a_run_box_and_header_has_an_artifact() {
    let document = document(true, false);
    let model = model(&document, &PdfOptions::default());
    let page = &model.pages[0];
    let mut linked = String::new();
    for (index, op) in page.ops.iter().enumerate() {
        let Op::Link {
            rects,
            target: LinkTarget::Uri(uri),
        } = op
        else {
            continue;
        };
        assert_eq!(uri, LINK);
        let start = page.ops[..index]
            .iter()
            .rposition(|op| matches!(op, Op::PushState))
            .unwrap();
        for run in runs(&page.ops[start..index]) {
            linked.push_str(&run.text);
            assert!(rects.iter().any(|rect| run.glyphs.iter().all(|glyph| {
                let x = run.origin.x + glyph.x;
                let y = run.origin.y + glyph.y;
                x >= rect.x && x <= rect.x + rect.width && y >= rect.y && y <= rect.y + rect.height
            })));
        }
    }
    assert_eq!(linked, TEXT);
    let header = page
        .artifacts
        .iter()
        .filter(|artifact| artifact.kind == ArtifactKind::Header)
        .flat_map(|artifact| runs(&page.ops[artifact.ops.clone()]))
        .map(|run| run.text.as_str())
        .collect::<String>();
    assert_eq!(header, "Header text");
}

#[test]
fn export_writes_pdf_and_can_select_one_page() {
    let document = document(false, true);
    let all = document.export_pdf(&PdfOptions::default()).unwrap();
    assert!(all.bytes.starts_with(b"%PDF-"));
    let options = PdfOptions::default().pages([1]);
    let selected = document.export_pdf(&options).unwrap();
    assert!(selected.bytes.starts_with(b"%PDF-"));
    assert!(
        selected
            .bytes
            .windows(b"/Count 1".len())
            .any(|bytes| bytes == b"/Count 1")
    );
    let model = model(&document, &options);
    assert_eq!(model.pages.len(), 1);
    assert_eq!(
        runs(&model.pages[0].ops)
            .map(|run| run.text.as_str())
            .collect::<String>(),
        "Second page"
    );
}

#[test]
fn non_finite_supplied_glyph_is_a_render_error() {
    let document = document(false, false);
    let mut list: DisplayList = serde_json::from_value(json!({
        "pages": [{
            "pageIndex": 0, "width": 96, "height": 96,
            "primitives": [{
                "kind": "glyphRun", "fontId": 0, "size": 12, "color": "#000000", "text": "a",
                "glyphs": [{"id": 1, "x": 1, "y": 2, "cluster": 0, "advance": 3}]
            }]
        }]
    }))
    .unwrap();
    let Primitive::GlyphRun(run) = &mut list.pages[0].primitives[0] else {
        panic!("expected glyph run")
    };
    run.glyphs[0].y = f64::INFINITY;
    assert!(matches!(
        document.pdf_model(&list, &PdfOptions::default(), Default::default(), Vec::new()),
        Err(Error::Render(message)) if message.contains("non-finite")
    ));
}
