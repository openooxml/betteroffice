#[cfg(feature = "raster")]
use docx_layout::display_list::Primitive;
#[cfg(feature = "raster")]
use docx_layout::text_placement::{
    FontSpecCache, PlacementEvent, PreparedGlyphRun, PreparedText, place_glyph_run, place_text,
};
#[cfg(feature = "raster")]
use ooxml_pdf::{ArtifactKind, GlyphRun};
use ooxml_pdf::{LinkTarget, Op};
use serde_json::json;

use super::PdfOptions;
use super::adapter::{Resources, paint_page};
use super::geometry::PT;
#[cfg(feature = "raster")]
use crate::DisplayList;
use crate::{Document, Error};

const TEXT: &str = "Latin text";
const LINK: &str = "https://example.com/docx";
#[cfg(feature = "raster")]
const BASE_LATIN: &str = "12px BetterOffice Base Latin";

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
    #[cfg(feature = "fonts")]
    let document = Document::open_with_options(
        &bytes,
        &crate::OpenOptions {
            font_source: crate::fonts::FontSource::Backstop,
            ..Default::default()
        },
    )
    .unwrap();
    #[cfg(not(feature = "fonts"))]
    let document = Document::open(&bytes).unwrap();
    #[cfg(feature = "raster")]
    let mut document = document;
    #[cfg(feature = "raster")]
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

#[cfg(feature = "raster")]
fn model(document: &Document, options: &PdfOptions) -> ooxml_pdf::Document {
    document
        .with_pdf_display_list(options, |list, aliases, report| {
            document
                .pdf_model(list, options, aliases, report, false)
                .map(|(model, ..)| model)
        })
        .unwrap()
}

#[cfg(feature = "raster")]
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

#[cfg(feature = "raster")]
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

#[cfg(feature = "raster")]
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

#[cfg(feature = "raster")]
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

#[cfg(feature = "raster")]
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
    document
        .with_pdf_display_list(&options, |list, _, _| {
            assert!(list.pages[0].unbuilt);
            assert!(!list.pages[1].unbuilt);
            Ok(())
        })
        .unwrap();
    let model = model(&document, &options);
    assert_eq!(model.pages.len(), 1);
    assert_eq!(
        runs(&model.pages[0].ops)
            .map(|run| run.text.as_str())
            .collect::<String>(),
        "Second page"
    );
}

#[cfg(feature = "raster")]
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
        document.pdf_model(
            &list,
            &PdfOptions::default(),
            Default::default(),
            Vec::new(),
            false,
        ),
        Err(Error::Render(message)) if message.contains("non-finite")
    ));
}

fn display_page(primitives: Vec<serde_json::Value>) -> crate::DisplayPage {
    serde_json::from_value(json!({
        "pageIndex": 0, "width": 96, "height": 96, "primitives": primitives,
    }))
    .unwrap()
}

pub(super) fn shape(w: i32, h: i32) -> serde_json::Value {
    json!({
        "kind": "shape", "x": 10, "y": 10, "w": w, "h": h, "fill": "#000000",
        "geometryPath": [
            {"type": "move", "x": 10, "y": 10}, {"type": "line", "x": 20, "y": 20},
            {"type": "line", "x": 10, "y": 20}, {"type": "close"}
        ],
    })
}

fn image(reference: &str, width: f32, height: f32) -> serde_json::Value {
    json!({
        "kind": "image", "relId": reference, "x": 10, "y": 10, "w": width, "h": height,
    })
}

fn paint_display(
    page: &crate::DisplayPage,
    resources: &mut Resources<'_>,
) -> crate::Result<ooxml_pdf::Page> {
    paint_page(page, 0, &Default::default(), &Default::default(), resources)
}

#[test]
fn empty_page_selection_is_invalid() {
    let document = document(false, false);
    assert!(matches!(
        document.export_pdf(&PdfOptions::default().pages([])),
        Err(Error::Export(failure)) if failure.code == crate::structured::ExportFailureCode::InvalidOptions
    ));
    assert!(matches!(
        PdfOptions::default().pages([1]).validate(1),
        Err(Error::Export(failure))
            if failure.code == crate::structured::ExportFailureCode::InvalidOptions
                && failure.message == "page 1 is out of range for 1 pages"
    ));
}

#[test]
fn writer_receives_the_memory_and_output_limits() {
    let options = PdfOptions::default().max_bytes(4096).write_options();
    assert_eq!(options.max_memory, Some(super::budget::MAX_WRITER_MEMORY));
    assert_eq!(options.max_bytes, Some(4096));
}

#[test]
fn empty_clips_skip_invalid_primitives() {
    let mut off_page = shape(10, 10);
    off_page["fill"] = json!("invalid");
    off_page["clipGroup"] = json!({"clip": {"x": 100, "y": 0, "w": 10, "h": 10}});
    let mut zero_area = off_page.clone();
    zero_area["clipGroup"] = json!({"clip": {"x": 10, "y": 0, "w": 0, "h": 10}});
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![off_page, zero_area]), &mut resources).unwrap();
    assert_eq!(output.ops.len(), 1);
    assert!(resources.warnings.is_empty());
}

#[test]
fn shape_geometry_accepts_signed_dimensions_and_requires_a_drawable_path() {
    let mut resources = Resources::new(None, None, None);
    paint_display(&display_page(vec![shape(-10, -10)]), &mut resources).unwrap();
    let mut empty = shape(10, 10);
    empty["geometryPath"] = json!([]);
    assert!(matches!(
        paint_display(&display_page(vec![empty]), &mut resources),
        Err(Error::Render(message)) if message.contains("no drawable commands")
    ));
}

#[test]
fn degenerate_shape_gradients_return_a_render_error() {
    let mut resources = Resources::new(None, None, None);
    for (kind, w, h, angle) in [
        ("linear", 0.0, 10, 0),
        ("linear", 3.4e38, 10, 30),
        ("linear", 10.0, 0, 90),
        ("radial", 0.0, 0, 0),
        ("radial", 1e-40, 0, 0),
        ("path", -10.0, -5, 0),
    ] {
        let mut primitive = shape(0, h);
        primitive["w"] = json!(w);
        primitive["fillPaint"] = json!({"kind": "gradient", "gradientType": kind, "angle": angle});
        assert!(matches!(
            paint_display(&display_page(vec![primitive]), &mut resources),
            Err(Error::Render(message)) if message == "invalid shape gradient"
        ));
    }
}

#[test]
fn gradient_size_limit_uses_layout_pixels() {
    let mut resources = Resources::new(None, None, None);
    for (kind, width) in [("linear", 5.0 / 16384.0), ("radial", 5.0 / 8192.0)] {
        let mut primitive = shape(0, 0);
        primitive["w"] = json!(width);
        primitive["fillPaint"] = json!({"kind": "gradient", "gradientType": kind});
        paint_display(&display_page(vec![primitive]), &mut resources).unwrap();
    }
}

#[test]
fn link_whitespace_is_trimmed_and_internal_destinations_are_deferred() {
    let mut external = shape(10, 10);
    external["href"] = json!(format!("  {LINK}  "));
    external["field"] = json!({"type": "PAGE"});
    let mut internal = shape(10, 10);
    internal["href"] = json!(" #bookmark ");
    let mut other = shape(10, 10);
    other["href"] = json!("#other");
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(
        &display_page(vec![external, internal.clone(), internal.clone(), other]),
        &mut resources,
    )
    .unwrap();
    let links: Vec<_> = output
        .ops
        .iter()
        .filter_map(|op| match op {
            Op::Link { target, .. } => Some(target),
            _ => None,
        })
        .collect();
    assert_eq!(links, [&LinkTarget::Uri(LINK.to_owned())]);
    assert!(output.artifacts.is_empty());

    let next = paint_page(
        &display_page(vec![internal.clone(), internal]),
        1,
        &Default::default(),
        &Default::default(),
        &mut resources,
    )
    .unwrap();
    assert!(!next.ops.iter().any(|op| matches!(op, Op::Link { .. })));
    assert_eq!(
        resources.warnings,
        [(0, "bookmark"), (0, "other"), (1, "bookmark")].map(|(page, name)| {
            super::PdfWarning {
                page: Some(page),
                kind: super::PdfWarningKind::DestinationMissing { name: name.into() },
            }
        })
    );
}

#[test]
fn word_deleted_picture_paints_an_author_colored_horizontal_strike() {
    let mut picture = image(&inline_picture("image/png", &png_pixel()), 20.0, 10.0);
    picture["revision"] = json!({
        "author": "Ann", "date": "", "revisionId": "1", "kind": "del",
        "revisionColor": "#0078D4",
    });
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![picture]), &mut resources).unwrap();
    let strokes: Vec<_> = output
        .ops
        .iter()
        .filter_map(|op| match op {
            Op::StrokePath {
                path,
                stroke,
                paint,
            } => Some((path, stroke.width, paint)),
            _ => None,
        })
        .collect();
    assert_eq!(
        strokes,
        [(
            &super::geometry::line((10.0, 15.0), (30.0, 15.0)),
            2.0 * PT,
            &super::geometry::paint("#0078D4", 1.0).unwrap(),
        )]
    );
}

#[test]
fn ellipse_placeholder_stroke_is_inset_and_clipped() {
    let mut oval = image("missing", 10.0, 10.0);
    oval["shapeType"] = json!("ellipse");
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![oval.clone()]), &mut resources).unwrap();
    let (clip, stroke) = output
        .ops
        .windows(2)
        .find_map(|ops| match ops {
            [
                Op::Clip { path: clip, .. },
                Op::StrokePath { path: stroke, .. },
            ] => Some((clip, stroke)),
            _ => None,
        })
        .expect("expected an oval clip and inset stroke");
    assert_ne!(clip, stroke);
    assert_eq!(
        stroke.0[0],
        ooxml_pdf::PathSeg::MoveTo(ooxml_pdf::Point {
            x: 19.5 * PT,
            y: 15.0 * PT
        })
    );
    oval["w"] = json!(1);
    let output = paint_display(&display_page(vec![oval]), &mut resources).unwrap();
    let [
        Op::FillPath {
            paint: ooxml_pdf::Paint::Solid(color),
            ..
        },
    ] = &output.ops[2..3]
    else {
        panic!("expected a solid oval placeholder");
    };
    assert_eq!((color.r, color.g, color.b, color.a), (191, 191, 191, 255));
    assert_eq!(output.ops.len(), 4);
}

#[test]
fn malformed_encoded_image_never_reaches_the_writer() {
    use base64::{Engine as _, engine::general_purpose::STANDARD};

    let reference = format!(
        "data:image/png;base64,{}",
        STANDARD.encode(b"\x89PNG\r\n\x1a\n")
    );
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(
        &display_page(vec![image(&reference, 10.0, 10.0)]),
        &mut resources,
    )
    .unwrap();
    assert!(!output.ops.iter().any(|op| matches!(op, Op::Image { .. })));
    assert_eq!(
        resources.warnings[0].kind,
        super::PdfWarningKind::ImageUndecodable
    );
}

#[cfg(feature = "raster")]
#[test]
fn metafile_placeholder_is_not_rasterized() {
    use base64::{Engine as _, engine::general_purpose::STANDARD};

    let markup = ooxml_metafile::placeholder_svg(30.0, 40.0);
    let reference = format!("data:image/svg+xml;base64,{}", STANDARD.encode(markup));
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(
        &display_page(vec![image(&reference, 10.0, 10.0)]),
        &mut resources,
    )
    .unwrap();
    assert!(!output.ops.iter().any(|op| matches!(op, Op::Image { .. })));
    assert_eq!(resources.warnings.len(), 1);
    assert_eq!(
        resources.warnings[0].kind,
        super::PdfWarningKind::ImageUndecodable
    );
}

#[cfg(feature = "raster")]
fn glyph(text: &str, cluster: u32) -> serde_json::Value {
    json!({
        "kind": "glyphRun", "fontId": ooxml_text::FontId::base_latin(false, false).to_u32(),
        "size": 12, "color": "#000000", "text": text,
        "glyphs": [{"id": 1, "x": 1, "y": 10, "cluster": cluster, "advance": 3}],
    })
}

#[cfg(feature = "raster")]
#[test]
fn reading_order_follows_the_story_with_watermark_after_body() {
    let glyph_at = |text, pos| {
        let mut run = glyph(text, 0);
        run["docStart"] = json!(pos);
        run
    };
    let mut rtl_marker = glyph("RTL marker", 0);
    rtl_marker["listMarker"] = json!(true);
    rtl_marker["fragmentDocStart"] = json!(29);
    let mut section = display_page(vec![
        glyph("watermark", 0),
        glyph_at("later", 20),
        glyph("marker", 0),
        glyph_at("paragraph", 10),
        rtl_marker,
        glyph_at("RTL last", 32),
        glyph_at("RTL first", 30),
    ]);
    section.watermark_primitive_count = Some(1);
    let mut page_field = glyph_at("second header", 2);
    page_field["field"] = json!({"type": "PAGE"});
    section.header = Some(
        serde_json::from_value(json!({
            "rId": "h", "kind": "header", "y": 0, "height": 10,
            "primitives": [page_field, glyph_at("first header", 1)],
        }))
        .unwrap(),
    );
    section.note_areas = serde_json::from_value(json!([{
        "primitives": [glyph_at("second note", 2), glyph_at("first note", 1)],
    }]))
    .unwrap();
    let footer_run = |text, order| {
        let mut run = glyph(text, 0);
        run["logicalOrder"] = json!(order);
        run
    };
    section.footer = Some(
        serde_json::from_value(json!({
            "rId": "f", "kind": "footer", "y": 80, "height": 10,
            "primitives": [footer_run("second footer", 1), footer_run("first footer", 0)],
        }))
        .unwrap(),
    );
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&section, &mut resources).unwrap();
    let mut ordered: Vec<_> = runs(&output.ops).collect();
    ordered.sort_by_key(|run| run.reading_index);
    assert_eq!(
        ordered
            .iter()
            .map(|run| run.text.as_str())
            .collect::<Vec<_>>(),
        [
            "marker",
            "paragraph",
            "later",
            "RTL marker",
            "RTL first",
            "RTL last",
            "watermark",
            "first header",
            "second header",
            "first footer",
            "second footer",
            "first note",
            "second note"
        ],
    );
    assert_eq!(output.artifacts[0].kind, ArtifactKind::Other);
    assert_eq!(output.artifacts[1].kind, ArtifactKind::PageNumber);
}

#[cfg(feature = "raster")]
#[test]
fn overlapping_glyph_clusters_use_one_full_span_cluster() {
    let mut primitive = glyph("ab", 0);
    primitive["glyphs"].as_array_mut().unwrap().extend([
        json!({"id": 2, "x": 4, "y": 10, "cluster": 1, "advance": 3}),
        json!({"id": 3, "x": 7, "y": 10, "cluster": 0, "advance": 3}),
    ]);
    let page = display_page(vec![primitive.clone(), primitive]);
    let mut resources = Resources::new(None, None, None);
    for index in 0..2 {
        let output = paint_page(
            &page,
            index,
            &Default::default(),
            &Default::default(),
            &mut resources,
        )
        .unwrap();
        let placed: Vec<_> = runs(&output.ops).collect();
        assert_eq!(placed.len(), 2);
        for run in placed {
            assert_eq!(run.text, "ab");
            assert_eq!(
                run.clusters,
                [ooxml_pdf::Cluster {
                    glyphs: 0..3,
                    text: 0..2,
                }]
            );
            assert_eq!(
                run.glyphs.iter().map(|glyph| glyph.id).collect::<Vec<_>>(),
                [1, 2, 3]
            );
        }
    }
    assert!(resources.warnings.is_empty());
    assert_eq!(resources.unmapped_runs, 0);
}

#[cfg(feature = "raster")]
#[test]
fn rtl_glyph_clusters_follow_drawing_order() {
    let mut malformed = glyph("éx", 2);
    malformed["bidiLevel"] = json!(2);
    malformed["glyphs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id": 2, "x": 4, "y": 10, "cluster": 0, "advance": 3}));
    let mut valid = malformed.clone();
    valid["bidiLevel"] = json!(1);
    valid["rtl"] = json!(true);
    valid["glyphs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id": 4, "x": 4, "y": 10, "cluster": 0, "advance": 0}));
    malformed["glyphs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id": 3, "x": 7, "y": 10, "cluster": 1, "advance": 3}));
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![malformed, valid]), &mut resources).unwrap();
    let placed: Vec<_> = runs(&output.ops).collect();
    assert_eq!(placed[0].level, 2);
    assert!(placed[0].text.is_empty());
    assert_eq!(
        placed[0].clusters,
        [ooxml_pdf::Cluster {
            glyphs: 0..3,
            text: 0..0,
        }]
    );
    assert_eq!(placed[0].glyphs.len(), 3);
    assert_eq!(
        resources.warnings,
        [super::PdfWarning {
            page: Some(0),
            kind: super::PdfWarningKind::TextUnmapped,
        }]
    );
    assert_eq!(resources.unmapped_runs, 1);
    assert_eq!(placed[1].text, "éx");
    assert_eq!(placed[1].level, 1);
    assert_eq!(
        placed[1]
            .glyphs
            .iter()
            .map(|glyph| glyph.id)
            .collect::<Vec<_>>(),
        [1, 2, 4]
    );
    assert_eq!(
        placed[1].clusters,
        [
            ooxml_pdf::Cluster {
                glyphs: 0..1,
                text: 2..3,
            },
            ooxml_pdf::Cluster {
                glyphs: 1..3,
                text: 0..2,
            },
        ]
    );
}

#[cfg(feature = "raster")]
#[test]
fn single_segment_text_is_limited_to_its_source_span() {
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![glyph("éx", 2)]), &mut resources).unwrap();
    let run = runs(&output.ops).next().unwrap();
    assert_eq!(run.text, "x");
    assert_eq!(run.clusters[0].text, 0..1);
}

#[cfg(feature = "raster")]
#[test]
fn translucent_synthetic_bold_uses_an_isolated_round_stroke() {
    let mut bold = glyph("a", 0);
    bold["syntheticBold"] = json!(true);
    bold["opacity"] = json!(0.5);
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![bold]), &mut resources).unwrap();
    let (opacity, run) = output
        .ops
        .iter()
        .find_map(|op| match op {
            Op::Group { opacity, ops } => Some((opacity, runs(ops).next().unwrap())),
            _ => None,
        })
        .unwrap();
    assert_eq!(*opacity, 0.5);
    assert!(
        matches!(&run.mode, ooxml_pdf::TextMode::FillStroke(stroke) if stroke.join == ooxml_pdf::LineJoin::Round)
    );
    assert!(matches!(&run.paint, ooxml_pdf::Paint::Solid(color) if color.a == 255));
}

pub(super) fn inline_picture(mime: &str, bytes: &[u8]) -> String {
    use base64::{Engine as _, engine::general_purpose::STANDARD};

    format!("data:{mime};base64,{}", STANDARD.encode(bytes))
}

pub(super) fn png_pixel() -> Vec<u8> {
    let mut bytes = Vec::new();
    let mut encoder = png::Encoder::new(&mut bytes, 1, 1);
    encoder.set_color(png::ColorType::Rgba);
    encoder.set_depth(png::BitDepth::Eight);
    encoder
        .write_header()
        .unwrap()
        .write_image_data(&[0, 0, 0, 255])
        .unwrap();
    bytes
}

#[test]
fn retained_image_bytes_are_capped_across_pages() {
    let png = png_pixel();
    let encoded = inline_picture("image/png", &png);
    let inputs = [
        ("registered".to_owned(), png.len() as u64),
        #[cfg(feature = "raster")]
        {
            let svg = br#"<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"><rect width="4" height="4"/></svg>"#;
            let (pixels, _) = ooxml_raster::svg::parse(svg).unwrap().render().unwrap();
            (inline_picture("image/svg+xml", svg), pixels.len() as u64)
        },
    ];
    let images = std::collections::HashMap::from([("registered".to_owned(), png)]);
    let mut resources = Resources::new(None, None, Some(&images));
    assert_eq!(
        resources.image_bytes_left,
        super::budget::MAX_IMAGE_CACHE_BYTES
    );
    resources.image_bytes_left = inputs.iter().map(|(_, bytes)| bytes).sum();
    let fonts = Default::default();
    let chains = Default::default();
    for (index, (reference, _)) in inputs.iter().enumerate() {
        let page = display_page(vec![image(reference, 10.0, 10.0)]);
        let output = paint_page(&page, index as u32, &fonts, &chains, &mut resources).unwrap();
        assert!(output.ops.iter().any(|op| matches!(op, Op::Image { .. })));
    }
    assert_eq!(resources.image_bytes_left, 0);

    let page = display_page(vec![
        image("registered", 10.0, 10.0),
        image(&encoded, 10.0, 10.0),
    ]);
    let index = inputs.len() as u32;
    let output = paint_page(&page, index, &fonts, &chains, &mut resources).unwrap();
    assert_eq!(
        output
            .ops
            .iter()
            .filter(|op| matches!(op, Op::Image { .. }))
            .count(),
        1
    );
    assert!(output.ops.iter().any(|op| matches!(
        op, Op::FillPath { paint: ooxml_pdf::Paint::Solid(color), .. }
            if (color.r, color.g, color.b, color.a) == (242, 242, 242, 255)
    )));
    assert_eq!(resources.document.images.len(), inputs.len());
    assert_eq!(
        resources.warnings.last(),
        Some(&super::PdfWarning {
            page: Some(index),
            kind: super::PdfWarningKind::ImageUndecodable,
        })
    );
}

#[test]
fn picture_paint_nulls_use_default_crop_stretch_and_opacity() {
    let mut primitive = shape(10, 10);
    primitive["fillPaint"] = json!({
        "kind": "picture", "pictureSrc": inline_picture("image/png", &png_pixel()),
        "pictureOpacity": null, "pictureStretchRect": {"left": null},
        "pictureSrcRect": {"top": null},
    });
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![primitive]), &mut resources).unwrap();
    let rect = output
        .ops
        .iter()
        .find_map(|op| match op {
            Op::Image { rect, opacity, .. } if *opacity == 1.0 => Some(rect),
            _ => None,
        })
        .unwrap();
    assert_eq!(
        (rect.x, rect.y, rect.width, rect.height),
        (10.0 * PT, 10.0 * PT, 10.0 * PT, 10.0 * PT)
    );
}

#[cfg(feature = "raster")]
fn text_run(text: &str, font: &str) -> serde_json::Value {
    json!({
        "kind": "text", "text": text, "font": font, "width": 60,
        "x": 1, "baselineY": 10, "color": "#000000",
    })
}

#[cfg(feature = "raster")]
#[test]
fn glyph_budget_is_cumulative_and_resets_per_page() {
    let mut leader = text_run("\t", BASE_LATIN);
    leader["leaderGlyphs"] = json!({"glyph": ".", "count": 600_000, "advance": 0});
    let single = display_page(vec![leader.clone()]);
    let mut resources = Resources::new(None, None, None);
    paint_display(&single, &mut resources).unwrap();
    paint_display(&single, &mut resources).unwrap();
    assert!(matches!(
        paint_display(&display_page(vec![leader.clone(), leader]), &mut resources),
        Err(Error::Render(error)) if error.contains("glyph budget")
    ));
}

#[cfg(feature = "raster")]
#[test]
fn adjacent_runs_with_the_same_cell_clip_share_one_clip() {
    let clip = |x| json!({"clip": {"x": x, "y": 0, "w": 50, "h": 20}});
    let mut first = glyph("a", 0);
    first["clipGroup"] = clip(0);
    let mut second = glyph("b", 0);
    second["clipGroup"] = clip(0);
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![first, second]), &mut resources).unwrap();
    let clips: Vec<usize> = output
        .ops
        .iter()
        .enumerate()
        .filter_map(|(index, op)| matches!(op, Op::Clip { .. }).then_some(index))
        .collect();
    assert_eq!(clips.len(), 1);
    assert!(matches!(output.ops[clips[0] - 1], Op::PushState));
    let placed: Vec<usize> = output
        .ops
        .iter()
        .enumerate()
        .filter_map(|(index, op)| matches!(op, Op::GlyphRun(_)).then_some(index))
        .collect();
    assert_eq!(placed.len(), 2);
    assert!(placed.iter().all(|index| *index > clips[0]));
    assert!(matches!(output.ops.last(), Some(Op::PopState)));

    let mut first = glyph("a", 0);
    first["clipGroup"] = clip(0);
    let mut second = glyph("b", 0);
    second["clipGroup"] = clip(10);
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![first, second]), &mut resources).unwrap();
    assert_eq!(
        output
            .ops
            .iter()
            .filter(|op| matches!(op, Op::Clip { .. }))
            .count(),
        2
    );
}

#[cfg(feature = "raster")]
fn glyph_word(text: &str, doc_start: i64, x: f64) -> serde_json::Value {
    let glyphs: Vec<_> = text
        .char_indices()
        .map(|(index, _)| {
            json!({"id": 1, "x": x + index as f64 * 3.0, "y": 10, "cluster": index, "advance": 3})
        })
        .collect();
    json!({
        "kind": "glyphRun", "fontId": ooxml_text::FontId::base_latin(false, false).to_u32(),
        "size": 12, "color": "#000000", "text": text, "docStart": doc_start,
        "docEnd": doc_start + text.len() as i64, "lineIndex": 0, "glyphs": glyphs,
    })
}

#[cfg(feature = "raster")]
fn painted(primitives: Vec<serde_json::Value>) -> ooxml_pdf::Page {
    let mut resources = Resources::new(None, None, None);
    paint_display(&display_page(primitives), &mut resources).unwrap()
}

#[cfg(feature = "raster")]
#[test]
fn adjacent_glyph_runs_merge_into_one_run() {
    let (page, _) = written_page(&display_page(vec![
        glyph_word("ab", 0, 1.0),
        glyph_word("cd", 2, 7.0),
        glyph_word("ef", 4, 13.0),
    ]));
    let placed: Vec<_> = runs(&page.ops).collect();
    assert_eq!(placed.len(), 1);
    let run = placed[0];
    assert_eq!(run.text, "abcdef");
    assert_eq!(run.reading_index, 0);
    assert_eq!(
        run.glyphs
            .iter()
            .map(|glyph| (
                (run.origin.x + glyph.x) / PT,
                (run.origin.y + glyph.y) / PT,
                glyph.advance / PT
            ))
            .collect::<Vec<_>>(),
        [1.0, 4.0, 7.0, 10.0, 13.0, 16.0]
            .into_iter()
            .map(|x| (x, 10.0, 3.0))
            .collect::<Vec<_>>()
    );
    assert_eq!(
        run.clusters,
        (0..6)
            .map(|index| ooxml_pdf::Cluster {
                glyphs: index..index + 1,
                text: index..index + 1,
            })
            .collect::<Vec<_>>()
    );
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_for_different_font() {
    let mut second = glyph_word("cd", 2, 7.0);
    second["fontId"] = json!(ooxml_text::FontId::base_latin(true, false).to_u32());
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), second]).ops).count(),
        2
    );
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_for_different_size() {
    let mut second = glyph_word("cd", 2, 7.0);
    second["size"] = json!(13);
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), second]).ops).count(),
        2
    );
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_for_different_colour() {
    let mut second = glyph_word("cd", 2, 7.0);
    second["color"] = json!("#ff0000");
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), second]).ops).count(),
        2
    );
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_for_different_baseline_or_line() {
    let mut baseline = glyph_word("cd", 2, 7.0);
    for glyph in baseline["glyphs"].as_array_mut().unwrap() {
        glyph["y"] = json!(20);
    }
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), baseline]).ops).count(),
        2
    );
    let mut line = glyph_word("cd", 2, 7.0);
    line["lineIndex"] = json!(1);
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), line]).ops).count(),
        2
    );
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_for_different_cell_or_clip() {
    let cell = |col| json!({"row": 0, "col": col, "rowSpan": 1, "colSpan": 1});
    let mut first = glyph_word("ab", 0, 1.0);
    first["cell"] = cell(0);
    let mut second = glyph_word("cd", 2, 7.0);
    second["cell"] = cell(1);
    assert_eq!(runs(&painted(vec![first, second]).ops).count(), 2);
    let mut clipped = glyph_word("cd", 2, 7.0);
    clipped["clipGroup"] = json!({"clip": {"x": 0, "y": 0, "w": 50, "h": 20}});
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), clipped]).ops).count(),
        2
    );
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_for_different_transform() {
    let mut second = glyph_word("cd", 2, 7.0);
    second["rotationDeg"] = json!(45);
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), second]).ops).count(),
        2
    );
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_for_different_level() {
    let mut second = glyph_word("cd", 2, 7.0);
    second["bidiLevel"] = json!(1);
    second["rtl"] = json!(true);
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), second]).ops).count(),
        2
    );
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_across_a_link() {
    let mut second = glyph_word("cd", 2, 7.0);
    second["href"] = json!(LINK);
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), second]).ops).count(),
        2
    );
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_across_a_field_boundary() {
    let mut second = glyph_word("cd", 2, 7.0);
    second["field"] = json!({"type": "PAGE"});
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), second]).ops).count(),
        2
    );
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_for_non_contiguous_source() {
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), glyph_word("cd", 10, 7.0)]).ops).count(),
        2
    );
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_with_another_op_between() {
    assert_eq!(
        runs(
            &painted(vec![
                glyph_word("ab", 0, 1.0),
                shape(10, 10),
                glyph_word("cd", 2, 7.0),
            ])
            .ops
        )
        .count(),
        2
    );
}

#[cfg(feature = "raster")]
#[test]
fn glyphless_source_space_is_kept_in_the_merged_run() {
    let mut space = glyph_word(" ", 5, 16.0);
    space["glyphs"] = json!([]);
    let (page, _) = written_page(&display_page(vec![
        glyph_word("hello", 0, 1.0),
        space,
        glyph_word("world", 6, 19.0),
    ]));
    let placed: Vec<_> = runs(&page.ops).collect();
    assert_eq!(placed.len(), 1);
    assert_eq!(placed[0].text, "hello world");
    assert!(placed[0].clusters.contains(&ooxml_pdf::Cluster {
        glyphs: 5..5,
        text: 5..6,
    }));
    assert_eq!(
        placed[0]
            .glyphs
            .iter()
            .map(|glyph| (placed[0].origin.x + glyph.x) / PT)
            .collect::<Vec<_>>(),
        [1.0, 4.0, 7.0, 10.0, 13.0, 19.0, 22.0, 25.0, 28.0, 31.0]
    );
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_across_artifact_ranges() {
    let mut page = display_page(vec![glyph_word("ab", 0, 1.0), glyph_word("cd", 2, 7.0)]);
    page.watermark_primitive_count = Some(2);
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&page, &mut resources).unwrap();
    assert_eq!(runs(&output.ops).count(), 2);
    assert_eq!(output.artifacts.len(), 2);
    for artifact in &output.artifacts {
        let ops = &output.ops[artifact.ops.clone()];
        assert!(matches!(ops.first(), Some(Op::PushState)));
        assert!(matches!(ops.last(), Some(Op::PopState)));
        assert_eq!(runs(ops).count(), 1);
    }
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_when_emitted_text_is_trimmed() {
    let trimmed = |doc_start: i64, x: f64| {
        let mut run = glyph("éx", 2);
        run["docStart"] = json!(doc_start);
        run["docEnd"] = json!(doc_start + 2);
        run["lineIndex"] = json!(0);
        run["glyphs"][0]["x"] = json!(x);
        run
    };
    let page = painted(vec![trimmed(0, 1.0), trimmed(2, 4.0)]);
    let placed: Vec<_> = runs(&page.ops).collect();
    assert_eq!(placed.len(), 2);
    assert!(placed.iter().all(|run| run.text == "x"));
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_for_mismatched_or_misplaced_gap() {
    let gap = |doc_start: i64| {
        let mut run = glyph_word(" ", doc_start, 16.0);
        run["glyphs"] = json!([]);
        run
    };
    let mut other_line = gap(5);
    other_line["lineIndex"] = json!(1);
    let mut separated = gap(5);
    separated["separatorBefore"] = json!("\n");
    let mut other_cell = gap(5);
    other_cell["cell"] = json!({"row": 0, "col": 1, "rowSpan": 1, "colSpan": 1});
    let mut other_para = gap(5);
    other_para["paraId"] = json!("other");
    let mut rtl_gap = gap(5);
    rtl_gap["bidiLevel"] = json!(1);
    rtl_gap["rtl"] = json!(true);
    for gap in [other_line, separated, other_cell, other_para, rtl_gap] {
        assert_eq!(
            runs(
                &painted(vec![
                    glyph_word("hello", 0, 1.0),
                    gap,
                    glyph_word("world", 6, 19.0),
                ])
                .ops
            )
            .count(),
            2
        );
    }
    for words in [
        vec![
            glyph_word("hello", 0, 1.0),
            gap(10),
            glyph_word("world", 5, 19.0),
        ],
        vec![
            glyph_word("hello", 1, 1.0),
            gap(0),
            glyph_word("world", 6, 19.0),
        ],
    ] {
        assert_eq!(runs(&painted(words).ops).count(), 2);
    }
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_when_rebased_glyph_overflows() {
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, -3e38), glyph_word("cd", 2, 3e38),]).ops).count(),
        2
    );
}

#[cfg(feature = "raster")]
#[test]
fn merge_refused_across_note_separator_region() {
    let mut page = display_page(vec![]);
    page.note_areas = serde_json::from_value(json!([{
        "separatorPrimitives": [glyph_word("ab", 0, 1.0)],
        "primitives": [glyph_word("cd", 2, 7.0)],
    }]))
    .unwrap();
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&page, &mut resources).unwrap();
    assert_eq!(runs(&output.ops).count(), 2);
}

#[cfg(feature = "raster")]
fn rtl_word(text: &str, doc_start: i64, x: f64) -> serde_json::Value {
    let mut run = glyph_word(text, doc_start, x);
    run["bidiLevel"] = json!(1);
    run["rtl"] = json!(true);
    run
}

#[cfg(feature = "raster")]
#[test]
fn rtl_merge_uses_logical_separator_and_minimum_reading_rank() {
    let merged = painted(vec![rtl_word("cd", 2, 7.0), rtl_word("ab", 0, 1.0)]);
    let placed: Vec<_> = runs(&merged.ops).collect();
    assert_eq!(placed.len(), 1);
    assert_eq!(placed[0].text, "abcd");

    let mut separated = rtl_word("cd", 2, 7.0);
    separated["separatorBefore"] = json!("\n");
    assert_eq!(
        runs(&painted(vec![separated, rtl_word("ab", 0, 1.0)]).ops).count(),
        2
    );

    let mut middle = text_run("z", BASE_LATIN);
    middle["docStart"] = json!(1);
    let output = painted(vec![middle, rtl_word("cd", 2, 7.0), rtl_word("ab", 0, 1.0)]);
    let mut ordered: Vec<_> = runs(&output.ops).collect();
    ordered.sort_by_key(|run| run.reading_index);
    assert_eq!(
        ordered
            .iter()
            .map(|run| run.text.as_str())
            .collect::<Vec<_>>(),
        ["abcd", "z"]
    );
}

#[cfg(feature = "raster")]
#[test]
fn default_ignorable_text_is_not_unmapped() {
    for text in ["\u{200b}", "\u{ad}", "\u{200f}", "\u{feff}"] {
        let mut primitive = glyph(text, 0);
        primitive["glyphs"] = json!([]);
        let mut resources = Resources::new(None, None, None);
        paint_display(&display_page(vec![primitive]), &mut resources).unwrap();
        assert_eq!(resources.unmapped_runs, 0, "{text:?}");
        assert!(resources.warnings.is_empty());
    }
    let mut resources = Resources::new(None, None, None);
    paint_display(
        &display_page(vec![text_run("\u{200b}\u{ad}", BASE_LATIN)]),
        &mut resources,
    )
    .unwrap();
    assert_eq!(resources.unmapped_runs, 0);
    assert!(resources.warnings.is_empty());
}

#[cfg(feature = "raster")]
fn agreement_text(primitives: Vec<serde_json::Value>) -> String {
    let page = display_page(primitives);
    let list: DisplayList =
        serde_json::from_value(json!({"pages": [serde_json::to_value(page).unwrap()]})).unwrap();
    let document = document(false, false);
    let (_, _, agreement, ..) = document
        .pdf_model(
            &list,
            &PdfOptions::default(),
            Default::default(),
            Vec::new(),
            true,
        )
        .unwrap();
    agreement[0].0.clone()
}

#[cfg(feature = "raster")]
#[test]
fn agreement_expected_text_drops_object_replacement_and_soft_hyphen() {
    let page = display_page(vec![glyph("a\u{fffc}\u{ad}b", 0)]);
    let list: DisplayList =
        serde_json::from_value(json!({"pages": [serde_json::to_value(page).unwrap()]})).unwrap();
    let document = document(false, false);
    let (_, _, agreement, ..) = document
        .pdf_model(
            &list,
            &PdfOptions::default(),
            Default::default(),
            Vec::new(),
            true,
        )
        .unwrap();
    assert_eq!(agreement[0].0, "ab");
}

#[cfg(feature = "raster")]
#[test]
fn height_clipped_text_records_no_ink_box() {
    let mut clipped = glyph("a", 0);
    clipped["clipGroup"] = json!({"clip": {"x": 0, "y": 0, "w": 50, "h": 5}});
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    paint_display(&display_page(vec![clipped]), &mut resources).unwrap();
    assert_eq!(resources.agreement[0][0].text, "a");
    assert!(resources.agreement[0][0].ink.is_none());

    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    paint_display(&display_page(vec![glyph("a", 0)]), &mut resources).unwrap();
    assert_eq!(resources.agreement[0][0].text, "a");
    assert!(resources.agreement[0][0].ink.is_some());
}

#[cfg(feature = "raster")]
#[test]
fn unmapped_emoji_is_omitted_from_agreement_text() {
    let mut emoji = glyph("\u{1f600}", 0);
    emoji["glyphs"][0]["cluster"] = json!(99);
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    paint_display(
        &display_page(vec![glyph("a", 0), emoji, glyph("b", 0)]),
        &mut resources,
    )
    .unwrap();
    assert_eq!(
        resources.warnings,
        [super::PdfWarning {
            page: Some(0),
            kind: super::PdfWarningKind::TextUnmapped,
        }]
    );
    assert_eq!(resources.unmapped_runs, 1);
    assert_eq!(
        resources.agreement[0]
            .iter()
            .map(|entry| entry.text.as_str())
            .collect::<String>(),
        "ab"
    );
}

#[cfg(feature = "raster")]
#[test]
fn text_counts_separate_written_soft_hyphens_and_unmapped() {
    let mut emoji = glyph("\u{1f600}", 0);
    emoji["glyphs"][0]["cluster"] = json!(99);
    let mut notdef = glyph("c", 0);
    notdef["glyphs"][0]["id"] = json!(0);
    let mut resources = Resources::new(None, None, None);
    paint_display(
        &display_page(vec![glyph("a\u{ad}b", 0), emoji, notdef]),
        &mut resources,
    )
    .unwrap();
    assert_eq!(resources.text_counts, vec![[5, 2, 1, 2]]);
    let [source, written, soft_hyphens, unmapped] = resources.text_counts[0];
    assert_eq!(source, written + soft_hyphens + unmapped);
    assert!(
        resources
            .warnings
            .iter()
            .any(|warning| warning.kind == super::PdfWarningKind::TextUnmapped)
    );
}

#[cfg(feature = "raster")]
#[test]
fn clipped_run_keeps_its_text_counts() {
    let mut clipped = glyph("a", 0);
    clipped["clipGroup"] = json!({"clip": {"x": 0, "y": 0, "w": 50, "h": 5}});
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    paint_display(&display_page(vec![clipped]), &mut resources).unwrap();
    assert_eq!(resources.text_counts, vec![[1, 1, 0, 0]]);
    assert_eq!(resources.agreement[0][0].text, "a");
    assert!(resources.agreement[0][0].ink.is_none());
}

#[cfg(feature = "raster")]
#[test]
fn notdef_segment_is_omitted_from_agreement_text() {
    let mut notdef = glyph("a", 0);
    notdef["glyphs"][0]["id"] = json!(0);
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    paint_display(&display_page(vec![notdef]), &mut resources).unwrap();
    assert_eq!(
        resources.agreement[0]
            .iter()
            .map(|entry| entry.text.as_str())
            .collect::<String>(),
        ""
    );
}

#[cfg(feature = "raster")]
#[test]
fn rtl_notdef_segment_keeps_agreement_text() {
    let mut notdef = glyph("a", 0);
    notdef["glyphs"][0]["id"] = json!(0);
    notdef["bidiLevel"] = json!(1);
    notdef["rtl"] = json!(true);
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    paint_display(&display_page(vec![notdef]), &mut resources).unwrap();
    assert_eq!(
        resources.agreement[0]
            .iter()
            .map(|entry| entry.text.as_str())
            .collect::<String>(),
        "a"
    );
    assert!(
        resources.agreement[0]
            .iter()
            .all(|entry| entry.ink.is_none())
    );
}

#[cfg(feature = "raster")]
#[test]
fn unmapped_only_run_records_no_ink_box() {
    let mut emoji = glyph("\u{1f600}", 0);
    emoji["glyphs"][0]["cluster"] = json!(99);
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    paint_display(&display_page(vec![emoji]), &mut resources).unwrap();
    assert_eq!(resources.unmapped_runs, 1);
    assert!(
        resources.agreement[0]
            .iter()
            .all(|entry| entry.ink.is_none())
    );
}

#[cfg(feature = "raster")]
#[test]
fn soft_hyphen_is_always_dropped() {
    let run = |advance| {
        let mut primitive = glyph("a\u{ad}", 0);
        primitive["glyphs"]
            .as_array_mut()
            .unwrap()
            .push(json!({"id": 2, "x": 4, "y": 10, "cluster": 1, "advance": advance}));
        primitive
    };
    for advance in [0, 3] {
        let mut resources = Resources::new(None, None, None);
        let output = paint_display(&display_page(vec![run(advance)]), &mut resources).unwrap();
        assert_eq!(
            runs(&output.ops)
                .map(|run| run.text.as_str())
                .collect::<String>(),
            "a"
        );
    }
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![glyph("a\u{ad}", 0)]), &mut resources).unwrap();
    let placed: Vec<_> = runs(&output.ops).collect();
    assert_eq!(placed.len(), 1);
    assert_eq!(placed[0].text, "a");
    assert_eq!(
        placed[0].clusters,
        [ooxml_pdf::Cluster {
            glyphs: 0..1,
            text: 0..1,
        }]
    );
}

#[cfg(feature = "raster")]
#[test]
fn unpainted_and_notdef_text_count_as_unmapped() {
    let mut empty = glyph("\u{1f600}", 0);
    empty["glyphs"] = json!([]);
    let mut notdef = glyph("\u{1f600}", 0);
    notdef["glyphs"][0]["id"] = json!(0);
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![empty, notdef]), &mut resources).unwrap();
    let placed: Vec<_> = runs(&output.ops).collect();
    assert_eq!(placed.len(), 1);
    assert_eq!(placed[0].glyphs[0].id, 0);
    assert_eq!(resources.unmapped_runs, 2);
    assert!(resources.unmapped_pages.contains(&0));
    assert_eq!(
        resources.warnings,
        [super::PdfWarning {
            page: Some(0),
            kind: super::PdfWarningKind::TextUnmapped,
        }]
    );

    let mut resources = Resources::new(None, None, None);
    let output = paint_display(
        &display_page(vec![text_run("\u{1f600}", BASE_LATIN)]),
        &mut resources,
    )
    .unwrap();
    assert_eq!(resources.unmapped_runs, 1);
    for run in runs(&output.ops) {
        assert!(run.glyphs.iter().all(|glyph| glyph.id == 0));
    }
}

#[cfg(feature = "raster")]
#[test]
fn leader_stamps_without_source_have_one_empty_cluster() {
    let mut leader = text_run("\t", BASE_LATIN);
    leader["leaderGlyphs"] = json!({"glyph": ".", "count": 1, "advance": 4});
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![leader]), &mut resources).unwrap();
    let run = runs(&output.ops).next().unwrap();
    assert!(!run.glyphs.is_empty());
    assert!(run.text.is_empty());
    assert_eq!(
        run.clusters,
        [ooxml_pdf::Cluster {
            glyphs: 0..run.glyphs.len() as u32,
            text: 0..0,
        }]
    );
    assert!(resources.warnings.is_empty());
    assert_eq!(resources.unmapped_runs, 0);
}

#[cfg(feature = "raster")]
#[test]
fn empty_or_whitespace_glyph_run_is_not_unmapped_and_has_no_ink() {
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    let output = paint_display(
        &display_page(vec![glyph("", 0), glyph(" ", 0), glyph("  ", 0)]),
        &mut resources,
    )
    .unwrap();
    assert_eq!(runs(&output.ops).count(), 3);
    assert!(resources.warnings.is_empty());
    assert_eq!(resources.unmapped_runs, 0);
    assert!(resources.unmapped_pages.is_empty());
    assert_eq!(resources.agreement.len(), 1);
    assert!(
        resources.agreement[0]
            .iter()
            .all(|entry| entry.ink.is_none())
    );
}

#[cfg(feature = "raster")]
#[test]
fn agreement_recording_requires_opt_in() {
    let mut resources = Resources::new(None, None, None);
    paint_display(&display_page(vec![glyph("a", 0)]), &mut resources).unwrap();
    assert!(resources.agreement.is_empty());
    resources.collect_agreement = true;
    paint_display(&display_page(vec![glyph("a", 0)]), &mut resources).unwrap();
    assert_eq!(resources.agreement.len(), 1);
    assert_eq!(resources.agreement[0].len(), 1);
    assert_eq!(resources.agreement[0][0].text, "a");
    assert!(resources.agreement[0][0].ink.is_some());
}

#[cfg(feature = "raster")]
#[test]
fn leader_agreement_matches_pdf_text() {
    let mut mapped = text_run("...", BASE_LATIN);
    mapped["leaderGlyphs"] = json!({"glyph": ".", "count": 3, "advance": 4});
    let mut unmapped = text_run("\t", BASE_LATIN);
    unmapped["leaderGlyphs"] = json!({"glyph": ".", "count": 1, "advance": 4});
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    let output = paint_display(&display_page(vec![mapped, unmapped]), &mut resources).unwrap();
    let pdf_text: String = runs(&output.ops).map(|run| run.text.as_str()).collect();
    assert_eq!(pdf_text, "...");
    assert!(resources.warnings.is_empty());
    assert_eq!(resources.unmapped_runs, 0);
    assert_eq!(resources.agreement.len(), 1);
    let texts: Vec<_> = resources.agreement[0]
        .iter()
        .map(|entry| entry.text.as_str())
        .collect();
    assert_eq!(texts, ["...", ""]);
    assert!(
        resources.agreement[0]
            .iter()
            .all(|entry| entry.ink.is_some())
    );
}

#[cfg(feature = "raster")]
fn written_page(page: &crate::DisplayPage) -> (ooxml_pdf::Page, usize) {
    let mut resources = Resources::new(None, None, None);
    let painted = paint_display(page, &mut resources).unwrap();
    let unmapped = resources.unmapped_runs;
    let mut document = std::mem::take(&mut resources.document);
    document.pages = vec![painted.clone()];
    let output = ooxml_pdf::write(&document, &PdfOptions::default().write_options()).unwrap();
    assert!(output.bytes.starts_with(b"%PDF-"));
    (painted, unmapped)
}

#[cfg(feature = "raster")]
#[test]
fn writer_accepts_a_leader_line() {
    let mut leader = text_run("\t", BASE_LATIN);
    leader["leaderGlyphs"] = json!({"glyph": ".", "count": 3, "advance": 4});
    let (page, unmapped) = written_page(&display_page(vec![leader]));
    let run = runs(&page.ops).next().unwrap();
    assert_eq!(run.clusters[0].glyphs, 0..run.glyphs.len() as u32);
    assert_eq!(run.clusters[0].text, 0..0);
    assert_eq!(unmapped, 0);
}

#[cfg(feature = "raster")]
#[test]
fn writer_accepts_a_run_with_a_glyph_lacking_source() {
    let mut primitive = glyph("a", 0);
    primitive["glyphs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id": 2, "x": 4, "y": 10, "cluster": 99, "advance": 3}));
    let (page, unmapped) = written_page(&display_page(vec![primitive]));
    let run = runs(&page.ops).next().unwrap();
    assert!(run.text.is_empty());
    assert_eq!(run.clusters.len(), 1);
    assert_eq!(run.clusters[0].glyphs, 0..run.glyphs.len() as u32);
    assert_eq!(run.clusters[0].text, 0..0);
    assert_eq!(unmapped, 1);
}

#[cfg(feature = "raster")]
#[test]
fn writer_accepts_overlapping_clusters() {
    let mut primitive = glyph("ab", 0);
    primitive["glyphs"].as_array_mut().unwrap().extend([
        json!({"id": 2, "x": 4, "y": 10, "cluster": 1, "advance": 3}),
        json!({"id": 3, "x": 7, "y": 10, "cluster": 0, "advance": 3}),
    ]);
    let (page, unmapped) = written_page(&display_page(vec![primitive]));
    let run = runs(&page.ops).next().unwrap();
    assert_eq!(run.text, "ab");
    assert_eq!(run.clusters[0].glyphs, 0..3);
    assert_eq!(unmapped, 0);
}

#[cfg(feature = "raster")]
#[test]
fn writer_accepts_an_rtl_run() {
    let mut valid = glyph("éx", 2);
    valid["bidiLevel"] = json!(1);
    valid["rtl"] = json!(true);
    valid["glyphs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id": 2, "x": 4, "y": 10, "cluster": 0, "advance": 3}));
    let (page, _) = written_page(&display_page(vec![valid]));
    let run = runs(&page.ops).next().unwrap();
    assert_eq!(run.text, "éx");
    assert_eq!(run.level, 1);
}

#[cfg(feature = "raster")]
#[test]
fn writer_accepts_an_empty_segment() {
    let empty = json!({
        "kind": "glyphRun", "fontId": ooxml_text::FontId::base_latin(false, false).to_u32(),
        "size": 12, "color": "#000000", "text": "a", "glyphs": [],
    });
    let (page, _) = written_page(&display_page(vec![empty, glyph("a", 0)]));
    assert_eq!(runs(&page.ops).count(), 1);
}

#[cfg(feature = "raster")]
#[test]
fn tracked_fixture_document_exports_pdf() {
    let bytes = include_bytes!("../../../ooxml-opc/tests/fixtures/betteroffice-demo.docx");
    #[cfg(feature = "fonts")]
    let document = Document::open_with_options(
        bytes,
        &crate::OpenOptions {
            font_source: crate::fonts::FontSource::Backstop,
            ..Default::default()
        },
    )
    .unwrap();
    #[cfg(not(feature = "fonts"))]
    let document = Document::open(bytes).unwrap();
    let export = document.export_pdf(&PdfOptions::default()).unwrap();
    assert!(export.bytes.starts_with(b"%PDF-"));
}

#[cfg(feature = "raster")]
#[test]
fn leader_level_uses_the_leaders_direction() {
    let mut leader = text_run(".", BASE_LATIN);
    leader["rtl"] = json!(true);
    leader["bidiLevel"] = json!(1);
    leader["leaderGlyphs"] = json!({"glyph": ".", "count": 1, "advance": 4});
    let mut rtl = leader.clone();
    rtl["rtl"] = json!(false);
    rtl["bidiLevel"] = json!(0);
    rtl["leaderGlyphs"]["rtl"] = json!(true);
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![leader, rtl]), &mut resources).unwrap();
    assert_eq!(
        runs(&output.ops).map(|run| run.level).collect::<Vec<_>>(),
        [0, 1]
    );
}

#[cfg(feature = "raster")]
#[test]
fn rtl_segments_keep_paint_order_and_receive_logical_reading_indices() {
    let mut rtl = text_run("aB", BASE_LATIN);
    rtl["rtl"] = json!(true);
    rtl["smallCaps"] = json!(true);
    rtl["bidiLevel"] = json!(3);
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![rtl]), &mut resources).unwrap();
    let placed: Vec<_> = runs(&output.ops).collect();
    assert_eq!(placed.len(), 2);
    assert_eq!(
        (placed[0].text.as_str(), placed[1].text.as_str()),
        ("B", "a")
    );
    assert!(placed[0].reading_index > placed[1].reading_index);
    assert!(placed.iter().all(|run| run.level == 3));
}

#[cfg(feature = "raster")]
#[test]
fn scaled_font_views_share_embedded_bytes_and_keep_their_glyph_positions() {
    let mut fonts = ooxml_text::FontStore::new();
    let owner = fonts
        .register_slice(ooxml_text::base_latin_face(false, false))
        .unwrap();
    let view = fonts
        .register_named_substitute(owner, "Lucida Bright")
        .unwrap();
    let scale = fonts.advance_scale(view).unwrap();
    assert_ne!(scale, 1.0);
    let mut original = glyph("a", 0);
    original["fontId"] = json!(owner.to_u32());
    let mut scaled = original.clone();
    scaled["fontId"] = json!(view.to_u32());
    scaled["glyphs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id": 2, "x": 4, "y": 10, "cluster": 0, "advance": 3}));
    let mut resources = Resources::new(None, None, None);
    let output = paint_page(
        &display_page(vec![original, scaled]),
        0,
        &fonts,
        &Default::default(),
        &mut resources,
    )
    .unwrap();
    assert_eq!(resources.document.fonts.len(), 1);
    let run = runs(&output.ops).nth(1).unwrap();
    assert!(output.ops.iter().any(|op| matches!(
        op, Op::Transform(affine) if affine.0 == [scale, 0.0, 0.0, 1.0, run.origin.x * (1.0 - scale), 0.0]
    )));
    assert!((run.origin.x + run.glyphs[1].x * scale - 4.0 * PT).abs() < 0.0001);
}

#[cfg(feature = "raster")]
#[test]
fn forbidden_embedding_returns_the_facade_font_error() {
    let mut bytes = ooxml_text::base_latin_face(false, false).to_vec();
    let table_count = usize::from(u16::from_be_bytes(bytes[4..6].try_into().unwrap()));
    let (records, _) = bytes[12..12 + table_count * 16].as_chunks::<16>();
    let record = records.iter().find(|entry| &entry[..4] == b"OS/2").unwrap();
    let offset = u32::from_be_bytes(record[8..12].try_into().unwrap()) as usize;
    bytes[offset + 8..offset + 10].copy_from_slice(&0x0002u16.to_be_bytes());
    let mut fonts = ooxml_text::FontStore::new();
    let font = fonts.register(bytes).unwrap();
    let mut primitive = glyph("a", 0);
    primitive["fontId"] = json!(font.to_u32());
    let mut resources = Resources::new(None, None, None);
    assert!(matches!(
        paint_page(&display_page(vec![primitive]), 0, &fonts, &Default::default(), &mut resources),
        Err(Error::Font(error)) if error.contains("cannot be embedded")
    ));
    assert!(resources.document.fonts.is_empty());
}

#[cfg(feature = "raster")]
#[test]
fn display_only_font_substitutions_match_the_raster_report() {
    let mut page = display_page(vec![text_run("watermark", "12px Missing Example Face")]);
    page.watermark_primitive_count = Some(1);
    let list = DisplayList {
        contract_version: None,
        pages: vec![page],
    };
    let document = document(false, false);
    let raster = document.render_display_list_png(&list, 0).unwrap();
    assert!(!raster.substitutions.is_empty());
    let (_, warnings, ..) = document
        .pdf_model(
            &list,
            &PdfOptions::default(),
            Default::default(),
            Vec::new(),
            false,
        )
        .unwrap();
    assert!(warnings.contains(&super::PdfWarning {
        page: Some(0),
        kind: super::PdfWarningKind::FontSubstituted,
    }));
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_separates_adjacent_table_cells() {
    let cell = |col| json!({"row": 0, "col": col, "rowSpan": 1, "colSpan": 1});
    let mut left = glyph_word("Left", 0, 1.0);
    left["cell"] = cell(0);
    let mut right = glyph_word("Right", 4, 30.0);
    right["cell"] = cell(1);
    assert_eq!(agreement_text(vec![left, right]), "Left Right");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_joins_cells_whose_text_touches() {
    let cell = |col| json!({"row": 0, "col": col, "rowSpan": 1, "colSpan": 1});
    let mut left = glyph_word("ID 001", 0, 1.0);
    left["cell"] = cell(0);
    let mut right = glyph_word("Row", 6, 19.0);
    right["cell"] = cell(1);
    assert_eq!(agreement_text(vec![left, right]), "ID 001Row");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_separates_list_marker_from_paragraph_text_after_its_tab() {
    let mut marker = glyph_word("1.", 0, 1.0);
    marker["listMarker"] = json!(true);
    let text = glyph_word("Direct", 2, 20.0);
    assert_eq!(agreement_text(vec![marker, text]), "1. Direct");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_joins_a_list_marker_without_suffix() {
    let mut marker = glyph_word("1.", 0, 1.0);
    marker["listMarker"] = json!(true);
    let text = glyph_word("Direct", 2, 7.0);
    assert_eq!(agreement_text(vec![marker, text]), "1.Direct");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_keeps_note_reference_attached() {
    let note = glyph_word("note", 0, 1.0);
    let mut mark = glyph_word("1", 4, 13.0);
    mark["noteRef"] = json!({"kind": "footnote", "id": 1});
    for glyph in mark["glyphs"].as_array_mut().unwrap() {
        glyph["y"] = json!(7);
    }
    let aside = glyph_word(" and an aside", 5, 16.0);
    assert_eq!(
        agreement_text(vec![note, mark, aside]),
        "note1 and an aside"
    );
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_separates_a_note_reference_from_text_after_a_tab() {
    let item = glyph_word("Item", 0, 1.0);
    let mut mark = glyph_word("1", 4, 13.0);
    mark["noteRef"] = json!({"kind": "footnote", "id": 1});
    for glyph in mark["glyphs"].as_array_mut().unwrap() {
        glyph["y"] = json!(7);
    }
    let value = glyph_word("Value", 5, 60.0);
    assert_eq!(agreement_text(vec![item, mark, value]), "Item1 Value");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_breaks_before_a_note_mark_on_its_own_line() {
    let aside = glyph_word("aside", 0, 1.0);
    let mut mark = glyph_word("1", 5, 1.0);
    mark["noteRef"] = json!({"kind": "footnote", "id": 1});
    for glyph in mark["glyphs"].as_array_mut().unwrap() {
        glyph["y"] = json!(23.8);
    }
    let mut body = glyph_word(" Note", 6, 4.0);
    for glyph in body["glyphs"].as_array_mut().unwrap() {
        glyph["y"] = json!(23.8);
    }
    assert_eq!(agreement_text(vec![aside, mark, body]), "aside\n1 Note");
}

#[test]
fn text_counts_skip_default_ignorables_and_count_each_character_once() {
    assert_eq!(
        super::text::text_counts("a\u{200b}\u{ad}b c", &[0..1, 0..1, 6..7]),
        [4, 2, 1, 1]
    );
    assert_eq!(
        super::text::text_counts("\u{200b}\u{feff}", &[]),
        [0, 0, 0, 0]
    );
}
