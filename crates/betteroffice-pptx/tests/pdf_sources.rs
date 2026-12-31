#![cfg(feature = "pdf")]

#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use ooxml_pdf::Op;
use pptx_edit::DeckSession;
use pptx_render::SlideRenderer;
use pptx_render::pdf::{PdfBuilder, PdfSlide};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

#[test]
fn letters_of_a_wider_substitute_font_stay_in_their_own_places() {
    let paragraph = r#"<a:p><a:r><a:rPr lang="en-US" sz="4000"><a:latin typeface="Arial Narrow"/></a:rPr><a:t>WWW</a:t></a:r></a:p>"#;
    let shape = support::placeholder(2, "body", paragraph, false)
        .replace(r#"<p:ph type="body"/>"#, "")
        .replace(
            "<p:spPr/>",
            r#"<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="8000000" cy="4000000"/></a:xfrm></p:spPr>"#,
        );
    let deck = support::deck(&[(shape.as_str(), false)], "", "", "", None);
    let session = DeckSession::open(&deck, 1).unwrap();
    let mut renderer = SlideRenderer::new();
    renderer.register_font("Arial", false, false, FONT).unwrap();
    renderer
        .register_fallback_font("Arial", false, false, FONT)
        .unwrap();
    let scope = session.slide_scope(0).unwrap();
    let rendered = renderer
        .layout_scoped_slide(session.package(), &scope)
        .unwrap();
    let mut builder = PdfBuilder::new();
    builder
        .add_slide(PdfSlide {
            list: &rendered.display_list,
            fonts: renderer.fonts(),
            media: &|_| None,
            index: 0,
            destination: &|_| None,
        })
        .unwrap();

    // Liberation Sans draws a W 1933 units wide, of 2048 to the em.
    let (document, _) = builder.finish();
    let mut across = vec![(1.0, 0.0)];
    let mut letters = Vec::new();
    for op in &document.pages[0].ops {
        let &(scale, shift) = across.last().unwrap();
        match op {
            Op::PushState => across.push((scale, shift)),
            Op::PopState => {
                across.pop();
            }
            Op::Transform(matrix) => {
                let [a, _, _, _, e, _] = matrix.0;
                *across.last_mut().unwrap() = (scale * a, scale * e + shift);
            }
            Op::GlyphRun(run) => letters.extend(run.glyphs.iter().map(|glyph| {
                let left = (run.origin.x + glyph.x) * scale + shift;
                (left, left + run.size * scale * 1933.0 / 2048.0)
            })),
            _ => {}
        }
    }
    assert_eq!(letters.len(), 3);
    for pair in letters.windows(2) {
        assert!(pair[0].1 <= pair[1].0 + 0.1, "{letters:?}");
    }
}

#[cfg(feature = "raster")]
#[test]
fn an_svg_added_to_a_slide_is_drawn() {
    use betteroffice_pptx::{
        EditCtx, PdfOptions, PdfWarningKind, PictureDraft, Presentation, ShapeRect,
    };

    let shape = support::placeholder(2, "body", &support::text("Text"), false);
    let deck = support::deck(&[(shape.as_str(), false)], "", "", "", None);
    let mut presentation = Presentation::open(&deck).unwrap();
    presentation
        .register_font("Arial", false, false, FONT)
        .unwrap();
    let slide = presentation.snapshot().unwrap().slides[0].id.clone();
    let draft = PictureDraft {
        name: "Logo".into(),
        rect: ShapeRect {
            x: 0,
            y: 0,
            width: 900_000,
            height: 900_000,
        },
        content_type: "image/svg+xml".into(),
        media_bytes: br##"<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"><rect width="4" height="4" fill="#ff0000"/></svg>"##.to_vec(),
    };
    presentation
        .add_picture(&EditCtx::local("pdf"), &slide, &draft)
        .unwrap();
    let export = presentation.export_pdf(&PdfOptions::default()).unwrap();
    let kinds: Vec<_> = export
        .warnings
        .iter()
        .map(|warning| &warning.kind)
        .collect();
    assert!(
        !kinds.contains(&&PdfWarningKind::ImageUndecodable),
        "{kinds:?}"
    );
    let image = b"/Subtype /Image";
    assert!(export.bytes.windows(image.len()).any(|part| part == image));
}
