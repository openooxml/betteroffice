//! Page numbers beside tabs in headers. A header is measured once, with the numbers stored in the
//! file, and painted on every page with that page's own.

use docx_edit::{EngineSession, layout_request, seed_from_docx};
use serde_json::{Map, Value, json};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const PAGES: usize = 12;
const TEXT_WIDTH: u32 = 9026;
const EDGE: f64 = (1440 + TEXT_WIDTH) as f64 / 15.0;
const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#
);
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const OFFICE: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";

fn text(value: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{value}</w:t></w:r>"#)
}

fn stored_field(kind: &str, stored: &str) -> String {
    format!(r#"<w:fldSimple w:instr=" {kind} "><w:r><w:t>{stored}</w:t></w:r></w:fldSimple>"#)
}

/// A field whose stored result is "1".
fn field(kind: &str) -> String {
    stored_field(kind, "1")
}

const TAB: &str = "<w:r><w:tab/></w:r>";

/// Twelve pages numbered from `start` with a first, an even and a default header of one paragraph:
/// a stop, the name of the header and `content`.
fn display_list(start: u32, (alignment, position): (&str, u32), content: &str) -> Value {
    let body: String = (0..PAGES)
        .map(|page| {
            let break_before = if page > 0 { "<w:pageBreakBefore/>" } else { "" };
            format!("<w:p><w:pPr>{break_before}</w:pPr>{}</w:p>", text("Body"))
        })
        .collect();
    let kinds = ["first", "even", "default"];
    let references: String = kinds
        .map(|kind| format!(r#"<w:headerReference w:type="{kind}" r:id="{kind}"/>"#))
        .concat();
    let mut parts = vec![
        (
            "_rels/.rels".to_owned(),
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/document.xml".to_owned(),
            format!(
                r#"<w:document {NS}><w:body>{body}<w:sectPr>{references}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/><w:pgNumType w:start="{start}"/><w:titlePg/></w:sectPr></w:body></w:document>"#
            ),
        ),
        (
            "word/settings.xml".to_owned(),
            format!("<w:settings {NS}><w:evenAndOddHeaders/></w:settings>"),
        ),
    ];
    let mut overrides = String::new();
    let mut relationships =
        format!(r#"<Relationship Id="settings" Type="{REL}/settings" Target="settings.xml"/>"#);
    for kind in kinds {
        overrides += &format!(
            r#"<Override PartName="/word/{kind}.xml" ContentType="{OFFICE}.header+xml"/>"#
        );
        relationships +=
            &format!(r#"<Relationship Id="{kind}" Type="{REL}/header" Target="{kind}.xml"/>"#);
        parts.push((format!("word/{kind}.xml"), format!(r#"<w:hdr {NS}><w:p><w:pPr><w:tabs><w:tab w:val="{alignment}" w:pos="{position}"/></w:tabs></w:pPr>{}</w:p></w:hdr>"#, content.replace("NAME", &text(kind)))));
    }
    parts.push(("word/_rels/document.xml.rels".to_owned(), format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationships}</Relationships>"#)));
    parts.push(("[Content_Types].xml".to_owned(), format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{OFFICE}.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="{OFFICE}.settings+xml"/>{overrides}</Types>"#)));
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(name, xml)| (name, xml.into_bytes()))
        .collect();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();

    docx_layout::clear_measure_fonts();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let engine = EngineSession::new(77);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    let package = docx_parse::parse_docx_s9_wire(&bytes, Default::default())
        .unwrap()
        .document
        .package;
    let mut request =
        layout_request::region_layout_request(&serde_json::to_value(package).unwrap(), 24.0);
    let needs: Vec<Value> = serde_json::from_str(
        &engine
            .layout_font_requirements_json(&request.to_string())
            .unwrap(),
    )
    .unwrap();
    let chains: Map<String, Value> = needs
        .iter()
        .map(|need| (need["key"].as_str().unwrap().to_owned(), json!([font])))
        .collect();
    request["measurement"] =
        json!({"fontChains": chains, "defaults": {"fontSize": 11, "fontFamily": "Calibri"}});
    let output = engine
        .layout_document_with_regions_json(&request.to_string())
        .unwrap();
    serde_json::from_str(&engine.build_display_list_json(&output).unwrap()).unwrap()
}

struct Piece {
    text: String,
    left: f64,
    /// The right end of a field.
    right: Option<f64>,
}

/// The painted pieces of a page's header from left to right.
fn header(display: &Value, page: usize) -> Vec<Piece> {
    fn collect(value: &Value, out: &mut Vec<Piece>) {
        match value {
            Value::Object(map) => {
                let left = map
                    .get("x")
                    .or_else(|| map.get("glyphs")?.get(0)?.get("x"))
                    .and_then(Value::as_f64);
                if let (Some(text), Some(left)) = (map.get("text").and_then(Value::as_str), left) {
                    let width = map.get("field").and_then(|_| map.get("width")?.as_f64());
                    out.push(Piece {
                        text: text.to_owned(),
                        left,
                        right: width.map(|width| left + width),
                    });
                } else {
                    map.values().for_each(|value| collect(value, out));
                }
            }
            Value::Array(items) => items.iter().for_each(|value| collect(value, out)),
            _ => {}
        }
    }
    let mut pieces = Vec::new();
    collect(&display["pages"][page]["header"], &mut pieces);
    pieces.retain(|piece| !piece.text.trim().is_empty());
    pieces.sort_by(|a, b| a.left.total_cmp(&b.left));
    pieces
}

fn line(pieces: &[Piece]) -> String {
    pieces.iter().map(|piece| piece.text.trim()).collect()
}

fn assert_close(actual: f64, expected: f64, label: &str) {
    assert!(
        (actual - expected).abs() < 0.01,
        "{label}: {actual} vs {expected}"
    );
}

/// The first pages of a document and the ones around page 100.
const STARTS: [u32; 2] = [1, 95];

#[test]
fn the_page_number_ends_at_the_text_edge_in_every_header() {
    let content = format!("NAME{TAB}{}", field("PAGE"));
    for position in [TEXT_WIDTH, TEXT_WIDTH + 30, TEXT_WIDTH + 288] {
        for start in STARTS {
            let display = display_list(start, ("right", position), &content);
            assert_eq!(display["pages"].as_array().unwrap().len(), PAGES);
            for page in 0..PAGES {
                let number = start as usize + page;
                let name = match (page, number % 2) {
                    (0, _) => "first",
                    (_, 0) => "even",
                    _ => "default",
                };
                let pieces = header(&display, page);
                assert_eq!(line(&pieces), format!("{name}{number}"));
                let right = pieces.last().unwrap().right.unwrap();
                assert_close(right, EDGE, &format!("page {number}, stop {position}"));
            }
        }
    }
}

#[test]
fn a_page_number_with_the_total_beside_it_ends_at_the_text_edge() {
    let content = format!(
        "NAME{TAB}{}{}{}",
        field("PAGE"),
        text(" of "),
        field("NUMPAGES")
    );
    for start in STARTS {
        let display = display_list(start, ("right", TEXT_WIDTH), &content);
        for page in 0..PAGES {
            let pieces = header(&display, page);
            let number = start as usize + page;
            assert!(line(&pieces).ends_with(&format!("{number}of12")));
            let right = pieces.last().unwrap().right.unwrap();
            assert_close(right, EDGE, &format!("page {number}"));
        }
    }
}

#[test]
fn text_around_a_page_number_keeps_its_place_at_right_and_center_stops() {
    let content = format!("NAME{TAB}{}{}{}", text("- "), field("PAGE"), text(" -"));
    for (alignment, position) in [("right", 6000), ("right", TEXT_WIDTH), ("center", 4513)] {
        let ends = |display: &Value, page: usize| {
            let pieces = header(display, page);
            let first = pieces
                .iter()
                .find(|piece| piece.text.trim() == "-")
                .unwrap();
            (first.left, pieces.last().unwrap().left)
        };
        for start in STARTS {
            let display = display_list(start, (alignment, position), &content);
            let (left, right) = ends(&display, 0);
            for page in 1..PAGES {
                let (first, last) = ends(&display, page);
                let label = format!("{alignment} {position}, page {}", start as usize + page);
                if alignment == "center" {
                    assert_close(first + last, left + right, &label);
                } else {
                    assert_close(last, right, &label);
                }
            }
        }
    }
}

#[test]
fn text_after_a_page_number_and_a_left_tab_keeps_its_place() {
    let content = format!("{}{TAB}NAME", field("PAGE"));
    for start in STARTS {
        let display = display_list(start, ("left", 1000), &content);
        for page in 0..PAGES {
            let pieces = header(&display, page);
            assert_close(
                pieces[1].left,
                (1440 + 1000) as f64 / 15.0,
                &format!("page {}", start as usize + page),
            );
        }
    }
}

/// The total takes less room than stored, the number after the tab more.
#[test]
fn two_page_numbers_that_change_against_each_other_stay_inside_the_text_edge() {
    let content = format!("{}{TAB}{}", stored_field("NUMPAGES", "100"), field("PAGE"));
    let display = display_list(10, ("left", TEXT_WIDTH - 180), &content);
    for page in 0..PAGES {
        let right = header(&display, page).last().unwrap().right.unwrap();
        assert!(right < EDGE + 0.01, "page {}: {right}", 10 + page);
    }
}
