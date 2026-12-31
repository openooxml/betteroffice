#[allow(dead_code)]
#[path = "support/page_fixture.rs"]
mod fixture;

use docx_edit::{EditingDoc, EngineSession, UndoSession, seed_from_docx};
use docx_layout::display_list::{DisplayList, PlacedGlyph, Primitive};
use serde_json::{Value, json};

const JAPANESE: &[u8] =
    include_bytes!("../../../packages/fonts-cjk/assets/NotoSansJP-Regular.otf.zst");

fn paragraph(index: usize, text: &str, page_break: bool, note: bool) -> String {
    let before = if page_break {
        "<w:pageBreakBefore/>"
    } else {
        ""
    };
    let reference = if note {
        r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#
    } else {
        ""
    };
    fixture::p(
        &format!("{:08X}", 0x7100_0000 + index),
        &format!(
            r#"<w:pPr>{before}<w:widowControl w:val="0"/>
                <w:spacing w:before="0" w:after="0" w:line="300" w:lineRule="exact"/>
                <w:jc w:val="both"/></w:pPr>
            <w:r><w:rPr>
                <w:rFonts w:ascii="Noto Sans JP" w:hAnsi="Noto Sans JP" w:eastAsia="Noto Sans JP"/>
                <w:sz w:val="24"/><w:szCs w:val="24"/>
            </w:rPr><w:t>{text}</w:t></w:r>{reference}"#
        ),
    )
}

fn bulk_session(body: &str, width: f64) -> (EngineSession, Value) {
    docx_layout::clear_measure_fonts();
    let bytes = betteroffice_fonts::decode(JAPANESE, None, 64 << 20).unwrap();
    let font = docx_layout::register_measure_font(&bytes).unwrap();
    let package = fixture::with_body(body);
    let seed = EditingDoc::new(3901);
    seed_from_docx(&seed, &package).unwrap();
    let engine = EngineSession::new(3902);
    engine.layout_document_with_regions_retained("{}").unwrap();
    engine
        .doc()
        .apply_host_update_v1(&seed.encode_state_as_update_v1())
        .unwrap();
    engine
        .doc()
        .set_note_separator_state(seed.note_separator_state().unwrap());
    let mut request = fixture::region_request(&engine, &package, font);
    request["regions"]["sections"] = json!([{
        "sectionId": "main",
        "pageSize": {"w": width + 192.0, "h": 600},
        "margins": {"top": 96, "right": 96, "bottom": 96, "left": 96}
    }]);
    (engine, request)
}

fn glyphs(list: &DisplayList, page: usize) -> Vec<&PlacedGlyph> {
    list.pages[page]
        .primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::GlyphRun(run) => Some(&run.glyphs),
            _ => None,
        })
        .flatten()
        .collect()
}

fn resident_page(engine: &EngineSession, request: &Value, page: usize) -> DisplayList {
    let chains = serde_json::from_value(request["measurement"]["fontChains"].clone()).unwrap();
    let (list, unreadable) = engine.retained_page_display_list(&chains, page).unwrap();
    assert!(unreadable.is_empty());
    list
}

#[test]
fn retained_cjk_positions_match_full_layout_after_two_bulk_edits() {
    const PAGES: usize = 128;
    const LAST: usize = 6 * (PAGES - 1);
    const UNTOUCHED: usize = 12;
    let run = "中文日本".repeat(6);
    let body: String = (0..=LAST)
        .map(|index| {
            paragraph(
                index,
                &format!("{run}{index:03}"),
                index > 0 && index % 6 == 0,
                index == LAST,
            )
        })
        .collect();
    let (engine, request) = bulk_session(&body, 260.0);
    let input = request.to_string();
    let initial = engine
        .layout_document_with_regions_retained_json(&input)
        .unwrap();
    let initial: Value = serde_json::from_str(&initial).unwrap();
    let pages = initial["layout"]["pages"].as_array().unwrap();
    assert_eq!(pages.len(), PAGES);
    assert_eq!(pages[PAGES - 1]["footnoteIds"][0].as_f64(), Some(1.0));

    let paragraphs = engine.doc().paragraphs("body").unwrap();
    for index in [LAST / 2, LAST / 2 + 6] {
        let batch = serde_json::from_value(json!({
            "expectVersion": engine.doc().version(),
            "history": "none",
            "steps": [{"op": "insertText", "at": "end", "text": "中", "target": {
                "kind": "paragraph", "story": "body", "paraId": paragraphs[index].para_id
            }}]
        }))
        .unwrap();
        let before = engine.stats();
        assert!(
            engine
                .doc()
                .apply_edits(&batch, &UndoSession::new())
                .unwrap()
                .unwrap()
                .applied
        );
        engine
            .layout_document_with_regions_retained(&input)
            .unwrap();
        let after = engine.stats();
        assert_eq!(after.retained_pages, PAGES);
        assert_eq!(
            after.incremental_pagination_calls,
            before.incremental_pagination_calls + 1
        );
        let placed = after.pagination_blocks_placed - before.pagination_blocks_placed;
        assert!(placed > 0 && placed < paragraphs.len() as u64);
    }

    let fresh = EngineSession::new(3903);
    fresh
        .doc()
        .apply_update_v1(&engine.doc().encode_state_as_update_v1())
        .unwrap();
    fresh
        .doc()
        .set_note_separator_state(engine.doc().note_separator_state().unwrap());
    fresh.layout_document_with_regions_retained(&input).unwrap();
    assert_eq!(fresh.stats().incremental_pagination_calls, 0);

    let retained = resident_page(&engine, &request, UNTOUCHED);
    let full = resident_page(&fresh, &request, UNTOUCHED);
    let actual = glyphs(&retained, UNTOUCHED);
    let expected = glyphs(&full, UNTOUCHED);
    assert!(expected[0].advance > 16.0, "the fresh line must stretch");
    assert_eq!(actual.len(), expected.len());
    for (index, (a, b)) in actual.iter().zip(expected).enumerate() {
        assert_eq!(
            (a.x, a.y, a.advance),
            (b.x, b.y, b.advance),
            "glyph {index}"
        );
    }
}

const PER_PAGE: usize = 14;
const NOTE_INDEX: usize = 36 * PER_PAGE;

#[derive(Clone, Copy, Debug, PartialEq)]
enum Case {
    Cjk,
    Mixed,
    Float,
    Table,
    ComplexSize,
    FootnoteSplit,
}

fn generated_body(case: Case) -> String {
    let shape = concat!(
        r#"<w:r><w:drawing "#,
        r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
        r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
        r#"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">"#,
        r#"<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" "#,
        r#"behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>"#,
        r#"<wp:positionH relativeFrom="margin"><wp:align>left</wp:align></wp:positionH>"#,
        r#"<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>"#,
        r#"<wp:extent cx="914400" cy="381000"/><wp:wrapSquare wrapText="bothSides"/>"#,
        r#"<wp:docPr id="1" name="Square"/><a:graphic><a:graphicData "#,
        r#"uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>"#,
        r#"<wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="381000"/>"#,
        r#"</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/>"#,
        r#"</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"#
    );
    let long = "中文日本".repeat(6);
    let mut body = String::new();
    for index in 0..NOTE_INDEX {
        let first = index.is_multiple_of(PER_PAGE);
        let beside_shape = case == Case::Float && index == NOTE_INDEX / 3 + 1;
        let text = if first || beside_shape {
            &long
        } else if case == Case::Mixed && index % 2 == 1 {
            "Latin"
        } else {
            "中文"
        };
        let mut p = paragraph(index, text, first && index > 0, false);
        if case == Case::ComplexSize && first {
            p = p.replace(r#"<w:szCs w:val="24"/>"#, r#"<w:szCs w:val="36"/>"#);
        }
        if beside_shape {
            p = p.replace("</w:pPr>", &format!("</w:pPr>{shape}"));
        }
        body.push_str(&p);
        if case == Case::Table && index == NOTE_INDEX / 3 {
            body.push_str(&format!(
                r#"<w:tbl><w:tblPr><w:tblW w:w="3600" w:type="dxa"/></w:tblPr>
                <w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>
                <w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
                paragraph(NOTE_INDEX + 2, &long, false, false)
            ));
        }
    }
    body.push_str(&paragraph(NOTE_INDEX, "日本", true, true));
    if case == Case::FootnoteSplit {
        body.push_str(&paragraph(
            NOTE_INDEX + 1,
            &"中文日本".repeat(80),
            false,
            false,
        ));
    }
    body
}

#[derive(Clone, Copy, Debug)]
enum Sequence {
    InsertPage,
    DeletePageText,
    PageStarts,
    TwoRanges,
}

fn batches(doc: &EditingDoc, sequence: Sequence) -> Vec<Vec<Value>> {
    let paragraphs = doc.paragraphs("body").unwrap();
    let insert = |index: usize, text: &str| {
        json!({"op": "insertText", "at": "end", "text": text, "target": {
            "kind": "paragraph", "story": "body", "paraId": paragraphs[index].para_id
        }})
    };
    let start = 3 * NOTE_INDEX / 4;
    match sequence {
        Sequence::InsertPage => vec![vec![insert(start, &"中文日本".repeat(80))]],
        Sequence::DeletePageText => vec![
            paragraphs[start..start + PER_PAGE]
                .iter()
                .map(|p| {
                    json!({"op": "deleteText", "target": {
                        "kind": "paragraph", "story": "body", "paraId": p.para_id
                    }})
                })
                .collect(),
        ],
        Sequence::PageStarts => vec![
            (start..NOTE_INDEX)
                .step_by(PER_PAGE)
                .map(|index| insert(index, "中"))
                .collect(),
        ],
        Sequence::TwoRanges => [2 * NOTE_INDEX / 3, start]
            .map(|index| vec![insert(index, "中")])
            .into(),
    }
}

fn resident_positions(engine: &EngineSession, request: &Value) -> Vec<Vec<(f64, f64, f64)>> {
    let chains = serde_json::from_value(request["measurement"]["fontChains"].clone()).unwrap();
    let (list, unreadable) = engine
        .retained_pages_display_list(&chains, &|_| true)
        .unwrap();
    assert!(unreadable.is_empty());
    list.pages
        .iter()
        .map(|page| {
            assert!(!page.unbuilt);
            page.primitives
                .iter()
                .chain(
                    page.note_areas
                        .iter()
                        .flat_map(|area| area.separator_primitives.iter().chain(&area.primitives)),
                )
                .filter_map(|primitive| match primitive {
                    Primitive::GlyphRun(run) => Some(&run.glyphs),
                    _ => None,
                })
                .flatten()
                .map(|g| (g.x, g.y, g.advance))
                .collect()
        })
        .collect()
}

#[test]
fn justified_positions_match_full_layout_after_each_bulk_edit() {
    docx_layout::clear_measure_fonts();
    let bytes = betteroffice_fonts::decode(JAPANESE, None, 64 << 20).unwrap();
    let font = docx_layout::register_measure_font(&bytes).unwrap();
    let mut mismatches = Vec::new();
    for case in [
        Case::Cjk,
        Case::Mixed,
        Case::Float,
        Case::Table,
        Case::ComplexSize,
        Case::FootnoteSplit,
    ] {
        let package = fixture::with_body(&generated_body(case));
        for sequence in [
            Sequence::InsertPage,
            Sequence::DeletePageText,
            Sequence::PageStarts,
            Sequence::TwoRanges,
        ] {
            let host = EditingDoc::new(3911);
            seed_from_docx(&host, &package).unwrap();
            let engine = EngineSession::new(3912);
            engine.layout_document_with_regions_retained("{}").unwrap();
            engine
                .doc()
                .apply_host_update_v1(&host.encode_state_as_update_v1())
                .unwrap();
            engine
                .doc()
                .set_note_separator_state(host.note_separator_state().unwrap());
            let mut request = fixture::region_request(&engine, &package, font);
            request["regions"]["sections"] = json!([{
                "sectionId": "main", "pageSize": {"w": 452, "h": 600},
                "margins": {"top": 96, "right": 96, "bottom": 96, "left": 96}
            }]);
            let input = request.to_string();
            if case == Case::FootnoteSplit {
                let initial = engine
                    .layout_document_with_regions_retained_json(&input)
                    .unwrap();
                let initial: Value = serde_json::from_str(&initial).unwrap();
                let page = &initial["layout"]["pages"][NOTE_INDEX / PER_PAGE];
                assert!(page["footnoteReservedHeight"].as_f64().unwrap() > 0.0);
                let split = &page["fragments"][1];
                assert_eq!(split["carriedToNext"], true);
                assert!(split["toLine"].as_u64().unwrap() < 19);
            } else {
                engine
                    .layout_document_with_regions_retained(&input)
                    .unwrap();
            }
            for (edit, steps) in batches(&host, sequence).into_iter().enumerate() {
                let batch = serde_json::from_value(json!({
                    "expectVersion": host.version(), "history": "none", "steps": steps
                }))
                .unwrap();
                assert!(
                    host.apply_edits(&batch, &UndoSession::new())
                        .unwrap()
                        .unwrap()
                        .applied
                );
                let before = engine.stats();
                let min_entries = 2 * before.retained_measured_blocks + before.retained_pages;
                assert!(
                    min_entries > 1024,
                    "uncompacted pass must exceed the entry budget"
                );
                let update = host.encode_state_as_update_v1();
                engine.doc().apply_host_update_v1(&update).unwrap();
                engine
                    .layout_document_with_regions_retained(&input)
                    .unwrap();
                let after = engine.stats();
                assert_eq!(
                    after.incremental_pagination_calls,
                    before.incremental_pagination_calls + 1,
                    "{case:?} {sequence:?} edit {edit}"
                );
                let placed = after.pagination_blocks_placed - before.pagination_blocks_placed;
                assert!(
                    placed > 0 && placed < before.retained_measured_blocks as u64,
                    "{case:?} {sequence:?} edit {edit} placed {placed} blocks"
                );
                if matches!(sequence, Sequence::InsertPage) {
                    assert!(after.retained_pages > before.retained_pages);
                }
                let fresh = EngineSession::new(3913);
                fresh.doc().apply_update_v1(&update).unwrap();
                fresh
                    .doc()
                    .set_note_separator_state(host.note_separator_state().unwrap());
                fresh.layout_document_with_regions_retained(&input).unwrap();
                assert_eq!(fresh.stats().incremental_pagination_calls, 0);
                let actual = resident_positions(&engine, &request);
                let expected = resident_positions(&fresh, &request);
                assert!(expected.len() >= NOTE_INDEX / PER_PAGE);
                for page in 0..actual.len().max(expected.len()) {
                    if actual.get(page) != expected.get(page) {
                        mismatches.push((case, sequence, edit, page));
                    }
                }
            }
        }
    }
    assert!(
        mismatches.is_empty(),
        "(case, sequence, edit, page): {mismatches:?}"
    );
}
