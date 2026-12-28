//! A region layout measured a few blocks at a time lays out exactly as one pass, on the
//! repository's DOCX corpus and on generated documents, and leaves the same retained state.

#[allow(dead_code)]
#[path = "support/page_fixture.rs"]
mod fixture;
#[path = "support/page_end.rs"]
mod page_end;

use std::path::PathBuf;

use docx_edit::{
    EditCtx, EngineSession, FormatPolicy, Position, SegmentContent, StoryRange, seed_from_docx,
};
use fixture::{FONT, p, r, region_request, with_body, with_body_and_note};

const CORPUS: &[&str] = &[
    "crates/betteroffice-docx/tests/corpus/fixtures/betteroffice-demo.docx",
    "crates/betteroffice-docx/tests/corpus/fixtures/wordprocessingml-comprehensive.docx",
    "crates/docx-edit/tests/fixtures/page-fragments/pages.docx",
    "crates/docx-edit/tests/fixtures/structured-export/principal.docx",
    "crates/docx-edit/tests/fixtures/footnote-anchor.docx",
    "crates/docx-edit/tests/fixtures/suppressed-list-markers.docx",
    "crates/ooxml-redact/tests/fixtures/redaction-integrity.docx",
    "packages/docx-react/src/components/DocxEditor/hooks/__fixtures__/probe-linked-header.docx",
];

fn seeded(bytes: &[u8], font: u32) -> (EngineSession, String) {
    let engine = EngineSession::new(71);
    seed_from_docx(engine.doc(), bytes).unwrap();
    let request = region_request(&engine, bytes, font).to_string();
    (engine, request)
}

fn stepped(engine: &EngineSession, request: &str, blocks: usize) -> String {
    let mut progress = engine.begin_region_layout(request).unwrap();
    while progress.layout_json.is_none() {
        let before = progress.measured_blocks;
        progress = engine.resume_region_layout(blocks).unwrap();
        assert!(progress.layout_json.is_some() || progress.measured_blocks == before + blocks);
    }
    progress.layout_json.unwrap()
}

/// Types into the middle of the body's first run of text.
fn type_into(engine: &EngineSession) {
    let mut offset = 0;
    let mut at = None;
    for segment in engine.doc().story_segments("body").unwrap() {
        match segment.content {
            SegmentContent::Text(text) => {
                let units = text.encode_utf16().count() as u32;
                if units > 1 {
                    at = Some(offset + units / 2);
                    break;
                }
                offset += units;
            }
            _ => offset += 1,
        }
    }
    engine
        .doc()
        .insert_text(
            &EditCtx::local("", ""),
            Position::new("body", at.expect("the body has text")),
            "typed ",
            FormatPolicy::Inherit,
        )
        .unwrap();
}

fn assert_retained_matches_fresh(
    name: &str,
    engine: &EngineSession,
    request: &str,
    bytes: &[u8],
    font: u32,
) {
    let (fresh, _) = seeded(bytes, font);
    fresh
        .doc()
        .apply_update_v1(&engine.doc().encode_state_as_update_v1())
        .unwrap();
    let expected = fresh
        .layout_document_with_regions_retained_json(request)
        .unwrap();
    assert_eq!(
        engine.retained_layout_json().unwrap(),
        expected,
        "{name}: retained JSON"
    );
    assert_eq!(
        engine.retained_kernel_inputs_json().unwrap(),
        fresh.retained_kernel_inputs_json().unwrap(),
        "{name}: kernel inputs"
    );
    engine.build_display_list_frame("{}", 0).unwrap();
    fresh.build_display_list_frame("{}", 0).unwrap();
    let pages = |engine: &EngineSession| {
        engine
            .with_display_list(|list| serde_json::to_vec(&list.pages).unwrap())
            .unwrap()
    };
    assert_eq!(pages(engine), pages(&fresh), "{name}: display pages");
}

fn assert_stepped_equals_whole(name: &str, bytes: &[u8], edit_after: bool) {
    docx_layout::clear_measure_fonts();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let (whole, request) = seeded(bytes, font);
    let expected = whole
        .layout_document_with_regions_retained_json(&request)
        .unwrap();
    assert_eq!(
        whole
            .layout_document_with_regions_retained_json(&request)
            .unwrap(),
        expected,
        "{name}: identical resident pass"
    );
    assert_retained_matches_fresh(name, &whole, &request, bytes, font);
    for blocks in [1, 5, 64] {
        let (engine, _) = seeded(bytes, font);
        assert_eq!(
            stepped(&engine, &request, blocks),
            expected,
            "{name}: {blocks} blocks a step"
        );
    }
    let (engine, _) = seeded(bytes, font);
    engine
        .layout_document_with_regions_prefix_retained_json(&request, 1)
        .unwrap();
    assert_eq!(
        stepped(&engine, &request, 3),
        expected,
        "{name}: completing a prefix"
    );
    if !edit_after {
        return;
    }
    // The retained state matches too: the next pass after an edit reuses it alike.
    type_into(&whole);
    type_into(&engine);
    let after_edit = whole
        .layout_document_with_regions_retained_json(&request)
        .unwrap();
    assert_eq!(
        engine
            .layout_document_with_regions_retained_json(&request)
            .unwrap(),
        after_edit,
        "{name}: the pass after an edit"
    );
    assert_retained_matches_fresh(name, &engine, &request, bytes, font);
}

#[test]
fn final_empty_paragraph_across_layout_routes() {
    use docx_edit::structured::{PageExportOptions, RevisionView};
    use serde_json::{Value, json};

    #[track_caller]
    fn check_layout(reply: String, pages: usize) {
        let reply: Value = serde_json::from_str(&reply).unwrap();
        let layout = reply.get("layout").unwrap_or(&reply);
        assert_eq!(layout["pages"].as_array().unwrap().len(), pages);
        let first = layout["pages"][0]["fragments"].as_array().unwrap();
        assert_eq!(first.len(), if pages == 1 { 2 } else { 1 });
    }

    docx_layout::clear_measure_fonts();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    for (bytes, mut input, pages) in page_end::cases() {
        let (engine, request) = seeded(&bytes, font);
        let fresh = || seeded(&bytes, font).0;
        engine
            .layout_document_with_regions_retained(&request)
            .unwrap();
        assert_eq!(engine.stats().retained_pages, pages);
        let meta = fresh()
            .layout_document_with_regions_retained_meta(&request)
            .unwrap();
        assert_eq!(meta.page_count, pages);
        let full = fresh().layout_document_with_regions_json(&request).unwrap();
        check_layout(full, pages);
        let retained = fresh()
            .layout_document_with_regions_retained_json(&request)
            .unwrap();
        check_layout(retained, pages);
        check_layout(stepped(&fresh(), &request, 1), pages);

        let prefix = |session: &EngineSession| {
            session
                .layout_document_with_regions_prefix_retained_json(&request, 1)
                .unwrap()
        };
        check_layout(prefix(&fresh()), pages);
        let preview = EngineSession::new(72);
        assert!(docx_edit::seed_docx_preview(preview.doc(), &bytes, 2).unwrap());
        check_layout(prefix(&preview), pages);
        let exact = fresh();
        let result = exact
            .layout_document_with_regions_exact_prefix_retained(&request, 1)
            .unwrap();
        assert_eq!(result.pages, pages);
        check_layout(exact.retained_layout_json().unwrap(), pages);

        input["options"]["documentHasNotes"] = json!(pages == 1);
        let measured = input.to_string();
        check_layout(fresh().layout_document_json(&measured).unwrap(), pages);
        let regions = fresh()
            .layout_document_with_regions_json(&measured)
            .unwrap();
        check_layout(regions, pages);

        let mut worker: Value = serde_json::from_str(&request).unwrap();
        worker["notes"]["contents"] = json!([{"id": 1, "noteKind": "footnote", "height": 0}]);
        let plain = json!({"workerOwned": worker, "measured": [], "options": input["options"]});
        let session = fresh();
        let reply = session.layout_document_json(&plain.to_string()).unwrap();
        check_layout(reply, pages);
        if pages == 1 {
            session.build_display_list_frame("{}", 0).unwrap();
            session.doc().create_story("fn:1", "Note", "", "").unwrap();
            session.apply_and_layout("body", 1).unwrap();
            assert_eq!(session.stats().retained_pages, 2);

            input["options"]["documentHasNotes"] = json!(false);
            input["notes"] = worker["notes"].clone();
            let output = fresh()
                .layout_document_with_regions_json(&input.to_string())
                .unwrap();
            check_layout(output, 2);
        }

        let options = PageExportOptions::new(RevisionView::Markup);
        let live = engine.export_structured_with_pages(&options).unwrap();
        assert_eq!(live.content.layout.pages.len(), pages);
        let snapshot = fresh()
            .export_snapshot_with_private_fonts(&[FONT], &request, &options)
            .unwrap()
            .unwrap();
        assert_eq!(snapshot.layout.pages.len(), pages);

        let resident = fresh();
        worker["regions"]["sections"]
            .as_array_mut()
            .unwrap()
            .truncate(1);
        worker["notes"]["contents"] = json!([]);
        resident
            .layout_document_with_regions_retained(&worker.to_string())
            .unwrap();
        resident.build_display_list_frame("{}", 0).unwrap();
        let before = resident.stats().resident_reused_blocks;
        type_into(&resident);
        resident.apply_and_layout("body", 1).unwrap();
        assert!(resident.stats().resident_reused_blocks > before);
        check_layout(resident.retained_layout_json().unwrap(), pages);
    }
}

#[test]
fn the_corpus_lays_out_alike_in_steps() {
    let root = PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../..");
    for path in CORPUS {
        assert_stepped_equals_whole(path, &std::fs::read(root.join(path)).unwrap(), true);
    }
}

/// A small deterministic generator, so each document is reproducible from its seed.
struct Rng(u64);

impl Rng {
    fn next(&mut self, below: u64) -> u64 {
        self.0 ^= self.0 << 13;
        self.0 ^= self.0 >> 7;
        self.0 ^= self.0 << 17;
        self.0 % below
    }
}

fn section(columns: u64, last: bool) -> String {
    let properties = format!(
        r#"<w:cols w:num="{columns}" w:space="360"/><w:pgSz w:w="7200" w:h="5760"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="300" w:footer="300" w:gutter="0"/>"#
    );
    if last {
        format!("<w:sectPr>{properties}</w:sectPr>")
    } else {
        p(
            "",
            &format!("<w:pPr><w:sectPr>{properties}</w:sectPr></w:pPr>"),
        )
    }
}

/// A generated document.
fn generated(seed: u64) -> Vec<u8> {
    let mut rng = Rng(seed * 2_654_435_761 + 1);
    let mut body = String::new();
    let text = |rng: &mut Rng, words: u64| {
        (0..words)
            .map(|index| format!("w{}{}", index, rng.next(1000)))
            .collect::<Vec<_>>()
            .join(" ")
    };
    for index in 0..40 + rng.next(80) {
        let id = format!("{:08X}", seed * 1000 + index);
        match rng.next(12) {
            0 => body.push_str(&p(
                &id,
                &format!("<w:pPr><w:keepNext/></w:pPr>{}", r(&text(&mut rng, 3))),
            )),
            1 => body.push_str(&p(&id, r#"<w:r><w:br w:type="page"/></w:r>"#)),
            2 => {
                body.push_str(&section(1 + rng.next(3), false));
            }
            3 => body.push_str(&p(
                &id,
                &format!(
                    r#"{}<w:r><w:footnoteReference w:id="1"/></w:r>{}"#,
                    r(&text(&mut rng, 8)),
                    r(&text(&mut rng, 8))
                ),
            )),
            4 | 5 => {
                let floating = rng.next(3) == 0;
                let rows = 1 + rng.next(12);
                let mut table = String::from("<w:tbl><w:tblPr>");
                if floating {
                    table.push_str(r#"<w:tblpPr w:leftFromText="120" w:rightFromText="120" w:vertAnchor="text" w:horzAnchor="text" w:tblpY="60"/><w:tblW w:w="1800" w:type="dxa"/>"#);
                }
                table.push_str(r#"</w:tblPr><w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="1800"/></w:tblGrid>"#);
                for row in 0..rows {
                    let header = if row == 0 && !floating {
                        "<w:trPr><w:tblHeader/></w:trPr>"
                    } else {
                        ""
                    };
                    let (left, right) = (1 + rng.next(10), 1 + rng.next(4));
                    table.push_str(&format!(
                        "<w:tr>{header}<w:tc>{}</w:tc><w:tc>{}</w:tc></w:tr>",
                        p("", &r(&text(&mut rng, left))),
                        p("", &r(&text(&mut rng, right)))
                    ));
                }
                table.push_str("</w:tbl>");
                body.push_str(&table);
            }
            6 => body.push_str(&p(&id, "")),
            _ => {
                let words = 5 + rng.next(60);
                body.push_str(&p(&id, &r(&text(&mut rng, words))));
            }
        }
    }
    body.push_str(&section(1, true));
    let note = p(
        "",
        &r("A note long enough to take a line or two of its own."),
    );
    with_body_and_note(&body, &note)
}

#[test]
fn generated_documents_lay_out_alike_in_steps() {
    for seed in 1..=24 {
        let bytes = generated(seed);
        assert_stepped_equals_whole(&format!("generated document {seed}"), &bytes, true);
    }
}

enum SplitRowSize {
    FitsPage,
    Oversized,
}

fn generated_split_table(seed: u64, size: SplitRowSize, with_minimum: bool) -> Vec<u8> {
    let mut rng = Rng(seed * 2_654_435_761 + 1);
    let table = |width: u64, rows: &str| {
        format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="{width}" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="{width}"/></w:tblGrid>{rows}</w:tbl>"#
        )
    };
    let row = |properties: &str, content: &str| {
        format!("<w:tr><w:trPr>{properties}</w:trPr><w:tc>{content}</w:tc></w:tr>")
    };
    let minimum = |height: u64| format!(r#"<w:trHeight w:val="{height}" w:hRule="atLeast"/>"#);
    if matches!(size, SplitRowSize::FitsPage) {
        let line = |id, height, text: &str| exact_line(id, height, &r(text));
        let content: String = (0..11 + rng.next(2))
            .map(|i| line(10 + i, 300, "Cell"))
            .collect();
        let height = minimum(1800 + rng.next(300));
        let body = [
            line(1, 4320, "A"),
            line(2, 300, "B"),
            line(3, 1350 + rng.next(150), "Above"),
            table(
                3000 + rng.next(1200),
                &row(if with_minimum { &height } else { "" }, &content),
            ),
            section(1, true),
        ]
        .concat();
        return with_body(&body);
    }
    let nested: String = (0..3 + rng.next(3))
        .map(|i| {
            row(
                "",
                &p(&format!("030000{i:02X}"), &r(&format!("Nested {i}"))),
            )
        })
        .collect();
    let mut tall = p("02000001", &r("Top"));
    let nested_at = 4 + rng.next(8);
    for i in 0..17 + rng.next(6) {
        if i == nested_at {
            tall.push_str(&table(2100, &nested));
        }
        tall.push_str(&p(&format!("021000{i:02X}"), &r(&format!("Line {i}"))));
    }
    tall.push_str(&p("02000002", ""));
    tall.push_str(&p("02000003", &r("End")));
    let note = p(
        "01000003",
        &format!(r#"{}<w:r><w:footnoteReference w:id="1"/></w:r>"#, r("Note")),
    );
    let note_minimum = minimum(600 + rng.next(600));
    let height = 480 + rng.next(1500);
    let tall_minimum = minimum(if seed == 1 { 3300 } else { height });
    let rows = [
        row("<w:tblHeader/>", &p("01000002", &r("Header"))),
        row(&note_minimum, &note),
        row(if with_minimum { &tall_minimum } else { "" }, &tall),
        row("<w:cantSplit/>", &p("01000004", &r("Keep together"))),
    ]
    .concat();
    let body = [
        p("01000001", &r("Above")),
        table(3000 + rng.next(1200), &rows),
        p("01000005", &r("Below")),
        section(1, true),
    ]
    .concat();
    with_body_and_note(&body, &p("04000001", &r("Table footnote")))
}

#[test]
fn oversized_rows_keep_their_first_slice_and_lay_out_alike_after_edits() {
    const CELL: &str = "body:t0:r2c0";
    docx_layout::clear_measure_fonts();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let ctx = EditCtx::local("", "");
    let mut checked_slice = false;
    for seed in 1..=24 {
        let bytes = generated_split_table(seed, SplitRowSize::Oversized, true);
        let (engine, request) = seeded(&bytes, font);
        let initial: serde_json::Value =
            serde_json::from_str(&stepped(&engine, &request, 2)).unwrap();
        let split_pages = initial["layout"]["pages"]
            .as_array()
            .unwrap()
            .iter()
            .filter(|page| {
                let fragments = page["fragments"].as_array().unwrap();
                fragments.iter().any(|fragment| {
                    fragment["kind"] == "table"
                        && fragment["rowStart"].as_u64().unwrap() <= 2
                        && fragment["rowEnd"].as_u64().unwrap() > 2
                })
            })
            .count();
        assert!(split_pages > 1, "seed {seed}: tall row must split");
        let pages = &initial["layout"]["pages"];
        let start = &pages[0]["fragments"][1];
        if !checked_slice {
            let plain = generated_split_table(seed, SplitRowSize::Oversized, false);
            let (control, request) = seeded(&plain, font);
            let without: serde_json::Value =
                serde_json::from_str(&stepped(&control, &request, 2)).unwrap();
            let first = &without["layout"]["pages"][0]["fragments"][1];
            if first["rowEnd"] == 3 && first["clipBottom"].is_number() {
                assert_eq!(start["rowEnd"], 3);
                assert_eq!(start["clipBottom"], first["clipBottom"]);
                checked_slice = true;
            }
        }
        engine.build_display_list_frame("{}", 0).unwrap();
        let check = |edit: &str| {
            engine
                .layout_document_with_regions_retained(&request)
                .unwrap();
            assert_retained_matches_fresh(
                &format!("split table {seed}: {edit}"),
                &engine,
                &request,
                &bytes,
                font,
            );
        };
        let doc = engine.doc();
        type_into(&engine);
        check("type above");

        let (story, at) = match seed % 4 {
            0 => ("body", 0),
            1 => (CELL, 0),
            2 => (CELL, doc.story_len(CELL).unwrap() - 1),
            _ => ("body", doc.story_len("body").unwrap() - 1),
        };
        doc.split_paragraph(&ctx, Position::new(story, at), None)
            .unwrap();
        check("insert paragraph");
        doc.delete_range(&ctx, StoryRange::new(story, at, at + 1))
            .unwrap();
        check("delete paragraph");

        let before = engine.stats().incremental_pagination_calls;
        doc.replace_range(
            &ctx,
            StoryRange::new(CELL, 0, 3),
            "The first line now wraps across the width of the cell.",
        )
        .unwrap();
        check("replace before the split");
        let end = doc.story_len(CELL).unwrap() - 1;
        doc.replace_range(&ctx, StoryRange::new(CELL, end - 3, end), "Last line")
            .unwrap();
        check("replace after the split");
        assert!(
            engine.stats().incremental_pagination_calls > before,
            "seed {seed}: cell edits must exercise incremental pagination"
        );

        doc.insert_text(
            &ctx,
            Position::new("body", doc.story_len("body").unwrap() - 1),
            " typed",
            FormatPolicy::Inherit,
        )
        .unwrap();
        check("type below");
    }
    assert!(checked_slice, "no seed started the tall row on page one");
}

#[test]
fn edits_above_a_row_move_it_to_the_next_page_and_back() {
    docx_layout::clear_measure_fonts();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let ctx = EditCtx::local("", "");
    let mut started = false;
    let mut stopped = false;
    for seed in 1..=8 {
        let bytes = generated_split_table(seed, SplitRowSize::FitsPage, true);
        let plain = generated_split_table(seed, SplitRowSize::FitsPage, false);
        let (engine, request) = seeded(&bytes, font);
        let (control, _) = seeded(&plain, font);
        let mut request: serde_json::Value = serde_json::from_str(&request).unwrap();
        request["notes"]["contents"] = serde_json::json!([]);
        let request = request.to_string();
        let place = |session: &EngineSession| {
            let output = session
                .layout_document_with_regions_retained_json(&request)
                .unwrap();
            let layout: serde_json::Value = serde_json::from_str(&output).unwrap();
            let pages = layout["layout"]["pages"].as_array().unwrap();
            for (page, value) in pages.iter().enumerate() {
                for part in value["fragments"].as_array().unwrap() {
                    if part["kind"] == "table" {
                        assert!(part["clipTop"].is_null());
                        return (page, part["clipBottom"].as_f64());
                    }
                }
            }
            panic!("seed {seed}: missing table")
        };
        let initial = place(&engine);
        assert_eq!(initial, place(&control));
        assert!(initial.1.is_some_and(|clip| clip > 0.0));
        let at = "A\nB\nAb".len() as u32;
        let mut moved = false;
        for insert in [true, false] {
            let edit = |session: &EngineSession, source: &[u8]| {
                let before = session.stats().incremental_pagination_calls;
                let doc = session.doc();
                if insert {
                    doc.insert_hard_break(&ctx, Position::new("body", at))
                        .unwrap();
                } else {
                    doc.delete_range(&ctx, StoryRange::new("body", at, at + 1))
                        .unwrap();
                }
                let start = place(session);
                assert!(session.stats().incremental_pagination_calls > before);
                assert_retained_matches_fresh(
                    &format!("seed {seed}, insert break: {insert}"),
                    session,
                    &request,
                    source,
                    font,
                );
                start
            };
            let actual = edit(&engine, &bytes);
            let without = edit(&control, &plain);
            assert!(without.1.is_some_and(|clip| clip > 0.0));
            let now = actual == (without.0 + 1, None);
            started |= !moved && now;
            stopped |= moved && actual == without;
            moved = now;
        }
    }
    assert!(started, "no edit moved a row that had room for lines");
    assert!(stopped, "no edit restored the split above the page break");
}

fn exact_line(id: u64, height: u64, content: &str) -> String {
    p(
        &format!("{id:08X}"),
        &format!(
            r#"<w:pPr><w:spacing w:before="0" w:after="0" w:line="{height}" w:lineRule="exact"/><w:widowControl w:val="0"/></w:pPr>{content}"#
        ),
    )
}

const LAST_BODY_LINE: u64 = 4 + 22 * 7;

fn minimum_row_document(reference: Option<u64>) -> Vec<u8> {
    let cell: String = (2..12).map(|id| exact_line(id, 300, &r("Cell"))).collect();
    let mut body = exact_line(1, 3000, &r("Above"));
    body.push_str(&format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="3600" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="2100" w:hRule="atLeast"/></w:trPr><w:tc>{cell}</w:tc></w:tr></w:tbl>"#
    ));
    for index in 0..=LAST_BODY_LINE {
        let mut content = r("Body");
        if Some(index) == reference {
            content.push_str(r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#);
        }
        body.push_str(&exact_line(100 + index, 600, &content));
    }
    body.push_str(&section(1, true));
    with_body_and_note(&body, &exact_line(500, 300, &r("Note")))
}

fn assert_minimum_row(engine: &EngineSession, split: bool, reserved: bool) {
    let output: serde_json::Value =
        serde_json::from_str(&engine.retained_layout_json().unwrap()).unwrap();
    let pages = output["layout"]["pages"].as_array().unwrap();
    assert!(pages.len() > 20);
    let has_reservation = pages.iter().any(|page| {
        page["footnoteReservedHeight"]
            .as_f64()
            .is_some_and(|height| height > 0.0)
    });
    assert_eq!(has_reservation, reserved);
    assert_first_row(pages, split);
}

fn assert_first_row(pages: &[serde_json::Value], split: bool) {
    let first = pages[0]["fragments"].as_array().unwrap();
    let second = &pages[1]["fragments"][0];
    assert_eq!(second["kind"], "table");
    if split {
        assert_eq!(first[1]["kind"], "table");
        assert_eq!(first[1]["clipBottom"], 80.0);
        assert_eq!(second["clipTop"], 80.0);
    } else {
        assert_eq!(first.len(), 1);
        assert!(second["clipTop"].is_null());
        assert!(second["clipBottom"].is_null());
    }
}

fn without_note_stories(bytes: &[u8]) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(bytes).unwrap();
    for (name, xml) in &mut parts {
        let root = match name.as_str() {
            "word/footnotes.xml" => "footnotes",
            "word/endnotes.xml" => "endnotes",
            _ => continue,
        };
        *xml = format!(
            r#"<w:{root} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#
        )
        .into_bytes();
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn assert_partial_row(json: &str, split: bool, provisional: bool) {
    let output: serde_json::Value = serde_json::from_str(json).unwrap();
    assert_eq!(
        output["provisional"].as_bool().unwrap_or(false),
        provisional
    );
    assert_eq!(output["layout"]["partial"], true);
    let pages = output["layout"]["pages"].as_array().unwrap();
    assert_first_row(pages, split);
    assert!(
        pages
            .iter()
            .all(|page| page.get("footnoteReservedHeight").is_none())
    );
}

fn assert_row_preview(bytes: &[u8], font: u32, preview_split: bool, full_split: bool) {
    let (engine, request) = seeded(bytes, font);
    let preview = EngineSession::new(71);
    assert!(docx_edit::seed_docx_preview(preview.doc(), bytes, 64).unwrap());
    for session in [&engine, &preview] {
        let prefix = session
            .layout_document_with_regions_prefix_retained_json(&request, 1)
            .unwrap();
        assert_partial_row(&prefix, preview_split, true);
    }

    engine
        .layout_document_with_regions_retained(&request)
        .unwrap();
    assert_minimum_row(&engine, full_split, preview_split && full_split);
    assert_retained_matches_fresh("completing a preview", &engine, &request, bytes, font);
}

#[test]
fn first_pages_preview_leaves_a_row_split_when_the_document_has_a_note() {
    docx_layout::clear_measure_fonts();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let with_note = minimum_row_document(Some(LAST_BODY_LINE));
    let without_note = without_note_stories(&minimum_row_document(None));
    for (bytes, split) in [(&with_note, true), (&without_note, false)] {
        assert_row_preview(bytes, font, split, split);

        let session = EngineSession::new(71);
        assert!(docx_edit::seed_docx_preview(session.doc(), bytes, 8).unwrap());
        session.set_partial_document(true);
        let request = region_request(&session, bytes, font).to_string();
        let prefix = session
            .layout_document_with_regions_prefix_retained_json(&request, 1)
            .unwrap();
        assert_partial_row(&prefix, split, false);
        let retained = session
            .layout_document_with_regions_retained_json(&request)
            .unwrap();
        assert_partial_row(&retained, split, false);

        for story in session.doc().list_stories().stories {
            session.doc().delete_story(&story.story).unwrap();
        }
        seed_from_docx(session.doc(), bytes).unwrap();
        session.set_partial_document(false);
        let request = region_request(&session, bytes, font).to_string();
        let meta = session
            .layout_document_with_regions_retained_meta(&request)
            .unwrap();
        assert!(!meta.partial);
        assert_minimum_row(&session, split, split);
        let inputs: serde_json::Value =
            serde_json::from_str(&session.retained_kernel_inputs_json().unwrap()).unwrap();
        assert!(inputs["options"]["footnoteReservedHeights"]["0"].is_null());
    }
}

#[test]
fn known_limit_first_pages_preview_misjudges_a_note_without_a_visible_reference() {
    docx_layout::clear_measure_fonts();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let reference_only = without_note_stories(&minimum_row_document(Some(LAST_BODY_LINE)));
    let stories_only = minimum_row_document(None);
    assert_row_preview(&reference_only, font, false, true);
    assert_row_preview(&stories_only, font, true, false);
}

#[test]
fn row_starts_ignore_notes_that_never_reserve_room() {
    const NOTE: &str = r#"<w:footnoteReference w:id="1"/>"#;
    const HEADER: &str = r#"<w:headerReference w:type="default" r:id="rIdHeader1"/>"#;
    let text_box = format!(
        r#"<w:r><w:drawing
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wp:inline><wp:extent cx="914400" cy="304800"/><wp:docPr id="1" name="Box"/>
            <a:graphic><a:graphicData
                uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/></wps:spPr>
            <wps:txbx><w:txbxContent><w:p><w:r><w:t>Box</w:t></w:r><w:r>{NOTE}</w:r></w:p>
            </w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>
            </wp:inline></w:drawing></w:r>"#
    );
    let hidden = format!("<w:r><w:rPr><w:vanish/></w:rPr>{NOTE}</w:r>");
    docx_layout::clear_measure_fonts();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let base = ooxml_opc::unzip_parts(&minimum_row_document(None)).unwrap();
    let last = 100 + LAST_BODY_LINE;
    for (name, story, extra) in [
        ("header", "hf:rIdHeader1", None),
        ("box", "body", Some(text_box)),
        ("hidden", "body", Some(hidden)),
    ] {
        let package = |note: &str| {
            let mut parts = base.clone();
            let mut replace = |part: &str, from: &str, to: &str| {
                let (_, data) = parts.iter_mut().find(|(path, _)| path == part).unwrap();
                let xml = std::str::from_utf8(data).unwrap();
                assert!(xml.contains(from));
                *data = xml.replacen(from, to, 1).into_bytes();
            };
            if let Some(run) = &extra {
                let content = run.replace(NOTE, note) + &r("Body");
                replace(
                    "word/document.xml",
                    &exact_line(last, 600, &r("Body")),
                    &exact_line(last, 600, &content),
                );
            } else {
                let section = format!("<w:sectPr>{HEADER}");
                let end = format!("<w:r>{note}</w:r></w:p>");
                replace("word/document.xml", "<w:sectPr>", &section);
                replace("word/header1.xml", "</w:p>", &end);
            }
            ooxml_opc::rezip_parts(&parts).unwrap()
        };
        let bytes = package(NOTE);
        let (engine, request) = seeded(&bytes, font);
        let (control, control_request) = seeded(&package(""), font);
        let segments = engine.doc().story_segments(story).unwrap();
        let has_reference = segments.iter().any(|segment| {
            let SegmentContent::OtherEmbed { kind, payload } = &segment.content else {
                return false;
            };
            if name == "box" {
                matches!(
                    payload.get("shapeJson"),
                    Some(yrs::Any::String(shape)) if shape.contains("footnoteRef")
                )
            } else {
                kind == "noteRef"
            }
        });
        assert!(has_reference, "{name}");
        let row = |session: &EngineSession, request: &str| {
            let output = session
                .layout_document_with_regions_retained_json(request)
                .unwrap();
            let output: serde_json::Value = serde_json::from_str(&output).unwrap();
            let pages = output["layout"]["pages"].as_array().unwrap();
            assert_first_row(pages, false);
            for page in pages {
                assert!(page.get("footnoteReservedHeight").is_none(), "{name}");
                assert!(page.get("noteAreas").is_none(), "{name}");
            }
            if name == "header" {
                assert_eq!(pages[0]["headerFooterRefs"]["headerDefault"], "rIdHeader1");
            } else if name == "box" {
                let inputs = session.retained_kernel_inputs_json().unwrap();
                let inputs: serde_json::Value = serde_json::from_str(&inputs).unwrap();
                assert!(
                    inputs["measured"]
                        .as_array()
                        .unwrap()
                        .iter()
                        .flat_map(|entry| entry["block"]["runs"].as_array().into_iter().flatten())
                        .any(|run| run["inlineShape"].is_object())
                );
            }
            pages[1]["fragments"][0].clone()
        };
        let expected = row(&control, &control_request);
        assert_eq!(row(&engine, &request), expected, "{name}");
        let ctx = EditCtx::local("", "");
        let at = engine.doc().story_len("body").unwrap() - 3;
        engine
            .doc()
            .replace_range(&ctx, StoryRange::new("body", at, at + 1), "x")
            .unwrap();
        assert_eq!(row(&engine, &request), expected, "{name}");
        assert_retained_matches_fresh(name, &engine, &request, &bytes, font);
    }
}

#[test]
fn a_first_distant_footnote_splits_a_moved_row_until_removed() {
    docx_layout::clear_measure_fonts();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let bytes = minimum_row_document(None);
    let ctx = EditCtx::local("", "");
    for with_content in [true, false] {
        let (engine, request) = seeded(&bytes, font);
        let mut request: serde_json::Value = serde_json::from_str(&request).unwrap();
        if !with_content {
            request["notes"]["contents"] = serde_json::json!([]);
        }
        let request = request.to_string();
        let doc = engine.doc();
        let at = doc.story_len("body").unwrap() - 1;
        engine
            .layout_document_with_regions_retained(&request)
            .unwrap();
        assert_minimum_row(&engine, false, false);
        for insert in [true, false] {
            let before = engine.stats().incremental_pagination_calls;
            if insert {
                doc.insert_embed(
                    &ctx,
                    Position::new("body", at),
                    "noteRef",
                    vec![("footnoteRefId".to_owned(), yrs::Any::Number(1.0))],
                )
                .unwrap();
            } else {
                doc.delete_range(&ctx, StoryRange::new("body", at, at + 1))
                    .unwrap();
            }
            engine
                .layout_document_with_regions_retained(&request)
                .unwrap();
            if !with_content {
                assert!(engine.stats().incremental_pagination_calls > before);
            }
            assert_minimum_row(&engine, insert, insert && with_content);
            assert_retained_matches_fresh("distant footnote", &engine, &request, &bytes, font);
        }
    }
}

#[test]
fn text_edits_above_inside_and_below_a_moved_row_match_fresh_layout() {
    docx_layout::clear_measure_fonts();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let bytes = minimum_row_document(None);
    let (engine, request) = seeded(&bytes, font);
    let mut request: serde_json::Value = serde_json::from_str(&request).unwrap();
    request["notes"]["contents"] = serde_json::json!([]);
    let request = request.to_string();
    let doc = engine.doc();
    let below = doc.story_len("body").unwrap() - 2;
    engine
        .layout_document_with_regions_retained(&request)
        .unwrap();
    assert_minimum_row(&engine, false, false);
    for (story, at) in [("body", 1), ("body:t0:r0c0", 1), ("body", below)] {
        let before = engine.stats().incremental_pagination_calls;
        doc.replace_range(
            &EditCtx::local("", ""),
            StoryRange::new(story, at, at + 1),
            "x",
        )
        .unwrap();
        engine
            .layout_document_with_regions_retained(&request)
            .unwrap();
        assert!(engine.stats().incremental_pagination_calls > before);
        assert_minimum_row(&engine, false, false);
        assert_retained_matches_fresh(story, &engine, &request, &bytes, font);
    }
}

#[test]
fn removing_or_adding_the_only_footnote_matches_a_fresh_layout() {
    use serde_json::Value;

    #[derive(Clone, Copy, Debug)]
    enum Pass {
        Retained,
        Json,
        Stepped,
        Interactive,
    }

    docx_layout::clear_measure_fonts();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let ctx = EditCtx::local("", "");
    const PAGE_SIX: u64 = 4 + 3 * 7;
    for reference in [PAGE_SIX, LAST_BODY_LINE] {
        let bytes = minimum_row_document(Some(reference));
        let (probe, request) = seeded(&bytes, font);
        probe
            .layout_document_with_regions_retained(&request)
            .unwrap();
        let inputs: Value =
            serde_json::from_str(&probe.retained_kernel_inputs_json().unwrap()).unwrap();
        let mut request: Value = serde_json::from_str(&request).unwrap();
        request["options"]["noteSeparatorHeights"] =
            inputs["options"]["noteSeparatorHeights"].clone();
        let request = request.to_string();
        for pass in [Pass::Retained, Pass::Json, Pass::Stepped, Pass::Interactive] {
            let (host, _) = seeded(&bytes, font);
            let engine = EngineSession::new(72);
            engine.layout_document_with_regions_retained("{}").unwrap();
            engine
                .doc()
                .apply_host_update_v1(&host.doc().encode_state_as_update_v1())
                .unwrap();
            engine
                .doc()
                .set_note_separator_state(host.doc().note_separator_state().unwrap());
            if matches!(pass, Pass::Stepped) {
                engine
                    .layout_document_with_regions_prefix_retained_json(&request, 1)
                    .unwrap();
                stepped(&engine, &request, 5);
            } else {
                engine
                    .layout_document_with_regions_retained(&request)
                    .unwrap();
            }
            let check = |edit: &str, has_note: bool| {
                let name = format!("{pass:?}, reference {reference}, {edit}");
                assert_retained_matches_fresh(&name, &engine, &request, &bytes, font);
                let output: Value =
                    serde_json::from_str(&engine.retained_layout_json().unwrap()).unwrap();
                let pages = output["layout"]["pages"].as_array().unwrap();
                assert!(pages.len() > 20, "{name}");
                assert_eq!(pages[1]["fragments"][0]["kind"], "table", "{name}");
                let reserved: Vec<_> = pages
                    .iter()
                    .enumerate()
                    .filter(|(_, page)| {
                        page["footnoteReservedHeight"].as_f64().unwrap_or(0.0) > 0.0
                    })
                    .map(|(index, _)| index + 1)
                    .collect();
                let page = if reference == LAST_BODY_LINE {
                    pages.len()
                } else {
                    6
                };
                assert_eq!(reserved, has_note.then_some(page).as_slice(), "{name}");
            };
            check("initial", true);
            let bulk = matches!(pass, Pass::Retained | Pass::Json);
            let doc = if bulk { host.doc() } else { engine.doc() };
            let mut offset = 0;
            let at = doc
                .story_segments("body")
                .unwrap()
                .into_iter()
                .find_map(|segment| {
                    match segment.content {
                        SegmentContent::Text(text) => offset += text.encode_utf16().count() as u32,
                        SegmentContent::OtherEmbed { kind, .. } if kind == "noteRef" => {
                            return Some(offset);
                        }
                        _ => offset += 1,
                    }
                    None
                })
                .expect("footnote reference");
            let relayout = |edit: &str, has_note: bool| {
                if bulk {
                    engine
                        .doc()
                        .apply_host_update_v1(&doc.encode_state_as_update_v1())
                        .unwrap();
                }
                match pass {
                    Pass::Retained => engine
                        .layout_document_with_regions_retained(&request)
                        .unwrap(),
                    Pass::Json => {
                        engine
                            .layout_document_with_regions_retained_json(&request)
                            .unwrap();
                    }
                    Pass::Stepped => {
                        stepped(&engine, &request, 5);
                    }
                    Pass::Interactive => {
                        engine
                            .apply_and_layout("body", engine.stats().frame_epoch)
                            .unwrap();
                    }
                }
                check(edit, has_note);
            };
            let replace = |text, has_note| {
                doc.replace_range(&ctx, StoryRange::new("body", at - 4, at), text)
                    .unwrap();
                relayout(text, has_note);
            };
            let before = engine.stats().incremental_pagination_calls;
            replace("Edit", true);
            doc.delete_range(&ctx, StoryRange::new("body", at, at + 1))
                .unwrap();
            relayout("remove reference", false);
            replace("More", false);
            doc.insert_embed(
                &ctx,
                Position::new("body", at),
                "noteRef",
                vec![("footnoteRefId".to_owned(), yrs::Any::Number(1.0))],
            )
            .unwrap();
            relayout("restore reference", true);
            replace("Last", true);
            if bulk {
                assert!(engine.stats().incremental_pagination_calls > before);
            }
        }
    }
}

fn measured_paragraph(id: u32, lines: usize, height: f64) -> serde_json::Value {
    use serde_json::json;

    let line = json!({
        "headRun": 0, "tailRun": 0, "headChar": 0, "tailChar": 1, "width": 10,
        "ascent": height * 0.8, "descent": height * 0.2, "lineHeight": height
    });
    json!({
        "block": {"kind": "paragraph", "id": id, "attrs": {"widowControl": false},
            "runs": [{"kind": "text", "text": "x"}]},
        "measure": {"kind": "paragraph", "lines": vec![line; lines],
            "totalHeight": height * lines as f64}
    })
}

fn measured_minimum_row(id: u32, row_id: u32) -> serde_json::Value {
    let cell = measured_paragraph(id + 1, 3, 20.0);
    serde_json::json!({
        "block": {"kind": "table", "id": id, "columnWidths": [100], "rows": [{
            "id": row_id, "height": 50, "heightRule": "atLeast",
            "cells": [{"id": row_id + 1, "blocks": [cell["block"]]}]
        }]},
        "measure": {"kind": "table", "columnWidths": [100], "totalWidth": 100,
            "totalHeight": 60, "rows": [{"height": 60, "cells": [{
                "width": 100, "height": 60, "blocks": [cell["measure"]]
            }]}]}
    })
}

#[test]
fn per_page_footnote_labels_follow_the_split_table() {
    use serde_json::{Value, json};

    let reference = |note: u32, height| {
        let mut item = measured_paragraph(3 + note, 1, height);
        let run = &mut item["block"]["runs"][0];
        run["pmStart"] = json!(note * 10);
        run["pmEnd"] = json!(note * 10 + 1);
        run["footnoteRefId"] = json!(note);
        item
    };
    let request = json!({
        "measured": [
            measured_paragraph(1, 1, 60.0), measured_minimum_row(2, 6),
            reference(1, 20.0), reference(2, 30.0)
        ],
        "options": {
            "pageSize": {"w": 100, "h": 100},
            "margins": {"top": 0, "right": 0, "bottom": 0, "left": 0}
        },
        "regions": {"noteSettings": {"footnote": {"numRestart": "eachPage"}}},
        "notes": {"contents": [{"id": 1, "height": 9}, {"id": 2, "height": 9}]}
    });
    let engine = EngineSession::new(73);
    let output: Value = serde_json::from_str(
        &engine
            .layout_document_with_regions_retained_json(&request.to_string())
            .unwrap(),
    )
    .unwrap();
    assert_eq!(output["notesConverged"], true);
    let pages = output["layout"]["pages"].as_array().unwrap();
    assert_eq!(pages.len(), 2);
    for (page, bottom) in pages.iter().zip([100.0, 70.0]) {
        let margins = page.get("bodyMargins").unwrap_or(&page["margins"]);
        let reserved = page["footnoteReservedHeight"].as_f64().unwrap_or_default();
        let limit = page["size"]["h"].as_f64().unwrap() - margins["bottom"].as_f64().unwrap();
        assert_eq!(limit - reserved, bottom);
    }
    assert_eq!(pages[0]["number"], 1);
    assert_eq!(pages[1]["number"], 2);
    let fragments = |page: &Value| {
        page["fragments"]
            .as_array()
            .unwrap()
            .iter()
            .map(|part| {
                (
                    part["blockId"].as_f64().unwrap(),
                    part["y"].as_f64().unwrap(),
                    part["height"].as_f64().unwrap(),
                )
            })
            .collect::<Vec<_>>()
    };
    assert_eq!(fragments(&pages[0]), [(1.0, 0.0, 60.0), (2.0, 60.0, 40.0)]);
    assert_eq!(
        fragments(&pages[1]),
        [(2.0, 0.0, 20.0), (4.0, 20.0, 20.0), (5.0, 40.0, 30.0)]
    );
    assert!(pages[0]["footnoteReservedHeight"].is_null());
    assert!(pages[0]["noteAreas"].is_null());
    assert_eq!(pages[1]["footnoteReservedHeight"], 30.0);
    assert_eq!(pages[1]["noteAreas"].as_array().unwrap().len(), 1);
    assert_eq!(pages[1]["noteAreas"][0]["y"], 70.0);
    let notes = pages[1]["noteAreas"][0]["notes"].as_array().unwrap();
    assert_eq!(notes.len(), 2);
    assert_eq!(notes[0]["id"], 1);
    assert_eq!(notes[1]["id"], 2);
    assert_eq!(notes[0]["height"], 9.0);
    assert_eq!(notes[1]["height"], 9.0);
    assert_eq!(notes[0]["displayLabel"], "1");
    assert_eq!(notes[1]["displayLabel"], "2");
}

#[test]
fn empty_hide_mark_row_leaves_three_text_lines_on_page_one() {
    use serde_json::{Value, json};

    docx_layout::clear_measure_fonts();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let lines: String = (1..=4).map(|id| exact_line(id, 300, &r("Text"))).collect();
    let bytes = with_body(&format!(
        r#"<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>
           <w:tblGrid><w:gridCol w:w="1500"/></w:tblGrid>
           <w:tr><w:trPr><w:trHeight w:hRule="exact" w:val="600"/></w:trPr>
             <w:tc><w:tcPr><w:hideMark/></w:tcPr><w:p/></w:tc></w:tr>
           <w:tr><w:trPr><w:trHeight w:hRule="atLeast" w:val="1050"/></w:trPr>
             <w:tc>{lines}</w:tc></w:tr></w:tbl><w:sectPr/>"#
    ));
    let (engine, request) = seeded(&bytes, font);
    let mut request: Value = serde_json::from_str(&request).unwrap();
    request["regions"]["sections"] = json!([{
        "sectionId": "main", "pageSize": {"w": 200, "h": 120},
        "margins": {"top": 10, "right": 10, "bottom": 10, "left": 10}
    }]);
    let output: Value = serde_json::from_str(
        &engine
            .layout_document_with_regions_json(&request.to_string())
            .unwrap(),
    )
    .unwrap();
    let rows = &output["measured"][0]["measure"]["rows"];
    assert_eq!(rows[0]["height"], 40.0);
    assert_eq!(rows[1]["height"], 80.0);
    let pages = output["layout"]["pages"].as_array().unwrap();
    assert_eq!(pages.len(), 2);
    let first = &pages[0]["fragments"][0];
    assert_eq!(first["rowEnd"], 2);
    assert_eq!(first["clipBottom"], 60.0);
    assert_eq!(pages[1]["fragments"][0]["clipTop"], 60.0);
}

#[test]
fn split_row_before_a_float_matches_full_after_an_edit() {
    check_split_row_before_float(100);
}

#[test]
fn split_row_before_a_taller_page_with_a_float_matches_full_after_an_edit() {
    check_split_row_before_float(140);
}

fn check_split_row_before_float(page_height: u32) {
    use docx_layout::place::{layout_document_checkpointed, layout_document_incremental};
    use docx_layout::types::{Fragment, Input};
    use serde_json::json;

    let input = |height| -> Input {
        serde_json::from_value(json!({
            "measured": [
                measured_paragraph(1, 1, height), measured_paragraph(2, 1, 20.0),
                measured_minimum_row(3, 5)
            ],
            "options": {
                "pageSize": {"w": 100, "h": page_height},
                "margins": {"top": 0, "right": 0, "bottom": 0, "left": 0},
                "sectionPageMargins": [{"first": {
                    "top": 0, "right": 0, "bottom": page_height - 100, "left": 0
                }}],
                "sectionPageFloatBands": [{"even": [{"top": 20, "bottom": 40}]}]
            }
        }))
        .unwrap()
    };
    let mut before = layout_document_checkpointed(&mut input(70.0)).unwrap();
    let [Fragment::Table(first), Fragment::Table(last)] =
        before.layout.pages[1].fragments.as_slice()
    else {
        panic!("expected the row to straddle the float")
    };
    assert_eq!((first.height, last.y, last.height), (20.0, 40.0, 40.0));
    let incremental = layout_document_incremental(
        &mut input(50.0),
        &mut before.layout,
        &before.checkpoints,
        &[70, 20, 60],
        &[50, 20, 60],
        0,
    )
    .unwrap();
    let full = layout_document_checkpointed(&mut input(50.0)).unwrap();
    assert_eq!(
        serde_json::to_value(incremental.layout).unwrap(),
        serde_json::to_value(&full.layout).unwrap()
    );
    let Some(Fragment::Table(start)) = full.layout.pages[0].fragments.last() else {
        panic!("expected one line above the page break")
    };
    assert_eq!((start.y, start.height), (70.0, 20.0));
    let fragments = full.layout.pages[1].fragments.as_slice();
    let [Fragment::Table(first), Fragment::Table(last)] = fragments else {
        panic!("expected the remaining lines on either side of the float")
    };
    assert_eq!((first.height, last.y, last.height), (20.0, 40.0, 20.0));
}

#[test]
fn a_change_between_steps_abandons_the_pass() {
    docx_layout::clear_measure_fonts();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let bytes = generated(3);

    let (engine, request) = seeded(&bytes, font);
    assert!(
        engine
            .begin_region_layout(&request)
            .unwrap()
            .layout_json
            .is_none()
    );
    type_into(&engine);
    assert!(engine.resume_region_layout(1).is_err());
    assert!(
        engine.resume_region_layout(1).is_err(),
        "nothing is left to resume"
    );

    let (engine, request) = seeded(&bytes, font);
    assert!(
        engine
            .begin_region_layout(&request)
            .unwrap()
            .layout_json
            .is_none()
    );
    engine
        .layout_document_with_regions_prefix_retained_json(&request, 1)
        .unwrap();
    assert!(
        engine.resume_region_layout(1).is_err(),
        "another pass replaces it"
    );

    let (engine, request) = seeded(&bytes, font);
    assert!(
        engine
            .begin_region_layout(&request)
            .unwrap()
            .layout_json
            .is_none()
    );
    engine
        .layout_document_json(
            r#"{"measured": [], "options": {"pageSize": {"w": 816, "h": 1056},
                "margins": {"top": 96, "right": 96, "bottom": 96, "left": 96}}}"#,
        )
        .unwrap();
    assert!(
        engine.resume_region_layout(1).is_err(),
        "a layout without regions replaces it"
    );

    let (engine, request) = seeded(&bytes, font);
    assert!(
        engine
            .begin_region_layout(&request)
            .unwrap()
            .layout_json
            .is_none()
    );
    docx_layout::register_measure_font(fixture::OTHER_FONT).unwrap();
    assert!(
        engine.resume_region_layout(1).is_err(),
        "new fonts abandon it"
    );
}

/// An abandoned pass that lowered the body with another environment leaves
/// the next resident edit as it would be without it.
#[test]
fn an_abandoned_pass_leaves_resident_edits_alone() {
    docx_layout::clear_measure_fonts();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let body = format!(
        "{}{}<w:sectPr/>",
        p("00000001", &r("Visible text before the hidden run.")),
        p(
            "00000002",
            r#"<w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space="preserve">hidden words that take up a line or more of their own when shown</w:t></w:r>"#
        )
    );
    let bytes = with_body(&body);
    let edited = |abandon: bool| {
        let (engine, request) = seeded(&bytes, font);
        // One section and no note contents, so edits take the resident path.
        let mut request: serde_json::Value = serde_json::from_str(&request).unwrap();
        request["notes"]["contents"] = serde_json::json!([]);
        let last = request["regions"]["sections"]
            .as_array()
            .unwrap()
            .last()
            .cloned();
        request["regions"]["sections"] = serde_json::json!([last]);
        let request = request.to_string();
        engine
            .layout_document_with_regions_retained_json(&request)
            .unwrap();
        engine.build_display_list_frame("{}", 0).unwrap();
        if abandon {
            let mut shown: serde_json::Value = serde_json::from_str(&request).unwrap();
            shown["renderEnv"]["showHiddenText"] = true.into();
            shown["measurement"]["defaults"]["fontSize"] = 12.into();
            let progress = engine.begin_region_layout(&shown.to_string()).unwrap();
            assert!(progress.layout_json.is_none());
        }
        type_into(&engine);
        engine.apply_and_layout("body", 1).unwrap();
        engine.retained_kernel_inputs_json().unwrap()
    };
    assert_eq!(edited(true), edited(false));
}
