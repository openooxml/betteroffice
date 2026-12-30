use docx_edit::EngineSession;
use docx_layout::display_list::{DisplayList, Primitive};
use serde_json::{Value, json};

fn paragraph(id: u32, lines: usize, attrs: Value) -> Value {
    let justified = attrs["alignment"] == "justify";
    let text = if justified {
        "中文文文文文文文"
    } else {
        "x"
    };
    let chars = text.encode_utf16().count();
    let rows: Vec<_> = (0..lines)
        .map(|line| {
            let start = line * chars;
            let mut row = json!({
                "headRun": 0, "tailRun": 0, "headChar": start, "tailChar": start + chars,
                "width": 10, "ascent": 8, "descent": 2, "lineHeight": 10
            });
            if justified {
                let clusters: Vec<_> = (start..start + chars)
                    .map(|ch| {
                        json!({"runIndex": 0, "startChar": ch, "endChar": ch + 1, "advance": 9.5})
                    })
                    .collect();
                row["width"] = json!(chars as f64 * 9.5);
                row["clusterAdvances"] = json!(clusters);
            }
            row
        })
        .collect();
    json!({
        "block": {"kind": "paragraph", "id": id, "attrs": attrs,
                  "runs": [{"kind": "text", "text": text.repeat(lines)}]},
        "measure": {"kind": "paragraph", "totalHeight": lines * 10, "lines": rows}
    })
}

fn section(id: &str, count: usize) -> Value {
    json!({
        "block": {"kind": "sectionBreak", "id": id, "type": "nextPage",
                  "columns": {"count": count, "gap": 20},
                  "pageSize": {"w": 200, "h": 120},
                  "margins": {"top": 10, "bottom": 10, "left": 10, "right": 10}},
        "measure": {"kind": "sectionBreak"}
    })
}

fn request(measured: &mut [Value]) -> String {
    let mut pos = 0;
    for entry in &mut *measured {
        let block = &mut entry["block"];
        if block["kind"] == "paragraph" {
            let len = block["runs"][0]["text"]
                .as_str()
                .unwrap()
                .encode_utf16()
                .count();
            block["pmStart"] = json!(pos);
            block["runs"][0]["pmStart"] = json!(pos + 1);
            block["runs"][0]["pmEnd"] = json!(pos + 1 + len);
            pos += len + 2;
            block["pmEnd"] = json!(pos);
        } else {
            pos += 1;
        }
    }
    json!({
        "measured": measured,
        "options": {
            "pageSize": {"w": 200, "h": 120},
            "margins": {"top": 10, "bottom": 10, "left": 10, "right": 10},
            "sectionPageMargins": [{"first": {"top": 50, "bottom": 10, "left": 10, "right": 10}}]
        }
    })
    .to_string()
}

fn check_update(mut blocks: Vec<Value>, edit: impl FnOnce(&mut [Value])) -> DisplayList {
    let engine = EngineSession::new(72);
    engine.layout_document_json(&request(&mut blocks)).unwrap();
    edit(&mut blocks);
    check_incremental(&engine, &mut blocks)
}

fn check_incremental(engine: &EngineSession, blocks: &mut [Value]) -> DisplayList {
    let input = request(blocks);
    let before = engine.stats();
    let updated = engine.layout_document_json(&input).unwrap();
    let after = engine.stats();
    assert_eq!(after.pagination_calls, before.pagination_calls + 1);
    assert_eq!(
        after.incremental_pagination_calls,
        before.incremental_pagination_calls + 1
    );

    let fresh = EngineSession::new(73);
    let full = fresh.layout_document_json(&input).unwrap();
    let display = |session: &EngineSession| {
        session
            .retained_pages_display_list(&Default::default(), &|_| true)
            .unwrap()
            .0
    };
    let actual = display(engine);
    let expected = display(&fresh);
    let layout_matches = updated == full;
    let display_matches = actual == expected;
    assert!(
        layout_matches && display_matches,
        "incremental vs full: layout matches = {layout_matches}, display matches = {display_matches}"
    );
    expected
}

fn break_change_blocks() -> Vec<Value> {
    vec![
        paragraph(0, 12, json!({})),
        paragraph(1, 6, json!({"keepNext": true})),
        paragraph(2, 5, json!({"keepLines": true})),
        section("S0", 2),
        paragraph(3, 1, json!({})),
        section("S1", 1),
        paragraph(4, 1, json!({})),
        section("S2", 1),
        paragraph(5, 1, json!({})),
    ]
}

fn change_break_type(blocks: &mut [Value]) {
    blocks[7]["block"]["type"] = json!("evenPage");
}

#[test]
fn d1_break_type_change_after_two_column_section() {
    check_update(break_change_blocks(), change_break_type);
}

#[test]
fn d1_break_type_change_keeps_justified_lines() {
    let mut blocks = break_change_blocks();
    blocks[1] = paragraph(1, 6, json!({"keepNext": true, "alignment": "justify"}));
    blocks[3]["block"]["columns"] = json!({
        "count": 2, "equalWidth": false, "gap": 24,
        "columns": [{"width": 80}, {"width": 76}]
    });
    let full = check_update(blocks, change_break_type);
    assert!(full.pages.iter().any(|page| {
        page.primitives.iter().any(|primitive| {
            matches!(primitive, Primitive::Text(run)
                if run.text == "中" && run.width.as_f64().unwrap() > 9.5)
        })
    }));
}

#[test]
fn d1_text_edit_after_two_column_section() {
    let blocks = vec![
        paragraph(0, 7, json!({})),
        paragraph(1, 3, json!({})),
        paragraph(2, 6, json!({"keepNext": true})),
        paragraph(3, 5, json!({"keepLines": true})),
        section("S0", 2),
        paragraph(4, 1, json!({})),
    ];
    check_update(blocks, |blocks| {
        blocks[5]["block"]["runs"][0]["text"] = json!("y");
    });
}

#[test]
fn changing_the_following_break_reflows_one_page_of_columns() {
    for edit_earlier in [false, true] {
        let mut blocks = vec![
            paragraph(0, 1, json!({})),
            section("intro", 1),
            paragraph(1, 3, json!({})),
            paragraph(2, 3, json!({})),
            section("columns", 2),
            paragraph(3, 1, json!({})),
            section("following", 1),
            paragraph(4, 1, json!({})),
        ];
        blocks[6]["block"]["type"] = json!("continuous");
        let engine = EngineSession::new(72);
        engine.layout_document_json(&request(&mut blocks)).unwrap();
        for (start, text) in [("nextPage", "y"), ("continuous", "x")] {
            blocks[6]["block"]["type"] = json!(start);
            if edit_earlier {
                blocks[0]["block"]["runs"][0]["text"] = json!(text);
            }
            check_incremental(&engine, &mut blocks);
        }
    }
}

#[test]
fn changing_the_following_break_reflows_columns_that_spill_onto_a_second_page() {
    for edit_text in [false, true] {
        let mut blocks = vec![
            paragraph(0, 1, json!({})),
            section("intro", 1),
            paragraph(1, 3, json!({})),
            paragraph(2, 1, json!({})),
            paragraph(3, 1, json!({"pageBreakBefore": true})),
            paragraph(4, 1, json!({})),
            section("columns", 2),
            paragraph(5, 1, json!({})),
            section("following", 1),
            paragraph(6, 1, json!({})),
        ];
        blocks[6]["block"]["type"] = json!("continuous");
        blocks[8]["block"]["type"] = json!("continuous");
        let engine = EngineSession::new(72);
        engine.layout_document_json(&request(&mut blocks)).unwrap();
        for (start, text) in [("nextPage", "y"), ("continuous", "x")] {
            blocks[8]["block"]["type"] = json!(start);
            if edit_text {
                blocks[5]["block"]["runs"][0]["text"] = json!(text);
            }
            check_incremental(&engine, &mut blocks);
        }
    }
}

#[test]
fn editing_after_a_hundred_two_column_pages_reuses_their_checkpoints() {
    let mut blocks: Vec<_> = (0..100)
        .map(|id| paragraph(id, 1, json!({"pageBreakBefore": id > 0})))
        .collect();
    blocks.push(section("columns", 2));
    blocks.push(paragraph(100, 1, json!({})));
    let engine = EngineSession::new(72);
    engine.layout_document_json(&request(&mut blocks)).unwrap();
    let before = engine.stats().pagination_blocks_placed;
    blocks.last_mut().unwrap()["block"]["runs"][0]["text"] = json!("y");
    check_incremental(&engine, &mut blocks);
    let placed = engine.stats().pagination_blocks_placed - before;
    assert!(placed <= 5, "placed {placed} blocks");
}

#[test]
fn a_paragraph_kept_with_a_picture_uses_the_original_page_capacity() {
    let blocks = vec![
        paragraph(0, 6, json!({})),
        paragraph(1, 6, json!({"keepNext": true})),
        json!({
            "block": {"kind": "image", "id": "image", "src": "rId1", "width": 20, "height": 50},
            "measure": {"kind": "image", "width": 20, "height": 50}
        }),
        section("S0", 1),
        paragraph(2, 1, json!({})),
        section("S1", 2),
        paragraph(3, 1, json!({})),
    ];
    for edit in [6, 4] {
        check_update(blocks.clone(), |blocks| {
            blocks[edit]["block"]["runs"][0]["text"] = json!("y");
        });
    }
}
