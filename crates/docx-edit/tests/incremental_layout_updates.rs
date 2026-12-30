use docx_edit::EngineSession;
use docx_layout::display_list::Primitive;
use serde_json::{Value, json};

fn paragraph(id: u32, lines: usize, chars: usize) -> Value {
    let text = format!("中{}", "文".repeat(chars - 1)).repeat(lines);
    let rows: Vec<_> = (0..lines)
        .map(|line| {
            let start = line * chars;
            let clusters: Vec<_> = (start..start + chars)
                .map(
                    |ch| json!({"runIndex": 0, "startChar": ch, "endChar": ch + 1, "advance": 9.5}),
                )
                .collect();
            json!({
                "headRun": 0, "tailRun": 0, "headChar": start, "tailChar": start + chars,
                "width": chars as f64 * 9.5, "ascent": 8, "descent": 2, "lineHeight": 10,
                "clusterAdvances": clusters
            })
        })
        .collect();
    json!({
        "block": {"kind": "paragraph", "id": id, "attrs": {"alignment": "justify"},
                  "runs": [{"kind": "text", "text": text}]},
        "measure": {"kind": "paragraph", "totalHeight": lines * 10, "lines": rows}
    })
}

fn section(id: &str, count: usize, start: &str) -> Value {
    json!({
        "block": {"kind": "sectionBreak", "id": id, "type": start,
                  "columns": {"count": count, "gap": 20},
                  "pageSize": {"w": 200, "h": 120},
                  "margins": {"top": 10, "bottom": 10, "left": 10, "right": 10}},
        "measure": {"kind": "sectionBreak"}
    })
}

fn flow_break(id: &str, kind: &str) -> Value {
    json!({"block": {"kind": kind, "id": id}, "measure": {"kind": kind}})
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
        "options": {"pageSize": {"w": 200, "h": 120},
                    "margins": {"top": 10, "bottom": 10, "left": 10, "right": 10}}
    })
    .to_string()
}

fn compare(engine: &EngineSession, request: &str, same_count: bool) -> Result<(), String> {
    let before = engine.stats();
    let updated = engine.layout_document_json(request)?;
    let after = engine.stats();
    let fresh = EngineSession::new(73);
    let full = fresh.layout_document_json(request)?;
    let display = |session: &EngineSession| {
        session
            .retained_pages_display_list(&Default::default(), &|_| true)
            .map(|(list, _)| list)
    };
    let actual = display(engine)?;
    let expected = display(&fresh)?;
    let mut differences = Vec::new();
    if after.pagination_calls != before.pagination_calls + 1 {
        differences.push("expected one pagination pass");
    }
    let expected_incremental = before.incremental_pagination_calls + u64::from(same_count);
    if after.incremental_pagination_calls != expected_incremental {
        differences.push(if same_count {
            "expected incremental layout"
        } else {
            "expected full layout"
        });
    }
    if updated != full {
        differences.push("layout");
    }
    if actual != expected {
        differences.push("display including line justification");
    }
    if !expected.pages.iter().any(|page| {
        page.primitives.iter().any(|primitive| {
            matches!(primitive, Primitive::Text(run)
                if run.text == "中" && run.width.as_f64().unwrap() > 9.5)
        })
    }) {
        differences.push("no justified lines in full layout");
    }
    if differences.is_empty() {
        Ok(())
    } else {
        Err(differences.join(", "))
    }
}

fn exercise(columns: usize, following: &str, failures: &mut Vec<String>) {
    let chars = [18, 8, 4][columns - 1];
    let mut blocks = vec![
        paragraph(0, 1, 1),
        paragraph(1, 2, 18),
        paragraph(2, 1, 18),
        section("intro", 1, "nextPage"),
    ];
    blocks[2]["block"]["attrs"]["pageBreakBefore"] = json!(true);
    blocks.extend((3..7).map(|id| paragraph(id, 3, chars)));
    let inner = blocks.len();
    blocks.push(flow_break("inner", "columnBreak"));
    blocks.extend((7..19).map(|id| paragraph(id, 3, chars)));
    let boundary = blocks.len();
    blocks.push(flow_break("boundary", "pageBreak"));
    blocks.push(paragraph(19, 6, 18));
    let end = blocks.len();
    blocks.push(section("columns", columns, "nextPage"));
    blocks.push(paragraph(20, 3, 18));
    blocks.push(section("following", 1, following));
    blocks.push(paragraph(21, 2, 18));

    let engine = EngineSession::new(72);
    let shape = format!("{columns} columns, {following} successor");
    if let Err(error) = engine.layout_document_json(&request(&mut blocks)) {
        failures.push(format!("{shape}, update 0 (initial layout): {error}"));
        return;
    }
    let mut index = 0;
    let mut count = blocks.len();
    let mut check = |blocks: &mut [Value], kind: &str| {
        index += 1;
        if let Err(error) = compare(&engine, &request(blocks), count == blocks.len()) {
            failures.push(format!("{shape}, update {index} ({kind}): {error}"));
        }
        count = blocks.len();
    };

    let last = blocks.len() - 1;
    let text = &mut blocks[last]["block"]["runs"][0]["text"];
    *text = json!(text.as_str().unwrap().replacen('文', "字", 1));
    let placed = engine.stats().pagination_blocks_placed;
    check(&mut blocks, "edit last paragraph");
    assert!(
        engine.stats().pagination_blocks_placed - placed < blocks.len() as u64,
        "{shape}, last paragraph edit restarted at block 0"
    );
    blocks[last] = paragraph(21, 2, 18);
    check(&mut blocks, "restore last paragraph");
    let other = if following == "continuous" {
        "nextPage"
    } else {
        "continuous"
    };
    blocks[end + 2]["block"]["type"] = json!(other);
    check(&mut blocks, "change closing break type");
    blocks[end + 2]["block"]["type"] = json!(following);
    check(&mut blocks, "restore closing break type");
    let next = columns % 3 + 1;
    blocks[end]["block"]["columns"]["count"] = json!(next);
    check(&mut blocks, "change column count");
    blocks[end]["block"]["columns"]["count"] = json!(columns);
    check(&mut blocks, "restore column count");

    blocks[0] = paragraph(0, 1, 2);
    check(&mut blocks, "insert text");
    blocks.insert(5, paragraph(22, 2, chars));
    check(&mut blocks, "insert paragraph");
    blocks.remove(5);
    check(&mut blocks, "delete paragraph");
    blocks[5] = paragraph(4, 1, chars);
    blocks.insert(6, paragraph(23, 2, chars));
    check(&mut blocks, "split paragraph");
    blocks[5] = paragraph(4, 3, chars);
    blocks.remove(6);
    check(&mut blocks, "join paragraphs");

    let mut length = 2;
    let mut paired = |blocks: &mut [Value], kind: &str| {
        length += 1;
        blocks[0] = paragraph(0, 1, length);
        check(blocks, &format!("insert text + {kind}"));
    };
    blocks[inner] = flow_break("inner", "pageBreak");
    paired(&mut blocks, "column break to page break");
    blocks[inner] = flow_break("inner", "columnBreak");
    paired(&mut blocks, "page break to column break");
    blocks[boundary] = section("inserted", 1, "nextPage");
    paired(&mut blocks, "page break to section break");
    blocks[end] = flow_break("columns", "pageBreak");
    paired(&mut blocks, "section break to page break");
    blocks[end] = section("columns", columns, "nextPage");
    paired(&mut blocks, "restore column section");
    blocks[boundary] = flow_break("boundary", "pageBreak");
    paired(&mut blocks, "restore page break");
    blocks.insert(inner, section("extra", 1, "continuous"));
    paired(&mut blocks, "insert section break");
    blocks.remove(inner);
    paired(&mut blocks, "remove section break");
    blocks[end + 2]["block"]["type"] = json!(other);
    paired(&mut blocks, "change closing break type");
    blocks[end + 2]["block"]["type"] = json!(following);
    paired(&mut blocks, "restore closing break type");
    blocks[end]["block"]["columns"]["count"] = json!(next);
    paired(
        &mut blocks,
        &format!("change columns from {columns} to {next}"),
    );
    blocks[end]["block"]["margins"] = json!({"top": 20, "bottom": 10, "left": 14, "right": 14});
    paired(&mut blocks, "change section margins");
    blocks[end]["block"]["pageSize"] = json!({"w": 240, "h": 150});
    paired(&mut blocks, "change page size");
}

#[test]
fn incremental_layout_matches_full_after_each_update() {
    let mut failures = Vec::new();
    for columns in 1..=3 {
        for following in ["nextPage", "continuous"] {
            exercise(columns, following, &mut failures);
        }
    }
    assert!(failures.is_empty(), "\n{}", failures.join("\n"));
}
