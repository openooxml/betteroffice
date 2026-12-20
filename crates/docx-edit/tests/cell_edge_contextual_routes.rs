use docx_edit::session::{EditSessionCore, Host};
use docx_layout::types::{
    BlockExtent, BlockId, LayoutBlock, ParagraphSpacing, TableBlock, TableExtent,
};
use serde_json::{Value, json};
use std::sync::Arc;

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

fn open(contextual: &str) -> EditSessionCore {
    let rows = format!(
        r#"<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:p><w:pPr><w:spacing w:after="720"/>{contextual}</w:pPr><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr>"#
    )
    .repeat(16);
    session(&package(&table(&rows)))
}

fn table(rows: &str) -> String {
    format!(
        r#"<w:tbl xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>{rows}</w:tbl>"#
    )
}

fn package(body: &str) -> Vec<u8> {
    let styles = format!(
        r#"<w:styles {}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>"#,
        fixture::NS
    );
    let settings = format!(
        r#"<w:settings {}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>"#,
        fixture::NS
    );
    fixture::Package::new(body)
        .styles(&styles)
        .part(
            "settings.xml",
            "rIdSettings",
            "settings",
            "settings",
            &settings,
        )
        .bytes()
}

fn session(bytes: &[u8]) -> EditSessionCore {
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0));
    let session = EditSessionCore::new(7, host);
    session.open_docx(bytes, true, None, None).unwrap();
    session
}

fn blocks(session: &EditSessionCore, story: &str) -> Vec<LayoutBlock> {
    serde_json::from_str(&session.yrs_blocks_for_story(story, "{}").unwrap()).unwrap()
}

fn body_table(session: &EditSessionCore) -> TableBlock {
    let LayoutBlock::Table(table) = blocks(session, "body").remove(0) else {
        panic!("expected a table");
    };
    table
}

fn spacing(block: &LayoutBlock) -> &ParagraphSpacing {
    let LayoutBlock::Paragraph(paragraph) = block else {
        panic!("expected a cell paragraph");
    };
    paragraph.attrs.as_ref().unwrap().spacing.as_ref().unwrap()
}

#[test]
fn aliased_false_keeps_cell_spacing_after() {
    let session = open(r#"<w:contextualSpacing x:val="0"/>"#);
    let table = body_table(&session);
    assert_eq!(table.rows.len(), 16);
    for row in &table.rows {
        assert_eq!(spacing(&row.cells[0].blocks[0]).after, Some(48.0));
    }
}

#[test]
fn cell_story_spacing_matches_body() {
    let session = open("<w:contextualSpacing/>");
    let cell = blocks(&session, "body:t0:r0c0");
    let table = body_table(&session);
    assert_eq!(
        spacing(&cell[0]),
        spacing(&table.rows[0].cells[0].blocks[0])
    );
}

fn assert_cell_spacing(session: &EditSessionCore, table: &TableBlock, case: &str) -> usize {
    let mut paragraphs = 0;
    for cell in table.rows.iter().flat_map(|row| &row.cells) {
        let BlockId::Str(story) = &cell.id else {
            panic!("{case}: expected a cell story");
        };
        let direct = blocks(session, story);
        assert_eq!(cell.blocks.len(), direct.len(), "{case}: {story}");
        for (index, (body, local)) in cell.blocks.iter().zip(&direct).enumerate() {
            match (body, local) {
                (LayoutBlock::Paragraph(_), LayoutBlock::Paragraph(_)) => {
                    assert_eq!(spacing(body), spacing(local), "{case}: {story} {index}");
                    paragraphs += 1;
                }
                (LayoutBlock::Table(inner), LayoutBlock::Table(outer_story_table)) => {
                    assert_eq!(
                        spacing(&inner.rows[0].cells[0].blocks[0]),
                        spacing(&outer_story_table.rows[0].cells[0].blocks[0]),
                        "{case}: {story} {index}"
                    );
                    paragraphs += assert_cell_spacing(session, inner, case);
                }
                _ => panic!("{case}: unexpected block at {story} {index}"),
            }
        }
    }
    paragraphs
}

fn layout_body(session: &EditSessionCore) -> Value {
    let font = session
        .register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
    let chains = json!({"calibri|0|0": [font]});
    let request = json!({
        "bodyStory": "body", "renderEnv": {},
        "regions": {"sections": [{"sectionId": "main", "properties": {}}]},
        "measurement": {
            "fontChains": chains,
            "defaults": {"fontFamily": "Calibri", "fontSize": 11},
            "authoritativeShaping": true
        }
    });
    session
        .layout_document_with_regions_retained(&request.to_string())
        .unwrap();
    chains
}

fn prepare_input(session: &EditSessionCore) {
    session.set_local_lowering(true);
    let chains = layout_body(session);
    session
        .build_display_list_frame(&json!({"fontChains": chains}).to_string(), 0.0)
        .unwrap();
}

fn row_heights(table: &TableExtent, heights: &mut Vec<f64>) {
    for row in &table.rows {
        heights.push(row.height);
        for block in row.cells.iter().flat_map(|cell| &cell.blocks) {
            if let BlockExtent::Table(inner) = block {
                row_heights(inner, heights);
            }
        }
    }
}

fn retained_geometry(session: &EditSessionCore) -> (usize, Vec<f64>) {
    let layout = session.retained_layout_json().unwrap();
    let layout: Value = serde_json::from_str(&layout).unwrap();
    let inputs = session.retained_kernel_inputs_json().unwrap();
    let mut inputs: Value = serde_json::from_str(&inputs).unwrap();
    let measure = inputs["measured"][0]["measure"].take();
    let table: TableExtent = serde_json::from_value(measure).unwrap();
    let mut heights = Vec::new();
    row_heights(&table, &mut heights);
    (layout["layout"]["pages"].as_array().unwrap().len(), heights)
}

#[test]
fn generated_cell_spacing_matches_across_stories_and_after_edits() {
    const CELL: &str = "body:t0:r0c0";
    const NESTED: &str = "body:t0:r0c0:t0:r0c0";
    const EDITED: &str = "00000A01";
    const ON: &str = "<w:contextualSpacing/>";
    const OFF: &str = r#"<w:contextualSpacing w:val="0"/>"#;
    const EXPLICIT_OFF: &str = r#"<w:contextualSpacing w:val="off"/>"#;
    const EXPLICIT_ON: &str = r#"<w:contextualSpacing w:val="on"/>"#;
    const ALIAS_OFF: &str = r#"<w:contextualSpacing x:val="0"/>"#;
    const ALIAS_ON: &str = r#"<w:contextualSpacing x:val="1"/>"#;
    const BEFORE: &str = r#"w:before="240""#;
    const AFTER: &str = r#"w:after="720""#;
    const BOTH: &str = r#"w:before="240" w:after="720""#;
    const LINES: &str = r#"w:beforeLines="100" w:afterLines="50""#;

    let paragraph = |id: &str, spacing: &str, contextual: &str| {
        fixture::para(
            id,
            &format!(
                r#"<w:pPr><w:pStyle w:val="Normal"/><w:spacing {spacing}/>{contextual}</w:pPr>{}"#,
                fixture::run("X")
            ),
        )
    };
    let row = |content: &str| format!("<w:tr><w:tc>{content}</w:tc></w:tr>");
    let single = |spacing: &str, contextual: &str| row(&paragraph(EDITED, spacing, contextual));
    let one_sided = single(BEFORE, ON) + &row(&paragraph("00000A02", AFTER, ON));
    let on = paragraph(EDITED, BOTH, ON);
    let plain = paragraph("00000A02", BOTH, "");
    let same = paragraph("00000A02", BOTH, ON);
    let nested = table(&row(&on)) + &same;
    let header = format!("<w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>{on}</w:tc></w:tr>");
    for (case, rows, story, count) in [
        ("before only and after only", one_sided, CELL, 2),
        ("absent", single(AFTER, ""), CELL, 1),
        ("off", single(AFTER, OFF), CELL, 1),
        ("explicit off", single(AFTER, EXPLICIT_OFF), CELL, 1),
        ("explicit on", single(BOTH, EXPLICIT_ON), CELL, 1),
        ("alias off", single(AFTER, ALIAS_OFF), CELL, 1),
        ("alias on", single(BOTH, ALIAS_ON), CELL, 1),
        ("lines", single(LINES, ON), CELL, 1),
        ("first", row(&format!("{on}{plain}")), CELL, 2),
        ("last", row(&format!("{plain}{on}")), CELL, 2),
        ("same style", row(&format!("{on}{same}")), CELL, 2),
        ("nested", row(&nested), NESTED, 2),
        ("header", header + &row(&plain), CELL, 2),
    ] {
        let bytes = package(&(table(&rows) + "<w:p/>"));
        let resident = session(&bytes);
        prepare_input(&resident);
        let before = body_table(&resident);
        assert_eq!(
            assert_cell_spacing(&resident, &before, case),
            count,
            "{case}"
        );

        resident.set_selection(story, EDITED, 1, EDITED, 1).unwrap();
        resident.apply_input("!", 1.0).unwrap();
        let incremental = blocks(&resident, "body");
        let fresh = session(&bytes);
        fresh
            .insert_text(story, EDITED, 1, "!", None, None)
            .unwrap();
        let full = blocks(&fresh, "body");
        assert_eq!(json!(incremental), json!(full), "{case}");
        layout_body(&fresh);
        let expected = retained_geometry(&fresh);
        assert_eq!(retained_geometry(&resident), expected, "{case}");
        let LayoutBlock::Table(after) = &incremental[0] else {
            panic!("{case}: expected the edited table");
        };
        assert_ne!(&before, after, "{case}");
        assert_eq!(assert_cell_spacing(&resident, after, case), count, "{case}");
    }
}
