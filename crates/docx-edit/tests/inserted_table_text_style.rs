use docx_edit::bridge::{RenderEnv, yrs_doc_to_layout_blocks};
use docx_edit::{
    EditCtx, EngineSession, FormatPolicy, Position, RawOp, SegmentContent, StoryInfoKind,
    seed_from_docx,
};
use docx_layout::types::{LayoutBlock, ParagraphBlock, Run, RunFormatting, UnderlineSpec};
use serde_json::{Map, Value, json};
use yrs::Any;

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REGIONS: [(&str, &str); 13] = [
    ("wholeTable", "111111"),
    ("firstRow", "223344"),
    ("lastRow", "334455"),
    ("firstCol", "445566"),
    ("lastCol", "556677"),
    ("band1Horz", "667788"),
    ("band2Horz", "778899"),
    ("band1Vert", "8899AA"),
    ("band2Vert", "99AABB"),
    ("nwCell", "AABBCC"),
    ("neCell", "BBCCDD"),
    ("swCell", "CCDDEE"),
    ("seCell", "DDEEFF"),
];

fn package(run_properties: &str, body: &str) -> Vec<u8> {
    package_with_normal("", run_properties, body)
}

fn package_with_normal(normal: &str, run_properties: &str, body: &str) -> Vec<u8> {
    let regions: String = REGIONS
        .into_iter()
        .map(|(region, color)| {
            let (paragraph, bold) = if region == "firstRow" {
                (r#"<w:pPr><w:jc w:val="center"/></w:pPr>"#, "<w:b/>")
            } else {
                ("", "")
            };
            format!(
                r#"<w:tblStylePr w:type="{region}">{paragraph}<w:rPr>{bold}<w:color w:val="{color}"/></w:rPr></w:tblStylePr>"#
            )
        })
        .collect();
    let styles = format!(
        concat!(
            r#"<w:styles xmlns:w="{w}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>{normal}</w:style>"#,
            r#"<w:style w:type="table" w:styleId="Regional"><w:name w:val="Regional"/>"#,
            r#"{run_properties}"#,
            r#"<w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/></w:tblPr>"#,
            r#"{regions}</w:style></w:styles>"#,
        ),
        w = W,
        normal = normal,
        run_properties = run_properties,
        regions = regions,
    );
    package_with_styles(styles, body)
}

fn package_with_styles(styles: String, body: &str) -> Vec<u8> {
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#)),
        ("word/_rels/document.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="{REL}/styles" Target="styles.xml"/></Relationships>"#)),
        ("word/document.xml", format!(r#"<w:document xmlns:w="{W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"><w:body>{body}<w:p w14:paraId="10000001"/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>"#)),
        ("word/styles.xml", styles),
    ];
    ooxml_opc::rezip_parts(&parts.map(|(name, xml)| (name.to_owned(), xml.into_bytes()))).unwrap()
}

fn open(bytes: &[u8], client: u64) -> EngineSession {
    let engine = EngineSession::new(client);
    seed_from_docx(engine.doc(), bytes).unwrap();
    engine
}

/// Direct formatting of cell 0,2: the run attributes inserted live and the `w:rPr` children
/// an export writes for them. The cell is also aligned right.
struct Direct {
    attributes: Value,
    run_properties: &'static str,
}

struct Table {
    changed_look: &'static [&'static str],
    direct: Option<Direct>,
    row_band_size: Option<u32>,
}

fn look(changed: &[&str]) -> [(&'static str, bool); 6] {
    [
        ("firstRow", true),
        ("lastRow", true),
        ("firstColumn", true),
        ("lastColumn", true),
        ("noHBand", false),
        ("noVBand", false),
    ]
    .map(|(flag, on)| (flag, on != changed.contains(&flag)))
}

fn direct_cell(table: &Table, row: usize, column: usize) -> Option<&Direct> {
    table.direct.as_ref().filter(|_| (row, column) == (0, 2))
}

fn insert(engine: &EngineSession, table: &Table) {
    let look: Map<String, Value> = look(table.changed_look)
        .into_iter()
        .map(|(flag, on)| (flag.to_owned(), json!(on)))
        .collect();
    let rows: Vec<_> = (0..4)
        .map(|row| {
            let cells: Vec<_> = (0..4)
                .map(|column| {
                    let (run, paragraph) = match direct_cell(table, row, column) {
                        Some(direct) => (direct.attributes.clone(), json!({"alignment": "right"})),
                        None => (json!({}), json!({})),
                    };
                    json!({"tcPr": {"rowspan": 1, "colspan": 1}, "content": [
                        {"kind": "text", "text": format!("Cell {row},{column}"), "attributes": run},
                        {"kind": "pilcrow", "properties": paragraph, "attributes": {}},
                    ]})
                })
                .collect();
            json!({"trPr": {}, "cells": cells})
        })
        .collect();
    let mut tbl_pr = json!({
        "width": 9360, "widthType": "dxa", "styleId": "Regional", "look": look
    });
    if let Some(size) = table.row_band_size {
        tbl_pr["styleRowBandSize"] = json!(size);
    }
    engine
        .doc()
        .insert_table_fragment(
            &EditCtx::local("Owner", "2026-12-10T12:00:00Z"),
            Position::new("body", 0),
            &json!({
                "tblPr": tbl_pr,
                "grid": [2340, 2340, 2340, 2340],
                "rows": rows,
            }),
        )
        .unwrap();
}

/// The table as WordprocessingML, the way an export of the live insert writes it.
fn table_xml(table: &Table) -> String {
    let look: String = look(table.changed_look)
        .into_iter()
        .map(|(flag, on)| format!(r#" w:{flag}="{}""#, u8::from(on)))
        .collect();
    let band = match table.row_band_size {
        Some(size) => format!(r#"<w:tblStyleRowBandSize w:val="{size}"/>"#),
        None => String::new(),
    };
    let columns = r#"<w:gridCol w:w="2340"/>"#.repeat(4);
    let rows: String = (0..4)
        .map(|row| {
            let cells: String = (0..4)
                .map(|column| {
                    let (paragraph, run) = match direct_cell(table, row, column) {
                        Some(direct) => (
                            r#"<w:pPr><w:jc w:val="right"/></w:pPr>"#,
                            format!("<w:rPr>{}</w:rPr>", direct.run_properties),
                        ),
                        None => ("", String::new()),
                    };
                    format!(
                        r#"<w:tc><w:tcPr><w:tcW w:w="2340" w:type="dxa"/></w:tcPr><w:p w14:paraId="2000{row}{column}00">{paragraph}<w:r>{run}<w:t>Cell {row},{column}</w:t></w:r></w:p></w:tc>"#
                    )
                })
                .collect();
            format!("<w:tr>{cells}</w:tr>")
        })
        .collect();
    format!(
        r#"<w:tbl><w:tblPr><w:tblStyle w:val="Regional"/>{band}<w:tblW w:w="9360" w:type="dxa"/><w:tblLook{look}/></w:tblPr><w:tblGrid>{columns}</w:tblGrid>{rows}</w:tbl>"#
    )
}

fn live(run_properties: &str, table: &Table, client: u64) -> EngineSession {
    let engine = open(&package(run_properties, ""), client);
    insert(&engine, table);
    engine
}

fn seeded(run_properties: &str, table: &Table, client: u64) -> EngineSession {
    open(&package(run_properties, &table_xml(table)), client)
}

#[derive(Debug, PartialEq)]
struct TextStyle {
    alignment: Option<String>,
    run: RunFormatting,
}

fn cell_text(engine: &EngineSession) -> Option<Vec<Vec<TextStyle>>> {
    let blocks = yrs_doc_to_layout_blocks(engine.doc(), "body", &RenderEnv::default()).unwrap();
    let table = blocks.iter().find_map(|block| match block {
        LayoutBlock::Table(table) => Some(table),
        _ => None,
    })?;
    Some(
        table
            .rows
            .iter()
            .map(|row| {
                row.cells
                    .iter()
                    .map(|cell| {
                        let LayoutBlock::Paragraph(paragraph) = &cell.blocks[0] else {
                            panic!("expected a cell paragraph");
                        };
                        let Run::Text(run) = &paragraph.runs[0] else {
                            panic!("expected cell text");
                        };
                        TextStyle {
                            alignment: paragraph
                                .attrs
                                .as_ref()
                                .and_then(|attrs| attrs.alignment.clone()),
                            run: run.fmt.clone(),
                        }
                    })
                    .collect()
            })
            .collect(),
    )
}

fn assert_color(rows: &[Vec<TextStyle>], row: usize, column: usize, expected: &str) {
    assert_eq!(
        rows[row][column].run.color.as_deref(),
        Some(expected),
        "{row},{column}"
    );
}

#[test]
fn live_text_matches_saved_table_in_each_active_style_region() {
    for (flags, probes) in [
        (
            &[][..],
            &[
                (0, 0, "#AABBCC"),
                (0, 1, "#223344"),
                (0, 3, "#BBCCDD"),
                (1, 0, "#445566"),
                (1, 1, "#8899AA"),
                (1, 2, "#99AABB"),
                (1, 3, "#556677"),
                (3, 0, "#CCDDEE"),
                (3, 1, "#334455"),
                (3, 3, "#DDEEFF"),
            ][..],
        ),
        (&["firstRow"], &[(0, 0, "#445566"), (0, 1, "#8899AA")]),
        (&["lastRow"], &[(3, 1, "#8899AA"), (3, 3, "#556677")]),
        (&["firstColumn"], &[(0, 0, "#223344"), (1, 0, "#8899AA")]),
        (&["lastColumn"], &[(0, 3, "#223344"), (1, 3, "#8899AA")]),
        (&["noVBand"], &[(1, 1, "#667788"), (2, 1, "#778899")]),
        (
            &["noVBand", "noHBand"],
            &[(1, 1, "#111111"), (2, 1, "#111111")],
        ),
    ] {
        let table = Table {
            changed_look: flags,
            direct: Some(Direct {
                attributes: json!({"textColor": {"rgb": "123456"}}),
                run_properties: r#"<w:color w:val="123456"/>"#,
            }),
            row_band_size: None,
        };
        let seeded_text = cell_text(&seeded("", &table, 31712)).unwrap();
        let live_text = cell_text(&live("", &table, 31711)).unwrap();
        for rows in [&seeded_text, &live_text] {
            for &(row, column, color) in probes {
                assert_color(rows, row, column, color);
            }
            let header = !flags.contains(&"firstRow");
            assert_eq!(rows[0][1].run.bold == Some(true), header);
            assert_eq!(rows[0][1].alignment.as_deref(), header.then_some("center"));
            assert_color(rows, 0, 2, "#123456");
            assert_eq!(rows[0][2].alignment.as_deref(), Some("right"));
        }
        assert_eq!(live_text, seeded_text, "{flags:?}");
    }
}

#[test]
fn live_direct_font_keeps_inherited_east_asian_font() {
    let style = r#"<w:rPr><w:rFonts w:eastAsia="MS Mincho"/></w:rPr>"#;
    let table = Table {
        changed_look: &[],
        direct: Some(Direct {
            attributes: json!({"fontFamily": {"ascii": "Arial", "hAnsi": "Arial"}}),
            run_properties: r#"<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>"#,
        }),
        row_band_size: None,
    };
    let live_text = cell_text(&live(style, &table, 31715)).unwrap();
    let fonts = live_text[0][2].run.font_slots.as_ref().unwrap();
    assert_eq!(fonts.ascii.as_deref(), Some("Arial"));
    assert_eq!(fonts.h_ansi.as_deref(), Some("Arial"));
    assert_eq!(fonts.east_asia.as_deref(), Some("MS Mincho"));
    let seeded_text = cell_text(&seeded(style, &table, 31716)).unwrap();
    assert_eq!(live_text[0][2].run, seeded_text[0][2].run);
}

#[test]
fn live_direct_underline_style_keeps_inherited_color() {
    let style = r#"<w:rPr><w:u w:val="double" w:color="FF0000"/></w:rPr>"#;
    let table = Table {
        changed_look: &[],
        direct: Some(Direct {
            attributes: json!({"underline": {"style": "single"}}),
            run_properties: r#"<w:u w:val="single"/>"#,
        }),
        row_band_size: None,
    };
    let live_text = cell_text(&live(style, &table, 31717)).unwrap();
    assert_eq!(
        live_text[0][2].run.underline,
        Some(UnderlineSpec::Styled {
            style: Some("single".to_owned()),
            color: Some("#FF0000".to_owned()),
        })
    );
    let seeded_text = cell_text(&seeded(style, &table, 31718)).unwrap();
    assert_eq!(live_text[0][2].run, seeded_text[0][2].run);
}

#[test]
fn live_row_bands_follow_the_table_style_as_after_export() {
    let saved = Table {
        changed_look: &["noVBand", "lastRow"],
        direct: None,
        row_band_size: None,
    };
    let table = Table {
        changed_look: &["noVBand", "lastRow"],
        direct: None,
        row_band_size: Some(2),
    };
    let seeded_text = cell_text(&seeded("", &saved, 31720)).unwrap();
    let live_text = cell_text(&live("", &table, 31719)).unwrap();
    assert_color(&live_text, 1, 1, "#667788");
    assert_color(&live_text, 2, 1, "#778899");
    assert_color(&live_text, 3, 1, "#667788");
    assert_eq!(live_text, seeded_text);
}

#[test]
fn live_text_keeps_the_paragraph_style_bold_off_as_export_writes_it() {
    let normal = "<w:rPr><w:b/></w:rPr>";
    let table = Table {
        changed_look: &["noVBand"],
        direct: None,
        row_band_size: None,
    };
    let engine = open(&package_with_normal(normal, "", ""), 31721);
    insert(&engine, &table);
    let live_text = cell_text(&engine).unwrap();
    let not_bold = r#"<w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>"#;
    let exported = table_xml(&table).replace("<w:r><w:t>", not_bold);
    let seeded = open(&package_with_normal(normal, "", &exported), 31722);
    let seeded_text = cell_text(&seeded).unwrap();
    for (row, cells) in live_text.iter().enumerate() {
        for (column, cell) in cells.iter().enumerate() {
            assert_ne!(cell.run.bold, Some(true), "{row},{column}");
        }
    }
    assert_color(&live_text, 0, 1, "#223344");
    assert_color(&live_text, 1, 1, "#667788");
    assert_eq!(live_text, seeded_text);
}

#[test]
fn live_style_is_render_only_and_follows_undo_redo_and_peer_updates() {
    let source = package("", "");
    let live = open(&source, 31713);
    let mut undo = live.doc().undo_manager();
    let table = Table {
        changed_look: &["noVBand"],
        direct: None,
        row_band_size: None,
    };
    insert(&live, &table);

    let state = live.doc().encode_state_as_update_v1();
    let styled = cell_text(&live).unwrap();
    assert_eq!(styled[0][1].run.bold, Some(true));
    assert_color(&styled, 0, 1, "#223344");
    assert_eq!(styled[0][1].alignment.as_deref(), Some("center"));
    assert_eq!(live.doc().encode_state_as_update_v1(), state);

    let peer = EngineSession::new(31714);
    let metadata = live.doc().encode_peer_metadata().unwrap();
    let prepared = peer
        .doc()
        .prepare_peer_bootstrap(&state, &metadata, Some(source.into()))
        .unwrap();
    peer.doc().install_peer_bootstrap(prepared, 17).unwrap();
    peer.doc().apply_update_v1(&state).unwrap();
    assert_eq!(cell_text(&peer).unwrap(), styled);

    assert!(undo.undo());
    assert!(cell_text(&live).is_none());
    assert!(undo.redo());
    assert_eq!(cell_text(&live).unwrap(), styled);
}

fn insert_with_pilcrow(engine: &EngineSession, pilcrow: &Value) {
    let look: Map<String, Value> = look(&[])
        .into_iter()
        .map(|(flag, on)| (flag.to_owned(), json!(on)))
        .collect();
    let rows: Vec<_> = (0..2)
        .map(|row| {
            let cells: Vec<_> = (0..2)
                .map(|column| {
                    json!({"tcPr": {"rowspan": 1, "colspan": 1}, "content": [
                        {"kind": "text", "text": format!("Cell {row},{column}"), "attributes": {}},
                        {"kind": "pilcrow", "properties": pilcrow, "attributes": {}},
                    ]})
                })
                .collect();
            json!({"trPr": {}, "cells": cells})
        })
        .collect();
    engine
        .doc()
        .insert_table_fragment(
            &EditCtx::local("Owner", "2026-12-10T12:00:00Z"),
            Position::new("body", 0),
            &json!({
                "tblPr": {"width": 4680, "widthType": "dxa", "styleId": "Regional", "look": look},
                "grid": [2340, 2340],
                "rows": rows,
            }),
        )
        .unwrap();
}

fn first_row_paragraph(engine: &EngineSession, column: usize) -> ParagraphBlock {
    let blocks = yrs_doc_to_layout_blocks(engine.doc(), "body", &RenderEnv::default()).unwrap();
    let table = blocks
        .iter()
        .find_map(|block| match block {
            LayoutBlock::Table(table) => Some(table),
            _ => None,
        })
        .unwrap();
    let LayoutBlock::Paragraph(paragraph) = &table.rows[0].cells[column].blocks[0] else {
        panic!("expected a cell paragraph");
    };
    paragraph.clone()
}

#[test]
fn inserted_cells_without_a_table_style_match_reopened_document_defaults() {
    let table = r#"<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr>
        <w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>
        <w:tr><w:tc><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc>
        <w:tc><w:p/></w:tc></w:tr></w:tbl>"#;
    let implicit = Some((160.0 / 15.0, 278.0 / 240.0));
    let stated = r#"<w:pPrDefault><w:pPr><w:spacing w:after="360" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault>"#;
    for (paragraph, expected) in [
        (None, implicit),
        (Some(""), implicit),
        (Some("<w:pPrDefault/>"), None),
        (Some(stated), Some((24.0, 1.25))),
    ] {
        let defaults = paragraph.map_or_else(String::new, |p| {
            format!(
                r#"<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="28"/></w:rPr></w:rPrDefault>{p}</w:docDefaults>"#
            )
        });
        let styles = format!(
            r#"<w:styles xmlns:w="{W}">{defaults}<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>"#
        );
        let live = open(&package_with_styles(styles.clone(), ""), 31725);
        let ctx = EditCtx::local("Owner", "2026-12-10T12:00:00Z");
        let inserted = live
            .doc()
            .insert_table(&ctx, Position::new("body", 0), 1, 2)
            .unwrap();
        live.doc()
            .insert_text(
                &ctx,
                Position::new(&inserted.created_story_ids[0], 0),
                "X",
                FormatPolicy::Inherit,
            )
            .unwrap();
        let reopened = open(&package_with_styles(styles, table), 31726);
        for column in 0..2 {
            let actual = first_row_paragraph(&live, column);
            let saved = first_row_paragraph(&reopened, column);
            assert_eq!(actual.attrs, saved.attrs, "{defaults}, column {column}");
            assert_eq!(actual.runs, saved.runs, "{defaults}, column {column}");
            let attrs = actual.attrs.unwrap();
            let spacing = attrs.spacing.map(|s| (s.after.unwrap(), s.line.unwrap()));
            assert_eq!(spacing, expected);
            let size = if paragraph.is_some() { 14.0 } else { 10.0 };
            assert_eq!(attrs.default_font_size, Some(size));
            if column == 0 {
                let Run::Text(run) = &actual.runs[0] else {
                    panic!("expected cell text");
                };
                assert_eq!(run.fmt.font_size, Some(size));
            } else {
                assert!(actual.runs.is_empty());
            }
        }
    }
}

#[test]
fn unstyled_inserted_cells_keep_live_paragraph_properties() {
    let engine = open(&package("", ""), 31727);
    let doc = engine.doc();
    let inserted = doc
        .insert_table(&EditCtx::local("", ""), Position::new("body", 0), 1, 1)
        .unwrap();
    doc.set_paragraph_attr(&inserted.new_para_ids[0], "keepNext", Any::Bool(true))
        .unwrap();
    let attrs = first_row_paragraph(&engine, 0).attrs.unwrap();
    assert_eq!(attrs.keep_next, Some(true));
    assert!(attrs.spacing.is_some());
}

fn assert_plain(formatting: &RunFormatting) {
    assert_ne!(formatting.bold, Some(true));
    assert_ne!(formatting.color.as_deref(), Some("#223344"));
}

#[test]
fn live_runs_of_a_paragraph_with_saved_run_boundaries_render_their_own_marks() {
    let engine = open(&package("", ""), 31723);
    insert_with_pilcrow(
        &engine,
        &json!({"_originalRunBoundaries": [{"text": "Cell 0,1", "formatting": {}}]}),
    );
    let runs = first_row_paragraph(&engine, 1).runs;
    let Run::Text(run) = &runs[0] else {
        panic!("expected cell text");
    };
    assert_plain(&run.fmt);
}

#[test]
fn a_live_field_result_in_a_styled_cell_renders_its_own_marks() {
    let engine = open(&package("", ""), 31724);
    insert_with_pilcrow(&engine, &json!({}));
    let holds_text = |story: &String| {
        let segments = engine.doc().story_segments(story).unwrap();
        segments
            .iter()
            .any(|segment| segment.content == SegmentContent::Text("Cell 0,1".to_owned()))
    };
    let story = engine
        .doc()
        .list_stories()
        .stories
        .into_iter()
        .filter(|info| info.kind == StoryInfoKind::TableCell)
        .map(|info| info.story)
        .find(holds_text)
        .unwrap();
    engine
        .doc()
        .apply_raw_ops(
            &story,
            vec![RawOp::InsertEmbed {
                index: 0,
                kind: "field".to_owned(),
                payload: vec![
                    ("instruction".to_owned(), Any::from("PAGE")),
                    ("fieldType".to_owned(), Any::from("PAGE")),
                    ("fieldKind".to_owned(), Any::from("simple")),
                    ("displayText".to_owned(), Any::from("7")),
                    ("hasCachedResult".to_owned(), Any::from(true)),
                ],
                attrs: Default::default(),
            }],
            &EditCtx::local("Owner", "2026-12-10T12:00:00Z"),
        )
        .unwrap();
    let runs = first_row_paragraph(&engine, 1).runs;
    let field = runs
        .iter()
        .find_map(|run| match run {
            Run::Field(field) => Some(field),
            _ => None,
        })
        .expect("expected the field");
    assert_plain(&field.fmt);
    let text = runs
        .iter()
        .find_map(|run| match run {
            Run::Text(text) => Some(text),
            _ => None,
        })
        .unwrap();
    assert_eq!(text.fmt.bold, Some(true));
}
