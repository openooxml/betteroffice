use docx_edit::bridge::{RenderEnv, yrs_doc_to_layout_blocks};
use docx_edit::{
    CellLoc, ColorPatch, EditCtx, EngineSession, FormatPolicy, InlineFormatDelta, Patch, Position,
    RawOp, SegmentContent, StoryInfoKind, StoryRange, TableRange, UnderlinePatch, seed_from_docx,
};
use docx_layout::types::{
    LayoutBlock, ParagraphBlock, Run, RunFormatting, TableBlock, UnderlineSpec,
};
use serde_json::{Map, Value, json};
use yrs::Any;

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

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

fn rendered_table(engine: &EngineSession) -> TableBlock {
    yrs_doc_to_layout_blocks(engine.doc(), "body", &RenderEnv::default())
        .unwrap()
        .into_iter()
        .find_map(|block| match block {
            LayoutBlock::Table(table) => Some(table),
            _ => None,
        })
        .unwrap()
}

fn table_at(engine: &EngineSession, index: usize) -> TableBlock {
    yrs_doc_to_layout_blocks(engine.doc(), "body", &RenderEnv::default())
        .unwrap()
        .into_iter()
        .filter_map(|block| match block {
            LayoutBlock::Table(table) => Some(table),
            _ => None,
        })
        .nth(index)
        .unwrap()
}

fn cell_paragraph(engine: &EngineSession, row: usize, column: usize) -> ParagraphBlock {
    let table = rendered_table(engine);
    let LayoutBlock::Paragraph(paragraph) = &table.rows[row].cells[column].blocks[0] else {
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
    for (styles_part, paragraph, expected) in [
        (false, None, None),
        (true, None, implicit),
        (true, Some(""), implicit),
        (true, Some("<w:pPrDefault/>"), None),
        (true, Some(stated), Some((24.0, 1.25))),
    ] {
        let defaults = paragraph.map_or_else(String::new, |p| {
            format!(
                r#"<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="28"/></w:rPr></w:rPrDefault>{p}</w:docDefaults>"#
            )
        });
        let styles = format!(
            r#"<w:styles xmlns:w="{W}">{defaults}<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>"#
        );
        let bytes = |body: &str| {
            if styles_part {
                package_with_styles(styles.clone(), body)
            } else {
                fixture::Package::new(&format!("{body}<w:p/>")).bytes()
            }
        };
        let live = open(&bytes(""), 31725);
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
        let reopened = open(&bytes(table), 31726);
        for column in 0..2 {
            let actual = cell_paragraph(&live, 0, column);
            let saved = cell_paragraph(&reopened, 0, column);
            assert_eq!(actual.attrs, saved.attrs, "{defaults}, column {column}");
            assert_eq!(actual.runs, saved.runs, "{defaults}, column {column}");
            let attrs = actual.attrs.unwrap();
            if styles_part {
                let spacing = attrs.spacing.map(|s| (s.after.unwrap(), s.line.unwrap()));
                assert_eq!(spacing, expected);
            }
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

fn check_row_insertion(bytes: impl Fn(&str) -> Vec<u8>, index: usize, regional: bool) {
    let original = r#"<w:tr><w:tc><w:p><w:pPr><w:spacing w:after="60"/></w:pPr><w:r><w:t>Original</w:t></w:r></w:p></w:tc>
        <w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>"#;
    let reset = if regional && index == 0 {
        r#"<w:rPr><w:b w:val="0"/></w:rPr>"#
    } else {
        ""
    };
    let added = format!(
        "<w:tr><w:tc><w:p><w:r>{reset}<w:t>X</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc>
        <w:tc><w:p><w:r>{reset}<w:t>Y</w:t></w:r></w:p><w:p><w:r>{reset}<w:t>Z</w:t></w:r></w:p></w:tc></w:tr>"
    );
    let mut rows = vec![original.to_owned(), original.to_owned()];
    let live = open(&bytes(&rows.concat()), 31728);
    let before = rendered_table(&live);
    let ctx = EditCtx::local("Owner", "2026-12-10T12:00:00Z");
    let at = CellLoc::new("body", 0, index.min(1) as u32, 0);
    let doc = live.doc();
    let inserted = doc.insert_row(&ctx, &at, index == 2).unwrap();
    let cells = inserted.created_story_ids;
    for (column, text) in [(0, "X"), (2, "YZ")] {
        let start = Position::new(&cells[column], 0);
        doc.insert_text(&ctx, start, text, FormatPolicy::Inherit)
            .unwrap();
    }
    doc.split_paragraph(&ctx, Position::new(&cells[2], 1), None)
        .unwrap();
    rows.insert(index, added);
    let reopened = open(&bytes(&rows.concat()), 31729);
    let mut actual = rendered_table(&live);
    let expected = rendered_table(&reopened);
    let inserted = actual.rows.remove(index);
    assert_eq!(actual.rows.len(), before.rows.len());
    for (row, old) in actual.rows.iter().zip(&before.rows) {
        assert_eq!(row.cells, old.cells);
    }
    for (column, count) in [1, 1, 2].into_iter().enumerate() {
        let blocks = &inserted.cells[column].blocks;
        let saved = &expected.rows[index].cells[column].blocks;
        assert_eq!(blocks.len(), count);
        assert_eq!(saved.len(), count);
        for (block, saved) in blocks.iter().zip(saved) {
            let (LayoutBlock::Paragraph(a), LayoutBlock::Paragraph(b)) = (block, saved) else {
                panic!("expected cell paragraphs");
            };
            let (Some(a_attrs), Some(b_attrs)) = (&a.attrs, &b.attrs) else {
                panic!("expected paragraph attributes");
            };
            assert_eq!(
                a_attrs.spacing.clone(),
                b_attrs.spacing.clone(),
                "row {index}, column {column}"
            );
            assert_eq!(
                a_attrs.default_font_size, b_attrs.default_font_size,
                "row {index}, column {column}"
            );
            assert_eq!(
                a_attrs.default_font_family.clone(),
                b_attrs.default_font_family.clone(),
                "row {index}, column {column}"
            );
            assert_eq!(a_attrs.alignment, None, "row {index}, column {column}");
            let without_colour = |runs: &[Run]| {
                runs.iter()
                    .map(|run| match run {
                        Run::Text(run) => {
                            let mut run = run.clone();
                            run.fmt.color = None;
                            Run::Text(run)
                        }
                        other => other.clone(),
                    })
                    .collect::<Vec<_>>()
            };
            assert_eq!(
                without_colour(&a.runs),
                without_colour(&b.runs),
                "row {index}, column {column}"
            );
        }
    }
}

#[test]
fn inserted_rows_resolve_document_defaults_and_current_table_regions() {
    let defaults = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault>
        <w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="278" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>"#;
    let styles = format!(
        r#"<w:styles xmlns:w="{W}">{defaults}
        <w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>
        <w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/>
        <w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style></w:styles>"#
    );
    let regional = r#"<w:pPr><w:spacing w:before="120" w:after="60"/></w:pPr><w:rPr><w:sz w:val="40"/></w:rPr>"#;
    let grid = r#"<w:gridCol w:w="3120"/>"#.repeat(3);
    for style in ["", "TableNormal", "TableGrid", "Regional"] {
        let named = match style {
            "" | "TableNormal" => String::new(),
            _ => format!(r#"<w:tblStyle w:val="{style}"/>"#),
        };
        let bytes = |rows: &str| {
            let body = format!(
                r#"<w:tbl><w:tblPr>{named}<w:tblLook w:firstRow="1" w:noVBand="1"/></w:tblPr>
                <w:tblGrid>{grid}</w:tblGrid>{rows}</w:tbl>"#
            );
            match style {
                "" => fixture::Package::new(&format!("{body}<w:p/>")).bytes(),
                "Regional" => package(regional, &body),
                _ => package_with_styles(styles.clone(), &body),
            }
        };
        for index in 0..3 {
            check_row_insertion(bytes, index, style == "Regional");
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
    let attrs = cell_paragraph(&engine, 0, 0).attrs.unwrap();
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
    let runs = cell_paragraph(&engine, 0, 1).runs;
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
    let runs = cell_paragraph(&engine, 0, 1).runs;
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

fn opened_styled_engine(run_properties: &str, client: u64) -> EngineSession {
    let styles = format!(
        r#"<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="table" w:styleId="Styled"><w:name w:val="Styled"/><w:rPr>{run_properties}</w:rPr></w:style></w:styles>"#
    );
    let body = r#"<w:tbl><w:tblPr><w:tblStyle w:val="Styled"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Original</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    open(&package_with_styles(styles, body), client)
}

fn first_run_format(engine: &EngineSession, row: usize, column: usize) -> RunFormatting {
    let paragraph = cell_paragraph(engine, row, column);
    let Run::Text(run) = &paragraph.runs[0] else {
        panic!("expected cell text");
    };
    run.fmt.clone()
}

#[test]
fn new_cells_in_an_opened_table_show_only_the_run_properties_they_carry() {
    let properties = r#"<w:b/><w:i/><w:caps/><w:strike/><w:u w:val="single"/><w:sz w:val="40"/>"#;
    let engine = opened_styled_engine(properties, 31730);
    let ctx = EditCtx::local("Owner", "2026-12-10T12:00:00Z");
    let doc = engine.doc();
    let inserted = doc
        .insert_row(&ctx, &CellLoc::new("body", 0, 0, 0), true)
        .unwrap();
    let story = inserted.created_story_ids[0].clone();
    doc.insert_text(&ctx, Position::new(&story, 0), "X", FormatPolicy::Inherit)
        .unwrap();
    let format = first_run_format(&engine, 1, 0);
    assert_eq!(format.bold, None);
    assert_eq!(format.italic, None);
    assert_eq!(format.all_caps, None);
    assert_eq!(format.strike, None);
    assert_eq!(format.underline, None);
    assert_eq!(format.font_size, Some(20.0));
    let original = first_run_format(&engine, 0, 0);
    assert_eq!(original.bold, Some(true));
    assert_eq!(original.italic, Some(true));
    assert_eq!(original.font_size, Some(20.0));
    let bold = InlineFormatDelta {
        bold: Patch::Set(true),
        ..Default::default()
    };
    doc.format_range(&ctx, StoryRange::new(&story, 0, 1), &bold)
        .unwrap();
    assert_eq!(first_run_format(&engine, 1, 0).bold, Some(true));
    let plain = InlineFormatDelta {
        bold: Patch::Set(false),
        ..Default::default()
    };
    doc.format_range(&ctx, StoryRange::new(&story, 0, 1), &plain)
        .unwrap();
    assert_eq!(first_run_format(&engine, 1, 0).bold, None);

    let styles = format!(
        r#"<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="table" w:styleId="Styled"><w:name w:val="Styled"/><w:rPr>{properties}</w:rPr></w:style></w:styles>"#
    );
    let inserted_engine = open(&package_with_styles(styles, ""), 31731);
    let look: Map<String, Value> = look(&[])
        .into_iter()
        .map(|(flag, on)| (flag.to_owned(), json!(on)))
        .collect();
    inserted_engine
        .doc()
        .insert_table_fragment(
            &ctx,
            Position::new("body", 0),
            &json!({
                "tblPr": {"width": 3000, "widthType": "dxa", "styleId": "Styled", "look": look},
                "grid": [3000],
                "rows": [{"trPr": {}, "cells": [{"tcPr": {"rowspan": 1, "colspan": 1}, "content": [
                    {"kind": "text", "text": "Cell 0,0", "attributes": {}},
                    {"kind": "pilcrow", "properties": {}, "attributes": {}},
                ]}]}],
            }),
        )
        .unwrap();
    let format = first_run_format(&inserted_engine, 0, 0);
    assert_eq!(format.bold, Some(true));
    assert_eq!(format.italic, Some(true));
    assert_eq!(format.all_caps, Some(true));
    assert_eq!(format.strike, Some(true));
    assert!(format.underline.is_some());
    assert_eq!(format.font_size, Some(20.0));
}

#[test]
fn values_set_in_a_new_cell_of_an_opened_table_show_live() {
    let styles = format!(
        r#"<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="200" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="table" w:styleId="Styled"><w:name w:val="Styled"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="40"/></w:rPr></w:style></w:styles>"#
    );
    let body = r#"<w:tbl><w:tblPr><w:tblStyle w:val="Styled"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Original</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let engine = open(&package_with_styles(styles, body), 31732);
    let ctx = EditCtx::local("Owner", "2026-12-10T12:00:00Z");
    let doc = engine.doc();
    let inserted = doc
        .insert_row(&ctx, &CellLoc::new("body", 0, 0, 0), true)
        .unwrap();
    let story = inserted.created_story_ids[0].clone();
    doc.insert_text(&ctx, Position::new(&story, 0), "X", FormatPolicy::Inherit)
        .unwrap();
    let para_id = &inserted.new_para_ids[0];
    doc.set_paragraph_attr(para_id, "spaceAfter", Any::Number(200.0))
        .unwrap();
    doc.set_paragraph_attr(para_id, "lineSpacing", Any::Number(276.0))
        .unwrap();
    doc.set_paragraph_attr(para_id, "keepNext", Any::Bool(true))
        .unwrap();
    let paragraph = cell_paragraph(&engine, 1, 0);
    let attrs = paragraph.attrs.unwrap();
    let spacing = attrs.spacing.unwrap();
    assert_eq!(spacing.after, Some(200.0 / 15.0));
    assert_eq!(spacing.line, Some(276.0 / 240.0));
    assert_eq!(attrs.keep_next, Some(true));
    let size = InlineFormatDelta {
        font_size: Patch::Set(11.0),
        ..Default::default()
    };
    doc.format_range(&ctx, StoryRange::new(&story, 0, 1), &size)
        .unwrap();
    assert_eq!(first_run_format(&engine, 1, 0).font_size, Some(11.0));
}

#[test]
fn a_null_space_after_in_an_inserted_cell_shows_the_document_default_spacing() {
    let styles = format!(
        r#"<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="28"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="278" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>"#
    );
    let engine = open(&package_with_styles(styles, ""), 31733);
    let ctx = EditCtx::local("Owner", "2026-12-10T12:00:00Z");
    let doc = engine.doc();
    let inserted = doc
        .insert_table(&ctx, Position::new("body", 0), 1, 1)
        .unwrap();
    doc.insert_text(
        &ctx,
        Position::new(&inserted.created_story_ids[0], 0),
        "X",
        FormatPolicy::Inherit,
    )
    .unwrap();
    doc.set_paragraph_attr(&inserted.new_para_ids[0], "spaceAfter", Any::Null)
        .unwrap();
    let paragraph = cell_paragraph(&engine, 0, 0);
    let spacing = paragraph.attrs.unwrap().spacing.unwrap();
    assert_eq!(spacing.after, Some(160.0 / 15.0));
    assert_eq!(spacing.line, Some(278.0 / 240.0));
}

#[test]
fn run_values_set_in_an_unstyled_inserted_table_show_live_with_document_defaults() {
    let styles = format!(
        r#"<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="28"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="278" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>"#
    );
    let engine = open(&package_with_styles(styles, ""), 31734);
    let ctx = EditCtx::local("Owner", "2026-12-10T12:00:00Z");
    let doc = engine.doc();
    let inserted = doc
        .insert_table(&ctx, Position::new("body", 0), 1, 1)
        .unwrap();
    let story = inserted.created_story_ids[0].clone();
    doc.insert_text(&ctx, Position::new(&story, 0), "X", FormatPolicy::Inherit)
        .unwrap();
    let defaults = |engine: &EngineSession| {
        let paragraph = cell_paragraph(engine, 0, 0);
        let attrs = paragraph.attrs.unwrap();
        let spacing = attrs.spacing.unwrap();
        assert_eq!(spacing.after, Some(160.0 / 15.0));
        assert_eq!(spacing.line, Some(278.0 / 240.0));
        assert_eq!(attrs.default_font_size, Some(14.0));
        assert_eq!(first_run_format(engine, 0, 0).font_size, Some(14.0));
    };
    defaults(&engine);
    let coloured = InlineFormatDelta {
        underline: Patch::Set(UnderlinePatch {
            style: Some("single".to_owned()),
            color: Some("FF0000".to_owned()),
        }),
        ..Default::default()
    };
    doc.format_range(&ctx, StoryRange::new(&story, 0, 1), &coloured)
        .unwrap();
    assert_eq!(
        first_run_format(&engine, 0, 0).underline,
        Some(UnderlineSpec::Styled {
            style: Some("single".to_owned()),
            color: Some("#FF0000".to_owned()),
        })
    );
    defaults(&engine);
    let double = InlineFormatDelta {
        underline: Patch::Set(UnderlinePatch {
            style: Some("double".to_owned()),
            color: None,
        }),
        ..Default::default()
    };
    doc.format_range(&ctx, StoryRange::new(&story, 0, 1), &double)
        .unwrap();
    assert_eq!(
        first_run_format(&engine, 0, 0).underline,
        Some(UnderlineSpec::Styled {
            style: Some("double".to_owned()),
            color: None,
        })
    );
    defaults(&engine);
    let emphasis = InlineFormatDelta {
        other: std::collections::BTreeMap::from([(
            "emphasisMark".to_owned(),
            Some(Any::Map(std::sync::Arc::new(
                std::collections::HashMap::from([("type".to_owned(), Any::from("dot"))]),
            ))),
        )]),
        ..Default::default()
    };
    doc.format_range(&ctx, StoryRange::new(&story, 0, 1), &emphasis)
        .unwrap();
    assert_eq!(
        first_run_format(&engine, 0, 0).emphasis_mark.as_deref(),
        Some("dot")
    );
    defaults(&engine);
    let bold = InlineFormatDelta {
        bold: Patch::Set(true),
        ..Default::default()
    };
    doc.format_range(&ctx, StoryRange::new(&story, 0, 1), &bold)
        .unwrap();
    assert_eq!(first_run_format(&engine, 0, 0).bold, Some(true));
    let plain = InlineFormatDelta {
        bold: Patch::Set(false),
        ..Default::default()
    };
    doc.format_range(&ctx, StoryRange::new(&story, 0, 1), &plain)
        .unwrap();
    assert_eq!(first_run_format(&engine, 0, 0).bold, None);
    defaults(&engine);
}

#[test]
fn a_new_cell_in_an_opened_table_shows_no_table_style_text_colour() {
    let reference_styles = format!(
        r#"<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>"#
    );
    let reference_body = r#"<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="1F3864"/></w:tcPr><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let reference = open(
        &package_with_styles(reference_styles, reference_body),
        31736,
    );
    let readable = first_run_format(&reference, 0, 0).color;
    assert_eq!(readable.as_deref(), Some("#FFFFFF"));
    for (defaults, normal) in [
        (
            r#"<w:docDefaults><w:rPrDefault><w:rPr><w:color w:val="333333"/></w:rPr></w:rPrDefault></w:docDefaults>"#,
            "",
        ),
        ("", r#"<w:rPr><w:color w:val="333333"/></w:rPr>"#),
    ] {
        let styles = format!(
            r#"<w:styles xmlns:w="{W}">{defaults}<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>{normal}</w:style><w:style w:type="table" w:styleId="Styled"><w:name w:val="Styled"/><w:rPr><w:color w:val="000000"/></w:rPr><w:tblStylePr w:type="firstRow"><w:rPr><w:color w:val="FFFFFF"/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="1F3864"/></w:tcPr></w:tblStylePr></w:style></w:styles>"#
        );
        let body = r#"<w:tbl><w:tblPr><w:tblStyle w:val="Styled"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Original</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
        let engine = open(&package_with_styles(styles, body), 31735);
        let ctx = EditCtx::local("Owner", "2026-12-10T12:00:00Z");
        let doc = engine.doc();
        let inserted = doc
            .insert_row(&ctx, &CellLoc::new("body", 0, 0, 0), true)
            .unwrap();
        let story = inserted.created_story_ids[0].clone();
        doc.insert_text(&ctx, Position::new(&story, 0), "X", FormatPolicy::Inherit)
            .unwrap();
        assert_eq!(
            rendered_table(&engine).rows[1].cells[0]
                .background
                .as_deref(),
            Some("#1F3864")
        );
        let colour = first_run_format(&engine, 1, 0).color;
        assert_eq!(colour, readable);
        assert_ne!(colour.as_deref(), Some("#000000"));
        assert_ne!(colour.as_deref(), Some("#333333"));
        let own = InlineFormatDelta {
            color: Patch::Set(ColorPatch::Rgb("FF0000".to_owned())),
            ..Default::default()
        };
        doc.format_range(&ctx, StoryRange::new(&story, 0, 1), &own)
            .unwrap();
        assert_eq!(
            first_run_format(&engine, 1, 0).color.as_deref(),
            Some("#FF0000")
        );
    }
    let styles = format!(
        r#"<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>"#
    );
    let engine = open(&package_with_styles(styles, ""), 31741);
    let ctx = EditCtx::local("Owner", "2026-12-10T12:00:00Z");
    let doc = engine.doc();
    let inserted = doc
        .insert_table(&ctx, Position::new("body", 0), 1, 1)
        .unwrap();
    let story = inserted.created_story_ids[0].clone();
    doc.insert_text(&ctx, Position::new(&story, 0), "X", FormatPolicy::Inherit)
        .unwrap();
    let own = InlineFormatDelta {
        color: Patch::Set(ColorPatch::Rgb("FF0000".to_owned())),
        ..Default::default()
    };
    doc.format_range(&ctx, StoryRange::new(&story, 0, 1), &own)
        .unwrap();
    assert_eq!(
        first_run_format(&engine, 0, 0).color.as_deref(),
        Some("#FF0000")
    );
    let removed = InlineFormatDelta {
        color: Patch::Clear,
        ..Default::default()
    };
    doc.format_range(&ctx, StoryRange::new(&story, 0, 1), &removed)
        .unwrap();
    assert_eq!(first_run_format(&engine, 0, 0).color, None);
}

#[test]
fn a_bulleted_paragraph_in_a_new_row_has_no_style_marker_formatting() {
    let styles = format!(
        r#"<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="table" w:styleId="Styled"><w:name w:val="Styled"/><w:rPr><w:b/><w:i/><w:color w:val="FF0000"/><w:vanish/></w:rPr></w:style></w:styles>"#
    );
    let numbering = format!(
        r#"<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
    );
    let body = r#"<w:tbl><w:tblPr><w:tblStyle w:val="Styled"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Original</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>"#;
    let bytes = fixture::Package::new(body)
        .styles(&styles)
        .numbering(&numbering)
        .bytes();
    let engine = open(&bytes, 31742);
    let ctx = EditCtx::local("Owner", "2026-12-10T12:00:00Z");
    let doc = engine.doc();
    let inserted = doc
        .insert_row(&ctx, &CellLoc::new("body", 0, 0, 0), true)
        .unwrap();
    assert_eq!(rendered_table(&engine).rows[1].cells[0].blocks.len(), 1);
    doc.set_paragraph_attr(
        &inserted.new_para_ids[0],
        "numPr",
        Any::from(std::collections::HashMap::from([
            ("numId".to_owned(), Any::Number(1.0)),
            ("ilvl".to_owned(), Any::Number(0.0)),
        ])),
    )
    .unwrap();
    doc.insert_text(
        &ctx,
        Position::new(&inserted.created_story_ids[0], 0),
        "X",
        FormatPolicy::Inherit,
    )
    .unwrap();
    let attrs = cell_paragraph(&engine, 1, 0).attrs.unwrap();
    assert!(attrs.list_marker.is_some());
    assert_eq!(attrs.list_marker_bold, None);
    assert_eq!(attrs.list_marker_italic, None);
    assert_eq!(attrs.list_marker_color, None);
}

#[test]
fn cleared_paragraph_values_stay_cleared_in_pasted_and_merged_cells() {
    let ctx = EditCtx::local("Owner", "2026-12-10T12:00:00Z");
    let opened = |client: u64| {
        let styles = format!(
            r#"<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>"#
        );
        let body = r#"<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="20000000"><w:pPr><w:keepNext/><w:shd w:val="clear" w:color="auto" w:fill="FF0000"/><w:rPr><w:sz w:val="60"/></w:rPr></w:pPr><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
        open(&package_with_styles(styles, body), client)
    };
    let clear = |engine: &EngineSession| {
        let para_id = cell_paragraph(engine, 0, 0).para_id.unwrap();
        engine
            .doc()
            .set_paragraph_attr(&para_id, "keepNext", Any::Null)
            .unwrap();
        engine
            .doc()
            .set_paragraph_attr(&para_id, "shading", Any::Null)
            .unwrap();
        engine
            .doc()
            .set_paragraph_attr(&para_id, "defaultTextFormatting", Any::Null)
            .unwrap();
    };
    let shown = |paragraph: &ParagraphBlock| {
        let Some(attrs) = paragraph.attrs.as_ref() else {
            return (false, false, false);
        };
        (
            attrs.keep_next == Some(true),
            attrs.shading.is_some(),
            attrs.default_font_size == Some(30.0),
        )
    };
    let paste = |engine: &EngineSession, cleared: bool| {
        let mut properties = json!({
            "keepNext": true,
            "shading": {"pattern": "clear", "fill": {"rgb": "FF0000"}},
            "defaultTextFormatting": {"fontSize": 60},
            "_originalFormatting": {
                "keepNext": true,
                "shading": {"pattern": "clear", "fill": {"rgb": "FF0000"}},
                "runProperties": {"fontSize": 60},
            },
        });
        if cleared {
            properties["keepNext"] = Value::Null;
            properties["shading"] = Value::Null;
            properties["defaultTextFormatting"] = Value::Null;
        }
        engine
            .doc()
            .insert_table_fragment(
                &ctx,
                Position::new("body", 0),
                &json!({
                    "tblPr": {"_originalFormatting": {}},
                    "grid": [3000],
                    "rows": [{"trPr": {}, "cells": [{"tcPr": {"rowspan": 1, "colspan": 1}, "content": [
                        {"kind": "text", "text": "X", "attributes": {}},
                        {"kind": "pilcrow", "properties": properties, "attributes": {}},
                    ]}]}],
                }),
            )
            .unwrap();
        let copy = table_at(engine, 0);
        let LayoutBlock::Paragraph(paragraph) = &copy.rows[0].cells[0].blocks[0] else {
            panic!("expected a pasted cell paragraph");
        };
        shown(paragraph)
    };
    let merged = |engine: &EngineSession| {
        engine
            .doc()
            .insert_row(&ctx, &CellLoc::new("body", 0, 0, 0), false)
            .unwrap();
        engine
            .doc()
            .merge_cells(
                &ctx,
                &TableRange::new(CellLoc::new("body", 0, 0, 0), CellLoc::new("body", 0, 1, 0)),
            )
            .unwrap();
        let table = rendered_table(engine);
        table.rows[0].cells[0]
            .blocks
            .iter()
            .filter_map(|block| match block {
                LayoutBlock::Paragraph(paragraph) => Some(shown(paragraph)),
                _ => None,
            })
            .collect::<Vec<_>>()
    };
    assert_eq!(paste(&opened(31737), false), (true, true, true));
    let engine = opened(31738);
    clear(&engine);
    assert_eq!(paste(&engine, true), (false, false, false));
    assert!(merged(&opened(31739)).contains(&(true, true, true)));
    let engine = opened(31740);
    clear(&engine);
    assert!(
        merged(&engine)
            .iter()
            .all(|&(keep_next, shading, mark_size)| !keep_next && !shading && !mark_size)
    );
}
