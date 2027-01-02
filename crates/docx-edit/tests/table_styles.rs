//! Changing the style and the style options of a table: the live table shows what a package with
//! them shows.

use std::collections::{BTreeSet, HashMap};

use docx_edit::bridge::{RenderEnv, yrs_doc_to_layout_blocks};
use docx_edit::{
    CellLoc, EditCtx, EditingDoc, FormatPolicy, Position, RowFormat, RowHeight, TableLocator,
    TableRange, seed_from_docx,
};
use docx_layout::types::LayoutBlock;
use docx_parse::builtin_table_styles::builtin_table_styles;
use serde_json::{Value, json};
use yrs::Any;

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const FLAGS: [(&str, u32); 6] = [
    ("firstRow", 0x20),
    ("lastRow", 0x40),
    ("firstColumn", 0x80),
    ("lastColumn", 0x100),
    ("noHBand", 0x200),
    ("noVBand", 0x400),
];

fn line(size: u32, color: &str) -> String {
    format!(r#"w:val="single" w:sz="{size}" w:space="0" w:color="{color}""#)
}

/// `Grid`, with borders and centred text, and `Regional`, whose every region changes the text, the
/// paragraph, the shading and the borders.
fn styles() -> String {
    let regions: String = [
        ("firstRow", "1F4E79"),
        ("lastRow", "7F6000"),
        ("firstCol", "385723"),
        ("lastCol", "833C0B"),
        ("band1Horz", "DDEBF7"),
        ("band1Vert", "FFF2CC"),
        ("nwCell", "000000"),
    ]
    .into_iter()
    .map(|(region, color)| {
        format!(
            concat!(
                r#"<w:tblStylePr w:type="{region}"><w:pPr><w:jc w:val="center"/></w:pPr>"#,
                r#"<w:rPr><w:b/><w:color w:val="{color}"/></w:rPr><w:tcPr>"#,
                r#"<w:tcBorders><w:bottom {line}/></w:tcBorders>"#,
                r#"<w:shd w:val="clear" w:color="auto" w:fill="{color}"/></w:tcPr></w:tblStylePr>"#,
            ),
            region = region,
            color = color,
            line = line(12, color),
        )
    })
    .collect();
    format!(
        concat!(
            r#"<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/>"#,
            r#"<w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:i/></w:rPr><w:tblPr><w:tblBorders>"#,
            r#"<w:top {line}/><w:left {line}/><w:bottom {line}/><w:right {line}/>"#,
            r#"<w:insideH {line}/><w:insideV {line}/></w:tblBorders>"#,
            r#"<w:tblCellMar><w:top w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>"#,
            r#"<w:style w:type="table" w:styleId="Regional"><w:name w:val="Regional"/>"#,
            r#"<w:pPr><w:spacing w:after="0"/></w:pPr><w:rPr><w:sz w:val="18"/></w:rPr>"#,
            r#"<w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/>"#,
            r#"<w:tblBorders><w:top {line}/><w:insideH {line}/></w:tblBorders>"#,
            r#"<w:tblCellMar><w:left w:w="200" w:type="dxa"/></w:tblCellMar></w:tblPr>"#,
            r#"{regions}</w:style>"#,
        ),
        line = line(4, "999999"),
        regions = regions,
    )
}

/// Properties of cell 0,0 and the run and paragraph properties of its text, over the style's.
const OWN_MARGINS: &str = r#"<w:tcMar><w:left w:w="50" w:type="dxa"/></w:tcMar>"#;
const OWN_CELL: &str = concat!(
    r#"<w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="FF0000"/></w:tcBorders>"#,
    r#"<w:shd w:val="clear" w:color="auto" w:fill="00FF00"/>"#,
    r#"<w:tcMar><w:left w:w="50" w:type="dxa"/></w:tcMar>"#,
);

/// A table of `style`; with `own`, cell 0,0 and cell 0,2 have
/// borders and shading of their own.
fn package(style: &str, look: Option<u32>, own: bool) -> Vec<u8> {
    package_defining("", style, look, own)
}

/// [`package`], whose styles also hold `more_styles`.
fn package_defining(more_styles: &str, style: &str, look: Option<u32>, own: bool) -> Vec<u8> {
    let look = look.map_or(String::new(), |look| {
        format!(r#"<w:tblLook w:val="{look:04X}"/>"#)
    });
    let rows: String = (0..4)
        .map(|row| {
            let cells: String = (0..4)
                .map(|column| {
                    let own = match (row, column) {
                        (0, 0) if own => OWN_CELL,
                        (0, 0) => OWN_MARGINS,
                        (0, 2) if own => r#"<w:shd w:val="clear" w:color="auto" w:fill="auto"/>"#,
                        _ => "",
                    };
                    // Bold on its own, which the header row also gives.
                    let bold = if column == 1 { "<w:rPr><w:b/></w:rPr>" } else { "" };
                    format!(
                        concat!(
                            r#"<w:tc><w:tcPr><w:tcW w:w="2340" w:type="dxa"/>{own}</w:tcPr>"#,
                            r#"<w:p w14:paraId="2000{row}{column}00"><w:r>{bold}<w:t>Cell {row},{column}</w:t></w:r></w:p></w:tc>"#,
                        ),
                        own = own,
                        bold = bold,
                        row = row,
                        column = column,
                    )
                })
                .collect();
            format!("<w:tr>{cells}</w:tr>")
        })
        .collect();
    let columns = r#"<w:gridCol w:w="2340"/>"#.repeat(4);
    let body = format!(
        r#"<w:tbl><w:tblPr><w:tblStyle w:val="{style}"/><w:tblW w:w="9360" w:type="dxa"/>{look}</w:tblPr><w:tblGrid>{columns}</w:tblGrid>{rows}</w:tbl><w:p w14:paraId="10000001"/>"#
    );
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#)),
        ("word/_rels/document.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="{REL}/styles" Target="styles.xml"/></Relationships>"#)),
        ("word/document.xml", format!(r#"<w:document xmlns:w="{W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#)),
        ("word/styles.xml", format!(r#"<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="160"/></w:pPr></w:style>{}{more_styles}</w:styles>"#, styles())),
    ];
    ooxml_opc::rezip_parts(&parts.map(|(name, xml)| (name.to_owned(), xml.into_bytes()))).unwrap()
}

fn open_package(bytes: &[u8]) -> EditingDoc {
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, bytes).unwrap();
    doc
}

fn open(look: Option<u32>) -> EditingDoc {
    open_package(&package("Regional", look, true))
}

fn shown(doc: &EditingDoc) -> Value {
    // The theme colours a package without a theme part is seeded with.
    let env: RenderEnv = serde_json::from_value(json!({ "themeColors": {
        "lt1": "FFFFFF", "dk1": "000000", "accent1": "4472C4", "accent2": "ED7D31",
        "accent3": "A5A5A5", "accent5": "5B9BD5", "accent6": "70AD47",
    } }))
    .unwrap();
    let blocks = yrs_doc_to_layout_blocks(doc, "body", &env).unwrap();
    let table = blocks
        .iter()
        .find_map(|block| match block {
            LayoutBlock::Table(table) => Some(table),
            _ => None,
        })
        .unwrap();
    serde_json::to_value(table).unwrap()
}

fn ctx() -> EditCtx {
    EditCtx::local("Owner", "2026-12-10T12:00:00Z")
}

fn try_patch(doc: &EditingDoc, key: &str, value: Value) -> Result<(), docx_edit::OpError> {
    let any: Any = serde_json::from_value(value).unwrap();
    doc.set_table_properties(
        &ctx(),
        &TableLocator::new("body", 0),
        &HashMap::from([(key.to_owned(), any)]),
    )
    .map(|_| ())
}

fn patch(doc: &EditingDoc, key: &str, value: Value) {
    try_patch(doc, key, value).unwrap();
}

#[test]
fn each_style_option_shows_what_reopening_the_table_with_it_shows() {
    for from in [0x04a0, 0x0060, 0x01e0, 0x0600] {
        let original = shown(&open(Some(from)));
        for (flag, bit) in FLAGS {
            let doc = open(Some(from));
            let on = from & bit == 0;
            patch(&doc, "look", json!({ flag: on }));
            assert_eq!(
                shown(&doc),
                shown(&open(Some(from ^ bit))),
                "{flag} {on} from {from:04X}"
            );
            patch(&doc, "look", json!({ flag: !on }));
            assert_eq!(shown(&doc), original, "{flag} back from {from:04X}");
        }
    }
}

#[test]
fn a_table_without_a_look_starts_from_the_default_one() {
    let doc = open(None);
    patch(&doc, "look", json!({ "firstRow": false }));
    assert_eq!(shown(&doc), shown(&open(Some(0x0480))));
}

#[test]
fn a_new_style_replaces_the_old_one_and_the_borders_and_shading_set_over_it() {
    for (from, to) in [("Grid", "Regional"), ("Regional", "Grid")] {
        let doc = open_package(&package(from, Some(0x04a0), true));
        patch(&doc, "styleId", json!(to));
        assert_eq!(
            shown(&doc),
            shown(&open_package(&package(to, Some(0x04a0), false))),
            "{from} to {to}"
        );
    }
}

#[test]
fn a_built_in_style_the_document_lacks_shows_as_in_a_document_that_defines_it() {
    let doc = open(Some(0x05e0));
    let plain = {
        let doc = open(Some(0x05e0));
        patch(&doc, "styleId", Value::Null);
        shown(&doc)
    };
    for builtin in builtin_table_styles() {
        let id = builtin.style.style_id.as_str();
        patch(&doc, "styleId", json!(id));
        let table = shown(&doc);
        assert_ne!(table, plain, "{id}");
        let defining = package_defining(builtin.xml, id, Some(0x05e0), false);
        assert_eq!(table, shown(&open_package(&defining)), "{id}");
    }
    patch(&doc, "styleId", Value::Null);
    assert_eq!(shown(&doc), plain);
    assert!(try_patch(&doc, "styleId", json!("Missing")).is_err());
    assert!(try_patch(&doc, "styleId", json!("Normal")).is_err());
}

#[test]
fn a_built_in_style_the_document_defines_under_another_id_is_the_documents_own() {
    let own = concat!(
        r#"<w:style w:type="table" w:styleId="Tabellenraster"><w:name w:val="Table Grid"/><w:tblPr>"#,
        r#"<w:tblBorders><w:top w:val="single" w:sz="24" w:space="0" w:color="C00000"/></w:tblBorders>"#,
        r#"</w:tblPr></w:style>"#
    );
    let opened = |style: &str| open_package(&package_defining(own, style, None, false));
    let doc = opened("Grid");
    patch(&doc, "styleId", json!("TableGrid"));
    assert_eq!(shown(&doc), shown(&opened("Tabellenraster")));
}

#[test]
fn a_style_gives_its_look_to_a_table_without_one() {
    let style = |look: &str| {
        format!(
            r#"<w:style w:type="table" w:styleId="Plain"><w:name w:val="Plain"/><w:tblPr>{look}</w:tblPr></w:style>"#
        )
    };
    let locator = TableLocator::new("body", 0);
    for look in [r#"w:val="0600""#, r#"w:noHBand="1" w:noVBand="1""#] {
        let style = style(&format!("<w:tblLook {look}/>"));
        let doc = open_package(&package_defining(&style, "Plain", None, false));
        let options = |last_row: bool| {
            json!({ "firstRow": false, "lastRow": last_row, "firstColumn": false,
                "lastColumn": false, "noHBand": true, "noVBand": true })
        };
        assert_eq!(doc.table_look(&locator).unwrap(), options(false), "{look}");
        patch(&doc, "look", json!({ "lastRow": true }));
        assert_eq!(doc.table_look(&locator).unwrap(), options(true), "{look}");
    }
}

#[test]
fn a_style_the_document_does_not_define_stays_without_effect_when_an_option_changes() {
    let doc = open_package(&package("TableGrid", Some(0x04a0), true));
    patch(&doc, "look", json!({ "firstRow": false }));
    assert_eq!(
        shown(&doc),
        shown(&open_package(&package("Unknown", Some(0x0480), true)))
    );
}

#[test]
fn a_row_copied_from_a_styled_one_follows_the_style_after_it_changes() {
    let doc = open(Some(0x04a0));
    doc.insert_row(&ctx(), &CellLoc::new("body", 0, 3, 0), true)
        .unwrap();
    patch(&doc, "look", json!({ "lastRow": true }));
    let table = shown(&doc);
    let fill = |row: usize| table["rows"][row]["cells"][3]["background"].clone();
    assert_eq!([fill(3), fill(4)], [json!("#DDEBF7"), json!("#7F6000")]);
}

/// The fill and borders of every cell as shown.
fn looks(doc: &EditingDoc) -> Vec<Vec<Value>> {
    let table = shown(doc);
    let rows = table["rows"].as_array().unwrap();
    rows.iter()
        .map(|row| {
            let cells = row["cells"].as_array().unwrap();
            cells
                .iter()
                .map(|cell| json!([cell["background"], cell["borders"]]))
                .collect()
        })
        .collect()
}

fn range(row: u32, column: u32, to_row: u32, to_column: u32) -> TableRange {
    TableRange::new(
        CellLoc::new("body", 0, row, column),
        CellLoc::new("body", 0, to_row, to_column),
    )
}

#[test]
fn a_cell_added_after_a_style_change_looks_like_the_one_it_was_copied_from() {
    for column in [false, true] {
        for style in [json!("GridTable4-Accent1"), Value::Null] {
            let doc = open(Some(0x0600));
            let at = |index| match column {
                true => CellLoc::new("body", 0, 0, index),
                false => CellLoc::new("body", 0, index, 0),
            };
            let insert = |index| match column {
                true => doc.insert_column(&ctx(), &at(index), true).unwrap(),
                false => doc.insert_row(&ctx(), &at(index), true).unwrap(),
            };
            let own = || {
                let at = TableLocator::new("body", 0);
                let table = serde_json::to_value(doc.table_payload(&at).unwrap()).unwrap();
                let cell = |row: usize, cell: usize| {
                    let tc_pr = &table["rows"][row]["cells"][cell]["tcPr"];
                    json!([tc_pr["backgroundColor"], tc_pr["borders"], tc_pr["margins"]])
                };
                (0..table["rows"].as_array().unwrap().len().min(6))
                    .map(|index| match column {
                        true => (0..4).map(|row| cell(row, index)).collect::<Vec<_>>(),
                        false => (0..4).map(|column| cell(index, column)).collect(),
                    })
                    .collect::<Vec<_>>()
            };
            insert(1);
            let colored = match column {
                true => range(0, 2, 3, 2),
                false => range(2, 0, 2, 3),
            };
            doc.set_cell_shading(&ctx(), &colored, Some("FFFF00"))
                .unwrap();
            patch(&doc, "styleId", style.clone());
            let styled = own();
            assert_ne!(styled[2][0][0], "FFFF00", "{style} {column}");
            for copied in [2, 3] {
                insert(copied);
                if !column {
                    assert_eq!(own()[copied as usize + 1], styled[2], "{style}");
                }
            }
            let table = looks(&doc);
            for line in 0..4 {
                let fill = |index: usize| match column {
                    true => &table[line][index][0],
                    false => &table[index][line][0],
                };
                assert_ne!(fill(3), "#FFFF00", "{style} {column}");
                assert_eq!(fill(3), fill(4), "{style} {column}");
            }
        }
    }
}

#[test]
fn a_diagonal_stays_in_its_cell_when_a_row_is_added_after_a_style_change() {
    let doc = open(Some(0x04a0));
    let line = json!({ "style": "single", "size": 8, "color": { "rgb": "FF0000" } });
    let line: Any = serde_json::from_value(line).unwrap();
    let borders = HashMap::from([("tl2br".to_owned(), line)]);
    doc.set_cell_borders(&ctx(), &range(1, 1, 1, 1), &borders)
        .unwrap();
    patch(&doc, "look", json!({ "lastRow": true }));
    doc.insert_row(&ctx(), &CellLoc::new("body", 0, 1, 0), true)
        .unwrap();
    let table = serde_json::to_value(doc.table_payload(&TableLocator::new("body", 0)).unwrap());
    let rows = &table.unwrap()["rows"];
    let diagonal = |row: usize| rows[row]["cells"][1]["tcPr"]["borders"]["tl2br"].is_object();
    assert_eq!([diagonal(1), diagonal(2)], [true, false]);
}

#[test]
fn a_style_change_and_a_concurrent_edit_of_the_table_leave_one_style() {
    let source = package("Regional", Some(0x04a0), true);
    let at = TableLocator::new("body", 0);
    let mut kept = BTreeSet::new();
    for other in [9101, 9103] {
        for edit in ["column", "delete", "shade", "width"] {
            let a = EditingDoc::new(9102);
            seed_from_docx(&a, &source).unwrap();
            let b = EditingDoc::new(other);
            b.apply_update_v1(&a.encode_state_as_update_v1()).unwrap();
            patch(&a, "styleId", json!("Grid"));
            let cell = CellLoc::new("body", 0, 1, 1);
            match edit {
                "column" => b.insert_column(&ctx(), &cell, true).map(|_| ()),
                "delete" => b.delete_row(&ctx(), &range(2, 0, 2, 0)).map(|_| ()),
                "shade" => b
                    .set_cell_shading(&ctx(), &range(1, 1, 1, 1), Some("FFFF00"))
                    .map(|_| ()),
                _ => b.set_column_width(&ctx(), &cell, 2000.0).map(|_| ()),
            }
            .unwrap();
            // The same edit with the new style set after it.
            let then = EditingDoc::new(9102);
            seed_from_docx(&then, &source).unwrap();
            then.apply_update_v1(&b.encode_state_as_update_v1())
                .unwrap();
            let edited = looks(&then);
            patch(&then, "styleId", json!("Grid"));
            let mut restyled = looks(&then);
            if edit == "shade" {
                restyled[1][1][0] = json!("#FFFF00");
            }
            let from_a = a.encode_state_as_update_v1();
            a.apply_update_v1(&b.encode_state_as_update_v1()).unwrap();
            b.apply_update_v1(&from_a).unwrap();
            let table = serde_json::to_value(a.table_payload(&at).unwrap()).unwrap();
            let style = table["tblPr"]["styleId"].as_str().unwrap().to_owned();
            let expected = if style == "Grid" { restyled } else { edited };
            assert_eq!(looks(&a), expected, "{edit} {other} {style}");
            assert_eq!(
                serde_json::to_value(b.table_payload(&at).unwrap()).unwrap(),
                table
            );
            kept.insert(style);
        }
    }
    assert_eq!(kept.len(), 2);
}

#[test]
fn a_cell_without_fill_shows_no_fill_of_the_style() {
    let doc = open(Some(0x04a0));
    patch(&doc, "styleId", json!("Regional"));
    let background = |column: usize| shown(&doc)["rows"][0]["cells"][column]["background"].clone();
    assert_eq!(background(1), json!("#1F4E79"));
    let cell = TableRange::cell(CellLoc::new("body", 0, 0, 1));
    doc.set_cell_shading(&ctx(), &cell, None).unwrap();
    assert_eq!(
        [background(1), background(2)],
        [Value::Null, json!("#1F4E79")]
    );
}

#[test]
fn a_cell_of_an_opened_table_hides_the_fill_of_its_style() {
    let doc = open(Some(0x04a0));
    let background = |column: usize| shown(&doc)["rows"][0]["cells"][column]["background"].clone();
    for column in [0, 1] {
        let cell = TableRange::cell(CellLoc::new("body", 0, 0, column));
        doc.set_cell_shading(&ctx(), &cell, None).unwrap();
    }
    let hidden = [Value::Null, Value::Null, json!("#1F4E79")];
    assert_eq!([background(0), background(1), background(3)], hidden);
    patch(&doc, "look", json!({ "lastRow": true }));
    assert_eq!([background(0), background(1), background(3)], hidden);
}

#[test]
fn one_undo_takes_a_new_style_back() {
    let doc = open(Some(0x04a0));
    let original = shown(&doc);
    let mut undo = doc.undo_manager();
    patch(&doc, "styleId", json!("GridTable4-Accent1"));
    assert_ne!(shown(&doc), original);
    assert!(undo.undo());
    assert_eq!(shown(&doc), original);
    assert!(!undo.can_undo());
}

#[test]
fn styling_a_table_or_a_row_keeps_a_concurrent_insert_and_its_text() {
    let source = package("Regional", Some(0x04a0), true);
    let at = TableLocator::new("body", 0);
    for other in [9101, 9103] {
        for change in ["style", "clear", "look", "row"] {
            let a = EditingDoc::new(9102);
            seed_from_docx(&a, &source).unwrap();
            let b = EditingDoc::new(other);
            b.apply_update_v1(&a.encode_state_as_update_v1()).unwrap();
            let mut undo = a.undo_manager();
            match change {
                "style" => patch(&a, "styleId", json!("Grid")),
                "clear" => patch(&a, "styleId", Value::Null),
                "look" => patch(&a, "look", json!({"lastRow": true})),
                _ => {
                    let format = RowFormat {
                        cant_split: Some(true),
                        height: Some(RowHeight::Exact(500.0)),
                    };
                    a.set_row_formats(&ctx(), &at, &[(1, 1, format)]).unwrap();
                }
            }
            let inserted = b
                .insert_row(&ctx(), &CellLoc::new("body", 0, 0, 0), true)
                .unwrap();
            let story = &inserted.created_story_ids[0];
            b.insert_text(&ctx(), Position::new(story, 0), "NEW", FormatPolicy::Plain)
                .unwrap();
            let from_a = a.encode_state_as_update_v1();
            a.apply_update_v1(&b.encode_state_as_update_v1()).unwrap();
            b.apply_update_v1(&from_a).unwrap();
            let read =
                |doc: &EditingDoc| serde_json::to_value(doc.table_payload(&at).unwrap()).unwrap();
            let payload = read(&a);
            assert_eq!(read(&b), payload);
            assert_eq!(payload["rows"].as_array().unwrap().len(), 5);
            assert_eq!(payload["rows"][1]["cells"][0]["story"], story.as_str());
            assert_eq!(a.paragraphs(story).unwrap()[0].text, "NEW");
            match change {
                "style" => assert_eq!(payload["tblPr"]["styleId"], "Grid"),
                "clear" => assert!(payload["tblPr"].get("styleId").is_none()),
                "look" => assert_eq!(payload["tblPr"]["look"]["lastRow"], true),
                _ => {
                    let row = &payload["rows"][2]["trPr"];
                    assert_eq!(row["_originalFormatting"]["cantSplit"], true);
                    assert_eq!(row["height"], 500.0);
                    assert!(payload["rows"][1]["trPr"].get("height").is_none());
                }
            }
            assert!(undo.undo());
            let undone = read(&a);
            assert_eq!(undone["rows"][1]["cells"][0]["story"], story.as_str());
            assert_eq!(a.paragraphs(story).unwrap()[0].text, "NEW");
            assert_ne!(undone, payload);
            if change == "row" {
                assert!(undone["rows"][2]["trPr"].get("height").is_none());
                assert!(
                    undone["rows"][2]["trPr"]["_originalFormatting"]
                        .get("cantSplit")
                        .is_none()
                );
            }
            assert!(undo.redo());
            assert_eq!(read(&a), payload);
            assert_eq!(a.paragraphs(story).unwrap()[0].text, "NEW");
        }
    }
}

#[test]
fn inserting_between_format_and_undo_preserves_the_original_row_target() {
    let at = TableLocator::new("body", 0);
    for column in [false, true] {
        for synced in [false, true] {
            let a = open(Some(0x04a0));
            let b = EditingDoc::new(2);
            let send = |from: &EditingDoc, to: &EditingDoc| {
                to.apply_update_v1(&from.encode_state_as_update_v1())
                    .unwrap();
            };
            send(&a, &b);
            let mut undo = a.undo_manager();
            let format = RowFormat {
                cant_split: Some(true),
                height: Some(RowHeight::Exact(567.0)),
            };
            a.set_row_formats(&ctx(), &at, &[(1, 1, format)]).unwrap();
            if synced {
                send(&a, &b);
            }
            let cell = CellLoc::new("body", 0, 0, 0);
            let inserted = if column {
                b.insert_column(&ctx(), &cell, false)
            } else {
                b.insert_row(&ctx(), &cell, true)
            }
            .unwrap();
            let story = &inserted.created_story_ids[0];
            b.insert_text(&ctx(), Position::new(story, 0), "NEW", FormatPolicy::Plain)
                .unwrap();
            send(&b, &a);
            let check = |formatted: bool| {
                send(&a, &b);
                for doc in [&a, &b] {
                    let table = serde_json::to_value(doc.table_payload(&at).unwrap()).unwrap();
                    let rows = table["rows"].as_array().unwrap();
                    assert_eq!(rows.len(), if column { 4 } else { 5 });
                    assert_eq!(
                        rows[if column { 0 } else { 1 }]["cells"][0]["story"],
                        story.as_str()
                    );
                    assert_eq!(doc.paragraphs(story).unwrap()[0].text, "NEW");
                    let target = &rows[if column { 1 } else { 2 }]["trPr"];
                    if formatted {
                        assert_eq!(target["height"].as_f64(), Some(567.0));
                    } else {
                        assert!(target.get("height").is_none());
                    }
                    assert_eq!(
                        target["_originalFormatting"]["cantSplit"],
                        if formatted { json!(true) } else { Value::Null }
                    );
                }
            };
            check(true);
            assert!(undo.undo());
            check(false);
            assert!(undo.redo());
            check(true);
        }
    }
}
