//! A formula the source marks as spilling by itself keeps its mark on save, and an
//! error without a value in the model stays an error.

use betteroffice_xlsx::{
    CalculationOptions, CellRange, CellRef, CellValue, Op, SheetId, StylePatch, Workbook,
};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SHEET: SheetId = SheetId(0);

/// The first cell entry is a dynamic array, the second one is not.
fn metadata(dynamic: &str) -> String {
    format!(
        r#"<metadata xmlns="{MAIN}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="2"><metadataType name="OTHER" cellMeta="1"/><metadataType name="XLDAPR" cellMeta="1"/></metadataTypes><futureMetadata name="OTHER" count="1"><bk/></futureMetadata><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}}"><xda:dynamicArrayProperties fDynamic="{dynamic}" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="2"><bk><rc t="2" v="0"/></bk><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>"#
    )
}

fn package(cells: &str, metadata: Option<String>) -> Vec<u8> {
    package_of(&[cells], metadata)
}

/// One sheet for each entry of `sheets`, all with the same first row.
fn package_of(sheets: &[&str], metadata: Option<String>) -> Vec<u8> {
    let mut entries = String::new();
    let mut related = String::new();
    let mut parts = Vec::new();
    for (sheet, cells) in (1..).zip(sheets) {
        entries.push_str(&format!(
            r#"<sheet name="Data{sheet}" sheetId="{sheet}" r:id="rId{sheet}"/>"#
        ));
        related.push_str(&format!(
            r#"<Relationship Id="rId{sheet}" Type="{RELS}/worksheet" Target="worksheets/sheet{sheet}.xml"/>"#
        ));
        let xml = format!(
            r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="D1"><v>1</v></c><c r="H1"><v>3</v></c></row>{cells}</sheetData></worksheet>"#
        );
        parts.push((format!("xl/worksheets/sheet{sheet}.xml"), xml.into_bytes()));
    }
    if let Some(metadata) = metadata {
        related.push_str(&format!(
            r#"<Relationship Id="rIdMetadata" Type="{RELS}/sheetMetadata" Target="metadata.xml"/>"#
        ));
        parts.push(("xl/metadata.xml".into(), metadata.into_bytes()));
    }
    let workbook = format!(
        r#"<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets>{entries}</sheets></workbook>"#
    );
    parts.push(("xl/workbook.xml".into(), workbook.into_bytes()));
    let relationships = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{related}</Relationships>"#
    );
    parts.push((
        "xl/_rels/workbook.xml.rels".into(),
        relationships.into_bytes(),
    ));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn spill(mark: &str, formula: &str) -> String {
    format!(
        r#"<row r="3"><c r="A3"{mark}><f t="array" ref="A3:A5">{formula}</f><v>1</v></c></row><row r="4"><c r="A4"><v>2</v></c></row><row r="5"><c r="A5"><v>3</v></c></row>"#
    )
}

fn at(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn cell(saved: &[u8], address: &str) -> String {
    cell_of(saved, 1, address)
}

fn cell_of(saved: &[u8], sheet: usize, address: &str) -> String {
    let part = format!("xl/worksheets/sheet{sheet}.xml");
    let parts = ooxml_opc::unzip_parts(saved).unwrap();
    let (_, xml) = parts.iter().find(|(path, _)| *path == part).unwrap();
    let xml = std::str::from_utf8(xml).unwrap();
    let start = xml.find(&format!(r#"<c r="{address}""#)).unwrap();
    let end = start + xml[start..].find("</c>").unwrap() + "</c>".len();
    xml[start..end].to_owned()
}

enum Edit {
    Type(&'static str, &'static str),
    Apply(Op),
}

fn typed(address: &'static str, input: &'static str) -> Edit {
    Edit::Type(address, input)
}

fn bold(address: &str) -> Edit {
    Edit::Apply(Op::PatchRangeStyle {
        sheet: SHEET,
        range: CellRange::parse_a1(address).unwrap(),
        patch: StylePatch {
            bold: Some(true),
            ..StylePatch::default()
        },
    })
}

fn row_on_top() -> Edit {
    Edit::Apply(Op::InsertRows {
        sheet: SHEET,
        at: 0,
        count: 1,
    })
}

fn change(workbook: &mut Workbook, edit: Edit) {
    let options = CalculationOptions::default();
    match edit {
        Edit::Type(address, input) => {
            workbook
                .edit_cell(SHEET, at(address), input, options)
                .unwrap();
        }
        Edit::Apply(op) => {
            workbook.apply_ops(vec![op], options).unwrap();
        }
    }
}

fn saved(source: &[u8], edit: Edit) -> Vec<u8> {
    let mut workbook = Workbook::open(source).unwrap();
    change(&mut workbook, edit);
    workbook.save().unwrap()
}

#[test]
fn a_changed_result_keeps_the_mark_of_a_formula_that_spills() {
    let kinds = r#"IF(D1=7,{"a";"b";"c"},{1;2;3})"#;
    for (formula, edit, expected) in [
        ("{1;2;3}*D1", typed("D1", "7"), ["", "A3:A5", "7"]),
        (kinds, typed("D1", "7"), [r#" t="str""#, "A3:A5", "a"]),
        (
            "{1;2;3}/D1",
            typed("D1", "0"),
            [r#" t="e""#, "A3:A5", "#DIV/0!"],
        ),
        ("_xlfn.SEQUENCE(H1)", typed("H1", "5"), ["", "A3:A7", "1"]),
        ("_xlfn.SEQUENCE(H1)", typed("H1", "2"), ["", "A3:A4", "1"]),
    ] {
        let source = package(&spill(r#" cm="1""#, formula), Some(metadata("1")));
        let [kind, range, value] = expected;
        let formula = formula.replace('"', "&quot;");
        assert_eq!(
            cell(&saved(&source, edit), "A3"),
            format!(
                r#"<c r="A3"{kind} cm="1"><f t="array" ref="{range}">{formula}</f><v>{value}</v></c>"#
            )
        );
    }
}

#[test]
fn a_moved_reference_and_a_new_style_keep_the_mark() {
    let source = package(&spill(r#" cm="1""#, "{1;2;3}*D1"), Some(metadata("1")));
    assert_eq!(
        cell(&saved(&source, row_on_top()), "A4"),
        r#"<c r="A4" cm="1"><f t="array" ref="A4:A6">{1;2;3}*D2</f><v>1</v></c>"#
    );
    let styled = cell(&saved(&source, bold("A3")), "A3");
    assert!(styled.contains(r#" cm="1""#), "{styled}");
    assert!(
        styled.ends_with(r#"><f t="array" ref="A3:A5">{1;2;3}*D1</f><v>1</v></c>"#),
        "{styled}"
    );
}

#[test]
fn a_result_after_an_error_loses_only_the_mark_of_the_error() {
    let source = package(
        r#"<row r="3"><c r="A3" t="e" cm="1" vm="1"><f t="array" aca="1" ref="A3" ca="1">{1;2;3}*D1</f><v>#VALUE!</v></c></row>"#,
        Some(metadata("1")),
    );
    let saved = saved(&source, typed("D1", "7"));
    assert_eq!(
        cell(&saved, "A3"),
        r#"<c r="A3" cm="1"><f t="array" ref="A3:A5">{1;2;3}*D1</f><v>7</v></c>"#
    );
    assert_eq!(cell(&saved, "A5"), r#"<c r="A5"><v>21</v></c>"#);
}

#[test]
fn a_kept_mark_outlives_the_next_save() {
    let source = package(
        &spill(r#" cm="1""#, "_xlfn.SEQUENCE(H1)"),
        Some(metadata("1")),
    );
    let first = saved(&source, typed("H1", "5"));
    let mut workbook = Workbook::open(&first).unwrap();
    change(&mut workbook, typed("H1", "4"));
    let second = workbook.save().unwrap();
    assert_eq!(
        cell(&second, "A3"),
        r#"<c r="A3" cm="1"><f t="array" ref="A3:A6">_xlfn.SEQUENCE(H1)</f><v>1</v></c>"#
    );
    let reopened = Workbook::open(&second).unwrap();
    assert_eq!(
        reopened.model().sheets[0].array_formula(at("A3")),
        Some(CellRange::parse_a1("A3:A6").unwrap())
    );
    assert_eq!(reopened.model().sheets[0].cell(at("A7")), None);
}

#[test]
fn sheets_that_share_a_mark_all_keep_it() {
    let cells = spill(r#" cm="1""#, "{1;2;3}*Data1!$D$1");
    let source = package_of(&[&cells, &cells], Some(metadata("1")));
    let saved = saved(&source, typed("D1", "7"));
    for sheet in [1, 2] {
        assert_eq!(
            cell_of(&saved, sheet, "A3"),
            r#"<c r="A3" cm="1"><f t="array" ref="A3:A5">{1;2;3}*Data1!$D$1</f><v>7</v></c>"#
        );
    }
}

#[test]
fn a_removed_sheet_leaves_the_marks_of_the_others() {
    let cells = spill(r#" cm="1""#, "{1;2;3}*D1");
    let source = package_of(&[&cells, &cells], Some(metadata("1")));
    let mut workbook = Workbook::open(&source).unwrap();
    change(&mut workbook, Edit::Apply(Op::RemoveSheet { index: 0 }));
    change(&mut workbook, typed("D1", "7"));
    let first = workbook.save().unwrap();
    let expected = |value| {
        format!(r#"<c r="A3" cm="1"><f t="array" ref="A3:A5">{{1;2;3}}*D1</f><v>{value}</v></c>"#)
    };
    assert_eq!(cell_of(&first, 2, "A3"), expected(7));
    assert_eq!(
        cell_of(&saved(&first, typed("D1", "9")), 2, "A3"),
        expected(9)
    );
}

#[test]
fn a_mark_that_names_no_dynamic_array_is_dropped_as_before() {
    let formula = "{1;2;3}*D1";
    for (mark, metadata) in [
        ("", Some(metadata("1"))),
        (r#" cm="1""#, None),
        (r#" cm="1""#, Some(metadata("0"))),
        (r#" cm="1""#, Some("<metadata".into())),
        (r#" cm="2""#, Some(metadata("1"))),
        (r#" cm="3""#, Some(metadata("1"))),
    ] {
        let source = package(&spill(mark, formula), metadata);
        assert_eq!(
            cell(&saved(&source, typed("D1", "7")), "A3"),
            format!(r#"<c r="A3"><f t="array" ref="A3:A5">{formula}</f><v>7</v></c>"#),
            "{mark}"
        );
    }
}

#[test]
fn a_formula_typed_over_a_spilling_one_takes_its_mark() {
    for (formula, input, expected) in [
        (
            "_xlfn.SEQUENCE(3)",
            "=SEQUENCE(5)",
            r#"<f t="array" ref="A3:A7">_xlfn.SEQUENCE(5)</f><v>1</v></c>"#,
        ),
        (
            "_xlfn.SEQUENCE(3)",
            "=D1+1",
            r#"<f t="array" ref="A3:A5">D1+1</f><v>2</v></c>"#,
        ),
    ] {
        for mark in [r#" cm="1""#, ""] {
            let source = package(&spill(mark, formula), Some(metadata("1")));
            assert_eq!(
                cell(&saved(&source, typed("A3", input)), "A3"),
                format!(r#"<c r="A3"{mark}>{expected}"#)
            );
        }
    }
}

#[test]
fn a_value_typed_over_a_spilling_formula_has_no_mark() {
    let source = package(&spill(r#" cm="1""#, "{1;2;3}*D1"), Some(metadata("1")));
    assert_eq!(
        cell(&saved(&source, typed("A3", "8")), "A3"),
        r#"<c r="A3"><v>8</v></c>"#
    );
}

#[test]
fn an_error_without_a_value_in_the_model_stays_an_error() {
    for error in [
        "#GETTING_DATA",
        "#FIELD!",
        "#BLOCKED!",
        "#CONNECT!",
        "#BUSY!",
    ] {
        let formula = "_xlfn.STOCKHISTORY(D1, 45000)";
        let source = package(
            &format!(
                r#"<row r="2"><c r="B2" t="e"><f>{formula}</f><v>{error}</v></c><c r="C2" t="e"><v>{error}</v></c></row>"#
            ),
            None,
        );
        assert_eq!(
            cell(&saved(&source, row_on_top()), "B3"),
            format!(r#"<c r="B3" t="e"><f>_xlfn.STOCKHISTORY(D2,45000)</f><v>{error}</v></c>"#)
        );
        for address in ["B2", "C2"] {
            let saved = saved(&source, bold(address));
            let cell = cell(&saved, address);
            assert!(cell.contains(r#" t="e""#), "{cell}");
            assert!(cell.ends_with(&format!("<v>{error}</v></c>")), "{cell}");
            let reopened = Workbook::open(&saved).unwrap();
            let value = CellValue::Text {
                value: error.to_owned(),
            };
            assert_eq!(
                reopened.model().sheets[0]
                    .cell(at(address))
                    .map(|cell| &cell.value),
                Some(&value)
            );
        }
        let replaced = cell(&saved(&source, typed("C2", "text")), "C2");
        assert!(!replaced.contains(r#" t="e""#), "{replaced}");
    }
}

#[test]
fn a_formula_that_gives_the_word_of_an_error_is_saved_as_text() {
    let source = package(
        r#"<row r="2"><c r="B2" t="e"><f>_xlfn.STOCKHISTORY(D1)</f><v>#FIELD!</v></c></row>"#,
        None,
    );
    assert_eq!(
        cell(&saved(&source, typed("B2", r##"="#FIELD!""##)), "B2"),
        r#"<c r="B2" t="str"><f>&quot;#FIELD!&quot;</f><v>#FIELD!</v></c>"#
    );
}
