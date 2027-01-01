use std::cell::Cell;

use xlsx_model::addr::{MAX_COLS, col_to_letters};

use super::{SourceSheetData, scan_sheet_data, scan_sheet_data_with};
use crate::{MAX_DEPTH, ParseError};

thread_local! {
    pub(super) static ORDINARY_ROWS: Cell<usize> = const { Cell::new(0) };
}

fn compare(data: &str) -> Result<Option<SourceSheetData>, ParseError> {
    compare_bytes(data.as_bytes())
}

fn compare_bytes(data: &[u8]) -> Result<Option<SourceSheetData>, ParseError> {
    ORDINARY_ROWS.set(0);
    let result = scan_sheet_data(data);
    assert_eq!(
        result,
        scan_sheet_data_with::<false>(data),
        "{}",
        String::from_utf8_lossy(data)
    );
    result
}

fn sheet(rows: &str) -> SourceSheetData {
    let data = format!(r#"<sheetData custom="1">{rows}</sheetData >"#);
    compare(&data).unwrap().unwrap()
}

#[test]
fn ordinary_rows_use_the_scanner_and_keep_every_tag() {
    let grid = sheet(concat!(
        r#"<row r=" 1 "  /><row r="2"></row><row r="3" note="l'été >"   >"#,
        r#"<c r="$A$3" /><c r="B3"></c><c t="s" r="C3"><v>&#49;</v></c>"#,
        r#"<c r="D3" t="inlineStr" ><is ><t xml:space="preserve" > été &amp; 表 </t></is></c>"#,
        r#"<c r="E3"><f >C3&lt;2</f><v  >1</v></c><c r="F3"><f  /></c>"#,
        r#"<c r="G3"><f t="shared" ref="G3:G4" si="7" >'表'!A1</f></c></row>"#,
        r#"<row r="4"><c r="G4"><f si="7" t="shared"  /></c>"#,
        r#"<c r="H4"><f t="array" ref="H4:H5">G4</f></c>"#,
        r#"<c r="I4"><f t="dataTable" r1="A1" r2="B2" /></c>"#,
        r#"<c r="J4"><f ref="bad"/></c><c r="K4"><f t="shared" si="bad"/></c>"#,
        r#"<c r="L4"><f></f></c><c r="M4"><f/></c></row>"#,
        r#"<row x:r="5" r="6"><c x:r="A5" r="B5" x:t="s" t="str"/></row>"#,
    ));
    assert_eq!(ORDINARY_ROWS.get(), 5);
    assert_eq!(grid.rows.len(), 5);
}

#[test]
fn invalid_positions_stop_before_later_errors() {
    for row in [
        "<row/>",
        "<row><c/></row>",
        r#"<row r="bad"/>"#,
        r#"<row r="0"/>"#,
        r#"<row r="1048577"/>"#,
        r#"<row r="2"/>"#,
        r#"<row r="1"></row>"#,
        r#"<row r="3"><c/></row>"#,
        r#"<row r="3"><c r="XFE3"/></row>"#,
        r#"<row r="3"><c r="A4"/></row>"#,
        r#"<row r="3"><c r="B3"/><c r="A3"/></row>"#,
        r#"<row r="3"><c r="A3"/><c r="$A$3"/></row>"#,
        r#"<row r="3"><c r="bad"/><c t="&missing;"/></row>"#,
        "<row r=\"3\"><c r=\"A\t3\"/></row>",
    ] {
        let data = format!(r#"<sheetData><row r="2"/>{row}<row r="&missing;"/>"#);
        assert_eq!(compare(&data), Ok(None), "{row}");
    }
}

#[test]
fn a_full_row_cannot_hide_a_repeated_address() {
    let mut cells = String::new();
    for col in 0..MAX_COLS {
        cells += &format!(r#"<c r="{}1"/>"#, col_to_letters(col));
    }
    let grid = sheet(&format!(r#"<row r="1">{cells}</row>"#));
    assert_eq!(grid.rows[0].cells.len(), MAX_COLS as usize);
    assert_eq!(ORDINARY_ROWS.get(), 1);
    let data = format!(r#"<sheetData><row r="1">{cells}<c r="A1"/></row></sheetData>"#);
    assert_eq!(compare(&data), Ok(None));
}

#[test]
fn mixed_rows_keep_gaps_and_resume_after_a_refusal() {
    for middle in [
        r#"<row r="2"><c r="A2"/><!--late--></row>"#,
        r#"<row r='2'/>"#,
        r#"<x:row r="2"><x:c r="A2"><x:f>2</x:f></x:c></x:row>"#,
        r#"<row r="2"><c r="A&#50;"><f ca="&#49;">2</f></c></row>"#,
        r#"<row r="2"><c r="A2"><is><r><t>rich</t></r></is></c></row>"#,
        r#"<row r="2"><c r="A2"><v><![CDATA[1]]></v></c></row>"#,
        "\n<!--gap--><row r=\"2\"/>",
    ] {
        sheet(&format!(
            r#"<row r="1"/>{middle}<row r="3"><c r="A3"/></row><row r="4"/>  "#
        ));
        assert_eq!(ORDINARY_ROWS.get(), 3, "{middle}");
    }
    sheet(r#"<row r='1'/><row r="2"/><row r="3"/>"#);
    assert_eq!(ORDINARY_ROWS.get(), 1);
}

#[test]
fn alternate_rows_and_cells_stay_with_the_xml_reader() {
    let wrap = |body: &str| {
        format!(
            r#"<mc:AlternateContent><mc:Choice Requires="x">{body}</mc:Choice><mc:Fallback>{body}</mc:Fallback></mc:AlternateContent>"#
        )
    };
    let first = wrap(r#"<row r="1"><c r="A1"/></row>"#);
    let middle = wrap(r#"<row r="4"/><row r="5"/>"#);
    let cells = wrap(r#"<c r="B7"/><c r="D7"/>"#);
    let last = wrap(r#"<row r="9"/>"#);
    let grid = sheet(&format!(
        r#"{first}<row r="2"/><row r="3"/>{middle}<row r="6"/><row r="7"><c r="A7"/>{cells}<c r="E7"/></row><row r="8"/>{last}"#
    ));
    assert_eq!(grid.alternates.len(), 3);
    assert_eq!(grid.rows[3].alternates.len(), 1);
    assert_eq!(ORDINARY_ROWS.get(), 3);
    for body in [
        "<mc:AlternateContent/>",
        "<mc:AlternateContent></mc:AlternateContent>",
    ] {
        let data = format!(r#"<sheetData><row r="1"/>{body}<row r="2"/></sheetData>"#);
        assert_eq!(compare(&data), Ok(None));
    }
}

#[test]
fn malformed_rows_and_truncated_sheets_keep_the_first_error() {
    for tail in [
        "",
        r#"<row r="2"><c r="A2"><f>1</f></c></row>"#,
        r#"<row r="2"><c r="A2"><f>1</f></c>"#,
        r#"<row r="2"><c r="A2"><v>1</v></row>"#,
        r#"<row r="2"><c r="A2"><v>1&</v></c></row></sheetData>"#,
        r#"<row r="2"><c r="A2" t="&missing;"/></row><row/>"#,
        r#"<row r="2"><c r="A2"><f ca="1" ca="0"/></c><c/></row>"#,
        r#"<row r="&missing;"/><row/>"#,
    ] {
        let data = format!(r#"<sheetData><row r="1"/>{tail}"#);
        assert!(compare(&data).is_err(), "{tail}");
    }
    let deep = "<a>".repeat(MAX_DEPTH);
    let data = format!(r#"<sheetData><row r="1"/><row r="2">{deep}"#);
    assert_eq!(compare(&data), Err(ParseError::DepthExceeded));
}

#[test]
fn declarations_and_empty_sheet_data_keep_reader_positions() {
    for encoding in ["UTF-8", "ISO-2022-JP", "utf-16le"] {
        let decl = format!(r#"<?xml version="1.0" encoding="{encoding}"?>"#);
        let rows = r#"<row r="2"><c r="A2" t="str"><v>Größe</v></c></row><row r="3"/>"#;
        for data in [
            format!("\u{feff}{decl}<sheetData>{rows}</sheetData>"),
            format!(r#"<sheetData><row r="1">{decl}</row>{rows}</sheetData>"#),
        ] {
            let _ = compare(&data);
        }
    }
    compare(r#"<sheetData /><row r="1"/>"#).unwrap().unwrap();
    assert_eq!(ORDINARY_ROWS.get(), 0);
}

#[test]
fn a_row_that_is_not_utf_8_stays_with_the_xml_reader() {
    let row = |index: u32, value: &[u8]| {
        let mut row = format!(r#"<row r="{index}"><c r="A{index}"><v>"#).into_bytes();
        row.extend_from_slice(value);
        row.extend_from_slice(b"</v></c></row>");
        row
    };
    let rows = [row(1, b"1"), row(2, b"\xff"), row(3, b"3"), row(4, b"4")].concat();
    let data = [&b"<sheetData>"[..], &rows, b"</sheetData>"].concat();
    assert_eq!(compare_bytes(&data).unwrap().unwrap().rows.len(), 4);
    assert_eq!(ORDINARY_ROWS.get(), 3);
}

#[test]
fn random_sheets_match_the_xml_reader() {
    const TEXT: &[&str] = &[
        "",
        "plain",
        "Größe",
        "日本語",
        "'",
        "\"",
        ">",
        "]]>",
        "&amp;",
        "&lt;b&gt;",
        "&#65;",
        "&#x1F600;",
        " ",
        "\n",
        "\t",
        "\u{a0}",
        "_x000D_",
    ];
    const SPACE: &[&str] = &["", "", " ", "  "];
    let mut seed = 0x2026_1231u32;
    let mut pick = |choices: &[&'static str]| {
        seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
        choices[(seed >> 16) as usize % choices.len()]
    };
    let mut ordinary = 0;
    for _ in 0..200 {
        let mut rows = String::new();
        for row in 1..=12 {
            let attrs = pick(&["", r#" ht="20.5""#, r#" hidden="1""#, r#" s="1""#]);
            rows += &format!(r#"<row r="{row}"{attrs}{}>"#, pick(SPACE));
            for col in ["A", "B", "C", "D"] {
                let text = [pick(TEXT), pick(TEXT), pick(TEXT)].concat();
                let style = pick(&["", r#" s="1""#, r#" x:s="1""#]);
                let space = pick(SPACE);
                let formula = pick(&[
                    "",
                    r#" ca="1""#,
                    r#" t="array" ref="A1:B2""#,
                    r#" t="shared" si="4""#,
                    r#" r1="A1""#,
                ]);
                let body = match pick(&["inline", "text", "number", "shared", "empty", "bare"]) {
                    "inline" => {
                        let keep = pick(&["", r#" xml:space="preserve""#]);
                        format!(r#" t="inlineStr"{space}><is><t{keep}>{text}</t></is></c>"#)
                    }
                    "text" => format!(
                        r#" t="str"{space}><f{formula}{space}>A1&amp;"{text}"</f><v>{text}</v></c>"#
                    ),
                    "number" => format!("{space}><f{formula}{space}/><v>&#49;{row}</v></c>"),
                    "shared" => format!(r#" t="s"{space}><v>1</v></c>"#),
                    "empty" => format!("{space}><v{space}/></c>"),
                    _ => format!("{space}/>"),
                };
                rows += &format!(r#"<c r="{col}{row}"{style}{body}"#);
            }
            rows += pick(&["</row>", "</row>", "<!--late--></row>", "</row>\n"]);
        }
        sheet(&rows);
        ordinary += ORDINARY_ROWS.get();
    }
    assert!(ordinary > 600, "{ordinary} of 2400 rows");
}
