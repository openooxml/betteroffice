use std::collections::BTreeSet;

use xlsx_model::{CellRef, CellValue};
use xlsx_parse::{ParsedWorkbook, parse_workbook, parse_workbook_with_package};

fn parts(rows: &str) -> Vec<(String, Vec<u8>)> {
    worksheet(&format!(r#"<sheetData custom="1">{rows}</sheetData>"#))
}

fn worksheet(body: &str) -> Vec<(String, Vec<u8>)> {
    let workbook = r#"<workbook><sheets><sheet name="Data" sheetId="1"/></sheets></workbook>"#;
    let sheet = format!(
        concat!(
            "\u{feff}",
            r#"<worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
            r#"<cols><col min="2" max="2" style="3"/></cols>"#,
            r#"{}<autoFilter ref="A1:C9"/>"#,
            r#"<conditionalFormatting sqref="B1:B9"><cfRule type="expression" priority="1">"#,
            "<formula>A1</formula></cfRule></conditionalFormatting></worksheet>"
        ),
        body
    );
    vec![
        ("xl/workbook.xml".into(), workbook.as_bytes().to_vec()),
        ("xl/worksheets/sheet1.xml".into(), sheet.into_bytes()),
        (
            "xl/sharedStrings.xml".into(),
            b"<sst><si><t>hello</t></si><si><t>world</t></si></sst>".to_vec(),
        ),
    ]
}

fn commented(rows: &str) -> String {
    let mut out = String::new();
    for tag in rows.split_inclusive('>') {
        if tag.starts_with("<row") {
            if let Some(start) = tag.strip_suffix("/>") {
                out.push_str(start);
                out.push_str("><!--slow--></row>");
            } else {
                out.push_str(tag);
                out.push_str("<!--slow-->");
            }
        } else if tag == "<x:row>" {
            out.push_str("<x:row><!--slow-->");
        } else {
            out.push_str(tag);
        }
    }
    out
}

fn compare(rows: &str) -> ParsedWorkbook {
    let parsed = parse_workbook_with_package(&parts(rows)).unwrap();
    let slow = parse_workbook_with_package(&parts(&commented(rows))).unwrap();
    assert_eq!(parsed.workbook, slow.workbook, "{rows}");
    assert_eq!(parsed.legacy_dimensions, slow.legacy_dimensions, "{rows}");
    assert_eq!(
        parsed.package.source_shared_string_cells(0),
        slow.package.source_shared_string_cells(0),
        "{rows}"
    );
    assert_eq!(
        parsed.package.source_cell_facts(0),
        slow.package.source_cell_facts(0),
        "{rows}"
    );
    let sheet = &parsed.workbook.sheets[0];
    assert!(sheet.auto_filter.is_some());
    assert_eq!(sheet.conditional_formats.len(), 1);
    parsed
}

#[test]
fn values_formulas_and_implicit_positions() {
    for cell in [
        r#"<c r="A1"><v> -2.5e+4 </v></c>"#,
        r#"<c t="s" s="1" r="B1"><v>1</v></c>"#,
        r#"<c t="s"><v>999</v></c>"#,
        r#"<c t="b"><v>1</v></c><c t="b"><v>0</v></c>"#,
        r#"<c t="e"><v>#DIV/0!</v></c><c t="e"><v>other</v></c>"#,
        r#"<c t="d"><v>2024-01-03</v></c>"#,
        r#"<c t="str"><f>IF(A1>0,"yes","no")</f><v>yes</v></c>"#,
        r#"<c><f>1+2</f><v>3</v></c><c><f>SUM(A1:C1)</f></c>"#,
        r#"<c><f></f><v></v></c><c t="str"></c><c s="4"/>"#,
        r#"<c/><c></c><c r="E1"/><c><v>6</v></c>"#,
        r#"<c t="n" r="$C$1" s="bad"><v>42</v></c>"#,
    ] {
        compare(&format!("<row>{cell}</row><row><c><v>9</v></c></row>"));
    }
}

#[test]
fn spaces_empty_tags_and_extra_attributes() {
    for row in [
        r#"<row r="1" />"#,
        r#"<row r="1"   ><c r="A1" s="2" /></row>"#,
        "<row ><c  ><v   >12</v></c></row>",
        "<row><c><v/></c></row>",
        "<row><c><v /></c></row>",
        "<row><c><v></v></c></row>",
        "<row><c><f/></c></row>",
        "<row><c><f /></c></row>",
        r#"<row><c cm="1" r="C1" vm="2" s="3" ph="1" t="s"><v>1</v></c></row>"#,
        r#"<row><c x:r="C1" r="D1" x:t="str" t="s"><v>1</v></c></row>"#,
        r#"<row note="l'été"><c extra="表'"><v>1</v></c></row>"#,
    ] {
        compare(&format!("{row}<row><c><v>2</v></c></row>"));
    }
    let parsed = compare("<row><c><f/></c><c><f /><v /></c><c><f>1</f><v></v></c></row>");
    let facts = parsed.package.source_cell_facts(0).unwrap();
    assert_eq!(facts.uncached_formulas, BTreeSet::from([(0, 0)]));
    assert_eq!(
        facts.blank_results,
        BTreeSet::from([(0, 0), (0, 1), (0, 2)])
    );
}

#[test]
fn inline_strings_and_escaped_text() {
    for cell in [
        r#"<c t="inlineStr"><is><t>text</t></is></c>"#,
        r#"<c t="inlineStr"><is><t xml:space="preserve">  text  </t></is></c>"#,
        r#"<c t="inlineStr"><is><t/></is></c>"#,
        r#"<c t="inlineStr"><is><t></t></is></c>"#,
        r#"<c t="inlineStr"><is ><t xml:space="preserve" /></is></c>"#,
        r#"<c t="inlineStr"><is><t>_x005F_x0041_ &amp; _X0042_</t></is></c>"#,
        r#"<c><is><t>no type</t></is></c>"#,
        r#"<c t="str"><v>café</v></c>"#,
        r#"<c t="str"><v>O'Brien</v></c>"#,
        r#"<c t="str"><v>&apos;&amp;&quot;&lt;&gt;&#x1F600;&#13;&amp;lt;</v></c>"#,
        r#"<c t="s"><v>&#x31;</v></c>"#,
        "<c><v>&#45;1&#46;5</v></c>",
        "<c><f>'表'!A1&lt;2</f><v>1</v></c>",
        "<c><f>_x0041_&amp;&quot;é&quot;</f></c>",
    ] {
        compare(&format!("<row>{cell}</row>"));
    }
    let rows = r#"<row><c t="inlineStr"><is><t>_x00&#52;1_&amp;表</t></is></c></row>"#;
    let parsed = compare(rows);
    let cell = parsed.workbook.sheets[0].cell(CellRef::new(0, 0)).unwrap();
    assert_eq!(
        cell.value,
        CellValue::Text {
            value: "A&表".into()
        }
    );
    let facts = parsed.package.source_cell_facts(0).unwrap();
    assert!(facts.rich_inline.is_empty());
}

#[test]
fn a_second_inline_string_replaces_the_first() {
    let parsed = compare(concat!(
        r#"<row><c t="inlineStr"><is><r><t>first</t></r></is>"#,
        "<is><t>last</t></is></c></row>"
    ));
    let cell = parsed.workbook.sheets[0].cell(CellRef::new(0, 0)).unwrap();
    assert_eq!(
        cell.value,
        CellValue::Text {
            value: "last".into()
        }
    );
    let facts = parsed.package.source_cell_facts(0).unwrap();
    assert!(facts.rich_inline.is_empty());
}

#[test]
fn formula_attributes_and_shared_members() {
    for cell in [
        r#"<c><f ca="1">1+2</f><v>3</v></c>"#,
        r#"<c><f t="array" ref="A1:A3">A2</f></c>"#,
        r#"<c><f t="array" ref="bad">1</f></c>"#,
        r#"<c><f t="dataTable" ref="A1:C3" /></c>"#,
        r#"<c><f t="shared" si="4" ref="A1:A1">1</f></c>"#,
    ] {
        compare(&format!("<row>{cell}</row>"));
    }
    let parsed = compare(concat!(
        r#"<row r="2"><c r="B2"><f t="shared" ref="B2:B9" si="0">B1+1</f></c></row>"#,
        r#"<row r="3"><c r="B3"><f t="shared" si="0"/></c></row>"#
    ));
    let member = parsed.workbook.sheets[0].cell(CellRef::new(2, 1)).unwrap();
    assert_eq!(member.formula.as_deref(), Some("B2+1"));
}

#[test]
fn mixed_ordinary_cells_in_one_row() {
    compare(concat!(
        r#"<row r="1" note="l'été"   ><c r="A1" s="2" />"#,
        r#"<c r="B1" cm="1"><f t="shared" ref="B1:C1" si="0" >A1&lt;2</f><v /></c>"#,
        r#"<c vm="1"><f si="0" t="shared" /><v>&#49;</v></c>"#,
        r#"<c ph="0" t="inlineStr" ><is ><t xml:space="preserve" > l'été &amp; 表 </t></is></c>"#,
        r#"<c t="inlineStr"><is><t/></is></c><c><f /><v/></c>"#,
        r#"<c><f t="array" ref="G1:G3" ca="1">'表'!A1</f><v>3</v></c></row>"#
    ));
}

#[test]
fn row_attributes_empty_rows_and_out_of_order_rows() {
    let parsed = compare(concat!(
        r#"<row r="7" customFormat="true" s="2" ht="630" hidden="1"><c/></row>"#,
        r#"<row/><row r="2" ht="17.5"/><row></row>"#,
        r#"<row x:r="4" spans="1:4" hidden="on"><c/><c s="5"/></row>"#,
        r#"<row customFormat="1" s="bad" ht="bad"><c><v>10</v></c></row>"#,
        r#"<row r="2"><c r="D2"/><c><v>8</v></c></row>"#
    ));
    assert_eq!(parsed.legacy_dimensions[0].row_heights[&6], 409.5);
    assert_eq!(parsed.workbook.sheets[0].row_heights[&6], 0.0);
    assert_eq!(parsed.workbook.sheets[0].row_styles[&6], 2);
}

#[test]
fn ordinary_rows_on_both_sides_of_a_fallback() {
    for row in [
        r#"<row><c r="A&#50;"><v>2</v></c></row>"#,
        r#"<row><c><f ca="&#49;">2</f></c></row>"#,
        "<row><c t=\"str\"><v>a\r\nb</v></c></row>",
        "<row r='2'><c t='b'><v>1</v></c></row>",
        "<x:row><x:c><x:v>2</x:v></x:c></x:row>",
        "<row><c><v><![CDATA[2]]></v></c></row>",
        "<row><c><v>2</v></c><!--late--></row>",
        r#"<row><c t="inlineStr"><is><r><t>rich</t></r></is></c></row>"#,
        r#"<row><c t="inlineStr"><is><t>text</t><rPh><t>p</t></rPh></is></c></row>"#,
        r#"<row><c><f t="normal" ca="0" ca="1">2</f></c></row>"#,
        "<row><c><v>2</v><v>3</v></c></row>",
        "<row><c><v>2</v><f>1+1</f></c></row>",
    ] {
        compare(&format!(
            "<row><c><v>1</v></c></row>{row}<row><c><v>3</v></c></row><row/>"
        ));
    }
}

#[test]
fn expanded_empty_sheet_data_does_not_consume_a_sibling_row() {
    let empty = worksheet(r#"<sheetData/><row r="7" ht="30"/>"#);
    let explicit = worksheet(r#"<sheetData></sheetData><row r="7" ht="30"/>"#);
    let parsed = parse_workbook(&empty).unwrap();
    assert_eq!(parsed, parse_workbook(&explicit).unwrap());
    assert!(parsed.sheets[0].row_heights.is_empty());
}

#[test]
fn wrapped_rows_keep_their_alternate_formula_flag() {
    let rows = concat!(
        "<row/>",
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">"#,
        r#"<mc:Fallback><row r="2"><c r="A2"><f>2+2</f><v>4</v></c></row></mc:Fallback>"#,
        "</mc:AlternateContent><row><c><v>3</v></c></row>"
    );
    let parsed = parse_workbook_with_package(&parts(rows)).unwrap();
    let slow = parse_workbook(&parts(&commented(rows))).unwrap();
    assert_eq!(parsed.workbook, slow);
    let facts = parsed.package.source_cell_facts(0).unwrap();
    assert!(facts.alternate_formulas);
}

#[test]
fn plain_formula_replaces_a_shared_formula_member() {
    compare(concat!(
        r#"<row><c r="A1"><f t="shared" si="3"/></c></row>"#,
        r#"<row><c r="A1"><f>4+5</f><v>9</v></c></row>"#
    ));
}

#[test]
fn the_first_error_matches_even_when_a_later_tag_is_bad() {
    for row in [
        r#"<row><c><v>not a number</v></c><c r="bad"/></row>"#,
        r#"<row><c r="XFE2"><v>bad</v></c></row>"#,
        r#"<row r="0"><c r="bad"/></row>"#,
        r#"<row r="bad"/>"#,
        r#"<row r="1048576"/><row/>"#,
        "<row><c r=\"A\t2\"/></row>",
        r#"<row><c r="A2" r="B2"/></row>"#,
        r#"<row><c cm="1" cm="2"/></row>"#,
        r#"<row><c><f ca="1" ca="2">1</f></c></row>"#,
        r#"<row><c><f t="shared" si="bad"/></c></row>"#,
        r#"<row><c><f t="shared">2</f></c></row>"#,
        r#"<row><c><f t="shared" si="bad"/><v>&bad;</v></c></row>"#,
        r#"<row><c><f t="shared" si="0" ref="A2:B2" /></c></row>"#,
        r#"<row><c><f t="shared" si="0"/></c></row>"#,
        r#"<row><c><v>&unknown;</v></c></row>"#,
        r#"<row><c><v>1&amp;&</v></c></row>"#,
        r#"<row><c><f>1&amp;&unknown;</f></c></row>"#,
        r#"<row><c><f>1&</f></c></row>"#,
        r#"<row><c t="inlineStr"><is><t>&unknown;</t></is></c></row>"#,
        r#"<row><c t="inlineStr"><is><t>text&</t></is></c></row>"#,
        "<row><c><v>&#x110000;</v></c></row>",
        "<row><c><v>&#65;</v></c></row>",
        "<row><c><v>bad</v></c><c><is><t>&bad;</t></is></c></row>",
        r#"<row><c><v>bad</v></c><c></row>"#,
        "<row><c><v>2</v></row>",
        "<row><c><v>2</v></c>",
    ] {
        let rows = format!("<row><c><v>1</v></c></row>{row}");
        let error = parse_workbook(&parts(&rows)).unwrap_err();
        let slow = parse_workbook(&parts(&commented(&rows))).unwrap_err();
        assert_eq!(error, slow, "{rows}");
    }
}

#[test]
fn another_encoding_reads_the_same_with_and_without_the_fast_path() {
    let same = |rows: &str, sheet: &dyn Fn(&str) -> String| {
        let read = |rows: &str| {
            let mut parts = parts("");
            parts[1].1 = sheet(rows).into_bytes();
            format!("{:?}", parse_workbook(&parts))
        };
        assert_eq!(read(rows), read(&commented(rows)), "{}", sheet(rows));
    };
    let rows = "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>\u{1b}$BF|K\\\u{1b}(B</v></c><c r=\"B1\"><v>1</v></c></row>";
    for declared in [
        "ISO-2022-JP",
        "utf-16",
        "utf-16le",
        "us-ascii",
        "UTF-8",
        "utf-8",
    ] {
        let declaration = format!(r#"<?xml version="1.0" encoding="{declared}"?>"#);
        for start in ["", "\u{feff}"] {
            same(rows, &|rows| {
                format!("{start}{declaration}<worksheet><sheetData>{rows}</sheetData></worksheet>")
            });
        }
        let text = r#"<row><c t="str"><v>Größe</v></c></row>"#.repeat(4);
        let inside = format!("<row><c><v>{declaration}1</v></c></row>{text}");
        same(&inside, &|rows| {
            format!("<worksheet><sheetData>{rows}</sheetData></worksheet>")
        });
    }
    same(rows, &|rows| {
        format!("<\0?\0><sheetData>{rows}</sheetData></\0?\0>")
    });
}

#[test]
fn random_rows_read_the_same_with_and_without_the_fast_path() {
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
        "_x005F_x000D_",
    ];
    const SPACE: &[&str] = &["", "", " ", "  "];
    let mut seed = 0x2026_1231u32;
    let mut pick = |choices: &[&'static str]| {
        seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
        choices[(seed >> 16) as usize % choices.len()]
    };
    for _ in 0..200 {
        let mut rows = String::new();
        for row in 1..=12 {
            let format = pick(&[
                "",
                r#" ht="20.5""#,
                r#" hidden="1""#,
                r#" s="1" customFormat="1""#,
            ]);
            rows += &format!(r#"<row r="{row}"{format}{}>"#, pick(SPACE));
            for column in ["A", "B", "C", "D"] {
                let text = [pick(TEXT), pick(TEXT), pick(TEXT)].concat();
                let style = pick(&["", r#" s="1""#, r#" x:s="1""#]);
                let space = pick(SPACE);
                let formula = pick(&["", r#" ca="1""#, r#" t="array" ref="A1:B2""#]);
                let body = match pick(&["inline", "text", "number", "shared", "empty", "bare"]) {
                    "inline" => {
                        let keep = pick(&["", r#" xml:space="preserve""#]);
                        format!(r#" t="inlineStr"{space}><is><t{keep}>{text}</t></is></c>"#)
                    }
                    "text" => format!(
                        r#" t="str"{space}><f{formula}{space}>A1&amp;"{text}"</f><v>{text}</v></c>"#
                    ),
                    "number" => format!(r#"{space}><f{space}/><v{space}>&#49;{row}</v></c>"#),
                    "shared" => format!(r#" t="s"{space}><v>1</v></c>"#),
                    "empty" => format!(r#"{space}><v{space}/></c>"#),
                    _ => format!("{space}/>"),
                };
                rows += &format!(r#"<c r="{column}{row}"{style}{body}"#);
            }
            rows += pick(&["</row>", "</row>", "</row>", "</row>\n"]);
        }
        compare(&rows);
    }
}
