use super::*;

const SHEET: &str = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xr="u:xr"><sheetData/><pageMargins left="1"/>"#;
const X14: &str = r#"<ext xmlns:x14="u:x14" uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations xmlns:xm="u:xm" count="2"><x14:dataValidation type="list" allowBlank="1" xr:uid="{1}"><x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>F1:F4</xm:sqref></x14:dataValidation><x14:dataValidation type="custom"><x14:formula1><xm:f>Lists!A1&gt;0</xm:f></x14:formula1><xm:sqref>G1:G4</xm:sqref></x14:dataValidation></x14:dataValidations></ext>"#;

fn edit(at: &str, rule: Option<DataValidationRule>) -> DataValidationEdit {
    DataValidationEdit {
        range: CellRange::parse_a1(at).unwrap(),
        rule,
        source: None,
    }
}

fn typed(values: &[&str]) -> DataValidationRule {
    DataValidationRule {
        values: values.iter().map(|value| (*value).into()).collect(),
        ..DataValidationRule::new(DataValidationType::List)
    }
}

fn custom(formula: &str) -> DataValidationRule {
    DataValidationRule {
        formula1: Some(formula.into()),
        ..DataValidationRule::new(DataValidationType::Custom)
    }
}

/// The worksheet `source` becomes under `edits`.
fn edited(source: &str, edits: &[DataValidationEdit]) -> String {
    let template = XmlTemplate::capture(source.as_bytes()).unwrap();
    let edited = edited_template(&template, &template, edits, FormulaNames::default())
        .unwrap()
        .unwrap();
    String::from_utf8(edited.render(Vec::new(), worksheet_child_rank).unwrap()).unwrap()
}

fn read(source: &str) -> Vec<SheetDataValidation> {
    validations(&XmlTemplate::capture(source.as_bytes()).unwrap()).unwrap()
}

fn covered(source: &str) -> Vec<(String, String)> {
    read(source)
        .into_iter()
        .map(|found| {
            let rule = found.rule;
            (
                sqref(&found.ranges),
                rule.formula1.unwrap_or_else(|| rule.values.join("|")),
            )
        })
        .collect()
}

fn pairs(expected: &[(&str, &str)]) -> Vec<(String, String)> {
    expected
        .iter()
        .map(|(at, rule)| ((*at).into(), (*rule).into()))
        .collect()
}

#[test]
fn a_first_rule_goes_where_excel_expects_it() {
    let rule = DataValidationRule {
        operator: Some(DataValidationOperator::NotBetween),
        formula1: Some("1".into()),
        formula2: Some("A1<5".into()),
        allow_blank: false,
        error_style: DataValidationErrorStyle::Warning,
        error_title: Some("Not \"that\"".into()),
        error: Some("one\ntwo".into()),
        prompt: Some("a & b _x000A_".into()),
        ..DataValidationRule::new(DataValidationType::Whole)
    };
    let edits = [
        edit("B2:B9", Some(typed(&["Yes", "\"No\""]))),
        edit("C2", Some(rule.clone())),
    ];
    let saved = edited(&format!("{SHEET}</worksheet>"), &edits);
    let body = concat!(
        r#"<sheetData/><dataValidations count="2">"#,
        r#"<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="B2:B9"><formula1>&quot;Yes,&quot;&quot;No&quot;&quot;&quot;</formula1></dataValidation>"#,
        r#"<dataValidation type="whole" errorStyle="warning" operator="notBetween" showInputMessage="1" showErrorMessage="1" errorTitle="Not &quot;that&quot;" error="one_x000A_two" prompt="a &amp; b _x005F_x000A_" sqref="C2"><formula1>1</formula1><formula2>A1&lt;5</formula2></dataValidation>"#,
        r#"</dataValidations><pageMargins left="1"/>"#
    );
    assert!(saved.contains(body), "{saved}");
    let found = read(&saved);
    assert_eq!(found[0].rule, typed(&["Yes", "\"No\""]));
    assert_eq!(found[1].rule, rule);

    let new = new_sheet_validations(&edits, FormulaNames::default()).unwrap();
    assert_eq!(new, found);
    let gone = edited(&saved, &[edit("A1:D20", None)]);
    assert_eq!(gone, format!("{SHEET}</worksheet>"));
}

#[test]
fn a_prefixed_or_empty_element_takes_a_rule() {
    let prefixed = r#"<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData/><x:dataValidations count="1" disablePrompts="0"><x:dataValidation sqref="A1"/></x:dataValidations></x:worksheet>"#;
    let saved = edited(prefixed, &[edit("B1", Some(typed(&["a"])))]);
    assert!(
        saved.contains(r#"<x:dataValidations count="2" disablePrompts="0"><x:dataValidation sqref="A1"/><x:dataValidation type="list""#)
            && saved.contains("<x:formula1>&quot;a&quot;</x:formula1></x:dataValidation></x:dataValidations>"),
        "{saved}"
    );
    let empty = format!("{SHEET}</worksheet>").replace(
        "<pageMargins",
        r#"<dataValidations count="0"/><pageMargins"#,
    );
    let saved = edited(&empty, &[edit("B1", Some(typed(&["a"])))]);
    assert_eq!(covered(&saved), pairs(&[("B1", "a")]));
    for (from, to) in [
        (
            r#"<x:dataValidations xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" disablePrompts="1" count="0" xr:uid="{1}"/>"#,
            r#"<x:dataValidations xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" disablePrompts="1" count="1" xr:uid="{1}"><x:dataValidation "#,
        ),
        (
            r#"<dataValidations yWindow='/>' />"#,
            r#"<dataValidations yWindow='/>' ><dataValidation "#,
        ),
    ] {
        let empty =
            format!("{SHEET}</worksheet>").replace("<pageMargins", &format!("{from}<pageMargins"));
        let saved = edited(&empty, &[edit("B1", Some(typed(&["a"])))]);
        assert!(saved.contains(to), "{saved}");
        assert_eq!(covered(&saved), pairs(&[("B1", "a")]));
    }
    let bare = r#"<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData/></x:worksheet>"#;
    let saved = edited(bare, &[edit("B1", Some(typed(&["a"])))]);
    assert_eq!(covered(&saved), pairs(&[("B1", "a")]));
}

#[test]
fn a_new_rule_takes_its_cells_and_leaves_the_others_as_they_were() {
    let kept = r#"<dataValidation type="date"  operator='equal' sqref="K1"><formula1>1</formula1></dataValidation>"#;
    let source = format!(
        r#"{}<dataValidations count="3">{kept}<dataValidation type="list" sqref="A1:C3 E5" xr:uid="{{2}}"><formula1>$H$1:$H$4</formula1></dataValidation><dataValidation type="custom" xr:uid="{{3}}" sqref="J1:J9"><formula1>I1&gt;$I$20</formula1></dataValidation></dataValidations><extLst>{X14}</extLst></worksheet>"#,
        SHEET.replace(r#"<pageMargins left="1"/>"#, "")
    );
    let saved = edited(
        &source,
        &[
            edit("A1", None),
            edit("E5", Some(typed(&["x"]))),
            edit("J1:J3", None),
            edit("J6", None),
        ],
    );
    assert_eq!(
        covered(&saved),
        pairs(&[
            ("K1", "1"),
            ("B1:C1 A2:C3", "$H$1:$H$4"),
            ("J4:J5", "I4>$I$20"),
            ("J7:J9", "I7>$I$20"),
            ("E5", "x"),
            ("F1:F4", "Lists!$A$1:$A$3"),
            ("G1:G4", "Lists!A1>0"),
        ])
    );
    assert!(saved.contains(r#"<dataValidations count="5">"#), "{saved}");
    assert!(saved.contains(kept) && saved.contains(X14), "{saved}");
    assert_eq!(saved.matches(r#"xr:uid="{3}""#).count(), 1);
}

#[test]
fn a_formula_stays_when_its_first_cell_does() {
    let source = format!(
        r#"{SHEET}<dataValidations><dataValidation type="custom" sqref="B2:D9"><formula1>A1=1</formula1></dataValidation></dataValidations></worksheet>"#
    );
    let saved = edited(&source, &[edit("C2:D4", None)]);
    assert_eq!(covered(&saved), pairs(&[("B2:B4 B5:D9", "A1=1")]));
    assert!(saved.contains("<dataValidations><"), "{saved}");

    // the range its formula counts from leads, wherever it stood
    let source = source.replace("B2:D9", "B9 B2:D4");
    let saved = edited(&source, &[edit("D4", None)]);
    assert_eq!(covered(&saved), pairs(&[("B2:D3 B9 B4:C4", "A1=1")]));
}

#[test]
fn extension_rules_give_up_cells_too() {
    let other = r#"<ext uri="{other}"><x14:thing xmlns:x14="u:x14"/></ext>"#;
    let source = format!("{SHEET}<extLst>{X14}{other}</extLst></worksheet>");
    assert!(read(&source).iter().all(|found| found.extension));
    let saved = edited(
        &source,
        &[edit("F2", None), edit("G1", Some(typed(&["x"])))],
    );
    assert_eq!(
        covered(&saved),
        pairs(&[
            ("G1", "x"),
            ("F1 F3:F4", "Lists!$A$1:$A$3"),
            ("G2:G4", "Lists!A2>0"),
        ])
    );
    let gone = edited(&source, &[edit("F1:G9", None)]);
    assert_eq!(gone, format!("{SHEET}<extLst>{other}</extLst></worksheet>"));
    let alone = format!("{SHEET}<extLst>{X14}</extLst></worksheet>");
    assert_eq!(
        edited(&alone, &[edit("F1:G9", None)]),
        format!("{SHEET}</worksheet>")
    );
}

#[test]
fn later_edits_win_over_earlier_ones() {
    let edits = [
        edit("A1:A9", Some(custom("B1>0"))),
        edit("A1:A2", Some(typed(&["x"]))),
        edit("A5", None),
        edit("A5:A6", Some(typed(&["y"]))),
    ];
    let saved = edited(&format!("{SHEET}</worksheet>"), &edits);
    assert_eq!(
        covered(&saved),
        pairs(&[("A3:A4 A7:A9", "B3>0"), ("A1:A2", "x"), ("A5:A6", "y"),])
    );
}

#[test]
fn an_edit_elsewhere_changes_no_byte() {
    let source = format!(
        r#"{SHEET}<dataValidations count="1"><dataValidation sqref="B2"/></dataValidations><extLst>{X14}</extLst></worksheet>"#
    );
    assert_eq!(edited(&source, &[edit("Z1", None)]), source);
}

#[test]
fn a_list_with_commas_in_its_entries_reads_whole() {
    let source = format!(
        r#"{SHEET}<dataValidations count="1"><dataValidation type="list" sqref="B2"><mc:AlternateContent xmlns:mc="u:mc"><mc:Choice Requires="x12ac"><x12ac:list xmlns:x12ac="u:x12ac">1,"1,5",2</x12ac:list></mc:Choice><mc:Fallback><formula1>"1,1,5,2"</formula1></mc:Fallback></mc:AlternateContent></dataValidation></dataValidations></worksheet>"#
    );
    assert_eq!(covered(&source), pairs(&[("B2", "1|1,5|2")]));
}

#[test]
fn whole_columns_and_rows_are_listed_and_cut() {
    let sheet = |sqref: &str| {
        format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/><dataValidations count="1"><dataValidation type="whole" sqref="{sqref}"><formula1>1</formula1></dataValidation></dataValidations></worksheet>"#
        )
    };
    for (sqref, listed, cut, rest) in [
        ("C:C", "C1:C1048576", "C5", "C1:C4 C6:C1048576"),
        ("3:3", "A3:XFD3", "B3", "A3 C3:XFD3"),
    ] {
        let source = sheet(sqref);
        assert_eq!(covered(&source)[0].0, listed);
        let source = edited(&source, &[edit(cut, None)]);
        assert_eq!(covered(&source)[0].0, rest);
    }
}
