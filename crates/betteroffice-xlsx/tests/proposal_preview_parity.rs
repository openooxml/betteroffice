use std::mem::discriminant;

use betteroffice_xlsx::{
    CalculationOptions, Cell, CellAddress, CellRef, CellValue, ConditionalFormatRule,
    ConditionalFormatting, DifferentialFormat, Error, NumberFormatMutation, ProposalAcceptance,
    ProposalEditInput, ProposalRequest, Result, Sheet, SheetId, Workbook, WorkbookModel,
};

const SHEET: SheetId = SheetId(0);
const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

fn cell(at: &str) -> CellRef {
    CellRef::parse_a1(at).unwrap()
}

fn number(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn value(workbook: &Workbook, at: &str) -> CellValue {
    workbook
        .sheet(SHEET)
        .unwrap()
        .cell(cell(at))
        .map(|cell| cell.value.clone())
        .unwrap_or_default()
}

fn model() -> WorkbookModel {
    WorkbookModel {
        sheets: vec![Sheet::new("Sheet1")],
        ..WorkbookModel::default()
    }
}

fn worksheet_parts(model: &WorkbookModel, body: &str) -> Vec<(String, Vec<u8>)> {
    let mut parts = xlsx_parse::serialize_workbook(model).unwrap();
    let (_, sheet) = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
        .unwrap();
    *sheet =
        format!(r#"<worksheet xmlns="{MAIN}" xmlns:r="{RELS}">{body}</worksheet>"#).into_bytes();
    parts
}

fn table_package(defined_names: &str) -> Vec<u8> {
    let mut parts = worksheet_parts(
        &model(),
        concat!(
            r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Old</t></is></c></row>"#,
            r#"<row r="2"><c r="A2"><v>10</v></c></row></sheetData>"#,
            r#"<tableParts count="1"><tablePart r:id="rId1"/></tableParts>"#,
        ),
    );
    for (path, closing_tag, addition) in [
        ("xl/workbook.xml", "</workbook>", defined_names),
        (
            "[Content_Types].xml",
            "</Types>",
            r#"<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>"#,
        ),
    ] {
        let (_, bytes) = parts.iter_mut().find(|(name, _)| name == path).unwrap();
        *bytes = std::str::from_utf8(bytes)
            .unwrap()
            .replace(closing_tag, &format!("{addition}{closing_tag}"))
            .into_bytes();
    }
    parts.push((
        "xl/worksheets/_rels/sheet1.xml.rels".into(),
        format!(
            r#"<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{RELS}/table" Target="../tables/table1.xml"/></Relationships>"#
        )
        .into_bytes(),
    ));
    parts.push((
        "xl/tables/table1.xml".into(),
        format!(
            concat!(
                r#"<table xmlns="{}" id="1" name="Table1" displayName="Table1" ref="A1:A2" headerRowCount="1" totalsRowShown="0">"#,
                r#"<autoFilter ref="A1:A2"/><tableColumns count="1"><tableColumn id="1" name="Old"/></tableColumns></table>"#,
            ),
            MAIN,
        )
        .into_bytes(),
    ));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn alternate_content(cell: &str) -> String {
    format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:test:ext"><mc:Choice Requires="x">{cell}</mc:Choice><mc:Fallback>{cell}</mc:Fallback></mc:AlternateContent>"#
    )
}

fn edit(at: &str, input: &str) -> ProposalEditInput {
    ProposalEditInput {
        sheet: SHEET,
        cell: cell(at),
        input: input.into(),
        number_format: None,
    }
}

fn propose(
    workbook: &mut Workbook,
    edits: Vec<ProposalEditInput>,
    options: CalculationOptions,
) -> String {
    workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits,
            },
            options,
        )
        .unwrap()
        .id
}

fn assert_same_error(operation: &str, proposed: Option<&Error>, accepted: Option<&Error>) {
    assert_eq!(
        proposed.map(discriminant),
        accepted.map(discriminant),
        "{operation} error: {proposed:?}, accept error: {accepted:?}"
    );
}

fn assert_proposal_parity(
    workbook: &mut Workbook,
    id: &str,
    options: CalculationOptions,
) -> Result<ProposalAcceptance> {
    let before = workbook.sheet(SHEET).unwrap().clone();
    let preview = workbook.preview_proposal(id, options);
    #[cfg(feature = "raster")]
    let render_options = betteroffice_xlsx::RenderOptions::default();
    #[cfg(feature = "raster")]
    let rendered = workbook.render_proposal(id, SHEET, &render_options, options);
    let accepted = workbook.accept_proposal(id, false, options);

    assert_same_error("preview", preview.as_ref().err(), accepted.as_ref().err());
    #[cfg(feature = "raster")]
    assert_same_error("render", rendered.as_ref().err(), accepted.as_ref().err());

    if let Ok(preview) = preview {
        let after = workbook.sheet(SHEET).unwrap();
        for (at, _) in before.iter_cells().chain(after.iter_cells()) {
            if before.cell(at) == after.cell(at) {
                continue;
            }
            let address = CellAddress {
                sheet: SHEET,
                cell: at,
            };
            let expected = after
                .cell(at)
                .map(|cell| cell.value.clone())
                .unwrap_or_default();
            let reported = preview
                .cells
                .iter()
                .map(|change| (change.address, &change.value_after))
                .chain(
                    preview
                        .recalculated
                        .iter()
                        .map(|change| (change.address, &change.value_after)),
                )
                .find_map(|(found, value)| (found == address).then_some(value));
            assert_eq!(reported, Some(&expected), "cell {}", at.to_a1());
        }
    }
    #[cfg(feature = "raster")]
    if let Ok(rendered) = rendered {
        let committed = workbook.render_sheet(SHEET, &render_options).unwrap();
        assert!(
            rendered.bytes == committed.bytes,
            "proposal PNG differs from the accepted sheet"
        );
    }
    accepted
}

#[test]
fn preview_refuses_what_accept_refuses_for_oversized_collaborative_number_formats() {
    let parts = worksheet_parts(
        &model(),
        r#"<sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData>"#,
    );
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut workbook = Workbook::open_collaborative(&bytes, 7).unwrap();
    let options = CalculationOptions::default();
    let id = propose(
        &mut workbook,
        vec![ProposalEditInput {
            number_format: Some(NumberFormatMutation::Custom {
                pattern: "0".repeat(70_000),
            }),
            ..edit("A1", "5")
        }],
        options,
    );

    assert!(matches!(
        assert_proposal_parity(&mut workbook, &id, options),
        Err(Error::CollaborativeState(_))
    ));
}

#[test]
fn preview_refuses_what_accept_refuses_for_table_headers_with_ambiguous_defined_names() {
    let bytes = table_package(concat!(
        r#"<definedNames><definedName name="FirstTotal">SUM(Table1[Old])</definedName></definedNames>"#,
        r#"<definedNames><definedName name="SecondTotal">SUM(Table1[Old])</definedName></definedNames>"#,
    ));
    let mut workbook = Workbook::open(&bytes).unwrap();
    let options = CalculationOptions::default();
    let id = propose(&mut workbook, vec![edit("A1", "New")], options);

    assert!(matches!(
        assert_proposal_parity(&mut workbook, &id, options),
        Err(Error::Operation(xlsx_ops::OpError::TableHeaderUnsupported(
            _
        )))
    ));
}

#[test]
fn preview_recalculates_what_accept_recalculates_for_collaborative_alternate_content() {
    let wrapped = alternate_content(r#"<c r="Z1"><v>1</v></c>"#);
    let parts = worksheet_parts(
        &model(),
        &format!(
            r#"<sheetData><row r="1"><c r="A1"><v>10</v></c><c r="B1"><f>1+1</f><v>999</v></c>{wrapped}</row></sheetData>"#
        ),
    );
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut workbook = Workbook::open_collaborative(&bytes, 7).unwrap();
    assert_eq!(value(&workbook, "B1"), number(999.0));
    let options = CalculationOptions::default();
    let id = propose(&mut workbook, vec![edit("A1", "5")], options);

    assert_proposal_parity(&mut workbook, &id, options).unwrap();
    assert_eq!(value(&workbook, "B1"), number(2.0));
}

#[test]
fn preview_recalculates_what_accept_recalculates_for_iferror_after_a_table_header_rename() {
    let mut workbook = Workbook::open(&table_package("")).unwrap();
    let options = CalculationOptions::default();
    workbook
        .edit_cell(SHEET, cell("B1"), "=IFERROR(NO_SUCH_FN(), A2)", options)
        .unwrap();
    assert_eq!(value(&workbook, "B1"), number(10.0));
    let id = propose(
        &mut workbook,
        vec![edit("A1", "New"), edit("A2", "20")],
        options,
    );

    assert_proposal_parity(&mut workbook, &id, options).unwrap();
    assert_eq!(workbook.model().table("Table1").unwrap().columns, ["New"]);
    assert_eq!(value(&workbook, "B1"), number(20.0));
}

#[cfg(feature = "raster")]
#[test]
fn render_matches_the_accepted_sheet_for_a_noop_with_a_today_rule() {
    let mut model = model();
    let sheet = &mut model.sheets[0];
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: number(10.0),
            ..Cell::default()
        },
    );
    sheet.conditional_formats.push(ConditionalFormatting {
        sqref: "A1".into(),
        rules: vec![ConditionalFormatRule {
            id: "cf:0".into(),
            rule_type: "expression".into(),
            operator: None,
            formulas: vec!["TODAY()=45000".into()],
            priority: 1,
            dxf_id: None,
            format: DifferentialFormat {
                fill: Some("#FFFF00".into()),
                ..DifferentialFormat::default()
            },
            raw_xml: None,
        }],
    });
    let mut workbook = Workbook::from_model(model).unwrap();
    #[cfg(feature = "raster")]
    let unfilled = workbook.render_sheet(SHEET, &Default::default()).unwrap();
    workbook.recalculate_all(CalculationOptions {
        now_serial: Some(45000.0),
    });
    #[cfg(feature = "raster")]
    {
        let filled = workbook.render_sheet(SHEET, &Default::default()).unwrap();
        assert!(unfilled.bytes != filled.bytes);
    }

    let options = CalculationOptions::default();
    let id = propose(&mut workbook, vec![], options);
    let accepted = assert_proposal_parity(&mut workbook, &id, options).unwrap();
    assert!(!accepted.mutation.applied);
}
