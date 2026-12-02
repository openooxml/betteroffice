use betteroffice_xlsx::{
    AcceptOptions, CalculationOptions, CellRange, CellRef, CompareDiagnostic, CompareLimits,
    CompareOptions, EditFailureCode, Error, Op, Sheet, SheetId, Workbook, WorkbookModel,
    compare_xlsx,
};

const CALC: CalculationOptions = CalculationOptions { now_serial: None };

fn at(a1: &str) -> CellRef {
    CellRef::parse_a1(a1).unwrap()
}

fn original() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.sheets.push(Sheet::new("Summary"));
    model.sheets.push(Sheet::new("Old"));
    let mut workbook = Workbook::from_model(model).unwrap();
    for (sheet, cell, input) in [
        (0, "A1", "Region"),
        (0, "B1", "Units"),
        (0, "A2", "North"),
        (0, "B2", "1200"),
        (0, "A3", "South"),
        (0, "B3", "800"),
        (0, "A4", "West"),
        (0, "B4", "50"),
        (0, "B5", "=SUM(B2:B4)"),
        (1, "A1", "Total"),
        (1, "B1", "=Data!B5"),
        (2, "A1", "kept"),
    ] {
        workbook
            .edit_cell(SheetId(sheet), at(cell), input, CALC)
            .unwrap();
    }
    workbook.save().unwrap()
}

fn edited(bytes: &[u8], edit: impl FnOnce(&mut Workbook)) -> Vec<u8> {
    let mut workbook = Workbook::open(bytes).unwrap();
    edit(&mut workbook);
    workbook.save().unwrap()
}

fn inputs(workbook: &Workbook, sheet: SheetId) -> Vec<(String, String)> {
    let stored = workbook.sheet(sheet).unwrap();
    let mut cells: Vec<_> = stored
        .iter_cells()
        .map(|(cell, _)| (cell.to_a1(), workbook.cell(sheet, cell).unwrap().input))
        .filter(|(_, input)| !input.is_empty())
        .collect();
    cells.sort();
    cells
}

fn options() -> CompareOptions {
    CompareOptions::new("compare-agent")
}

#[test]
fn identical_workbooks_have_no_proposals() {
    let bytes = original();
    let result = compare_xlsx(&bytes, &bytes, &options()).unwrap();
    assert!(result.proposals.is_empty());
    assert!(result.diagnostics.is_empty());
    assert!(result.workbook.proposals().is_empty());
    assert_eq!(result.workbook.save().unwrap(), bytes);
}

#[test]
fn accepting_every_proposal_reproduces_the_revised_inputs() {
    let before = original();
    let after = edited(&before, |workbook| {
        for (sheet, cell, input) in [
            (0, "B2", "1450"),
            (0, "B5", "=SUM(B2:B4)*2"),
            (0, "A4", ""),
            (0, "C2", "note"),
            (1, "B1", "=Data!B2+Data!B3"),
        ] {
            workbook
                .edit_cell(SheetId(sheet), at(cell), input, CALC)
                .unwrap();
        }
        workbook
            .set_range_number_format(
                SheetId(0),
                CellRange::new(at("B3"), at("B3")),
                betteroffice_xlsx::NumberFormatMutation::Custom {
                    pattern: "0.00".into(),
                },
                CALC,
            )
            .unwrap();
    });
    let mut result = compare_xlsx(&before, &after, &options()).unwrap();
    assert!(result.diagnostics.is_empty(), "{:?}", result.diagnostics);
    assert_eq!(result.proposals.len(), 2);
    let proposals = result.workbook.proposals().to_vec();
    assert!(proposals.iter().all(|p| p.agent_id == "compare-agent"));
    let cells: Vec<_> = proposals[0].edits.iter().map(|e| e.a1.as_str()).collect();
    assert_eq!(cells, ["B2", "C2", "B3", "A4", "B5"]);
    assert_eq!(proposals[1].edits[0].a1, "B1");
    let number_formatted = proposals[0]
        .edits
        .iter()
        .find(|edit| edit.a1 == "B3")
        .unwrap();
    assert_eq!(number_formatted.new_text, "800.00");

    result
        .workbook
        .accept_proposal(&result.proposals[0], false, CALC)
        .unwrap();
    assert!(matches!(
        result
            .workbook
            .accept_proposal(&result.proposals[1], false, CALC),
        Err(Error::StaleProposal(_))
    ));
    result
        .workbook
        .accept_proposal(&result.proposals[1], true, CALC)
        .unwrap();
    let saved = result.workbook.save().unwrap();
    let reopened = Workbook::open(&saved).unwrap();
    let revised = Workbook::open(&after).unwrap();
    for sheet in 0..3 {
        assert_eq!(
            inputs(&reopened, SheetId(sheet)),
            inputs(&revised, SheetId(sheet)),
            "sheet {sheet}"
        );
    }
    assert!(
        compare_xlsx(&saved, &after, &options())
            .unwrap()
            .proposals
            .is_empty()
    );
}

#[test]
fn structural_differences_are_diagnostics() {
    let before = original();
    let after = edited(&before, |workbook| {
        workbook
            .apply_ops(
                vec![
                    Op::InsertRows {
                        sheet: SheetId(0),
                        at: 1,
                        count: 1,
                    },
                    Op::MergeCells {
                        sheet: SheetId(1),
                        range: CellRange::new(at("C1"), at("D1")),
                    },
                    Op::RenameSheet {
                        sheet: SheetId(2),
                        name: "New".into(),
                    },
                    Op::AddSheet {
                        index: 3,
                        name: "Extra".into(),
                    },
                ],
                CALC,
            )
            .unwrap();
    });
    let result = compare_xlsx(&before, &after, &options()).unwrap();
    let codes: Vec<_> = result
        .diagnostics
        .iter()
        .map(|diagnostic| {
            serde_json::to_value(diagnostic).unwrap()["code"]
                .as_str()
                .unwrap()
                .to_owned()
        })
        .collect();
    assert!(
        result
            .diagnostics
            .contains(&CompareDiagnostic::SheetRenamed {
                from: "Old".into(),
                to: "New".into(),
                index: 2,
            }),
        "{codes:?}"
    );
    assert!(result.diagnostics.contains(&CompareDiagnostic::SheetAdded {
        sheet: "Extra".into(),
        index: 3,
    }));
    assert!(
        result
            .diagnostics
            .contains(&CompareDiagnostic::MergedCellsChanged {
                sheet: "Summary".into(),
            })
    );
    assert!(result.diagnostics.iter().any(|diagnostic| matches!(
        diagnostic,
        CompareDiagnostic::RowsShifted { sheet, rows } if sheet == "Data" && *rows >= 3
    )));
    assert!(
        !result
            .diagnostics
            .iter()
            .any(|diagnostic| matches!(diagnostic, CompareDiagnostic::ColumnsShifted { .. }))
    );
    assert_eq!(
        serde_json::to_string(&CompareDiagnostic::SheetRemoved {
            sheet: "Old".into(),
            index: 2
        })
        .unwrap(),
        r#"{"code":"sheet-removed","sheet":"Old","index":2}"#
    );
}

#[test]
fn limits_refuse_before_registering_anything() {
    let before = original();
    let after = edited(&before, |workbook| {
        for row in 0..300 {
            workbook
                .edit_cell(SheetId(0), CellRef::new(row, 5), &row.to_string(), CALC)
                .unwrap();
        }
    });
    let split = compare_xlsx(&before, &after, &options()).unwrap();
    assert_eq!(split.proposals.len(), 2);
    assert_eq!(split.workbook.proposals()[0].edits.len(), 256);
    assert_eq!(split.workbook.proposals()[1].edits.len(), 44);

    let refused = |limits: CompareLimits| match compare_xlsx(&before, &after, &{
        let mut options = options();
        options.limits = limits;
        options
    }) {
        Err(Error::Refused { code, message }) => (code, message),
        Err(error) => panic!("unexpected {error}"),
        Ok(_) => panic!("accepted"),
    };
    let mut limits = CompareLimits::default();
    limits.max_changes = 299;
    let (code, message) = refused(limits);
    assert_eq!(code, EditFailureCode::LimitExceeded);
    assert!(message.starts_with("limits.maxChanges"), "{message}");
    let mut limits = CompareLimits::default();
    limits.max_proposals = 1;
    assert!(refused(limits).1.starts_with("limits.maxProposals"));
    let mut limits = CompareLimits::default();
    limits.max_cells = 10;
    assert!(refused(limits).1.starts_with("limits.maxCells"));
    let mut limits = CompareLimits::default();
    limits.max_input_bytes = 10;
    assert!(refused(limits).1.starts_with("limits.maxInputBytes"));

    let mut limits = CompareLimits::default();
    limits.max_changes = 0;
    let mut zero = options();
    zero.limits = limits;
    assert!(matches!(
        compare_xlsx(&before, &after, &zero),
        Err(Error::InvalidRequest(_))
    ));
    assert!(matches!(
        compare_xlsx(&before, &after, &CompareOptions::new(" ")),
        Err(Error::InvalidRequest(_))
    ));
}

#[test]
fn attributed_accepts_are_unsupported_and_change_nothing() {
    let before = original();
    let after = edited(&before, |workbook| {
        workbook
            .edit_cell(SheetId(0), at("B2"), "1450", CALC)
            .unwrap();
    });
    let mut result = compare_xlsx(&before, &after, &options()).unwrap();
    let id = result.proposals[0].clone();
    let refused = result
        .workbook
        .accept_proposal_with(
            &id,
            &AcceptOptions::attributed("2024-01-31T09:30:00Z"),
            CALC,
        )
        .unwrap_err();
    assert!(matches!(
        refused,
        Error::Refused {
            code: EditFailureCode::Unsupported,
            ..
        }
    ));
    assert!(matches!(
        result
            .workbook
            .accept_proposal_with(&id, &AcceptOptions::attributed("yesterday"), CALC),
        Err(Error::InvalidRequest(_))
    ));
    assert_eq!(result.workbook.save().unwrap(), before);
    result
        .workbook
        .accept_proposal_with(&id, &AcceptOptions::default(), CALC)
        .unwrap();
    let mut plain = compare_xlsx(&before, &after, &options()).unwrap();
    plain.workbook.accept_proposal(&id, false, CALC).unwrap();
    assert_eq!(
        result.workbook.save().unwrap(),
        plain.workbook.save().unwrap()
    );
}

#[test]
fn text_formatted_cells_take_the_revised_type() {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let mut workbook = Workbook::from_model(model).unwrap();
    workbook.edit_cell(SheetId(0), at("A1"), "7", CALC).unwrap();
    workbook
        .set_range_number_format(
            SheetId(0),
            CellRange::new(at("B1"), at("B2")),
            betteroffice_xlsx::NumberFormatMutation::PlainText,
            CALC,
        )
        .unwrap();
    workbook.edit_cell(SheetId(0), at("B1"), "x", CALC).unwrap();
    workbook.edit_cell(SheetId(0), at("B2"), "y", CALC).unwrap();
    let before = workbook.save().unwrap();
    let after = edited(&before, |workbook| {
        workbook
            .set_range_number_format(
                SheetId(0),
                CellRange::new(at("B1"), at("B2")),
                betteroffice_xlsx::NumberFormatMutation::Automatic,
                CALC,
            )
            .unwrap();
        workbook
            .edit_cell(SheetId(0), at("B1"), "=A1", CALC)
            .unwrap();
        workbook
            .edit_cell(SheetId(0), at("B2"), "42", CALC)
            .unwrap();
    });
    let mut result = compare_xlsx(&before, &after, &options()).unwrap();
    assert!(result.diagnostics.is_empty(), "{:?}", result.diagnostics);
    for id in result.proposals.clone() {
        result.workbook.accept_proposal(&id, false, CALC).unwrap();
    }
    let reopened = Workbook::open(&result.workbook.save().unwrap()).unwrap();
    let revised = Workbook::open(&after).unwrap();
    for cell in ["B1", "B2"] {
        let got = reopened.sheet(SheetId(0)).unwrap().cell(at(cell)).unwrap();
        let want = revised.sheet(SheetId(0)).unwrap().cell(at(cell)).unwrap();
        assert_eq!(
            (&got.formula, &got.value),
            (&want.formula, &want.value),
            "{cell}"
        );
    }
    assert_eq!(
        reopened
            .sheet(SheetId(0))
            .unwrap()
            .cell(at("B1"))
            .unwrap()
            .value,
        betteroffice_xlsx::CellValue::Number { value: 7.0 }
    );
    assert!(
        compare_xlsx(&result.workbook.save().unwrap(), &after, &options())
            .unwrap()
            .proposals
            .is_empty()
    );
}

mod chart_book {
    include!("fixtures/chart_control_book.rs");

    pub fn with_chart(replace: Option<(&str, &str)>) -> Vec<u8> {
        with_chart_xml(|xml| match replace {
            Some((from, to)) => {
                assert!(xml.contains(from));
                xml.replacen(from, to, 1)
            }
            None => xml,
        })
    }

    pub fn with_chart_xml(edit: impl Fn(String) -> String) -> Vec<u8> {
        let mut parts = ooxml_opc::unzip_parts(&book()).unwrap();
        for (name, bytes) in &mut parts {
            if name == CHART {
                *bytes = edit(String::from_utf8(bytes.clone()).unwrap()).into_bytes();
            }
        }
        ooxml_opc::rezip_parts(&parts).unwrap()
    }
}

#[test]
fn chart_content_changes_are_diagnostics() {
    let before = chart_book::with_chart(None);
    let titled = chart_book::with_chart(Some((
        "<c:chart>",
        r#"<c:chart><c:title><c:tx><c:rich><a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:t>Units</a:t></a:r></a:p></c:rich></c:tx></c:title>"#,
    )));
    let cached = chart_book::with_chart(Some(("<c:v>3</c:v>", "<c:v>4</c:v>")));
    assert!(
        compare_xlsx(&before, &cached, &options())
            .unwrap()
            .diagnostics
            .is_empty()
    );
    let result = compare_xlsx(&before, &titled, &options()).unwrap();
    assert!(
        result.diagnostics.iter().any(|diagnostic| matches!(
            diagnostic,
            CompareDiagnostic::ChartsChanged {
                original: 1,
                revised: 1,
                ..
            }
        )),
        "{:?}",
        result.diagnostics
    );
}

/// The fixture chart under the `ch` prefix with a multi-level category cache holding `label`,
/// a value cache whose last point is `last`, and an optional title.
fn prefixed_chart(label: &str, last: &str, title: bool) -> Vec<u8> {
    chart_book::with_chart_xml(|xml| {
        let xml = xml
            .replace("<c:v>3</c:v>", &format!("<c:v>{last}</c:v>"))
            .replace(
                "<c:val>",
                &format!(
                    "<c:cat><c:multiLvlStrRef><c:f>'A&#1;B'!$A$2:$A$4</c:f><c:multiLvlStrCache><c:ptCount val=\"1\"/><c:lvl><c:pt idx=\"0\"><c:v>{label}</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat><c:val>"
                ),
            );
        let xml = if title {
            xml.replace(
                "<c:chart>",
                "<c:chart><c:title><c:overlay val=\"0\"/></c:title>",
            )
        } else {
            xml
        };
        xml.replace("<c:", "<ch:")
            .replace("</c:", "</ch:")
            .replace("xmlns:c=", "xmlns:ch=")
    })
}

#[test]
fn chart_caches_are_ignored_whatever_their_prefix_and_kind() {
    let before = prefixed_chart("East", "3", false);
    let model = Workbook::open(&before).unwrap();
    assert_eq!(model.sheet(SheetId(0)).unwrap().charts.len(), 1);
    let cached = prefixed_chart("West", "4", false);
    assert_eq!(
        compare_xlsx(&before, &cached, &options())
            .unwrap()
            .diagnostics,
        []
    );
    let titled = prefixed_chart("East", "3", true);
    assert!(
        compare_xlsx(&before, &titled, &options())
            .unwrap()
            .diagnostics
            .iter()
            .any(|diagnostic| matches!(diagnostic, CompareDiagnostic::ChartsChanged { .. }))
    );
}
