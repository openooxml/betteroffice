//! A reference into another workbook, `[1]Budget!A1`, names cells no edit of
//! this workbook moves, even when it has a sheet called `Budget` of its own.

use xlsx_model::{
    AnchorCell, AnchorEditAs, Cell, CellRange, CellRef, CellValue, ChartAnchor, ChartRef,
    ChartRefKind, DefinedName, DifferentialFormat, Sheet, SheetChart, SheetId, Workbook,
};
use xlsx_ops::{Op, OpError, apply, apply_ops};

const LINKS: [&str; 13] = [
    "[1]Budget!A1",
    "[1]Budget!$A$1",
    "[1]Budget!A$1:$B3",
    "[1]Budget!A:B",
    "[1]Budget!$1:$2",
    "[1]Jan:Mar!A1",
    "[1]Jan:Mar!$A$1:$B$2",
    "[1]!Rate",
    "[12]!Rate",
    "[1]!Table1[Amount]",
    "[1]Budget!#REF!",
    "[1]!AddIn(1)",
    "[0]!Rate",
];

/// Each formula with `@` for the link and, after an edit of `Data` that moves
/// row 5 or column A, with `#` for what was `A5`.
const FORMULAS: [&str; 6] = [
    "@",
    "@*#",
    "SUM(@,#)",
    "IF(#>0,-@%,\"[1]Budget!A5\")",
    "Budget!A5+@",
    "INDEX(@,1):#",
];

fn at(a1: &str) -> CellRef {
    CellRef::parse_a1(a1).unwrap()
}

fn formula_cell(formula: &str) -> Cell {
    Cell {
        value: CellValue::Number { value: 7.0 },
        formula: Some(formula.to_owned()),
        ..Cell::default()
    }
}

fn book(formula: &str) -> Workbook {
    let mut sheets = ["Data", "Budget", "Jan", "Feb", "Mar"].map(Sheet::new);
    sheets[0].set_cell(at("J9"), formula_cell(formula));
    Workbook {
        sheets: sheets.to_vec(),
        ..Workbook::default()
    }
}

#[test]
fn rows_and_columns_come_and_go_beside_every_form_of_a_link() {
    let sheet = SheetId(0);
    let (one, count) = (1, 1);
    for (op, moved, cell) in [
        (
            Op::InsertRows {
                sheet,
                at: 0,
                count,
            },
            "A6",
            "J10",
        ),
        (
            Op::DeleteRows {
                sheet,
                at: one,
                count,
            },
            "A4",
            "J8",
        ),
        (
            Op::InsertCols {
                sheet,
                at: 0,
                count,
            },
            "B5",
            "K9",
        ),
        (
            Op::DeleteCols {
                sheet,
                at: one,
                count,
            },
            "A5",
            "I9",
        ),
    ] {
        for link in LINKS {
            for formula in FORMULAS {
                let written = |local: &str| formula.replace('@', link).replace('#', local);
                let written = |local: &str| match link.contains('#') {
                    true => formula.replace('#', local).replace('@', link),
                    false => written(local),
                };
                let mut wb = book(&written("A5"));
                let before = wb.clone();
                let inverse = apply(&mut wb, &op).unwrap_or_else(|error| {
                    panic!("{} under {op:?}: {error}", written("A5"));
                });
                let found = wb.sheets[0].cell(at(cell)).unwrap();
                assert_eq!(found, &formula_cell(&written(moved)), "{op:?}");
                apply_ops(&mut wb, &inverse.0).unwrap();
                assert_eq!(wb, before, "{op:?}");
            }
        }
    }
}

#[test]
fn an_edit_of_a_sheet_with_the_name_of_the_linked_one_leaves_the_link() {
    for sheet in 1..5 {
        for link in LINKS {
            let mut wb = book(&format!("Budget!A5+{link}"));
            let op = Op::InsertRows {
                sheet: SheetId(sheet),
                at: 0,
                count: 1,
            };
            apply(&mut wb, &op).unwrap();
            let own = if sheet == 1 { "A6" } else { "A5" };
            let expected = formula_cell(&format!("Budget!{own}+{link}"));
            assert_eq!(wb.sheets[0].cell(at("J9")), Some(&expected), "{sheet}");
        }
    }
}

#[test]
fn renaming_or_deleting_the_sheet_with_the_linked_name_leaves_the_link() {
    let rename = Op::RenameSheet {
        sheet: SheetId(1),
        name: "Plan".to_owned(),
    };
    for (op, own) in [(rename, "Plan!A5"), (Op::RemoveSheet { index: 1 }, "#REF!")] {
        for link in LINKS {
            let mut wb = book(&format!("Budget!A5+{link}"));
            apply(&mut wb, &op).unwrap();
            let found = wb.sheets[0].cell(at("J9")).unwrap().formula.as_deref();
            assert_eq!(found, Some(format!("{own}+{link}").as_str()), "{op:?}");
        }
    }
}

#[test]
fn names_and_chart_references_keep_their_links() {
    // beside a link a name keeps its spaces, except next to a call
    let spaced = |link: &str| {
        if link.contains('(') || link.starts_with("[0]!") {
            "*"
        } else {
            " * "
        }
    };
    let links = LINKS.map(|link| format!("{link}{}Data!$A$5", spaced(link)));
    let mut wb = book("1");
    let name = |(index, link): (usize, &String)| DefinedName {
        name: format!("Name{index}"),
        formula: link.clone(),
        local_sheet: None,
        hidden: false,
    };
    wb.defined_names = links.iter().enumerate().map(name).collect();
    let corner = |row| AnchorCell {
        col: 2,
        col_off: 0,
        row,
        row_off: 0,
    };
    wb.sheets[1].charts = vec![SheetChart {
        raw_xml: None,
        part: "xl/charts/chart1.xml".to_owned(),
        drawing: "xl/drawings/drawing1.xml".to_owned(),
        anchor_index: 0,
        anchor: ChartAnchor::TwoCell {
            from: corner(4),
            to: corner(9),
            edit_as: AnchorEditAs::TwoCell,
        },
        refs: ["[1]Data!$A$5:$A$9", "[1]!Rate", "Data!$A$5:$A$9"]
            .map(|formula| ChartRef {
                kind: ChartRefKind::Values,
                formula: formula.to_owned(),
            })
            .to_vec(),
    }];
    let op = Op::InsertRows {
        sheet: SheetId(0),
        at: 0,
        count: 1,
    };
    apply(&mut wb, &op).unwrap();
    for (name, link) in wb.defined_names.iter().zip(LINKS) {
        assert_eq!(name.formula, format!("{link}{}Data!$A$6", spaced(link)));
    }
    let refs = wb.sheets[1].charts[0].refs.iter();
    assert_eq!(
        refs.map(|found| found.formula.as_str()).collect::<Vec<_>>(),
        ["[1]Data!$A$5:$A$9", "[1]!Rate", "Data!$A$6:$A$10"]
    );
}

/// `[0]!Rate` is a name of this workbook, so a name that uses it is rewritten like any other,
/// whatever case its addresses are in.
#[test]
fn a_name_that_uses_a_name_of_its_own_workbook_follows_the_edit() {
    let after_a_row = |(sheets, scope, formula, _): (usize, _, &str, _)| {
        let mut wb = book("1");
        wb.sheets.truncate(sheets);
        wb.defined_names = vec![DefinedName {
            name: "Total".to_owned(),
            formula: formula.to_owned(),
            local_sheet: scope,
            hidden: false,
        }];
        let op = Op::InsertRows {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        };
        apply(&mut wb, &op)
            .map(|_| wb.defined_names[0].formula.clone())
            .map_err(|error| error.to_string())
    };
    let rows = [
        (1, None, "[0]!Rate*$a$5", "[0]!Rate*$A$6"),
        (5, Some(SheetId(0)), "[0]!Rate*$a$5", "[0]!Rate*$A$6"),
        (5, None, "[0]!Rate*Data!$a$5", "[0]!Rate*Data!$A$6"),
        (
            5,
            None,
            "_xlfn.LET(_xlpm.x,Data!$A$5,_xlpm.x*[0]!Rate)",
            "_xlfn.LET(_xlpm.x,Data!$A$6,_xlpm.x*[0]!Rate)",
        ),
    ];
    assert_eq!(
        rows.map(after_a_row),
        rows.map(|(.., moved)| Ok(moved.to_owned()))
    );
}

/// Only a link in a cell stays as it is written. One in a rule made in this session
/// refuses the edit as before, like a name.
#[test]
fn a_rule_with_a_link_still_refuses_the_edit() {
    for formula in [
        "[1]Data!$A$1>1",
        "AND([1]!Rate>1,[1]Jan:Mar!A1)",
        "[0]!Rate>1",
        "Rate>1",
    ] {
        let mut wb = book("1");
        let rule = Op::AddConditionalFormat {
            sheet: SheetId(1),
            range: CellRange::parse_a1("A1:A5").unwrap(),
            kind: "expression".to_owned(),
            operator: None,
            formulas: vec!["1>1".to_owned()],
            format: DifferentialFormat::default(),
        };
        apply(&mut wb, &rule).unwrap();
        wb.sheets[1].conditional_formats[0].rules[0].formulas = vec![formula.to_owned()];
        let op = Op::InsertRows {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        };
        assert!(apply(&mut wb, &op).is_err(), "{formula}");
    }
}

/// Index 0 is this workbook, so its cells do move and the text cannot stay. A call of a
/// function on a sheet of another workbook is refused as before.
#[test]
fn a_reference_with_index_0_and_a_call_on_a_sheet_still_refuse_the_edit() {
    for source in [
        "[0]Data!A5",
        "[0]Jan:Mar!A5",
        "[0]!Rate:[0]!Other",
        "[1]Macro1!Tax(D1)",
        "1+[1]Macro1!Tax (D1)",
    ] {
        let mut wb = book(source);
        let before = wb.clone();
        let op = Op::InsertRows {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        };
        let error = apply(&mut wb, &op).unwrap_err();
        assert!(
            matches!(error, OpError::FormulaNotRewritable { .. }),
            "{source}"
        );
        assert_eq!(wb, before);
    }
}

/// A name that uses a name of its own workbook keeps an argument that was left out.
#[test]
fn an_omitted_argument_beside_a_name_of_the_workbook_stays_omitted() {
    let mut wb = Workbook {
        sheets: vec![Sheet::new("Data"), Sheet::new("Other")],
        ..Workbook::default()
    };
    wb.defined_names = vec![DefinedName {
        name: "Total".to_owned(),
        formula: "IF(IF([0]!Rate,,1)=0,Data!$A$5,Data!$B$5)".to_owned(),
        local_sheet: None,
        hidden: false,
    }];
    let op = Op::InsertRows {
        sheet: SheetId(0),
        at: 0,
        count: 1,
    };
    apply(&mut wb, &op).unwrap();
    assert_eq!(
        wb.defined_names[0].formula,
        "IF(IF([0]!Rate,,1)=0,Data!$A$6,Data!$B$6)"
    );
}
