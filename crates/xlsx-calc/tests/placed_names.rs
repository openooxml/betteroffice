//! ROW, COLUMN, ROWS and COLUMNS over a name that calculates its place.

use xlsx_calc::{rebuild_and_recalc_all, recalc_after};
use xlsx_model::{Cell, CellRef, CellValue, DefinedName, Sheet, SheetId, Workbook};

fn at(a1: &str) -> CellRef {
    CellRef::parse_a1(a1).unwrap()
}

fn number(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn value(value: f64) -> Cell {
    Cell {
        value: number(value),
        ..Cell::default()
    }
}

fn formula(source: &str) -> Cell {
    Cell {
        formula: Some(source.into()),
        ..Cell::default()
    }
}

fn book(formulas: &[(&str, &str)]) -> Workbook {
    let mut sheet = Sheet::new("Sheet1");
    for (a1, source) in formulas {
        sheet.set_cell(at(a1), formula(source));
    }
    let mut data = Sheet::new("Data");
    for (index, a1) in ["A1", "A2", "A3", "A4", "A5"].into_iter().enumerate() {
        data.set_cell(at(a1), value(10.0 * (index + 1) as f64));
    }
    data.set_cell(at("B1"), value(1.0));
    let names = [
        ("Pick", "INDEX(Data!$A$1:$A$5,Data!$B$1)"),
        ("Across", "INDEX(Data!$A$1:$E$1,Data!$B$1)"),
        ("Span", "Data!$A$1:INDEX(Data!$A$1:$A$5,Data!$B$1)"),
        ("Wide", "Data!$A$1:INDEX(Data!$A$1:$E$1,Data!$B$1)"),
        ("Second", "Span"),
        ("Column", "Data!$A$1:$A$5"),
        ("Through", "INDEX(Column,Data!$B$1)"),
        ("Either", "IF(Data!$B$1>2,Data!$A$1:$A$5,Data!$A$1:$A$2)"),
        (
            "Chosen",
            "CHOOSE(Data!$B$1,Data!$A$1:$A$2,Data!$A$1:$A$3,Data!$A$1:$A$5)",
        ),
        ("Doubled", "Data!$A$1:$A$5*2"),
        ("Absolute", "ABS(Data!$A$1:$A$5)"),
    ];
    Workbook {
        sheets: vec![sheet, data],
        defined_names: names
            .map(|(name, formula)| DefinedName {
                name: name.into(),
                formula: formula.into(),
                local_sheet: None,
                hidden: false,
            })
            .into(),
        ..Workbook::default()
    }
}

fn values(book: &Workbook, sheet: usize, formulas: &[(&str, &str)]) -> Vec<CellValue> {
    let value = |(a1, _): &(&str, &str)| book.sheets[sheet].cell(at(a1)).unwrap().value.clone();
    formulas.iter().map(value).collect()
}

#[test]
fn a_changed_position_reaches_what_reads_only_the_place() {
    let formulas = [
        ("C1", "ROW(Pick)"),
        ("C2", "COLUMN(Across)"),
        ("C3", "ROWS(Span)"),
        ("C4", "COLUMNS(Wide)"),
        ("C5", "ROWS(Second)"),
        ("C6", "ROW(Through)"),
        ("C7", "C1*1"),
        ("C8", "INDEX(Data!$A$1:$A$5,ROW(Pick))/10"),
    ];
    let mut book = book(&formulas);
    let (mut graph, _) = rebuild_and_recalc_all(&mut book, None);
    for position in [1.0, 3.0, 2.0, 5.0] {
        book.sheets[1].set_cell(at("B1"), value(position));
        recalc_after(&mut book, &mut graph, &[(SheetId(1), at("B1"))], None);
        let expected = vec![number(position); formulas.len()];
        assert_eq!(values(&book, 0, &formulas), expected);
        rebuild_and_recalc_all(&mut book, None);
        assert_eq!(values(&book, 0, &formulas), expected);
    }
}

/// alone in a cell the size of a chosen range is `#VALUE!`, so what the size
/// follows shows in the graph.
#[test]
fn a_size_follows_the_choice_of_a_name_and_not_its_ranges() {
    let formulas = [("C1", "ROWS(Either)"), ("C2", "ROWS(Chosen)")];
    let mut book = book(&formulas);
    let (graph, _) = rebuild_and_recalc_all(&mut book, None);
    assert_eq!(graph.dependents_of(SheetId(1), at("B1")).count(), 2);
    for cell in ["A1", "A3", "A5"] {
        assert_eq!(graph.dependents_of(SheetId(1), at(cell)).count(), 0);
    }
}

#[test]
fn a_calculated_position_is_calculated_first() {
    let formulas = [("A1", "ROW(Pick)"), ("A2", "ROWS(Second)")];
    let mut book = book(&formulas);
    book.sheets[1].set_cell(at("B1"), formula("Sheet1!Z9+1"));
    book.sheets[0].set_cell(at("Z9"), formula("Data!C1*2"));
    book.sheets[1].set_cell(at("C1"), value(1.0));
    let (mut graph, _) = rebuild_and_recalc_all(&mut book, None);
    assert_eq!(values(&book, 0, &formulas), vec![number(3.0); 2]);
    book.sheets[1].set_cell(at("C1"), value(2.0));
    recalc_after(&mut book, &mut graph, &[(SheetId(1), at("C1"))], None);
    assert_eq!(values(&book, 0, &formulas), vec![number(5.0); 2]);
}

#[test]
fn a_place_inside_the_range_it_is_picked_from_is_no_circle() {
    let formulas = [
        ("A3", "ROW(Pick)"),
        ("A4", "ROWS(Second)"),
        ("A5", "ROW(Column)+ROWS(Column)"),
    ];
    let mut book = book(&[]);
    for (a1, source) in formulas {
        book.sheets[1].set_cell(at(a1), formula(source));
    }
    let (mut graph, result) = rebuild_and_recalc_all(&mut book, None);
    assert!(result.cycle_cells.is_empty());
    assert_eq!(values(&book, 1, &formulas), [1.0, 1.0, 6.0].map(number));
    book.sheets[1].set_cell(at("B1"), value(3.0));
    let result = recalc_after(&mut book, &mut graph, &[(SheetId(1), at("B1"))], None);
    assert!(result.cycle_cells.is_empty());
    assert_eq!(values(&book, 1, &formulas), [3.0, 3.0, 6.0].map(number));
}

#[test]
fn a_size_inside_the_ranges_of_a_computed_name_is_no_circle() {
    let formulas = [
        ("A2", "ROWS(Either)"),
        ("A3", "ROWS(Doubled)"),
        ("A4", "ROWS(Absolute)"),
        ("A5", "_xlfn.LET(_xlpm.s,0,ROWS(Either))"),
    ];
    let mut book = book(&[]);
    for (a1, source) in formulas {
        book.sheets[1].set_cell(at(a1), formula(source));
    }
    let (mut graph, result) = rebuild_and_recalc_all(&mut book, None);
    assert!(result.cycle_cells.is_empty());
    book.sheets[1].set_cell(at("B1"), value(3.0));
    let result = recalc_after(&mut book, &mut graph, &[(SheetId(1), at("B1"))], None);
    assert!(result.cycle_cells.is_empty());
}

#[test]
fn a_changed_value_does_not_reach_what_reads_only_the_place() {
    let formulas = [("C1", "ROW(Pick)"), ("C2", "ROWS(Second)")];
    let mut book = book(&formulas);
    let (graph, _) = rebuild_and_recalc_all(&mut book, None);
    assert_eq!(graph.dependents_of(SheetId(1), at("A2")).count(), 0);
    assert_eq!(graph.dependents_of(SheetId(1), at("B1")).count(), 2);
}
