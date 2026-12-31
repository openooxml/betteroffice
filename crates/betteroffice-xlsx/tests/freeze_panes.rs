//! What a save writes for the panes of a sheet and the selections in them.

use betteroffice_xlsx::{
    CalculationOptions, CellRef, FreezePane, Op, Sheet, SheetId, Workbook, WorkbookModel,
};
use serde_json::json;

const OPTIONS: CalculationOptions = CalculationOptions { now_serial: None };
const PART: &str = "xl/worksheets/sheet1.xml";
const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const CURSOR: &str = r#"activeCell="C5" sqref="C5""#;

type Frozen = (u32, u32);

fn file(worksheet: &str) -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let (_, part) = parts.iter_mut().find(|(path, _)| path == PART).unwrap();
    *part = worksheet.as_bytes().to_vec();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn with_views(views: &str) -> Vec<u8> {
    file(&format!(
        r#"<worksheet xmlns="{MAIN}"><sheetViews>{views}</sheetViews><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#
    ))
}

fn view(content: &str) -> String {
    format!(r#"<sheetView workbookViewId="0">{content}</sheetView>"#)
}

fn saved(workbook: &Workbook) -> String {
    let parts = ooxml_opc::unzip_parts(&workbook.save().unwrap()).unwrap();
    let (_, part) = parts.into_iter().find(|(path, _)| path == PART).unwrap();
    String::from_utf8(part).unwrap()
}

/// The views of a saved sheet, as they stand between `<sheetViews>` and its end.
fn views(workbook: &Workbook) -> String {
    let xml = saved(workbook);
    let start = xml.find("<sheetViews>").unwrap() + "<sheetViews>".len();
    xml[start..xml.find("</sheetViews>").unwrap()].to_owned()
}

fn freeze((rows, cols): Frozen) -> Op {
    let pane = FreezePane::new(rows, cols, CellRef::new(rows, cols));
    Op::SetFreezePane {
        sheet: SheetId(0),
        pane: (rows + cols > 0).then_some(pane),
    }
}

fn apply(workbook: &mut Workbook, op: Op) {
    workbook.apply_ops(vec![op], OPTIONS).unwrap();
}

fn active_pane(frozen: Frozen) -> &'static str {
    match frozen {
        (0, 0) => "topLeft",
        (0, _) => "topRight",
        (_, 0) => "bottomLeft",
        _ => "bottomRight",
    }
}

fn pane((rows, cols): Frozen) -> String {
    let split = |name, count| match count {
        0 => String::new(),
        _ => format!(r#"{name}="{count}" "#),
    };
    match rows + cols {
        0 => String::new(),
        _ => format!(
            r#"<pane {}{}topLeftCell="{}" activePane="{}" state="frozen"/>"#,
            split("xSplit", cols),
            split("ySplit", rows),
            CellRef::new(rows, cols).to_a1(),
            active_pane((rows, cols)),
        ),
    }
}

/// The cursor in the active pane, as Excel writes it.
fn cursor(frozen: Frozen) -> String {
    match active_pane(frozen) {
        "topLeft" => format!("<selection {CURSOR}/>"),
        pane => format!(r#"<selection pane="{pane}" {CURSOR}/>"#),
    }
}

fn selections(frozen: Frozen) -> String {
    let others = match active_pane(frozen) {
        "bottomRight" => r#"<selection pane="topRight"/><selection pane="bottomLeft"/>"#,
        _ => "",
    };
    format!("{others}{}", cursor(frozen))
}

fn every() -> impl Iterator<Item = Frozen> {
    (0..3).flat_map(|rows| (0..3).map(move |cols| (rows, cols)))
}

/// The view of a sheet that was opened frozen at `from` and is frozen at `to` now.
fn after(from: Frozen, to: Frozen) -> String {
    let stays = (from.0 == 0 || to.0 > 0) && (from.1 == 0 || to.1 > 0);
    let left = match stays {
        true => selections(from),
        false => cursor(to),
    };
    view(&format!("{}{left}", pane(to)))
}

#[test]
fn only_panes_that_exist_keep_a_selection() {
    for from in every() {
        let source = with_views(&view(&format!("{}{}", pane(from), selections(from))));
        for to in every() {
            let mut workbook = Workbook::open(&source).unwrap();
            let opened = saved(&workbook);
            apply(&mut workbook, freeze(to));
            assert_eq!(views(&workbook), after(from, to), "{from:?} to {to:?}");
            let again = Workbook::open(&workbook.save().unwrap()).unwrap();
            let frozen = |workbook: &Workbook| workbook.model().sheets[0].freeze_pane;
            assert_eq!(frozen(&again), frozen(&workbook), "{from:?} to {to:?}");

            workbook.undo(OPTIONS).unwrap();
            assert_eq!(saved(&workbook), opened, "{from:?} to {to:?}, undone");
            workbook.redo(OPTIONS).unwrap();
            assert_eq!(views(&workbook), after(from, to), "{from:?} to {to:?}");
        }
    }
}

/// Saving on the way changes nothing, and in the saved file the cursor goes on from where it was.
#[test]
fn panes_change_again_after_a_save() {
    for from in every() {
        let source = with_views(&view(&format!("{}{}", pane(from), selections(from))));
        for way in every() {
            for to in every() {
                let mut kept = Workbook::open(&source).unwrap();
                apply(&mut kept, freeze(way));
                let file = kept.save().unwrap();
                apply(&mut kept, freeze(to));
                assert_eq!(views(&kept), after(from, to), "{from:?} {way:?} {to:?}");

                let mut reopened = Workbook::open(&file).unwrap();
                apply(&mut reopened, freeze(to));
                let xml = views(&reopened);
                assert!(xml.contains(&pane(to)), "{from:?} {way:?} {to:?}: {xml}");
                assert_eq!(xml.matches(CURSOR).count(), 1, "{xml}");
                for (name, exists) in [
                    ("topRight", to.1 > 0),
                    ("bottomLeft", to.0 > 0),
                    ("bottomRight", to.0 > 0 && to.1 > 0),
                ] {
                    let selection = format!(r#"<selection pane="{name}""#);
                    let count = xml.matches(&selection).count();
                    assert!(
                        count <= usize::from(exists),
                        "{from:?} {way:?} {to:?}: {xml}"
                    );
                }
            }
        }
    }
}

/// Excel names the bottom right pane in a pivot selection whether the sheet has one or not, so that
/// one stays as it is.
#[test]
fn each_view_moves_its_own_cursor() {
    let pivot = r#"<pivotSelection pane="bottomRight" activeRow="3"/>"#;
    let both =
        r#"<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="ACTIVE" state="frozen"/>"#;
    let split = r#"<pane xSplit="2000" ySplit="900" topLeftCell="C4" activePane="topRight"/>"#;
    let at = |cell: &str| format!(r#"activeCell="{cell}" sqref="{cell}""#);
    let source = [
        format!(
            r#"{}<selection pane="topRight" {}/><selection pane="bottomLeft" {}/><selection pane="bottomRight" {}/>{pivot}"#,
            both.replace("ACTIVE", "bottomRight"),
            at("D1"),
            at("A4"),
            at("E5"),
        ),
        format!(
            r#"{}<selection {}/><selection pane="bottomLeft" {}/>"#,
            both.replace("ACTIVE", "bottomLeft"),
            at("A1"),
            at("A7"),
        ),
        format!(
            r#"{split}<selection/><selection pane="topRight" {}/><selection pane="bottomLeft"/><selection pane="bottomRight"/>"#,
            at("G2"),
        ),
    ];
    let source: String = source.iter().map(|content| view(content)).collect();
    let mut workbook = Workbook::open(&with_views(&source)).unwrap();
    let written = |contents: [String; 3], to: Frozen| {
        let view = |content: &String| view(&format!("{}{content}", pane(to)));
        contents.iter().map(view).collect::<String>()
    };

    apply(&mut workbook, freeze((1, 0)));
    let rows = [
        format!(r#"<selection pane="bottomLeft" {}/>{pivot}"#, at("E5")),
        format!(
            r#"<selection {}/><selection pane="bottomLeft" {}/>"#,
            at("A1"),
            at("A7")
        ),
        format!(r#"<selection/><selection pane="bottomLeft" {}/>"#, at("G2")),
    ];
    assert_eq!(views(&workbook), written(rows, (1, 0)));

    apply(&mut workbook, freeze((0, 0)));
    let none = [("E5", pivot), ("A7", ""), ("G2", "")]
        .map(|(cell, after)| format!("<selection {}/>{after}", at(cell)));
    assert_eq!(views(&workbook), written(none, (0, 0)));
}

#[test]
fn a_file_that_names_panes_it_has_not_is_mended() {
    let broken = r#"<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="topRight"/><selection pane="bottomLeft" activeCell="A9" sqref="A9"/><selection pane="bottomRight" activeCell="B2" sqref="B2"/>"#;
    for (to, left) in [
        (
            (2, 0),
            r#"<selection pane="bottomLeft" activeCell="A9" sqref="A9"/>"#,
        ),
        (
            (0, 1),
            r#"<selection pane="topRight" activeCell="A9" sqref="A9"/>"#,
        ),
        ((0, 0), r#"<selection activeCell="A9" sqref="A9"/>"#),
    ] {
        let mut workbook = Workbook::open(&with_views(&view(broken))).unwrap();
        apply(&mut workbook, freeze(to));
        assert_eq!(views(&workbook), view(&format!("{}{left}", pane(to))));
    }
}

#[test]
fn rows_and_columns_leave_the_panes_and_a_prefix_stays() {
    let source = format!(
        r#"<x:worksheet xmlns:x="{MAIN}"><x:sheetViews><x:sheetView workbookViewId="0"><x:pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/><x:selection pane="topRight"/><x:selection pane="bottomLeft"/><x:selection pane="bottomRight" {CURSOR}/></x:sheetView></x:sheetViews><x:sheetData><x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c></x:row></x:sheetData></x:worksheet>"#
    );
    let mut workbook = Workbook::open(&file(&source)).unwrap();
    let request = json!({
        "expectVersion": workbook.version(),
        "steps": [{
            "op": "setFreezePanes",
            "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": "A1" } },
            "rows": 1,
            "columns": 0,
        }],
    });
    let request = serde_json::from_value(request).unwrap();
    assert!(workbook.apply_edits(&request).unwrap().is_ok());
    let sheet = SheetId(0);
    for op in [
        Op::InsertRows {
            sheet,
            at: 0,
            count: 2,
        },
        Op::DeleteCols {
            sheet,
            at: 0,
            count: 1,
        },
    ] {
        apply(&mut workbook, op);
        let xml = saved(&workbook);
        assert!(xml.contains(r#"<x:selection pane="bottomLeft" "#), "{xml}");
        assert_eq!(xml.matches("selection ").count(), 1, "{xml}");
    }
}
