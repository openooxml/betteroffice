use betteroffice_xlsx::{
    CalculationOptions, CellRange, CellRef, DisplayList, DrawCmd, NumberFormatMutation, Op,
    RenderError, SheetChart, SheetId, Viewport, Workbook,
};
use ooxml_drawingml::chart::ChartSpace;
use xlsx_parse::{chart_counters, preserved_chart_space, reset_chart_counters};

const FIXTURE: &[u8] = include_bytes!("../../../packages/xlsx/test-fixtures/charts.xlsx");
const VALUE: CellRef = CellRef {
    row: 1,
    col: 1,
    abs_row: false,
    abs_col: false,
};

fn viewport() -> Viewport {
    Viewport {
        x: 0.0,
        y: 0.0,
        width: 300.0,
        height: 400.0,
    }
}

struct Fixture {
    workbook: Workbook,
    parts: Vec<(String, Vec<u8>)>,
}

impl Fixture {
    fn new() -> Self {
        let mut workbook = Workbook::open(FIXTURE).unwrap();
        workbook
            .apply_ops(
                vec![Op::AddSheet {
                    index: 1,
                    name: "Other".to_owned(),
                }],
                CalculationOptions::default(),
            )
            .unwrap();
        Self {
            workbook,
            parts: ooxml_opc::unzip_parts(FIXTURE).unwrap(),
        }
    }

    fn reference_space(&self, chart: &SheetChart) -> ChartSpace {
        let part = self
            .parts
            .iter()
            .find(|(path, _)| path == &chart.part)
            .unwrap();
        let model = self.workbook.model();
        let owner = &model.sheet(SheetId(0)).unwrap().name;
        let bytes = xlsx_parse::chart_bytes(&part.1, chart, model, owner).unwrap();
        preserved_chart_space(&bytes, model, owner, &model.styles.theme).unwrap()
    }

    fn render(&self, counters: (u64, u64)) -> DisplayList {
        self.render_at(0.0, counters)
    }

    fn render_at(&self, y: f32, counters: (u64, u64)) -> DisplayList {
        let viewport = Viewport { y, ..viewport() };
        reset_chart_counters();
        let actual = self
            .workbook
            .display_list_for(SheetId(0), &viewport)
            .unwrap();
        assert_eq!(chart_counters(), counters);
        assert_eq!(actual.charts.len(), 1);
        assert!(!actual.charts[0].placeholder);
        let reference = xlsx_render::build_display_list_with_charts(
            self.workbook.model(),
            SheetId(0),
            &viewport,
            |chart| Ok::<_, RenderError>(self.reference_space(chart)),
        )
        .unwrap();
        assert_eq!(
            serde_json::to_vec(&actual).unwrap(),
            serde_json::to_vec(&reference).unwrap(),
        );
        actual
    }

    fn edit(&mut self, sheet: SheetId, at: CellRef, input: &str) {
        self.workbook
            .edit_cell(sheet, at, input, CalculationOptions::default())
            .unwrap();
    }

    fn apply(&mut self, op: Op) {
        self.workbook
            .apply_ops(vec![op], CalculationOptions::default())
            .unwrap();
    }

    fn undo(&mut self) {
        assert!(
            self.workbook
                .undo(CalculationOptions::default())
                .unwrap()
                .applied
        );
    }

    fn redo(&mut self) {
        assert!(
            self.workbook
                .redo(CalculationOptions::default())
                .unwrap()
                .applied
        );
    }
}

fn chart_output(frame: &DisplayList) -> Vec<u8> {
    let commands = frame
        .commands
        .iter()
        .filter(|command| {
            matches!(
                command,
                DrawCmd::Path { .. } | DrawCmd::Text { chart: true, .. }
            )
        })
        .collect::<Vec<_>>();
    serde_json::to_vec(&(&frame.charts, commands)).unwrap()
}

fn rename() -> Op {
    Op::RenameSheet {
        sheet: SheetId(0),
        name: "Renamed".to_owned(),
    }
}

fn number_format() -> Op {
    Op::SetRangeNumberFormat {
        sheet: SheetId(0),
        range: CellRange::new(VALUE, VALUE),
        format: NumberFormatMutation::Custom {
            pattern: "0.00%".to_owned(),
        },
    }
}

#[test]
fn warm_viewport_reuses_chart_plan_and_space() {
    let fixture = Fixture::new();
    let first = fixture.render((1, 1));
    let second = fixture.render((0, 0));
    assert_eq!(
        serde_json::to_vec(&first).unwrap(),
        serde_json::to_vec(&second).unwrap(),
    );
}

#[test]
fn unrelated_edits_reuse_chart_space_on_both_sheets() {
    let mut fixture = Fixture::new();
    let before = chart_output(&fixture.render((1, 1)));
    for sheet in [SheetId(0), SheetId(1)] {
        fixture.edit(sheet, CellRef::new(6, 0), "77");
        assert_eq!(chart_output(&fixture.render((0, 0))), before);
    }
}

#[test]
fn referenced_value_edit_redecodes_chart_space() {
    let mut fixture = Fixture::new();
    let before = chart_output(&fixture.render((1, 1)));
    fixture.edit(SheetId(0), VALUE, "96");
    let after = fixture.render((0, 1));
    assert_ne!(chart_output(&after), before);
    let chart = &fixture.workbook.sheet(SheetId(0)).unwrap().charts[0];
    assert_eq!(
        fixture.reference_space(chart).plot_groups[0].series[0].values[0],
        96.0,
    );
    assert_eq!(chart_output(&fixture.render((0, 0))), chart_output(&after));
}

#[test]
fn moved_references_rebuild_once_per_epoch() {
    let mut fixture = Fixture::new();
    let before = chart_output(&fixture.render((1, 1)));
    fixture.apply(Op::InsertRows {
        sheet: SheetId(0),
        at: 0,
        count: 1,
    });
    let moved = chart_output(&fixture.render((1, 1)));
    fixture.render_at(8.0, (0, 0));
    fixture.edit(SheetId(0), CellRef::new(19, 5), "7");
    assert_eq!(chart_output(&fixture.render((1, 1))), moved);
    assert_eq!(chart_output(&fixture.render((0, 0))), moved);
    fixture.undo();
    fixture.undo();
    assert_eq!(chart_output(&fixture.render((0, 0))), before);
}

#[test]
fn referenced_sheet_rename_and_undo_match_uncached_chart() {
    let mut fixture = Fixture::new();
    fixture.edit(SheetId(0), VALUE, "96");
    let before = chart_output(&fixture.render((1, 1)));
    fixture.apply(rename());
    assert_eq!(chart_output(&fixture.render((1, 1))), before);
    fixture.undo();
    assert_eq!(chart_output(&fixture.render((0, 0))), before);
}

#[test]
fn referenced_edit_undo_redo_match_uncached_chart() {
    let mut fixture = Fixture::new();
    let before = chart_output(&fixture.render((1, 1)));
    fixture.edit(SheetId(0), VALUE, "96");
    let edited = chart_output(&fixture.render((0, 1)));
    assert_ne!(edited, before);
    fixture.undo();
    assert_eq!(chart_output(&fixture.render((0, 1))), before);
    fixture.redo();
    assert_eq!(chart_output(&fixture.render((0, 1))), edited);
}

/// The fixture with its first chart as lines that show a blank as `blanks`.
fn line_book(blanks: &str) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    for (name, bytes) in &mut parts {
        if name == "xl/charts/chart1.xml" {
            let bars = String::from_utf8(std::mem::take(bytes)).unwrap();
            assert!(bars.contains("</c:plotArea>") && bars.contains("clustered"));
            let lines = bars
                .replace("c:barChart", "c:lineChart")
                .replace(r#"<c:barDir val="col"/>"#, "")
                .replace("clustered", "standard")
                .replace(
                    "</c:legend>",
                    &format!(r#"</c:legend><c:dispBlanksAs val="{blanks}"/>"#),
                );
            *bytes = lines.into_bytes();
        }
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The line of the first chart, with everything the chart draws beside it.
fn picture(workbook: &Workbook) -> (Vec<u8>, Vec<u8>) {
    let frame = workbook.display_list_for(SheetId(0), &viewport()).unwrap();
    assert!(!frame.charts[0].placeholder);
    let lines = frame.commands.iter();
    let lines = lines.filter(|command| matches!(command, DrawCmd::Line { .. }));
    let lines = serde_json::to_vec(&lines.collect::<Vec<_>>()).unwrap();
    (chart_output(&frame), lines)
}

/// The line chart once `input` stands in its middle cell: the same on the screen, after undo and
/// redo, and in the saved file.
fn drawn_with(book: &[u8], input: &str) -> (Vec<u8>, Vec<u8>) {
    let options = CalculationOptions::default;
    let mut workbook = Workbook::open(book).unwrap();
    let before = picture(&workbook);
    workbook
        .edit_cell(SheetId(0), CellRef::new(2, 1), input, options())
        .unwrap();
    let edited = picture(&workbook);
    assert_ne!(edited, before, "{input}");
    let saved = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(picture(&saved), edited, "{input}");
    assert!(workbook.undo(options()).unwrap().applied);
    assert_eq!(picture(&workbook), before, "{input}");
    assert!(workbook.redo(options()).unwrap().applied);
    assert_eq!(picture(&workbook), edited, "{input}");
    edited
}

/// A line stops at a cleared cell or joins over it as the chart says, and joins over `#N/A`
/// whatever it says. A word and any other error stand at zero.
#[test]
fn a_cleared_cell_and_not_available_show_in_a_line_as_the_chart_says() {
    let [gap, joined, zero] = ["gap", "span", "zero"].map(|blanks| {
        let book = line_book(blanks);
        let drawn = |input: &str| drawn_with(&book, input).1;
        let [number, word, error] = ["0", "pending", "=1/0"].map(drawn);
        assert!(number == word && number == error, "{blanks}");
        (drawn(""), drawn("=NA()"), number)
    });
    assert!(gap.0 != joined.0 && gap.0 != zero.0 && joined.0 != zero.0);
    assert!(
        [&gap.1, &joined.1, &zero.1]
            .iter()
            .all(|line| **line == joined.0)
    );
    assert!(
        [&gap.2, &joined.2, &zero.2]
            .iter()
            .all(|line| **line == zero.0)
    );
}

/// A chart that stores no points is drawn from its cells also when the file is opened with one of
/// them empty.
#[test]
fn a_chart_without_stored_points_opens_with_an_empty_cell() {
    let mut parts = ooxml_opc::unzip_parts(&line_book("gap")).unwrap();
    let (_, chart) = parts
        .iter_mut()
        .find(|(name, _)| name == "xl/charts/chart1.xml")
        .unwrap();
    let mut text = String::from_utf8(std::mem::take(chart)).unwrap();
    for cache in ["strCache", "numCache"] {
        while let Some(from) = text.find(&format!("<c:{cache}>")) {
            let end = format!("</c:{cache}>");
            let to = from + text[from..].find(&end).unwrap() + end.len();
            text.replace_range(from..to, "");
        }
    }
    *chart = text.into_bytes();
    let bare = ooxml_opc::rezip_parts(&parts).unwrap();
    assert_eq!(drawn_with(&bare, "").1, drawn_with(&line_book("gap"), "").1);
}

#[test]
fn referenced_number_format_edit_reuses_chart_space() {
    let mut fixture = Fixture::new();
    let before = chart_output(&fixture.render((1, 1)));
    fixture.apply(number_format());
    assert_eq!(chart_output(&fixture.render((0, 0))), before);
}

#[test]
fn mixed_edits_match_uncached_chart_after_every_step() {
    enum Step {
        Edit(SheetId, CellRef, &'static str),
        Apply(Op),
        Undo,
        Redo,
    }

    let mut fixture = Fixture::new();
    fixture.render((1, 1));
    for (step, counters) in [
        (Step::Edit(SheetId(0), CellRef::new(6, 0), "77"), (0, 0)),
        (Step::Edit(SheetId(0), VALUE, "96"), (0, 1)),
        (
            Step::Edit(SheetId(1), CellRef::new(0, 0), "Other value"),
            (0, 0),
        ),
        (Step::Apply(number_format()), (0, 0)),
        (Step::Apply(rename()), (1, 1)),
        (Step::Undo, (0, 0)),
        (Step::Undo, (0, 0)),
        (Step::Edit(SheetId(0), CellRef::new(1, 0), "Q5"), (0, 1)),
        (Step::Undo, (0, 1)),
        (Step::Redo, (0, 1)),
    ] {
        match step {
            Step::Edit(sheet, at, input) => fixture.edit(sheet, at, input),
            Step::Apply(op) => fixture.apply(op),
            Step::Undo => fixture.undo(),
            Step::Redo => fixture.redo(),
        }
        fixture.render(counters);
    }
}
