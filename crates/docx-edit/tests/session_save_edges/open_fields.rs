use std::collections::HashMap;

use docx_edit::{
    CellLoc, EditCtx, EditingDoc, OpResult, RowFormat, RowHeight, TableLocator, TableRange,
    TableReceipt,
};
use yrs::Any;

use super::{SessionSaveError, open, package, paragraph, run};

type Command = fn(&EditingDoc, &EditCtx, &TableLocator) -> OpResult<TableReceipt>;

fn first(table: &TableLocator) -> CellLoc {
    CellLoc::new(table.story.clone(), table.table_index, 0, 0)
}

fn first_cell(table: &TableLocator) -> TableRange {
    TableRange::cell(first(table))
}

fn one(key: &str, value: Any) -> HashMap<String, Any> {
    HashMap::from([(key.to_owned(), value)])
}

const COMMANDS: [(&str, Command); 15] = [
    ("insert_row", |doc, ctx, at| {
        doc.insert_row(ctx, &first(at), true)
    }),
    ("insert_column", |doc, ctx, at| {
        doc.insert_column(ctx, &first(at), true)
    }),
    ("delete_row", |doc, ctx, at| {
        doc.delete_row(ctx, &first_cell(at))
    }),
    ("delete_column", |doc, ctx, at| {
        doc.delete_column(ctx, &first_cell(at))
    }),
    ("delete_table", |doc, ctx, at| doc.delete_table(ctx, at)),
    ("merge_cells", |doc, ctx, at| {
        let second = CellLoc::new(at.story.clone(), at.table_index, 0, 1);
        doc.merge_cells(ctx, &TableRange::new(first(at), second))
    }),
    ("split_cell_grid", |doc, ctx, at| {
        doc.split_cell_grid(ctx, &first(at), Some(1), Some(2))
    }),
    ("set_cell_shading", |doc, ctx, at| {
        doc.set_cell_shading(ctx, &first_cell(at), Some("FF0000"))
    }),
    ("set_cell_text_format", |doc, ctx, at| {
        doc.set_cell_text_format(ctx, &first_cell(at), &one("textDirection", "btLr".into()))
    }),
    ("set_column_widths", |doc, ctx, at| {
        doc.set_column_widths(ctx, at, &[1234.0, 2345.0])
    }),
    ("set_row_formats", |doc, ctx, at| {
        let format = RowFormat {
            height: Some(RowHeight::Exact(500.0)),
            cant_split: Some(true),
        };
        doc.set_row_formats(ctx, at, &[(0, 0, format)])
    }),
    ("set_table_header_rows", |doc, ctx, at| {
        doc.set_table_header_rows(ctx, at, 1)
    }),
    ("set_table_width", |doc, ctx, at| {
        doc.set_table_width(ctx, at, 3210.0)
    }),
    ("fit_table_columns", |doc, ctx, at| {
        doc.fit_table_columns(ctx, at, &[300.0, 400.0])
    }),
    ("set_table_properties", |doc, ctx, at| {
        doc.set_table_properties(ctx, at, &one("justification", "center".into()))
    }),
];

fn control(properties: &str, content: &str) -> String {
    format!("<w:sdt><w:sdtPr>{properties}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>")
}

#[test]
fn a_changed_table_in_an_open_field_of_a_locked_control_saves_as_any_other() {
    let cell = |id: u32, text: &str| {
        let text = paragraph(&format!("2000000{id}"), &run(text));
        format!(r#"<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>{text}</w:tc>"#)
    };
    let table = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>{}{}</w:tr><w:tr>{}{}</w:tr></w:tbl>"#,
        cell(1, "A"),
        cell(2, "B"),
        cell(3, "C"),
        cell(4, "D"),
    );
    let line = |id: &str, text: &str| paragraph(id, &run(text));
    let field = control(
        r#"<w:id w:val="11"/>"#,
        &format!(
            "{}{table}{}",
            line("10000003", "Open"),
            line("10000004", "End")
        ),
    );
    let inside = format!(
        "{}{field}{}",
        line("10000002", "Beside"),
        line("10000005", "Behind")
    );
    let locked = r#"<w:id w:val="9"/><w:lock w:val="contentLocked"/>"#;
    let item = control(r#"<w:id w:val="10"/><w15:repeatingSectionItem/>"#, &inside);
    let group = format!("{locked}<w:group/>");
    let section = format!("{locked}<w15:repeatingSection/>");
    for (held, story) in [
        (table.clone(), "body"),
        (control(locked, &inside), "body:sdt0:sdt0"),
        (control(&group, &inside), "body:sdt0:sdt0"),
        (control(&section, &item), "body:sdt0:sdt0:sdt0"),
    ] {
        let body = format!(
            "{}{held}{}",
            line("10000001", "Before"),
            line("10000006", "After")
        );
        let source = package(&body, false, &[]);
        let at = TableLocator::new(story, 0);
        for (name, command) in COMMANDS {
            let doc = open(&source);
            command(&doc, &EditCtx::local("", ""), &at)
                .unwrap_or_else(|error| panic!("{story} {name}: {error}"));
            // This save writes no changed table, wherever it stands; the editor's save does.
            let saved = doc.save_docx().map(|saved| saved.bytes.len());
            assert!(
                matches!(saved, Err(SessionSaveError::Unsupported(_))),
                "{story} {name}: {saved:?}"
            );
        }
    }
}
