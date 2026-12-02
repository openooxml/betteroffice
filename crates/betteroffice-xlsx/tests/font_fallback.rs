#![cfg(all(feature = "fonts", feature = "raster"))]

use betteroffice_xlsx::fonts::FontSource;
use betteroffice_xlsx::{
    Cell, CellRef, CellValue, Error, FontPolicy, OpenOptions, PngTarget, RenderOptions, Sheet,
    SheetId, SubstitutionReason, Workbook, WorkbookModel,
};
use xlsx_model::{CellFormat, Font};

fn workbook_bytes() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    let mut style = |name: &str| {
        model
            .styles
            .intern_cell_format(&CellFormat {
                font: Font {
                    name: Some(name.into()),
                    ..Default::default()
                },
                ..Default::default()
            })
            .unwrap()
    };
    let cambria = style("Cambria");
    let zapfino = style("Zapfino Imaginary");
    let mut sheet = Sheet::new("Text");
    for (row, (text, style)) in [
        ("Serif", cambria),
        ("More serif", cambria),
        ("Script", zapfino),
        ("\u{65e5}\u{672c}\u{8a9e}", zapfino),
    ]
    .into_iter()
    .enumerate()
    {
        sheet.set_cell(
            CellRef::new(row as u32, 0),
            Cell {
                value: CellValue::Text { value: text.into() },
                style,
                ..Default::default()
            },
        );
    }
    model.sheets.push(sheet);
    Workbook::from_model(model).unwrap().save().unwrap()
}

fn open(source: FontSource) -> Workbook {
    let options = OpenOptions {
        font_source: source,
        ..OpenOptions::default()
    };
    Workbook::open_with_options(&workbook_bytes(), &options).unwrap()
}

fn render(workbook: &Workbook, fonts: FontPolicy) -> Result<betteroffice_xlsx::RenderedPng, Error> {
    workbook.render_png(
        PngTarget::UsedRange { sheet: SheetId(0) },
        &RenderOptions {
            fonts,
            ..Default::default()
        },
    )
}

#[test]
fn a_render_with_no_fonts_succeeds_and_lists_each_stand_in() {
    let rendered = render(&open(FontSource::Backstop), FontPolicy::Fallback).unwrap();
    assert_eq!(&rendered.bytes[..4], b"\x89PNG");
    let listed: Vec<_> = rendered
        .substitutions
        .iter()
        .map(|entry| (entry.requested.as_str(), entry.used.as_str(), entry.runs))
        .collect();
    assert_eq!(
        listed,
        [
            ("Cambria", "Carlito", 2),
            ("Zapfino Imaginary", "Carlito", 2)
        ]
    );
    assert!(
        rendered
            .substitutions
            .iter()
            .all(|entry| entry.reason == SubstitutionReason::Fallback)
    );
}

#[test]
fn strict_with_no_fonts_refuses_the_render() {
    let error = render(&open(FontSource::Backstop), FontPolicy::Strict).unwrap_err();
    assert!(matches!(error, Error::FontUnavailable { .. }), "{error}");
}

#[test]
fn a_family_the_caller_registers_is_not_reported() {
    let mut workbook = open(FontSource::Backstop);
    workbook
        .register_font(
            "Cambria",
            false,
            false,
            include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"),
        )
        .unwrap();
    let rendered = render(&workbook, FontPolicy::Fallback).unwrap();
    let requested: Vec<_> = rendered
        .substitutions
        .iter()
        .map(|entry| entry.requested.as_str())
        .collect();
    assert_eq!(requested, ["Zapfino Imaginary"]);
}

#[cfg(feature = "fonts-latin")]
#[test]
fn bundled_faces_stand_in_with_their_reason() {
    let rendered = render(&open(FontSource::default()), FontPolicy::Strict).unwrap();
    let cambria = rendered
        .substitutions
        .iter()
        .find(|entry| entry.requested == "Cambria")
        .unwrap();
    assert_eq!(cambria.used, "Caladea");
    assert_eq!(cambria.reason, SubstitutionReason::MetricCompatible);
    assert_eq!(cambria.runs, 2);
}

#[test]
fn fonts_used_lists_every_family_with_its_scripts() {
    let needs = open(FontSource::Backstop).fonts_used();
    let families: Vec<_> = needs.iter().map(|need| need.family.as_str()).collect();
    assert_eq!(families, ["Calibri", "Cambria", "Zapfino Imaginary"]);
    let zapfino = needs
        .iter()
        .find(|need| need.family == "Zapfino Imaginary")
        .unwrap();
    assert!(
        zapfino
            .scripts
            .iter()
            .any(|script| script.starts_with("cjk")),
        "{needs:?}"
    );
}
