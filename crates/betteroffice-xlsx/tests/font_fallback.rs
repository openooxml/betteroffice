#![cfg(all(feature = "fonts", feature = "raster"))]

use betteroffice_xlsx::fonts::FontSource;
use betteroffice_xlsx::{
    Cell, CellRef, CellValue, Error, FontPolicy, OpenOptions, PngTarget, RenderOptions, Sheet,
    SheetId, SubstitutionReason, Viewport, Workbook, WorkbookModel,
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
fn strict_viewport_png_refuses_a_missing_family() {
    let error = open(FontSource::Backstop)
        .render_png(
            PngTarget::Viewport {
                sheet: SheetId(0),
                viewport: Viewport {
                    x: 0.0,
                    y: 0.0,
                    width: 128.0,
                    height: 64.0,
                },
            },
            &RenderOptions {
                fonts: FontPolicy::Strict,
                ..Default::default()
            },
        )
        .unwrap_err();
    assert!(matches!(error, Error::FontUnavailable { .. }), "{error}");
}

#[test]
fn strict_render_sheet_refuses_a_missing_family() {
    let error = open(FontSource::Backstop)
        .render_sheet(
            SheetId(0),
            &RenderOptions {
                fonts: FontPolicy::Strict,
                ..Default::default()
            },
        )
        .unwrap_err();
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

fn styled_bytes(name: &str, bold: bool) -> Vec<u8> {
    let mut model = WorkbookModel::default();
    let style = model
        .styles
        .intern_cell_format(&CellFormat {
            font: Font {
                name: Some(name.into()),
                bold,
                ..Default::default()
            },
            ..Default::default()
        })
        .unwrap();
    let mut sheet = Sheet::new("Text");
    sheet.set_cell(
        CellRef::new(0, 0),
        Cell {
            value: CellValue::Text {
                value: "Bold".into(),
            },
            style,
            ..Default::default()
        },
    );
    model.sheets.push(sheet);
    Workbook::from_model(model).unwrap().save().unwrap()
}

fn backstop_options() -> OpenOptions {
    OpenOptions {
        font_source: FontSource::Backstop,
        ..OpenOptions::default()
    }
}

#[test]
fn strict_after_a_fallback_render_still_refuses() {
    let workbook = open(FontSource::Backstop);
    render(&workbook, FontPolicy::Fallback).unwrap();
    let error = render(&workbook, FontPolicy::Strict).unwrap_err();
    assert!(matches!(error, Error::FontUnavailable { .. }), "{error}");
    assert_eq!(
        render(&workbook, FontPolicy::Fallback)
            .unwrap()
            .substitutions
            .len(),
        2
    );
}

#[test]
fn a_regular_face_does_not_hide_the_missing_bold_one() {
    let mut workbook =
        Workbook::open_with_options(&styled_bytes("Cambria", true), &backstop_options()).unwrap();
    workbook
        .register_font(
            "Cambria",
            false,
            false,
            include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"),
        )
        .unwrap();
    let error = render(&workbook, FontPolicy::Strict).unwrap_err();
    assert!(matches!(error, Error::FontUnavailable { .. }), "{error}");
    let rendered = render(&workbook, FontPolicy::Fallback).unwrap();
    assert_eq!(rendered.substitutions.len(), 1);
    assert_eq!(rendered.substitutions[0].requested, "Cambria");
}

#[test]
fn exports_with_supplied_faces_honour_the_policy_and_report() {
    let workbook = open(FontSource::Backstop);
    let target = PngTarget::UsedRange { sheet: SheetId(0) };
    let strict = RenderOptions {
        fonts: FontPolicy::Strict,
        ..Default::default()
    };
    let error = workbook
        .render_png_with_faces(target.clone(), &strict, Some(&[]))
        .unwrap_err();
    assert!(matches!(error, Error::FontUnavailable { .. }), "{error}");
    let rendered = workbook
        .render_png_with_faces(target, &RenderOptions::default(), Some(&[]))
        .unwrap();
    let requested: Vec<_> = rendered
        .substitutions
        .iter()
        .map(|entry| entry.requested.as_str())
        .collect();
    assert_eq!(requested, ["Cambria", "Zapfino Imaginary"]);
}

fn rich_bytes(strings: &str) -> Vec<u8> {
    let sheet = r#"<row r="1"><c r="A1" t="s"><v>0</v></c></row>"#;
    let mut parts = xlsx_parse::serialize_workbook(&WorkbookModel {
        sheets: vec![Sheet::new("Data")],
        ..WorkbookModel::default()
    })
    .unwrap();
    parts
        .iter_mut()
        .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
        .unwrap()
        .1 = format!("<worksheet><sheetData>{sheet}</sheetData></worksheet>").into_bytes();
    let items = format!("<sst>{strings}</sst>").into_bytes();
    match parts
        .iter_mut()
        .find(|(path, _)| path == "xl/sharedStrings.xml")
    {
        Some(part) => part.1 = items,
        None => parts.push(("xl/sharedStrings.xml".into(), items)),
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn fonts_used_includes_rich_text_run_families() {
    let bytes = rich_bytes(r#"<si><r><rPr><rFont val="Garamond"/></rPr><t>Rich</t></r></si>"#);
    let workbook = Workbook::open_with_options(&bytes, &backstop_options()).unwrap();
    let families: Vec<_> = workbook
        .fonts_used()
        .into_iter()
        .map(|need| need.family)
        .collect();
    assert!(
        families.iter().any(|family| family == "Garamond"),
        "{families:?}"
    );
}

fn strict_export(bytes: &[u8]) -> Result<betteroffice_xlsx::RenderedPng, Error> {
    let workbook = Workbook::open_with_options(bytes, &backstop_options()).unwrap();
    let garamond = betteroffice_xlsx::PngFontFace {
        family: "Garamond",
        bold: false,
        italic: false,
        bytes: include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"),
    };
    workbook.render_png_with_faces(
        PngTarget::UsedRange { sheet: SheetId(0) },
        &RenderOptions {
            fonts: FontPolicy::Strict,
            ..Default::default()
        },
        Some(&[garamond]),
    )
}

#[test]
fn a_run_covering_the_whole_cell_does_not_need_the_base_font() {
    let bytes = rich_bytes(r#"<si><r><rPr><rFont val="Garamond"/></rPr><t>Rich</t></r></si>"#);
    strict_export(&bytes).unwrap();
}

#[test]
fn a_partial_run_still_needs_the_base_font() {
    let bytes = rich_bytes(
        r#"<si><r><rPr><rFont val="Garamond"/></rPr><t>Ri</t></r><r><t>ch</t></r></si>"#,
    );
    let error = strict_export(&bytes).unwrap_err();
    assert!(matches!(error, Error::FontUnavailable { .. }), "{error}");
}

#[test]
fn a_registered_run_font_covering_the_cell_renders_strict() {
    let bytes = rich_bytes(r#"<si><r><rPr><rFont val="Garamond"/></rPr><t>Rich</t></r></si>"#);
    let mut workbook = Workbook::open_with_options(&bytes, &backstop_options()).unwrap();
    workbook
        .register_font(
            "Garamond",
            false,
            false,
            include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"),
        )
        .unwrap();
    render(&workbook, FontPolicy::Strict).unwrap();
}

#[test]
fn a_registered_run_font_still_needs_an_uncovered_base_font() {
    let bytes = rich_bytes(
        r#"<si><r><rPr><rFont val="Garamond"/></rPr><t>Ri</t></r><r><t>ch</t></r></si>"#,
    );
    let mut workbook = Workbook::open_with_options(&bytes, &backstop_options()).unwrap();
    workbook
        .register_font(
            "Garamond",
            false,
            false,
            include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"),
        )
        .unwrap();
    let error = render(&workbook, FontPolicy::Strict).unwrap_err();
    assert!(matches!(error, Error::FontUnavailable { .. }), "{error}");
}

#[test]
fn strict_renders_the_embedded_carlito_face() {
    let workbook =
        Workbook::open_with_options(&styled_bytes("Carlito", false), &backstop_options()).unwrap();
    let rendered = render(&workbook, FontPolicy::Strict).unwrap();
    assert!(rendered.substitutions.is_empty());
}

#[cfg(feature = "fonts-cjk")]
#[test]
fn a_fallback_render_of_other_text_does_not_refuse_a_later_strict_render() {
    use betteroffice_xlsx::fonts::{BundledFontOptions, FontPack};
    let cjk_only = || {
        let options = OpenOptions {
            font_source: FontSource::Bundled(BundledFontOptions {
                packs: vec![FontPack::Cjk],
                base_url: None,
            }),
            ..OpenOptions::default()
        };
        Workbook::open_with_options(&workbook_bytes(), &options).unwrap()
    };
    let cell = |workbook: &Workbook, row, fonts| {
        let at = CellRef::new(row, 0);
        workbook.render_png(
            PngTarget::Range {
                sheet: SheetId(0),
                range: betteroffice_xlsx::CellRange::new(at, at),
            },
            &RenderOptions {
                fonts,
                ..Default::default()
            },
        )
    };
    let fresh = cell(&cjk_only(), 3, FontPolicy::Strict).unwrap();
    let workbook = cjk_only();
    cell(&workbook, 2, FontPolicy::Fallback).unwrap();
    let after = cell(&workbook, 3, FontPolicy::Strict).unwrap();
    assert_eq!(after.substitutions, fresh.substitutions);
    assert!(cell(&workbook, 2, FontPolicy::Strict).is_err());
}

#[cfg(feature = "fonts-latin")]
#[test]
fn aptos_narrow_draws_its_numbers_and_signs_as_calibri_does() {
    let png = |family: &str, value: CellValue| {
        let mut model = WorkbookModel::default();
        let style = model
            .styles
            .intern_cell_format(&CellFormat {
                font: Font {
                    name: Some(family.into()),
                    ..Default::default()
                },
                number_format: xlsx_model::NumberFormat::Builtin { id: 3 },
                ..Default::default()
            })
            .unwrap();
        let mut sheet = Sheet::new("Text");
        sheet.set_cell(
            CellRef::new(0, 0),
            Cell {
                value,
                style,
                ..Default::default()
            },
        );
        model.sheets.push(sheet);
        let bytes = Workbook::from_model(model).unwrap().save().unwrap();
        let workbook = Workbook::open_with_options(&bytes, &OpenOptions::default()).unwrap();
        render(&workbook, FontPolicy::Fallback).unwrap().bytes
    };
    let text = |value: &str| CellValue::Text {
        value: value.into(),
    };
    for value in [
        CellValue::Number { value: 1234567.0 },
        text("\u{25b2} \u{25a0} \u{251c}"),
    ] {
        assert!(
            png("Aptos Narrow", value.clone()) == png("Calibri", value.clone()),
            "{value:?}"
        );
    }
    assert!(png("Aptos Narrow", text("\u{25b2}")) != png("Aptos Narrow", text("\u{e000}")));
}
