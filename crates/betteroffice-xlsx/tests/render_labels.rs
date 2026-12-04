#![cfg(feature = "raster")]

use betteroffice_xlsx::{
    Anchor, Cell, CellRange, CellRef, CellValue, DefinedName, EditRequest, LabelLevel,
    LabelOptions, LabelStyle, PngTarget, Region, RenderOptions, RenderedPng, Sheet, SheetId,
    Workbook, WorkbookModel,
};
use serde_json::json;

const TAG_FILL: [u8; 4] = [255, 214, 10, 255];

fn cell(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn text(value: &str) -> CellValue {
    CellValue::Text {
        value: value.to_owned(),
    }
}

fn put(sheet: &mut Sheet, address: &str, value: CellValue) {
    sheet.set_cell(
        cell(address),
        Cell {
            value,
            formula: None,
            style: None,
        },
    );
}

fn fixture() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    let mut data = Sheet::new("Data");
    put(&mut data, "A1", text("alpha"));
    put(&mut data, "B2", CellValue::Number { value: 5.0 });
    put(&mut data, "C3", text("gamma alpha"));
    put(&mut data, "D4", text("merged"));
    put(&mut data, "F8", text("far"));
    data.merges.push(CellRange::parse_a1("D4:E5").unwrap());
    model.sheets.push(data);
    model.defined_names.push(DefinedName {
        name: "Totals".into(),
        formula: "Data!$B$2:$C$3".into(),
        local_sheet: None,
        hidden: false,
    });
    model.defined_names.push(DefinedName {
        name: "Offsheet".into(),
        formula: "Other!$A$1".into(),
        local_sheet: None,
        hidden: false,
    });
    ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap()
}

fn open() -> Workbook {
    Workbook::open(&fixture()).unwrap()
}

fn range(address: &str) -> CellRange {
    CellRange::parse_a1(address).unwrap()
}

fn options(level: LabelLevel, style: LabelStyle, scale: f32) -> RenderOptions {
    RenderOptions {
        range: Some(range("A1:H10")),
        scale,
        labels: Some(LabelOptions { level, style }),
        ..RenderOptions::default()
    }
}

fn render(workbook: &Workbook, options: &RenderOptions) -> RenderedPng {
    workbook
        .render_png(
            PngTarget::Range {
                sheet: SheetId(0),
                range: options.range.unwrap(),
            },
            options,
        )
        .unwrap()
}

fn decode(bytes: &[u8]) -> (usize, Vec<u8>) {
    let mut reader = png::Decoder::new(std::io::Cursor::new(bytes))
        .read_info()
        .unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let info = reader.next_frame(&mut pixels).unwrap();
    (info.width as usize, pixels)
}

fn tag_pixels(width: usize, pixels: &[u8], region: &Region) -> usize {
    let b = region.bounds;
    let height = pixels.len() / (width * 4);
    let mut found = 0;
    for y in b.y.floor() as usize..((b.y + b.height).ceil() as usize).min(height) {
        for x in b.x.floor() as usize..((b.x + b.width).ceil() as usize).min(width) {
            if pixels[(y * width + x) * 4..(y * width + x) * 4 + 4] == TAG_FILL {
                found += 1;
            }
        }
    }
    found
}

fn label_of<'a>(regions: &'a [Region], label: &str) -> &'a Region {
    regions
        .iter()
        .find(|region| region.label == label)
        .unwrap_or_else(|| panic!("no region {label}"))
}

#[test]
fn cells_are_labelled_by_address_with_the_label_inside_the_bounds() {
    let workbook = open();
    for scale in [1.0, 2.0] {
        let drawn = render(
            &workbook,
            &options(LabelLevel::Cells, LabelStyle::Both, scale),
        );
        let mut plain_options = options(LabelLevel::Cells, LabelStyle::Both, scale);
        plain_options.labels = None;
        let plain = render(&workbook, &plain_options);
        assert_eq!(drawn.regions, plain.regions);
        let labels: Vec<&str> = drawn.regions.iter().map(|r| r.label.as_str()).collect();
        assert_eq!(labels, ["A1", "B2", "C3", "D4", "F8"]);
        assert_eq!(
            label_of(&drawn.regions, "D4").anchor,
            Anchor {
                sheet: SheetId(0),
                range: range("D4:E5")
            }
        );
        let (width, with) = decode(&drawn.bytes);
        let (_, without) = decode(&plain.bytes);
        for (at, (a, b)) in with.chunks(4).zip(without.chunks(4)).enumerate() {
            if a != b {
                let (x, y) = ((at % width) as f32, (at / width) as f32);
                assert!(drawn.regions.iter().any(|region| {
                    let b = region.bounds;
                    x + 1.0 > b.x && x < b.x + b.width && y + 1.0 > b.y && y < b.y + b.height
                }));
            }
        }
        for region in &drawn.regions {
            assert!(tag_pixels(width, &with, region) > 0, "{}", region.label);
        }
    }
}

#[test]
fn hit_testing_a_regions_centre_returns_its_anchor_and_any_cell_resolves() {
    let workbook = open();
    for scale in [1.0, 1.75] {
        let rendered = render(
            &workbook,
            &options(LabelLevel::Cells, LabelStyle::Tag, scale),
        );
        for region in &rendered.regions {
            let (x, y) = region.bounds.center();
            assert_eq!(
                rendered.hit_test(x, y),
                Some(region.anchor),
                "{}",
                region.label
            );
        }
        let empty = rendered.hit_test(1.0, 1.0).unwrap();
        assert_eq!(empty.range, range("A1"));
        let inside_merge = label_of(&rendered.regions, "D4").bounds;
        let (x, y) = (
            inside_merge.x + inside_merge.width - 2.0,
            inside_merge.y + inside_merge.height - 2.0,
        );
        assert_eq!(rendered.hit_test(x, y).unwrap().range, range("D4:E5"));
        assert_eq!(rendered.hit_test(-1.0, 4.0), None);
        assert_eq!(rendered.hit_test(rendered.width as f32 + 1.0, 4.0), None);
        assert_eq!(rendered.hit_test(f32::NAN, 4.0), None);
    }
}

#[test]
fn a_range_that_starts_inside_the_sheet_hits_the_right_cell() {
    let workbook = open();
    let windowed = RenderOptions {
        range: Some(range("C3:H10")),
        ..options(LabelLevel::Cells, LabelStyle::Tag, 1.5)
    };
    let rendered = render(&workbook, &windowed);
    let labels: Vec<&str> = rendered.regions.iter().map(|r| r.label.as_str()).collect();
    assert_eq!(labels, ["C3", "D4", "F8"]);
    for region in &rendered.regions {
        let (x, y) = region.bounds.center();
        assert_eq!(rendered.hit_test(x, y), Some(region.anchor));
    }
}

#[test]
fn headers_label_each_column_and_row() {
    let workbook = open();
    let rendered = render(
        &workbook,
        &options(LabelLevel::Headers, LabelStyle::Both, 1.0),
    );
    let labels: Vec<&str> = rendered.regions.iter().map(|r| r.label.as_str()).collect();
    assert_eq!(&labels[..8], ["A", "B", "C", "D", "E", "F", "G", "H"]);
    assert_eq!(labels[8], "1");
    assert_eq!(labels.len(), 8 + 10);
    let column = label_of(&rendered.regions, "B");
    assert_eq!(column.anchor.range.start.col, 1);
    assert_eq!(column.anchor.range.end.col, 1);
    assert_eq!(column.anchor.range.start.row, 0);
    let row = label_of(&rendered.regions, "7");
    assert_eq!(row.anchor.range.start.row, 6);
    assert_eq!(row.anchor.range.start.col, 0);
    assert_ne!(
        rendered.bytes,
        render(
            &workbook,
            &RenderOptions {
                range: Some(range("A1:H10")),
                ..RenderOptions::default()
            }
        )
        .bytes
    );
}

#[test]
fn defined_names_that_refer_to_the_sheet_are_labelled() {
    let workbook = open();
    let rendered = render(
        &workbook,
        &options(LabelLevel::Names, LabelStyle::Outline, 1.0),
    );
    assert_eq!(rendered.regions.len(), 1);
    assert_eq!(rendered.regions[0].label, "n1");
    assert_eq!(rendered.regions[0].anchor.range, range("B2:C3"));
}

#[test]
fn replacing_text_at_a_hit_test_result_applies() {
    let mut workbook = open();
    let rendered = render(&workbook, &options(LabelLevel::Cells, LabelStyle::Tag, 1.0));
    let region = label_of(&rendered.regions, "C3");
    let (x, y) = region.bounds.center();
    let anchor = rendered.hit_test(x, y).unwrap();
    let target = workbook.range_target(&anchor).unwrap();
    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": workbook.version(),
        "steps": [{
            "op": "replaceText",
            "target": target,
            "query": "alpha",
            "replacement": "omega",
            "entireCell": false,
            "lookIn": "values",
        }],
    }))
    .unwrap();
    workbook
        .apply_edits(&request)
        .unwrap()
        .expect("the batch applies");
    let stored = workbook
        .sheet(SheetId(0))
        .unwrap()
        .cell(cell("C3"))
        .unwrap();
    assert_eq!(stored.value, text("gamma omega"));
    let untouched = workbook
        .sheet(SheetId(0))
        .unwrap()
        .cell(cell("A1"))
        .unwrap();
    assert_eq!(untouched.value, text("alpha"));
}
