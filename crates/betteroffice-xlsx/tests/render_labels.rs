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

fn tag_boxes(width: usize, pixels: &[u8]) -> Vec<[usize; 4]> {
    let height = pixels.len() / (width * 4);
    let is_fill = |at: usize| pixels[at * 4..at * 4 + 4] == TAG_FILL;
    let mut seen = vec![false; width * height];
    let mut boxes = Vec::new();
    for start in 0..width * height {
        if seen[start] || !is_fill(start) {
            continue;
        }
        seen[start] = true;
        let mut found = [width, height, 0, 0];
        let mut pending = vec![start];
        while let Some(at) = pending.pop() {
            let (x, y) = (at % width, at / width);
            found = [
                found[0].min(x),
                found[1].min(y),
                found[2].max(x + 1),
                found[3].max(y + 1),
            ];
            for (nx, ny) in [
                (x.wrapping_sub(1), y),
                (x + 1, y),
                (x, y.wrapping_sub(1)),
                (x, y + 1),
            ] {
                if nx < width && ny < height && !seen[ny * width + nx] && is_fill(ny * width + nx) {
                    seen[ny * width + nx] = true;
                    pending.push(ny * width + nx);
                }
            }
        }
        boxes.push(found);
    }
    let all = boxes.clone();
    boxes.retain(|tag| {
        !all.iter().any(|other| {
            other != tag
                && other[0] <= tag[0]
                && other[1] <= tag[1]
                && other[2] >= tag[2]
                && other[3] >= tag[3]
        })
    });
    boxes
}

fn gap_between(tag: &[usize; 4], region: &Region) -> f32 {
    let b = region.bounds;
    let dx = (b.x - tag[2] as f32)
        .max(tag[0] as f32 - (b.x + b.width))
        .max(0.0);
    let dy = (b.y - tag[3] as f32)
        .max(tag[1] as f32 - (b.y + b.height))
        .max(0.0);
    dx.hypot(dy)
}

fn covers(tag: &[usize; 4], region: &Region) -> bool {
    let b = region.bounds;
    (tag[0] as f32) < b.x + b.width - 1.0
        && (tag[2] as f32) > b.x + 1.0
        && (tag[1] as f32) < b.y + b.height - 1.0
        && (tag[3] as f32) > b.y + 1.0
}

fn assert_tags_sit_beside_their_regions(
    width: usize,
    pixels: &[u8],
    regions: &[Region],
    scale: f32,
) {
    let boxes = tag_boxes(width, pixels);
    assert_eq!(boxes.len(), regions.len(), "tags overlap or are missing");
    let reach = 6.0 * 9.0 * (scale * 2.0).round();
    for region in regions {
        assert!(
            boxes.iter().any(|tag| gap_between(tag, region) <= reach),
            "no tag near {}",
            region.label
        );
    }
}

fn label_of<'a>(regions: &'a [Region], label: &str) -> &'a Region {
    regions
        .iter()
        .find(|region| region.label == label)
        .unwrap_or_else(|| panic!("no region {label}"))
}

#[test]
fn cells_are_labelled_by_address_with_the_tag_beside_the_cell() {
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
        assert_tags_sit_beside_their_regions(width, &with, &drawn.regions, scale);
    }
}

#[test]
fn a_tag_leaves_a_cell_with_room_uncovered() {
    let workbook = open();
    for scale in [1.0, 2.0] {
        let drawn = render(
            &workbook,
            &options(LabelLevel::Cells, LabelStyle::Tag, scale),
        );
        let (width, pixels) = decode(&drawn.bytes);
        let boxes = tag_boxes(width, &pixels);
        let cell = label_of(&drawn.regions, "C3");
        assert!(
            boxes.iter().all(|tag| !covers(tag, cell)),
            "a tag covers C3 at scale {scale}"
        );
    }
}

#[test]
fn the_column_and_row_header_tags_at_the_corner_do_not_overlap() {
    let workbook = open();
    for scale in [1.0, 1.5, 2.0] {
        let drawn = render(
            &workbook,
            &options(LabelLevel::Headers, LabelStyle::Tag, scale),
        );
        let (width, pixels) = decode(&drawn.bytes);
        assert_tags_sit_beside_their_regions(width, &pixels, &drawn.regions, scale);
    }
}

#[test]
fn a_tag_grows_with_the_render_scale() {
    let workbook = open();
    let tallest = |scale: f32| {
        let drawn = render(
            &workbook,
            &options(LabelLevel::Cells, LabelStyle::Tag, scale),
        );
        let (width, pixels) = decode(&drawn.bytes);
        tag_boxes(width, &pixels)
            .iter()
            .map(|tag| tag[3] - tag[1])
            .max()
            .unwrap()
    };
    let (one, wide, two) = (tallest(1.0), tallest(1.5), tallest(2.0));
    assert!(one < wide && wide < two, "{one} {wide} {two}");
    assert!(wide >= 24, "a 1.5x tag is {wide}px tall");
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
