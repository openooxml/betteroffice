#![cfg(feature = "raster")]

use betteroffice_xlsx::{
    Anchor, Bounds, Cell, CellRange, CellRef, CellValue, DefinedName, EditRequest, LabelLevel,
    LabelOptions, LabelStyle, PngTarget, Region, RenderOptions, RenderedPng, Sheet, SheetId,
    Workbook, WorkbookModel,
};
use serde_json::json;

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

fn aligned_fixture() -> Vec<u8> {
    let xf = |h| xlsx_model::styles::Xf {
        alignment: Some(xlsx_model::styles::Alignment {
            h: Some(h),
            ..Default::default()
        }),
        ..Default::default()
    };
    let mut model = WorkbookModel::default();
    model.styles.cell_xfs = vec![
        xlsx_model::styles::Xf::default(),
        xf(xlsx_model::styles::HAlign::Right),
        xf(xlsx_model::styles::HAlign::Left),
        xf(xlsx_model::styles::HAlign::Center),
    ];
    let mut data = Sheet::new("Data");
    let styled = |value, style| Cell {
        value,
        formula: None,
        style: Some(style),
    };
    data.set_cell(cell("A1"), styled(text("right"), 1));
    data.set_cell(cell("B2"), styled(CellValue::Number { value: 5.0 }, 2));
    data.set_cell(cell("C3"), styled(text("centre"), 3));
    model.sheets.push(data);
    ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap()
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

fn tag_boxes(width: usize, pixels: &[u8], plain: &[u8]) -> Vec<[usize; 4]> {
    let height = pixels.len() / (width * 4);
    let is_fill = |at: usize| pixels[at * 4..at * 4 + 4] != plain[at * 4..at * 4 + 4];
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

fn label_of<'a>(regions: &'a [Region], label: &str) -> &'a Region {
    regions
        .iter()
        .find(|region| region.label == label)
        .unwrap_or_else(|| panic!("no region {label}"))
}

fn tags(workbook: &Workbook, level: LabelLevel, scale: f32) -> (RenderedPng, Vec<[usize; 4]>) {
    let drawn = render(workbook, &options(level, LabelStyle::Tag, scale));
    let mut plain_options = options(level, LabelStyle::Tag, scale);
    plain_options.labels = None;
    let plain = render(workbook, &plain_options);
    let (width, with) = decode(&drawn.bytes);
    let (_, without) = decode(&plain.bytes);
    let boxes = tag_boxes(width, &with, &without);
    (drawn, boxes)
}

fn inside(tag: &[usize; 4], region: &Region) -> bool {
    let b = region.bounds;
    tag[0] as f32 >= b.x - 1.0
        && tag[1] as f32 >= b.y - 1.0
        && tag[2] as f32 <= b.x + b.width + 1.0
        && tag[3] as f32 <= b.y + b.height + 1.0
}

#[test]
fn cells_are_labelled_by_address_with_the_tag_in_the_corner_away_from_the_content() {
    let workbook = open();
    for scale in [1.0, 2.0] {
        let (drawn, boxes) = tags(&workbook, LabelLevel::Cells, scale);
        let mut plain_options = options(LabelLevel::Cells, LabelStyle::Tag, scale);
        plain_options.labels = None;
        assert_eq!(drawn.regions, render(&workbook, &plain_options).regions);
        let labels: Vec<&str> = drawn.regions.iter().map(|r| r.label.as_str()).collect();
        assert_eq!(labels, ["A1", "B2", "C3", "D4", "F8"]);
        assert_eq!(
            label_of(&drawn.regions, "D4").anchor,
            Anchor {
                sheet: SheetId(0),
                range: range("D4:E5")
            }
        );
        assert_eq!(boxes.len(), drawn.regions.len(), "tags overlap");
        for region in &drawn.regions {
            let b = region.bounds;
            let tag = boxes
                .iter()
                .find(|tag| inside(tag, region))
                .unwrap_or_else(|| panic!("no tag inside {} at scale {scale}", region.label));
            assert!(
                tag[1] as f32 <= b.y + 1.5,
                "{} is not at the top",
                region.label
            );
            if region.label == "B2" {
                assert!(
                    tag[0] as f32 <= b.x + 1.5,
                    "the number {} is not tagged at the left",
                    region.label
                );
            } else {
                assert!(
                    tag[2] as f32 >= b.x + b.width - 1.5,
                    "the text {} is not tagged at the right",
                    region.label
                );
            }
            let height = (tag[3] - tag[1]) as f32;
            assert!(
                height <= (b.height * 0.45).max(9.0),
                "{} tag is {height}px on a {}px cell",
                region.label,
                b.height
            );
        }
    }
}

#[test]
fn the_column_and_row_header_tags_stay_in_the_first_cell_and_do_not_overlap() {
    let workbook = open();
    for scale in [1.0, 1.5, 2.0] {
        let (drawn, boxes) = tags(&workbook, LabelLevel::Headers, scale);
        assert_eq!(boxes.len(), drawn.regions.len(), "scale {scale}");
        let first_row = label_of(&drawn.regions, "1").bounds;
        let first_col = label_of(&drawn.regions, "A").bounds;
        for region in &drawn.regions {
            let strip = if region.label.chars().all(|ch| ch.is_ascii_digit()) {
                Bounds {
                    width: first_col.width,
                    ..region.bounds
                }
            } else {
                Bounds {
                    height: first_row.height,
                    ..region.bounds
                }
            };
            let is_row = region.label.chars().all(|ch| ch.is_ascii_digit());
            assert!(
                boxes.iter().any(|tag| {
                    let b = strip;
                    let edge = if is_row {
                        tag[3] as f32 >= b.y + b.height - 1.5
                    } else {
                        tag[1] as f32 <= b.y + 1.5
                    };
                    edge && tag[0] as f32 >= b.x - 1.0
                        && tag[1] as f32 >= b.y - 1.0
                        && tag[2] as f32 <= b.x + b.width + 1.0
                        && tag[3] as f32 <= b.y + b.height + 1.0
                }),
                "no tag in the first cell of {} at scale {scale}",
                region.label
            );
        }
    }
}

#[test]
fn a_tag_grows_with_the_render_scale_and_is_capped_by_its_region() {
    let workbook = open();
    let tallest = |scale: f32| {
        let (drawn, boxes) = tags(&workbook, LabelLevel::Names, scale);
        let tag = boxes.iter().map(|tag| tag[3] - tag[1]).max().unwrap();
        (tag, drawn.regions[0].bounds.height)
    };
    let ((one, h1), (wide, h2), (two, h3)) = (tallest(1.0), tallest(1.5), tallest(2.0));
    assert!(one < wide && wide < two, "{one} {wide} {two}");
    assert!(wide >= 24, "a 1.5x tag is {wide}px tall");
    for (tag, height) in [(one, h1), (wide, h2), (two, h3)] {
        assert!(
            tag as f32 <= height * 0.45,
            "{tag}px tag on a {height}px region"
        );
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

#[test]
fn an_explicit_alignment_decides_the_corner_of_a_cell_tag() {
    let workbook = Workbook::open(&aligned_fixture()).unwrap();
    let (drawn, boxes) = tags(&workbook, LabelLevel::Cells, 2.0);
    for (label, at_left) in [("A1", true), ("B2", false), ("C3", false)] {
        let region = label_of(&drawn.regions, label);
        let b = region.bounds;
        let tag = boxes
            .iter()
            .find(|tag| inside(tag, region))
            .unwrap_or_else(|| panic!("no tag in {label}"));
        assert!(tag[1] as f32 <= b.y + 1.5, "{label} is not at the top");
        if at_left {
            assert!(tag[0] as f32 <= b.x + 1.5, "{label} is not at the left");
        } else {
            assert!(
                tag[2] as f32 >= b.x + b.width - 1.5,
                "{label} is not at the right"
            );
        }
    }
}
