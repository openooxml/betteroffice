use betteroffice_xlsx::{
    CalculationOptions, CellRef, CellValue, ChartAnchor, DrawCmd, Op, SheetId, SnapshotBudget,
    Viewport, Workbook, WorkbookSnapshotBuilder, WorkbookSnapshotEncoder,
};
#[cfg(feature = "raster")]
use betteroffice_xlsx::{MAX_PIXMAP_DIM, MAX_PIXMAP_PIXELS, RenderOptions};

const FIXTURE: &[u8] = include_bytes!("../../../packages/xlsx/test-fixtures/charts.xlsx");
const UNSUPPORTED: &[u8] =
    include_bytes!("../../../packages/xlsx/test-fixtures/unsupported-charts.xlsx");

#[test]
fn capped_frames_clip_charts_and_their_hits() {
    let workbook = Workbook::open_for_read(FIXTURE).unwrap();
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 1_000_000.0,
        height: 800.0,
    };
    let frame = workbook.display_list(&viewport).unwrap();
    assert!(frame.truncated);
    assert!(!frame.charts.is_empty());
    let bottom = *frame.grid.row_offsets.last().unwrap();
    assert!(
        frame
            .charts
            .iter()
            .all(|chart| chart.clip.y + chart.clip.h <= bottom)
    );
    for chart in &frame.charts {
        let hit = workbook
            .chart_at_point(
                &viewport,
                chart.clip.x + chart.clip.w / 2.0,
                chart.clip.y + chart.clip.h / 2.0,
            )
            .unwrap()
            .unwrap();
        assert!(frame.charts.iter().any(|chart| chart.id == hit.id));
    }
    assert!(
        workbook
            .chart_at_point(&viewport, 10.0, bottom + 1.0)
            .unwrap()
            .is_none()
    );
}

#[cfg(feature = "raster")]
#[test]
fn fixture_covers_anchor_families_display_list_and_raster() {
    let workbook = Workbook::open_for_read(FIXTURE).unwrap();
    let sheet = workbook.model().sheet(SheetId(0)).unwrap();
    assert_eq!(sheet.charts.len(), 4);
    assert!(matches!(
        sheet.charts.first().map(|chart| chart.anchor),
        Some(ChartAnchor::TwoCell { .. })
    ));
    assert!(
        sheet
            .charts
            .iter()
            .any(|chart| matches!(chart.anchor, ChartAnchor::OneCell { .. }))
    );
    assert!(
        sheet
            .charts
            .iter()
            .any(|chart| matches!(chart.anchor, ChartAnchor::Absolute { .. }))
    );

    let display_list = workbook
        .display_list_for(
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 800.0,
                height: 800.0,
            },
        )
        .unwrap();
    assert_eq!(display_list.charts.len(), 4);
    assert!(
        display_list
            .commands
            .iter()
            .any(|command| matches!(command, DrawCmd::Path { .. }))
    );

    let png = workbook
        .render_sheet(
            SheetId(0),
            &RenderOptions {
                max_width: Some(900),
                max_height: Some(900),
                ..RenderOptions::default()
            },
        )
        .unwrap();
    assert!(png.bytes.starts_with(&[0x89, b'P', b'N', b'G']));
}

#[cfg(feature = "raster")]
#[test]
fn stacked_chart_renders_beside_a_refused_chart() {
    let mut parts = ooxml_opc::unzip_parts(UNSUPPORTED).unwrap();
    let (_, chart) = parts
        .iter_mut()
        .find(|(name, _)| name == "xl/charts/chart2.xml")
        .expect("stacked chart part");
    let mut xml = String::from_utf8(chart.clone()).unwrap();
    let prefix = if xml.contains("<c:ser>") { "c:" } else { "" };
    let start = xml.find(&format!("<{prefix}ser>")).unwrap();
    let end = xml[start..].find(&format!("</{prefix}ser>")).unwrap()
        + start
        + format!("</{prefix}ser>").len();
    let second = xml[start..end]
        .replace(
            &format!("<{prefix}idx val=\"0\""),
            &format!("<{prefix}idx val=\"1\""),
        )
        .replace(
            &format!("<{prefix}order val=\"0\""),
            &format!("<{prefix}order val=\"1\""),
        );
    xml.insert_str(end, &second);
    *chart = xml.into_bytes();
    let fixture = ooxml_opc::rezip_parts(&parts).unwrap();
    let workbook = Workbook::open_for_read(&fixture).unwrap();
    assert_eq!(workbook.model().sheet(SheetId(0)).unwrap().charts.len(), 2);

    let display_list = workbook
        .display_list_for(
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 900.0,
                height: 500.0,
            },
        )
        .unwrap();

    let labels = display_list
        .charts
        .iter()
        .map(|chart| chart.label.as_str())
        .collect::<Vec<_>>();
    assert_eq!(
        labels,
        [
            "Revenue on one axis twice, column chart, 1 series, 4 categories, not shown",
            "Revenue stacked, bar chart, 2 series, 4 categories"
        ]
    );
    assert!(display_list.charts[0].placeholder);
    assert!(!display_list.charts[1].placeholder);

    assert!(display_list.commands.iter().any(|command| matches!(
        command,
        DrawCmd::Text { text, chart: false, .. } if &**text == "Quarter"
    )));
    assert!(display_list.grid.row_offsets.len() > 1);
    assert_eq!(
        display_list
            .commands
            .iter()
            .filter(|command| matches!(
                command,
                DrawCmd::FillRect { color, clip: Some(_), .. } if &**color == "#f2f2f2"
            ))
            .count(),
        1
    );
    let bars: Vec<_> = display_list
        .commands
        .iter()
        .filter_map(|command| match command {
            DrawCmd::FillRect {
                x,
                y,
                w,
                h,
                color,
                clip: Some(_),
                ..
            } if matches!(&**color, "#4472C4" | "#ED7D31" | "#A5A5A5" | "#FFC000") => {
                Some((*x, *y, *w, *h))
            }
            _ => None,
        })
        .collect();
    assert_eq!(bars.len(), 8);
    for (&[(x, y, w, h), (x2, y2, w2, h2)], ratio) in
        bars.as_chunks::<2>().0.iter().zip([1.0, 1.5, 1.25, 2.0])
    {
        assert!((x - bars[0].0).abs() < 0.01);
        assert!((w / bars[0].2 - ratio).abs() < 0.01);
        assert!(h > 0.0);
        assert!((x + w - x2).abs() < 0.01);
        assert!((y - y2).abs() < 0.01 && (h - h2).abs() < 0.01);
        assert!((w - w2).abs() < 0.01);
    }

    let png = workbook
        .render_sheet(
            SheetId(0),
            &RenderOptions {
                max_width: Some(900),
                max_height: Some(600),
                ..RenderOptions::default()
            },
        )
        .unwrap();
    assert!(png.bytes.starts_with(&[0x89, b'P', b'N', b'G']));

    let pixels = decode_rgba(&png.bytes);
    assert!(pixels.contains(&[0xf2, 0xf2, 0xf2]));
    assert!(pixels.contains(&[0x44, 0x72, 0xc4]));
    assert!(
        pixels
            .iter()
            .any(|pixel| *pixel != [0xff, 0xff, 0xff] && *pixel != [0xf2, 0xf2, 0xf2])
    );
}

type XmlEdit = dyn Fn(&str) -> String;

#[test]
fn three_d_charts_draw_as_their_flat_families() {
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 800.0,
        height: 800.0,
    };
    let parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    let stacked = |xml: &str| {
        xml.replace(
            r#"<c:grouping val="clustered"/>"#,
            r#"<c:grouping val="stacked"/><c:overlap val="100"/>"#,
        )
    };
    let depth_axis = |xml: &str| {
        xml.replace(
            r#"<c:axId val="1001"/><c:axId val="1002"/>"#,
            r#"<c:axId val="1001"/><c:axId val="1002"/><c:axId val="0"/>"#,
        )
    };
    let cases: [(&str, &str, &XmlEdit, &XmlEdit); 4] = [
        (
            "xl/charts/chart1.xml",
            "barChart",
            &str::to_owned,
            &str::to_owned,
        ),
        ("xl/charts/chart1.xml", "barChart", &stacked, &depth_axis),
        (
            "xl/charts/chart2.xml",
            "lineChart",
            &str::to_owned,
            &str::to_owned,
        ),
        (
            "xl/charts/chart3.xml",
            "pieChart",
            &str::to_owned,
            &str::to_owned,
        ),
    ];
    for (part, plot, flat_edit, deep_edit) in cases {
        // An unturned pie seen from straight above is flat.
        let (tilt, turn) = if plot == "pieChart" {
            (90, 0)
        } else {
            (15, 20)
        };
        let flat_xml = flat_edit(&String::from_utf8(part_of(&parts, part)).unwrap());
        let deep = deep_edit(&flat_xml)
            .replace(
                &format!("c:{plot}>"),
                &format!("c:{}>", plot.replace("Chart", "3DChart")),
            )
            .replacen(
                "<c:plotArea>",
                &format!(
                    r#"<c:view3D><c:rotX val="{tilt}"/><c:rotY val="{turn}"/><c:rAngAx val="1"/></c:view3D><c:plotArea>"#
                ),
                1,
            );
        assert!(
            deep.contains("3DChart>") && deep.contains("<c:view3D>"),
            "{part}"
        );
        let render = |xml: &str| {
            Workbook::open_for_read(&fixture_with(part, xml.as_bytes()))
                .unwrap()
                .display_list_for(SheetId(0), &viewport)
                .unwrap()
        };
        let flat = render(&flat_xml);
        let display_list = render(&deep);
        assert!(
            display_list.charts.iter().all(|chart| !chart.placeholder),
            "{deep}"
        );
        assert_eq!(display_list.commands, flat.commands, "{deep}");
    }
}

#[test]
fn a_three_d_pie_is_drawn_tilted_with_its_side() {
    let part = "xl/charts/chart3.xml";
    let parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    let flat = String::from_utf8(part_of(&parts, part)).unwrap();
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 800.0,
        height: 800.0,
    };
    let outlined_and_plain = |xml: &str| {
        let list = Workbook::open_for_read(&fixture_with(part, xml.as_bytes()))
            .unwrap()
            .display_list_for(SheetId(0), &viewport)
            .unwrap();
        let strokes: Vec<bool> = list
            .commands
            .iter()
            .filter_map(|command| match command {
                DrawCmd::Path { stroke, .. } => Some(stroke.is_some()),
                _ => None,
            })
            .collect();
        let outlined = strokes.iter().filter(|stroke| **stroke).count();
        (outlined, strokes.len() - outlined)
    };
    // The sheet's other charts have paths of their own.
    let (wedges, others) = outlined_and_plain(&flat);
    let (tilted, with_sides) = outlined_and_plain(&flat.replace("c:pieChart>", "c:pie3DChart>"));
    assert!(wedges > 0);
    assert_eq!(tilted, wedges);
    assert!(with_sides > others);
}

#[cfg(feature = "raster")]
fn decode_rgba(bytes: &[u8]) -> Vec<[u8; 3]> {
    let mut reader = png::Decoder::new(std::io::Cursor::new(bytes))
        .read_info()
        .unwrap();
    let mut buffer = vec![0; reader.output_buffer_size().unwrap()];
    let info = reader.next_frame(&mut buffer).unwrap();
    let (pixels, _) = buffer[..info.buffer_size()].as_chunks::<4>();
    pixels
        .iter()
        .map(|pixel| [pixel[0], pixel[1], pixel[2]])
        .collect()
}

const SHOWCASE: &[u8] = include_bytes!("../../../apps/demo/public/showcase.xlsx");

/// showcase.xlsx with its one `twoCellAnchor` repinned `from_row` rows down,
/// keeping the chart's 15-row height. Data stays in A1:F11.
fn showcase_with_chart_at_row(from_row: u32) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(SHOWCASE).unwrap();
    let drawing = parts
        .iter_mut()
        .find(|(name, _)| name == "xl/drawings/drawing1.xml")
        .expect("drawing part");
    drawing.1 = String::from_utf8(drawing.1.clone())
        .unwrap()
        .replace(
            "<xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>",
            &format!("<xdr:row>{from_row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"),
        )
        .replace(
            "<xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>",
            &format!(
                "<xdr:row>{}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>",
                from_row + 15
            ),
        )
        .into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// A chart anchored below the data still grows the default render to take it in.
#[cfg(feature = "raster")]
#[test]
fn a_reachable_chart_grows_the_default_render() {
    let workbook = Workbook::open_for_read(SHOWCASE).unwrap();
    let png = workbook
        .render_sheet(SheetId(0), &RenderOptions::default())
        .unwrap();
    assert_eq!((png.width, png.height), (1044, 340));

    let display_list = workbook
        .display_list_for(
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: png.width as f32,
                height: png.height as f32,
            },
        )
        .unwrap();
    assert_eq!(display_list.charts.len(), 1);
}

/// Where a chart sits may not decide whether a legal sheet renders at all: one
/// parked far below the data is out of frame, and the data still comes out.
#[cfg(feature = "raster")]
#[test]
fn a_chart_parked_far_below_the_data_leaves_the_sheet_renderable() {
    for row in [800, 1_000, 60_000] {
        let bytes = showcase_with_chart_at_row(row);
        let workbook = Workbook::open_for_read(&bytes).unwrap();
        let png = workbook
            .render_sheet(SheetId(0), &RenderOptions::default())
            .unwrap();
        assert!(png.bytes.starts_with(&[0x89, b'P', b'N', b'G']));
        assert_eq!((png.width, png.height), (532, 240), "chart at row {row}");
        assert!(u64::from(png.width) * u64::from(png.height) <= MAX_PIXMAP_PIXELS);
        assert!(png.width.max(png.height) <= MAX_PIXMAP_DIM);
    }
}

/// The frame the default render declines is still the caller's to ask for.
#[test]
fn an_explicit_viewport_still_reaches_a_far_chart() {
    let bytes = showcase_with_chart_at_row(1_000);
    let workbook = Workbook::open_for_read(&bytes).unwrap();
    let display_list = workbook
        .display_list_for(
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 20_000.0,
                width: 1075.0,
                height: 400.0,
            },
        )
        .unwrap();
    assert_eq!(display_list.charts.len(), 1);
    assert!(!display_list.charts[0].placeholder);
}

const CHART_PART: &str = "xl/charts/chart2.xml";
const DRAWING_PART: &str = "xl/drawings/drawing1.xml";

/// `charts.xlsx` with one part's bytes replaced.
fn fixture_with(part: &str, bytes: &[u8]) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    let slot = parts
        .iter_mut()
        .find(|(path, _)| path == part)
        .unwrap_or_else(|| panic!("{part} is not in the fixture"));
    slot.1 = bytes.to_vec();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// Opens a fixture whose chart part carries `bytes` and asserts the workbook is
/// whole apart from that one chart.
fn assert_damaged_chart_is_dropped(bytes: &[u8]) {
    let package = fixture_with(CHART_PART, bytes);
    let workbook = Workbook::open(&package).unwrap();
    let model = workbook.model();
    assert_eq!(model.sheets.len(), 1);
    let sheet = model.sheet(SheetId(0)).unwrap();
    assert_eq!(
        sheet.cell(CellRef::new(0, 0)).map(|cell| &cell.value),
        Some(&CellValue::Text {
            value: "Quarter".to_owned()
        })
    );
    assert_eq!(
        sheet.cell(CellRef::new(4, 1)).map(|cell| &cell.value),
        Some(&CellValue::Number { value: 24.0 })
    );
    assert_eq!(sheet.charts.len(), 3);
    assert!(sheet.charts.iter().all(|chart| chart.part != CHART_PART));

    let display_list = workbook
        .display_list_for(
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 800.0,
                height: 800.0,
            },
        )
        .unwrap();
    assert_eq!(display_list.charts.len(), 3);
    assert!(display_list.commands.iter().any(|command| matches!(
        command,
        DrawCmd::Text { text, chart: false, .. } if &**text == "Quarter"
    )));
}

#[test]
fn a_malformed_chart_part_drops_only_that_chart() {
    assert_damaged_chart_is_dropped(b"<c:chartSpace><c:chart></c:chartSpace>");
}

#[test]
fn an_empty_chart_part_drops_only_that_chart() {
    assert_damaged_chart_is_dropped(b"");
}

#[test]
fn a_doctype_bearing_chart_part_drops_only_that_chart() {
    assert_damaged_chart_is_dropped(
        br#"<?xml version="1.0"?><!DOCTYPE c:chartSpace [<!ENTITY x "y">]><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>"#,
    );
}

#[test]
fn a_truncated_chart_part_drops_only_that_chart() {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    let original = parts
        .iter_mut()
        .find(|(path, _)| path == CHART_PART)
        .map(|(_, bytes)| bytes.clone())
        .unwrap();
    assert_damaged_chart_is_dropped(&original[..original.len() / 2]);
}

#[test]
fn a_binary_chart_part_drops_only_that_chart() {
    assert_damaged_chart_is_dropped(&[0x00, 0xff, 0xfe, 0x01, 0x80, 0x7f]);
}

#[test]
fn an_undeclared_entity_in_a_chart_part_drops_only_that_chart() {
    assert_damaged_chart_is_dropped(
        br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:title>&nbsp;</c:title></c:chart></c:chartSpace>"#,
    );
}

/// A damaged drawing costs every chart it anchors, because anchor positions
/// name themselves by index, but never the sheet.
#[test]
fn a_malformed_drawing_part_drops_every_chart_and_keeps_the_sheet() {
    let package = fixture_with(DRAWING_PART, b"<xdr:wsDr><xdr:twoCellAnchor>");
    let mut workbook = Workbook::open(&package).unwrap();
    let sheet = workbook.model().sheet(SheetId(0)).unwrap();
    assert!(sheet.charts.is_empty());
    assert_eq!(
        sheet.cell(CellRef::new(0, 0)).map(|cell| &cell.value),
        Some(&CellValue::Text {
            value: "Quarter".to_owned()
        })
    );
    #[cfg(feature = "raster")]
    assert!(
        workbook
            .render_sheet(
                SheetId(0),
                &RenderOptions {
                    max_width: Some(900),
                    max_height: Some(900),
                    ..RenderOptions::default()
                },
            )
            .unwrap()
            .bytes
            .starts_with(&[0x89, b'P', b'N', b'G'])
    );

    assert_insert_is_refused(&mut workbook, SheetId(0));
    workbook
        .edit_cell(
            SheetId(0),
            CellRef::new(0, 0),
            "Period",
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = workbook.save().unwrap();
    assert_eq!(
        part_of(&ooxml_opc::unzip_parts(&saved).unwrap(), DRAWING_PART),
        b"<xdr:wsDr><xdr:twoCellAnchor>"
    );
}

/// Refusing to parse a chart part must not stop the package from carrying it.
#[test]
fn an_unparseable_chart_part_survives_a_save_byte_for_byte() {
    const DAMAGED: &[u8] = b"<c:chartSpace><c:chart></c:chartSpace>";
    let package = fixture_with(CHART_PART, DAMAGED);
    let saved = Workbook::open(&package).unwrap().save().unwrap();

    let before = ooxml_opc::unzip_parts(&package).unwrap();
    let after = ooxml_opc::unzip_parts(&saved).unwrap();
    let part_bytes = |parts: &[(String, Vec<u8>)]| {
        parts
            .iter()
            .find(|(path, _)| path == CHART_PART)
            .map(|(_, bytes)| bytes.clone())
            .unwrap()
    };
    assert_eq!(part_bytes(&after), DAMAGED);
    assert_eq!(part_bytes(&after), part_bytes(&before));
    assert_eq!(
        after.iter().map(|(path, _)| path).collect::<Vec<_>>(),
        before.iter().map(|(path, _)| path).collect::<Vec<_>>()
    );
}

const SECOND_DRAWING: &str = "xl/drawings/drawing2.xml";
const DRAWING_RELS: &str = "xl/drawings/_rels/drawing1.xml.rels";
const CONTENT_TYPES: &str = "[Content_Types].xml";

fn part_of(parts: &[(String, Vec<u8>)], path: &str) -> Vec<u8> {
    parts
        .iter()
        .find(|(existing, _)| existing == path)
        .map(|(_, bytes)| bytes.clone())
        .unwrap_or_else(|| panic!("{path} is not in the fixture"))
}

fn set_part(parts: &mut Vec<(String, Vec<u8>)>, path: &str, bytes: Vec<u8>) {
    match parts.iter_mut().find(|(existing, _)| existing == path) {
        Some(slot) => slot.1 = bytes,
        None => parts.push((path.to_owned(), bytes)),
    }
}

/// Rewrites a part's markup through `edit`.
fn rewrite_part(
    parts: &mut Vec<(String, Vec<u8>)>,
    path: &str,
    edit: impl FnOnce(String) -> String,
) {
    let source = String::from_utf8(part_of(parts, path)).unwrap();
    let edited = edit(source.clone());
    assert_ne!(edited, source, "{path} was left as it was");
    set_part(parts, path, edited.into_bytes());
}

/// `charts.xlsx` grown to a second sheet whose own drawing anchors the same four
/// chart parts, that drawing's markup passed through `damage`.
fn shared_chart_parts_fixture(damage: impl FnOnce(String) -> String) -> Vec<(String, Vec<u8>)> {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    let sheet = part_of(&parts, "xl/worksheets/sheet1.xml");
    let drawing = String::from_utf8(part_of(&parts, DRAWING_PART)).unwrap();
    let drawing_rels = part_of(&parts, DRAWING_RELS);
    set_part(&mut parts, "xl/worksheets/sheet2.xml", sheet);
    set_part(
        &mut parts,
        "xl/worksheets/_rels/sheet2.xml.rels",
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing2.xml"/></Relationships>"#.to_vec(),
    );
    set_part(&mut parts, SECOND_DRAWING, damage(drawing).into_bytes());
    set_part(
        &mut parts,
        "xl/drawings/_rels/drawing2.xml.rels",
        drawing_rels,
    );
    rewrite_part(&mut parts, "xl/workbook.xml", |text| {
        text.replace(
            r#"<sheet name="Charts" sheetId="1" r:id="rId1"/>"#,
            r#"<sheet name="Charts" sheetId="1" r:id="rId1"/><sheet name="Second" sheetId="2" r:id="rId2"/>"#,
        )
    });
    rewrite_part(&mut parts, "xl/_rels/workbook.xml.rels", |text| {
        text.replace(
            "</Relationships>",
            r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#,
        )
    });
    rewrite_part(&mut parts, CONTENT_TYPES, |text| {
        text.replace(
            "</Types>",
            r#"<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>"#,
        )
    });
    parts
}

/// `charts.xlsx` with a plain sheet `Spare` after `Charts`, and the first
/// chart's values read from another workbook, a form the save does not
/// rewrite, so that chart is one no save rewrites.
fn external_values_fixture() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    rewrite_part(&mut parts, "xl/charts/chart1.xml", |text| {
        text.replacen(
            "<c:f>Charts!$B$2:$B$5</c:f>",
            "<c:f>[1]Charts!$B$2:$B$5</c:f>",
            1,
        )
    });
    with_second_sheet(parts, "Spare", "<sheetData/>")
}

fn with_second_sheet(mut parts: Vec<(String, Vec<u8>)>, name: &str, data: &str) -> Vec<u8> {
    set_part(
        &mut parts,
        "xl/worksheets/sheet2.xml",
        format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{data}</worksheet>"#
        )
        .into_bytes(),
    );
    rewrite_part(&mut parts, "xl/workbook.xml", |text| {
        text.replace(
            "</sheets>",
            &format!(r#"<sheet name="{name}" sheetId="2" r:id="rId2"/></sheets>"#),
        )
    });
    rewrite_part(&mut parts, "xl/_rels/workbook.xml.rels", |text| {
        text.replace(
            "</Relationships>",
            r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#,
        )
    });
    rewrite_part(&mut parts, CONTENT_TYPES, |text| {
        text.replace(
            "</Types>",
            r#"<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#,
        )
    });
    ooxml_opc::rezip_parts(&parts).unwrap()
}

mod moved_refs {
    use super::*;
    use betteroffice_xlsx::{ChartEdit, ChartMutation, DisplayList};
    use xlsx_parse::{chart_counters, reset_chart_counters};

    const DATA: SheetId = SheetId(1);
    const BAR: &str = "xl/charts/chart1.xml";
    const OPTIONS: CalculationOptions = CalculationOptions { now_serial: None };

    fn insert_row(sheet: SheetId, at: u32) -> Op {
        Op::InsertRows {
            sheet,
            at,
            count: 1,
        }
    }

    fn fixture() -> Vec<u8> {
        let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
        rewrite_part(&mut parts, BAR, |mut xml| {
            let second = xml.match_indices("<c:ser>").nth(1).unwrap().0;
            let end = xml.rfind("</c:ser>").unwrap() + "</c:ser>".len();
            xml.replace_range(second..end, "");
            xml.replace("Charts!$A$2:$A$5", "Data!$C$3:$C$6")
                .replace("Charts!$B$2:$B$5", "Data!$B$3:$B$6")
        });
        let rows = [71, 12, 18, 15, 24, 93]
            .into_iter()
            .enumerate()
            .map(|(i, value)| {
                let row = i + 2;
                let neighbor = 50 - i * 7;
                format!(
                    r#"<row r="{row}"><c r="A{row}"><v>{neighbor}</v></c><c r="B{row}"><v>{value}</v></c><c r="C{row}" t="inlineStr"><is><t>Q{i}</t></is></c></row>"#
                )
            })
            .collect::<String>();
        with_second_sheet(parts, "Data", &format!("<sheetData>{rows}</sheetData>"))
    }

    fn frame(book: &Workbook) -> DisplayList {
        let viewport = Viewport {
            x: 0.0,
            y: 0.0,
            width: 300.0,
            height: 400.0,
        };
        let frame = book.display_list_for(SheetId(0), &viewport).unwrap();
        assert_eq!(frame.charts.len(), 1);
        let bar = &book.sheet(SheetId(0)).unwrap().charts[0];
        assert_eq!(bar.part, BAR);
        assert_eq!(frame.charts[0].id, bar.frame_id());
        frame
    }

    fn commands(book: &Workbook) -> Vec<DrawCmd> {
        let frame = frame(book);
        let chart = &frame.charts[0];
        assert!(!chart.placeholder);
        let commands: Vec<_> = frame
            .commands
            .into_iter()
            .filter(|cmd| match cmd {
                DrawCmd::FillRect { clip: Some(c), .. }
                | DrawCmd::Line { clip: Some(c), .. }
                | DrawCmd::Path { clip: Some(c), .. } => *c == chart.clip,
                DrawCmd::Text { chart: true, .. } => true,
                _ => false,
            })
            .collect();
        assert!(!commands.is_empty());
        commands
    }

    fn assert_reopens(book: &Workbook) -> Vec<DrawCmd> {
        let live = commands(book);
        let reopened = Workbook::open(&book.save().unwrap()).unwrap();
        assert_eq!(live, commands(&reopened));
        assert_eq!(live, commands(book));
        live
    }

    fn changed(op: Op) -> Workbook {
        let mut book = Workbook::open(&fixture()).unwrap();
        assert!(book.apply_ops(vec![op], OPTIONS).unwrap().applied);
        assert!(book.sheet(SheetId(0)).unwrap().charts[0].raw_xml.is_none());
        book
    }

    #[test]
    fn insert_row_above() {
        assert_reopens(&changed(insert_row(DATA, 0)));
    }

    #[test]
    fn delete_row_above() {
        assert_reopens(&changed(Op::DeleteRows {
            sheet: DATA,
            at: 0,
            count: 1,
        }));
    }

    #[test]
    fn delete_row_inside() {
        assert_reopens(&changed(Op::DeleteRows {
            sheet: DATA,
            at: 3,
            count: 1,
        }));
    }

    #[test]
    fn insert_column_before() {
        assert_reopens(&changed(Op::InsertCols {
            sheet: DATA,
            at: 0,
            count: 1,
        }));
    }

    #[test]
    fn rename_then_edit() {
        let mut book = changed(Op::RenameSheet {
            sheet: DATA,
            name: "Renamed".to_owned(),
        });
        let before = commands(&book);
        book.edit_cell(DATA, CellRef::new(2, 1), "96", OPTIONS)
            .unwrap();
        assert_ne!(assert_reopens(&book), before);
    }

    #[test]
    fn insert_row_then_edit() {
        let mut book = changed(insert_row(DATA, 0));
        for (cell, value) in [("F20", "5"), ("B5", "44")] {
            book.edit_cell(DATA, CellRef::parse_a1(cell).unwrap(), value, OPTIONS)
                .unwrap();
            assert_reopens(&book);
        }
    }

    #[test]
    fn insert_row_then_edit_chart_title() {
        let mut book = changed(insert_row(DATA, 0));
        let before = commands(&book);
        let mutation = ChartMutation {
            sheet: SheetId(0),
            chart: 0,
            edit: ChartEdit::SetChartTitle {
                title: Some("New title".into()),
            },
        };
        book.edit_charts(vec![mutation], OPTIONS).unwrap();
        assert!(book.sheet(SheetId(0)).unwrap().charts[0].raw_xml.is_some());
        assert_ne!(assert_reopens(&book), before);
    }

    #[test]
    fn moved_chart_parse_failure_is_cached_per_epoch() {
        let mut parts = ooxml_opc::unzip_parts(&fixture()).unwrap();
        rewrite_part(&mut parts, BAR, |xml| {
            xml.replace("barChart", "surface3DChart")
        });
        let mut book = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
        for _ in 0..2 {
            book.apply_ops(vec![insert_row(DATA, 0)], OPTIONS).unwrap();
            reset_chart_counters();
            assert!(frame(&book).charts[0].placeholder);
            assert!(chart_counters().1 > 0);
            reset_chart_counters();
            assert!(frame(&book).charts[0].placeholder);
            assert_eq!(chart_counters(), (0, 0));
        }
    }

    #[test]
    fn insert_row_then_delete_data_sheet() {
        let mut book = changed(insert_row(DATA, 0));
        let remove = Op::RemoveSheet { index: 1 };
        assert!(book.apply_ops(vec![remove], OPTIONS).unwrap().applied);
        assert_reopens(&book);
    }

    #[test]
    fn insert_row_on_chart_sheet() {
        let mut book = Workbook::open(FIXTURE).unwrap();
        book.edit_cell(SheetId(0), CellRef::new(1, 1), "96", OPTIONS)
            .unwrap();
        book.apply_ops(vec![insert_row(SheetId(0), 0)], OPTIONS)
            .unwrap();
        assert_reopens(&book);
    }

    #[test]
    fn delete_entire_range() {
        let book = changed(Op::DeleteRows {
            sheet: DATA,
            at: 2,
            count: 4,
        });
        let parts = ooxml_opc::unzip_parts(&book.save().unwrap()).unwrap();
        let xml = String::from_utf8(part_of(&parts, BAR)).unwrap();
        assert_eq!(xml.matches("<c:f>#REF!</c:f>").count(), 2);
        assert_eq!(xml.matches(r#"<c:ptCount val="0"/>"#).count(), 2);
        assert_reopens(&book);
    }

    #[test]
    fn undo_redo_insert() {
        let mut book = Workbook::open(&fixture()).unwrap();
        let before = commands(&book);
        book.apply_ops(vec![insert_row(DATA, 3)], OPTIONS).unwrap();
        let after = assert_reopens(&book);
        assert_ne!(before, after);
        assert!(book.undo(OPTIONS).unwrap().applied);
        assert_eq!(commands(&book), before);
        assert!(book.redo(OPTIONS).unwrap().applied);
        assert_eq!(commands(&book), after);
    }
}

/// A chart reading another workbook names no sheet of this one through that
/// reference, so it does not stop deleting a sheet it does not plot; the
/// sheet it does plot stays fenced off, as it was.
#[test]
fn a_chart_reading_another_workbook_does_not_block_deleting_an_unrelated_sheet() {
    let package = external_values_fixture();
    let mut workbook = Workbook::open(&package).unwrap();
    let error = workbook
        .apply_ops(
            vec![Op::RemoveSheet { index: 0 }],
            CalculationOptions::default(),
        )
        .unwrap_err();
    assert!(
        error
            .to_string()
            .contains("references cells this edit would move"),
        "{error}"
    );
    workbook
        .apply_ops(
            vec![Op::RemoveSheet { index: 1 }],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(workbook.model().sheets.len(), 1);
}

/// One anchor row this crate cannot read, which costs the whole drawing.
fn unreadable_anchor(drawing: String) -> String {
    drawing.replacen("<xdr:row>5</xdr:row>", "<xdr:row>not-a-row</xdr:row>", 1)
}

fn assert_insert_is_refused(workbook: &mut Workbook, sheet: SheetId) {
    let error = workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet,
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap_err();
    assert!(
        error
            .to_string()
            .contains("references cells this edit would move"),
        "{error}"
    );
}

fn assert_structural_edits_are_refused(package: &[u8]) {
    let mut workbook = Workbook::open(package).unwrap();
    assert_insert_is_refused(&mut workbook, SheetId(0));
}

/// A drawing this crate declined is one no save rewrites, so every structural
/// edit that would move what its anchors name is refused — on both sheets,
/// because the chart parts it holds are anchored from the other one too and so
/// look modelled.
#[test]
fn a_skipped_drawing_freezes_structural_edits_on_every_sheet() {
    let parts = shared_chart_parts_fixture(unreadable_anchor);
    let package = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut workbook = Workbook::open(&package).unwrap();
    assert_eq!(workbook.model().sheet(SheetId(0)).unwrap().charts.len(), 4);
    assert!(
        workbook
            .model()
            .sheet(SheetId(1))
            .unwrap()
            .charts
            .is_empty()
    );

    assert_insert_is_refused(&mut workbook, SheetId(0));
    assert_insert_is_refused(&mut workbook, SheetId(1));
    let error = workbook
        .apply_ops(
            vec![Op::RemoveSheet { index: 1 }],
            CalculationOptions::default(),
        )
        .unwrap_err();
    assert!(
        error
            .to_string()
            .contains("references cells this edit would move"),
        "{error}"
    );

    workbook
        .edit_cell(
            SheetId(0),
            CellRef::new(0, 0),
            "Period",
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = workbook.save().unwrap();
    let written = ooxml_opc::unzip_parts(&saved).unwrap();
    assert_eq!(
        part_of(&written, SECOND_DRAWING),
        part_of(&parts, SECOND_DRAWING)
    );
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(
        reopened
            .model()
            .sheet(SheetId(0))
            .unwrap()
            .cell(CellRef::new(0, 0))
            .map(|cell| &cell.value),
        Some(&CellValue::Text {
            value: "Period".to_owned()
        })
    );
}

/// A chart part two sheets anchor is rewritten only when both of them want the
/// same bytes out of it. A drawing this crate declined leaves one of the two
/// sheets holding nothing, so that agreement stops being asked for — and an
/// unqualified reference in the shared part would be moved for one sheet while
/// the other one's data stayed where it was.
#[test]
fn a_skipped_drawing_does_not_let_a_shared_chart_be_rewritten_alone() {
    let mut parts = shared_chart_parts_fixture(unreadable_anchor);
    rewrite_part(&mut parts, "xl/charts/chart3.xml", |text| {
        text.replace("Charts!", "")
    });
    let package = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut workbook = Workbook::open(&package).unwrap();
    assert_insert_is_refused(&mut workbook, SheetId(0));
}

/// A chart target outside the conventional layout that no content type claims
/// is in no inventory of the package, so only the decline itself can stop an
/// edit from stranding it.
#[test]
fn a_nonstandard_chart_target_that_cannot_be_read_freezes_structural_edits() {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    parts.retain(|(path, _)| path != CHART_PART);
    set_part(
        &mut parts,
        "xl/custom/badplot.xml",
        b"<c:chartSpace><c:chart></c:chartSpace>".to_vec(),
    );
    rewrite_part(&mut parts, DRAWING_RELS, |text| {
        text.replace("../charts/chart2.xml", "../custom/badplot.xml")
    });
    rewrite_part(&mut parts, CONTENT_TYPES, |text| {
        text.replace(
            r#"<Override PartName="/xl/charts/chart2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>"#,
            "",
        )
    });
    assert_structural_edits_are_refused(&ooxml_opc::rezip_parts(&parts).unwrap());
}

/// The same hole reached the other way: a chart target the package does not
/// hold at all, which nothing walking the parts can ever inventory.
#[test]
fn a_missing_chart_target_freezes_structural_edits() {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    parts.retain(|(path, _)| path != CHART_PART);
    rewrite_part(&mut parts, CONTENT_TYPES, |text| {
        text.replace(
            r#"<Override PartName="/xl/charts/chart2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>"#,
            "",
        )
    });
    assert_structural_edits_are_refused(&ooxml_opc::rezip_parts(&parts).unwrap());
}

/// An anchor that names a chart relationship the drawing rels never resolve,
/// with no chart part or content type left to veto on its behalf, is a frame
/// this crate cannot model, and its drawing is what a save would strand.
#[test]
fn an_anchor_whose_chart_relationship_is_unresolved_freezes_structural_edits() {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    parts.retain(|(path, _)| path != CHART_PART);
    rewrite_part(&mut parts, DRAWING_RELS, |text| {
        text.replace(
            r#"<Relationship Id="rIdChart2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart2.xml"/>"#,
            "",
        )
    });
    rewrite_part(&mut parts, CONTENT_TYPES, |text| {
        text.replace(
            r#"<Override PartName="/xl/charts/chart2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>"#,
            "",
        )
    });
    let package = ooxml_opc::rezip_parts(&parts).unwrap();
    assert_eq!(
        Workbook::open(&package)
            .unwrap()
            .model()
            .sheet(SheetId(0))
            .unwrap()
            .charts
            .len(),
        3
    );
    assert_structural_edits_are_refused(&package);
}

/// A `c:chart` that names no relationship is a frame this crate cannot model
/// either, and with nothing else left to veto on its behalf its drawing must.
#[test]
fn a_chart_element_without_a_relationship_freezes_structural_edits() {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    parts.retain(|(path, _)| path != CHART_PART);
    rewrite_part(&mut parts, DRAWING_PART, |text| {
        text.replace(r#"<c:chart r:id="rIdChart2"/>"#, "<c:chart/>")
    });
    rewrite_part(&mut parts, DRAWING_RELS, |text| {
        text.replace(
            r#"<Relationship Id="rIdChart2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart2.xml"/>"#,
            "",
        )
    });
    rewrite_part(&mut parts, CONTENT_TYPES, |text| {
        text.replace(
            r#"<Override PartName="/xl/charts/chart2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>"#,
            "",
        )
    });
    let package = ooxml_opc::rezip_parts(&parts).unwrap();
    assert_eq!(
        Workbook::open(&package)
            .unwrap()
            .model()
            .sheet(SheetId(0))
            .unwrap()
            .charts
            .len(),
        3
    );
    assert_structural_edits_are_refused(&package);
}

/// A declined chart target that another discovery already inventoried with
/// resolved areas has to be widened to name everything, not left as it was:
/// the pivot reader saw one cell, the chart reader saw nothing it could hold.
#[test]
fn a_declined_target_widens_an_entry_another_reader_resolved() {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    parts.retain(|(path, _)| path != CHART_PART);
    rewrite_part(&mut parts, CONTENT_TYPES, |text| {
        text.replace(
            r#"<Override PartName="/xl/charts/chart2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>"#,
            "",
        )
    });
    const PIVOT: &str = "xl/pivotCache/pivotCacheDefinition1.xml";
    set_part(
        &mut parts,
        PIVOT,
        br#"<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="worksheet"><worksheetSource sheet="Charts" ref="A1"/></cacheSource></pivotCacheDefinition>"#.to_vec(),
    );
    rewrite_part(&mut parts, DRAWING_RELS, |text| {
        text.replace(
            r#"Target="../charts/chart2.xml"/>"#,
            r#"Target="../pivotCache/pivotCacheDefinition1.xml"/>"#,
        )
    });
    rewrite_part(&mut parts, CONTENT_TYPES, |text| {
        text.replace(
            "</Types>",
            r#"<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/></Types>"#,
        )
    });
    let package = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut workbook = Workbook::open(&package).unwrap();
    assert_eq!(workbook.model().sheet(SheetId(0)).unwrap().charts.len(), 3);
    // an insert past A1 moves nothing the pivot named, so only the widened
    // entry can refuse it
    let refused = workbook.apply_ops(
        vec![Op::InsertRows {
            sheet: SheetId(0),
            at: 1,
            count: 1,
        }],
        CalculationOptions::default(),
    );
    assert!(
        refused.is_err(),
        "insert past the pivot's one cell was applied"
    );
}

/// Drawing relationships are reparsed by every real save, so opening over one
/// this crate cannot read would hand back a workbook that accepts an edit and
/// then refuses to write it. The open is where that can still be acted on.
#[test]
fn a_malformed_drawing_relationship_part_fails_the_open() {
    let package = fixture_with(
        DRAWING_RELS,
        b"<Relationships><Relationship></Relationships>",
    );
    assert!(Workbook::open(&package).is_err());
}

/// `charts.xlsx` with a `c:userShapes` part on its first chart: a text box
/// across the chart's bottom edge.
fn user_shapes_fixture(body_properties: &str) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    rewrite_part(&mut parts, "xl/charts/chart1.xml", |xml| {
        xml.replace(
            "</c:chartSpace>",
            r#"<c:userShapes xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdShapes"/></c:chartSpace>"#,
        )
    });
    set_part(
        &mut parts,
        "xl/charts/_rels/chart1.xml.rels",
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdShapes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes" Target="../drawings/drawing9.xml"/></Relationships>"#.to_vec(),
    );
    set_part(
        &mut parts,
        "xl/drawings/drawing9.xml",
        format!(
            r#"<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing">
              <cdr:relSizeAnchor>
                <cdr:from><cdr:x>0.05</cdr:x><cdr:y>0.85</cdr:y></cdr:from>
                <cdr:to><cdr:x>0.95</cdr:x><cdr:y>0.98</cdr:y></cdr:to>
                <cdr:sp macro="" textlink="">
                  <cdr:nvSpPr><cdr:cNvPr id="2" name="TextBox 1"/>
                    <cdr:cNvSpPr txBox="1"/></cdr:nvSpPr>
                  <cdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></cdr:spPr>
                  <cdr:txBody><a:bodyPr {body_properties}/><a:lstStyle/>
                    <a:p><a:r><a:rPr lang="en-US" sz="1000"/><a:t>Low influence</a:t></a:r></a:p>
                  </cdr:txBody>
                </cdr:sp>
              </cdr:relSizeAnchor>
            </c:userShapes>"#
        )
        .into_bytes(),
    );
    rewrite_part(&mut parts, CONTENT_TYPES, |xml| {
        xml.replace(
            "</Types>",
            r#"<Override PartName="/xl/drawings/drawing9.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"/></Types>"#,
        )
    });
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn a_chart_draws_its_user_shapes_inside_its_frame_after_a_snapshot_too() {
    let book = Workbook::open(&user_shapes_fixture(r#"wrap="square""#)).unwrap();
    let budget = SnapshotBudget::new(8, 65536).unwrap();
    let mut encoder = WorkbookSnapshotEncoder::new(&book, None, budget).unwrap();
    let mut builder = WorkbookSnapshotBuilder::new();
    while let Some(chunk) = encoder.next(&book).unwrap() {
        builder.push(&chunk).unwrap();
    }
    while !builder.advance(budget).unwrap().is_ready() {}
    let (restored, _) = builder.finish().unwrap().into_parts();
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 1600.0,
        height: 1200.0,
    };
    for workbook in [&book, &restored] {
        let frame = workbook.display_list_for(SheetId(0), &viewport).unwrap();
        let chart = frame
            .charts
            .iter()
            .find(|chart| {
                chart.id == workbook.model().sheet(SheetId(0)).unwrap().charts[0].frame_id()
            })
            .unwrap();
        let (x, y) = frame
            .commands
            .iter()
            .find_map(|command| match command {
                DrawCmd::Text { text, x, y, .. } if &**text == "Low influence" => Some((*x, *y)),
                _ => None,
            })
            .expect("the user shape's text is drawn");
        assert!(
            x > chart.rect.x && x < chart.rect.x + chart.rect.w * 0.95,
            "{x}"
        );
        assert!(
            y > chart.rect.y + chart.rect.h * 0.85 && y < chart.rect.y + chart.rect.h,
            "{y}"
        );
    }
}

#[test]
fn oversized_user_shape_insets_keep_the_chart_and_text_origin_inside_its_box() {
    let bytes = user_shapes_fixture(r#"wrap="none" lIns="1e45" tIns="1e45""#);
    let workbook = Workbook::open(&bytes).unwrap();
    let frame = workbook
        .display_list_for(
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 1600.0,
                height: 1200.0,
            },
        )
        .unwrap();
    let id = workbook.model().sheet(SheetId(0)).unwrap().charts[0].frame_id();
    let chart = frame.charts.iter().find(|chart| chart.id == id).unwrap();
    assert!(!chart.placeholder);
    let (x, y) = frame
        .commands
        .iter()
        .find_map(|command| match command {
            DrawCmd::Text { text, x, y, .. } if &**text == "Low influence" => Some((*x, *y)),
            _ => None,
        })
        .expect("the user shape's text is drawn");
    let rect = chart.rect;
    assert!((rect.x + rect.w * 0.05..=rect.x + rect.w * 0.95 + 0.001).contains(&x));
    assert!((rect.y + rect.h * 0.85..=rect.y + rect.h * 0.98 + 0.001).contains(&y));
}

#[test]
fn formula_only_series_draw_like_cached_series_without_changing_the_file() {
    const BAR_PART: &str = "xl/charts/chart1.xml";
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    rewrite_part(&mut parts, BAR_PART, |mut xml| {
        for tag in ["strCache", "numCache"] {
            let close = format!("</c:{tag}>");
            while let Some(start) = xml.find(&format!("<c:{tag}>")) {
                let end = xml.find(&close).unwrap() + close.len();
                xml.replace_range(start..end, "");
            }
        }
        xml.replace("<c:cat><c:strRef>", "<c:cat><c:numRef>")
            .replace("</c:strRef></c:cat>", "</c:numRef></c:cat>")
    });
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut book = Workbook::open(&bytes).unwrap();
    let mut cached = Workbook::open(FIXTURE).unwrap();
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 1600.0,
        height: 1200.0,
    };
    let commands = |book: &Workbook| book.display_list(&viewport).unwrap().commands;
    assert_eq!(commands(&book), commands(&cached));
    for workbook in [&mut book, &mut cached] {
        workbook
            .edit_cell(
                SheetId(0),
                CellRef::parse_a1("B2").unwrap(),
                "96",
                CalculationOptions::default(),
            )
            .unwrap();
    }
    let saved = book.save().unwrap();
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(commands(&book), commands(&cached));
    assert_eq!(commands(&reopened), commands(&cached));
    assert_eq!(
        part_of(&ooxml_opc::unzip_parts(&saved).unwrap(), BAR_PART),
        part_of(&parts, BAR_PART)
    );
}
