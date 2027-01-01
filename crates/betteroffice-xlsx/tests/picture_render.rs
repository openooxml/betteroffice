use betteroffice_xlsx::{
    CalculationOptions, CellInput, CellRange, CellRef, DisplayList, DrawCmd, EditHistory,
    EditOperation, EditRequest, EditStep, GridGeometry, Op, PrintMetrics, ProposalEditInput,
    ProposalRequest, RangeAddress, RangeTarget, SheetId, Viewport, Workbook,
};
use xlsx_model::PictureContent;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const DOC_RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MEDIA: &str = "xl/media/image1.png";

fn relationships(entries: &[(&str, &str, &str)]) -> String {
    let entries: String = entries
        .iter()
        .map(|(id, kind, target)| {
            format!(r#"<Relationship Id="{id}" Type="{DOC_RELS}/{kind}" Target="{target}"/>"#)
        })
        .collect();
    format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="{RELS}">{entries}</Relationships>"#
    )
}

fn marker(tag: &str, col: u32, row: u32) -> String {
    format!(
        "<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{tag}>"
    )
}

fn picture(hidden: bool) -> String {
    let hidden = if hidden { r#" hidden="1""# } else { "" };
    format!(
        r#"<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"{hidden}/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rIdImage"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/>"#
    )
}

fn two_cell(from: (u32, u32), to: (u32, u32), hidden: bool) -> String {
    format!(
        "<xdr:twoCellAnchor>{}{}{}</xdr:twoCellAnchor>",
        marker("from", from.0, from.1),
        marker("to", to.0, to.1),
        picture(hidden)
    )
}

fn red_png() -> Vec<u8> {
    let mut bytes = Vec::new();
    let mut encoder = png::Encoder::new(&mut bytes, 1, 1);
    encoder.set_color(png::ColorType::Rgba);
    encoder.set_depth(png::BitDepth::Eight);
    let mut writer = encoder.write_header().unwrap();
    writer.write_image_data(&[255, 0, 0, 255]).unwrap();
    writer.finish().unwrap();
    bytes
}

/// One sheet whose drawing holds `anchors`, each embedding the red PNG.
fn package(anchors: &str) -> Vec<u8> {
    let parts = [
        (
            "[Content_Types].xml",
            r#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            relationships(&[("rId1", "officeDocument", "xl/workbook.xml")]),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="{MAIN}" xmlns:r="{DOC_RELS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            relationships(&[("rId1", "worksheet", "worksheets/sheet1.xml")]),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="{MAIN}" xmlns:r="{DOC_RELS}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><drawing r:id="rIdDrawing"/></worksheet>"#
            ),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            relationships(&[("rIdDrawing", "drawing", "../drawings/drawing1.xml")]),
        ),
        (
            "xl/drawings/drawing1.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{DOC_RELS}">{anchors}</xdr:wsDr>"#
            ),
        ),
        (
            "xl/drawings/_rels/drawing1.xml.rels",
            relationships(&[("rIdImage", "image", "../media/image1.png")]),
        ),
    ];
    let mut parts = parts
        .into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect::<Vec<_>>();
    parts.push((MEDIA.to_owned(), red_png()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

const VIEWPORT: Viewport = Viewport {
    x: 0.0,
    y: 0.0,
    width: 640.0,
    height: 400.0,
};

fn geometry(workbook: &Workbook) -> GridGeometry {
    GridGeometry::new(&workbook.model().sheets[0], &workbook.model().styles)
}

fn images(list: &DisplayList) -> Vec<(f32, f32, f32, f32)> {
    list.commands
        .iter()
        .filter_map(|command| match command {
            DrawCmd::Image {
                x,
                y,
                w,
                h,
                asset_id,
                ..
            } => {
                assert_eq!(&**asset_id, MEDIA);
                Some((*x, *y, *w, *h))
            }
            _ => None,
        })
        .collect()
}

#[test]
fn a_picture_draws_over_the_cells_it_is_anchored_to() {
    let workbook = Workbook::open(&package(&two_cell((1, 1), (3, 4), false))).unwrap();
    let geometry = geometry(&workbook);
    let (x, y) = (geometry.col_x(1), geometry.row_y(1));
    assert_eq!(
        images(&workbook.display_list(&VIEWPORT).unwrap()),
        [(x, y, geometry.col_x(3) - x, geometry.row_y(4) - y)]
    );
}

#[test]
fn a_hidden_picture_draws_nothing() {
    let workbook = Workbook::open(&package(&two_cell((1, 1), (3, 4), true))).unwrap();
    assert!(images(&workbook.display_list(&VIEWPORT).unwrap()).is_empty());
}

#[test]
fn a_picture_follows_a_row_insert_above_it() {
    let mut workbook = Workbook::open(&package(&two_cell((1, 1), (3, 4), false))).unwrap();
    let [(_, before, _, height)] = images(&workbook.display_list(&VIEWPORT).unwrap())[..] else {
        panic!("expected one picture");
    };
    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 2,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let geometry = geometry(&workbook);
    let [(_, after, _, moved_height)] = images(&workbook.display_list(&VIEWPORT).unwrap())[..]
    else {
        panic!("expected one picture");
    };
    assert_eq!((after, moved_height), (geometry.row_y(3), height));
    assert!(after > before);
}

#[test]
fn a_printed_page_draws_the_picture_anchored_inside_it() {
    let workbook = Workbook::open(&package(&two_cell((1, 1), (3, 4), false))).unwrap();
    let metrics = PrintMetrics {
        dpi: 72.0,
        max_digit_width: 6.0,
        default_row_height_pt: 14.0,
        default_column_width: None,
        font_size_pt: 11.0,
        font_family: "Calibri".into(),
        font_ascent: 10.0,
        font_descent: 3.0,
    };
    let printed = workbook
        .print_display_list(
            SheetId(0),
            CellRange::parse_a1("A1:E6").unwrap(),
            &metrics,
            false,
        )
        .unwrap();
    let geometry = GridGeometry::for_print(
        &workbook.model().sheets[0],
        &workbook.model().styles,
        &metrics,
    );
    let (x, y) = (geometry.col_x(1), geometry.row_y(1));
    assert_eq!(
        images(&printed),
        [(x, y, geometry.col_x(3) - x, geometry.row_y(4) - y)]
    );
}

/// `package` with `cells` as the sheet's data and `parts` added or replaced.
fn package_with(anchors: &str, cells: &str, extra: &[(&str, String)]) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&package(anchors)).unwrap();
    for (name, bytes) in &mut parts {
        if name == "xl/worksheets/sheet1.xml" {
            let text = String::from_utf8(std::mem::take(bytes)).unwrap();
            let (head, rest) = text.split_once("<sheetData>").unwrap();
            let (_, tail) = rest.split_once("</sheetData>").unwrap();
            *bytes = format!("{head}<sheetData>{cells}</sheetData>{tail}").into_bytes();
        }
    }
    for (name, text) in extra {
        parts.retain(|(existing, _)| existing != name);
        parts.push(((*name).to_owned(), text.clone().into_bytes()));
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn set(workbook: &mut Workbook, cell: &str, input: &str) {
    workbook
        .edit_cell(
            SheetId(0),
            CellRef::parse_a1(cell).unwrap(),
            input,
            CalculationOptions::default(),
        )
        .unwrap();
}

fn paths(workbook: &Workbook) -> Vec<DrawCmd> {
    let list = workbook.display_list(&VIEWPORT).unwrap();
    list.commands
        .into_iter()
        .filter(|command| matches!(command, DrawCmd::Path { .. }))
        .collect()
}

/// A workbook with a check box on `Data` that names its cell by `link`, and A1 set there.
fn check_box_of(link: &str) -> Vec<u8> {
    let anchor = format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a14"><xdr:twoCellAnchor>{}{}<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="C" hidden="1"><a:extLst><a:ext uri="u"><a14:compatExt xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" spid="s1"/></a:ext></a:extLst></xdr:cNvPr></xdr:nvSpPr><xdr:spPr/></xdr:sp></xdr:twoCellAnchor></mc:Choice></mc:AlternateContent>"#,
        marker("from", 1, 1),
        marker("to", 3, 4)
    );
    package_with(
        &anchor,
        r#"<row r="1"><c r="A1" t="b"><v>1</v></c></row>"#,
        &[
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                relationships(&[
                    ("rIdDrawing", "drawing", "../drawings/drawing1.xml"),
                    ("rIdVml", "vmlDrawing", "../drawings/vmlDrawing1.vml"),
                ]),
            ),
            (
                "xl/drawings/vmlDrawing1.vml",
                format!(
                    r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="s1"><x:ClientData ObjectType="Checkbox"><x:FmlaLink>{link}</x:FmlaLink></x:ClientData></v:shape></xml>"#
                ),
            ),
        ],
    )
}

#[test]
fn a_check_box_shows_the_cell_it_is_linked_to() {
    let bytes = check_box_of("$A$1");
    let mut workbook = Workbook::open(&bytes).unwrap();
    assert_eq!(paths(&workbook).len(), 2);
    set(&mut workbook, "A1", "FALSE");
    assert_eq!(paths(&workbook).len(), 1);
    set(&mut workbook, "A1", "TRUE");
    let insert = Op::InsertRows {
        sheet: SheetId(0),
        at: 0,
        count: 1,
    };
    workbook
        .apply_ops(vec![insert], CalculationOptions::default())
        .unwrap();
    assert_eq!(paths(&workbook).len(), 2);
}

/// The link names a sheet of the file: that sheet under any name, and no other that takes the old one.
#[test]
fn a_check_box_keeps_its_cell_when_the_sheet_is_renamed() {
    let mut parts = ooxml_opc::unzip_parts(&check_box_of("'A&lt;B'!$A$1")).unwrap();
    let sheet = |value: u8| {
        format!(
            r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1" t="b"><v>{value}</v></c></row></sheetData></worksheet>"#
        )
    };
    for (name, text) in [
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{DOC_RELS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="A&lt;B" sheetId="2" r:id="rId2"/><sheet name="Third" sheetId="3" r:id="rId3"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            relationships(&[
                ("rId1", "worksheet", "worksheets/sheet1.xml"),
                ("rId2", "worksheet", "worksheets/sheet2.xml"),
                ("rId3", "worksheet", "worksheets/sheet3.xml"),
            ]),
        ),
        ("xl/worksheets/sheet2.xml", sheet(1)),
        ("xl/worksheets/sheet3.xml", sheet(0)),
    ] {
        parts.retain(|(existing, _)| existing != name);
        parts.push((name.to_owned(), text.into_bytes()));
    }
    let opened = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let saved = opened.recovery_checkpoint_with_history(1, None, true);
    let restored = Workbook::restore_recovery_checkpoint(&saved.unwrap());
    let restored = restored.unwrap().0;
    for mut workbook in [opened, restored] {
        let options = CalculationOptions::default();
        let rename = |sheet: u32, name: &str| Op::RenameSheet {
            sheet: SheetId(sheet),
            name: name.to_owned(),
        };
        assert_eq!(paths(&workbook).len(), 2);
        for op in [rename(1, "First"), rename(2, "A<B")] {
            workbook.apply_ops(vec![op], options).unwrap();
            assert_eq!(paths(&workbook).len(), 2);
        }
        let a1 = CellRef::parse_a1("A1").unwrap();
        workbook
            .edit_cell(SheetId(1), a1, "FALSE", options)
            .unwrap();
        assert_eq!(paths(&workbook).len(), 1);
    }
}

#[test]
fn a_picture_in_a_cell_follows_its_cell_until_the_value_changes() {
    let cells = r#"<row r="2"><c r="B2" t="e"
vm = "1"><v>#VALUE!</v></c></row><row r="3"><c r="B3" t="e"><v>#VALUE!</v></c></row>"#;
    let bytes = package_with(
        "",
        cells,
        &[
            (
                "xl/metadata.xml",
                r#"<metadata><metadataTypes><metadataType name="XLRICHVALUE"/></metadataTypes><futureMetadata name="XLRICHVALUE"><bk><extLst><ext><rvb i="0"/></ext></extLst></bk></futureMetadata><valueMetadata><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>"#.to_owned(),
            ),
            (
                "xl/richData/rdrichvalue.xml",
                r#"<rvData><rv s="0"><v>0</v><v>5</v></rv></rvData>"#.to_owned(),
            ),
            (
                "xl/richData/rdrichvaluestructure.xml",
                r#"<rvStructures><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s></rvStructures>"#.to_owned(),
            ),
            (
                "xl/richData/richValueRel.xml",
                format!(r#"<richValueRels xmlns:r="{DOC_RELS}"><rel r:id="rId1"/></richValueRels>"#),
            ),
            (
                "xl/richData/_rels/richValueRel.xml.rels",
                relationships(&[("rId1", "image", "../media/image1.png")]),
            ),
        ],
    );
    let mut workbook = Workbook::open(&bytes).unwrap();
    assert_eq!(workbook.media_bytes(MEDIA).unwrap(), red_png());
    let [(_, before, width, height)] = images(&workbook.display_list(&VIEWPORT).unwrap())[..]
    else {
        panic!("expected one picture");
    };
    assert_eq!(width, height);
    // A row inserted right below the cell must not stretch the picture.
    for (at, moved) in [(2, 0.0), (0, geometry(&workbook).row_y(1))] {
        workbook
            .apply_ops(
                vec![Op::InsertRows {
                    sheet: SheetId(0),
                    at,
                    count: 1,
                }],
                CalculationOptions::default(),
            )
            .unwrap();
        let [(_, y, _, same)] = images(&workbook.display_list(&VIEWPORT).unwrap())[..] else {
            panic!("expected one picture");
        };
        assert_eq!((y, same), (before + moved, height));
    }
    set(&mut workbook, "B3", "7");
    assert!(images(&workbook.display_list(&VIEWPORT).unwrap()).is_empty());

    // The error below a deleted picture does not take the picture over.
    let mut workbook = Workbook::open(&bytes).unwrap();
    let delete = Op::DeleteRows {
        sheet: SheetId(0),
        at: 1,
        count: 1,
    };
    workbook
        .apply_ops(vec![delete], CalculationOptions::default())
        .unwrap();
    assert!(images(&workbook.display_list(&VIEWPORT).unwrap()).is_empty());
}

#[test]
fn an_option_button_is_chosen_by_its_number_in_the_linked_cell() {
    let button = |n: u32| {
        format!(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a14"><xdr:twoCellAnchor>{}{}<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="{n}" name="O" hidden="1"><a:extLst><a:ext uri="u"><a14:compatExt xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" spid="s{n}"/></a:ext></a:extLst></xdr:cNvPr></xdr:nvSpPr><xdr:spPr/></xdr:sp></xdr:twoCellAnchor></mc:Choice></mc:AlternateContent>"#,
            marker("from", 1, 3 * n),
            marker("to", 3, 3 * n + 2)
        )
    };
    let bytes = package_with(
        &[button(1), button(2)].concat(),
        r#"<row r="1"><c r="A1"><v>1</v></c></row>"#,
        &[
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                relationships(&[
                    ("rIdDrawing", "drawing", "../drawings/drawing1.xml"),
                    ("rIdVml", "vmlDrawing", "../drawings/vmlDrawing1.vml"),
                ]),
            ),
            (
                "xl/drawings/vmlDrawing1.vml",
                r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="s1"><x:ClientData ObjectType="Radio"><x:Checked>1</x:Checked><x:FmlaLink>$A$1</x:FmlaLink><x:FirstButton/></x:ClientData></v:shape><v:shape id="s2"><x:ClientData ObjectType="Radio"></x:ClientData></v:shape></xml>"#.to_owned(),
            ),
        ],
    );
    let mut workbook = Workbook::open(&bytes).unwrap();
    let chosen = |workbook: &Workbook| {
        let checked = |content: &PictureContent| match content {
            PictureContent::Control(control) => control.checked,
            _ => None,
        };
        workbook
            .sheet_pictures(SheetId(0))
            .iter()
            .map(|picture| checked(&picture.content).unwrap())
            .collect::<Vec<_>>()
    };
    assert_eq!(chosen(&workbook), [true, false]);
    set(&mut workbook, "A1", "2");
    assert_eq!(chosen(&workbook), [false, true]);
    set(&mut workbook, "A1", "");
    assert_eq!(chosen(&workbook), [false, false]);
}

/// The values of a box plot that names its cells by `formula`, in a workbook with a name `spread`
/// for A1:A3 and another of the sheet itself for B1:B2.
fn box_plot_of(formula: &str) -> Workbook {
    let anchor = format!(
        r#"<xdr:twoCellAnchor>{}{}<xdr:graphicFrame><a:graphic><a:graphicData><cx:chart xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" r:id="rIdBox"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor>"#,
        marker("from", 3, 1),
        marker("to", 8, 18)
    );
    let cells: String = (1..=3)
        .map(|row| {
            format!(
                r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c><c r="B{row}"><v>{row}0</v></c></row>"#
            )
        })
        .collect();
    let bytes = package_with(
        &anchor,
        &cells,
        &[
            (
                "xl/workbook.xml",
                format!(
                    r#"<workbook xmlns="{MAIN}" xmlns:r="{DOC_RELS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="spread">Data!$A$1:$A$3</definedName><definedName name="spread" localSheetId="0">Data!$B$1:$B$2</definedName></definedNames></workbook>"#
                ),
            ),
            (
                "xl/drawings/_rels/drawing1.xml.rels",
                relationships(&[("rIdBox", "chartEx", "../charts/chartEx1.xml")]),
            ),
            (
                "xl/charts/chartEx1.xml",
                format!(
                    r#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chartData><cx:data id="0"><cx:numDim type="val"><cx:f>{formula}</cx:f><cx:lvl ptCount="1"><cx:pt idx="0">99</cx:pt></cx:lvl></cx:numDim></cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="boxWhisker"><cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>"#
                ),
            ),
        ],
    );
    Workbook::open(&bytes).unwrap()
}

fn box_plot_values(workbook: &Workbook) -> Vec<f64> {
    match &workbook.sheet_pictures(SheetId(0))[0].content {
        PictureContent::BoxPlot(plot) => plot.series[0].values.clone(),
        other => panic!("{other:?}"),
    }
}

#[test]
fn the_cells_a_box_plot_names_itself_cannot_be_moved() {
    let mut workbook = box_plot_of("Data!$A$1:$A$3");
    let insert = Op::InsertRows {
        sheet: SheetId(0),
        at: 0,
        count: 1,
    };
    let options = CalculationOptions::default();
    assert!(workbook.apply_ops(vec![insert], options).is_err());
    assert_eq!(box_plot_values(&workbook), [1.0, 2.0, 3.0]);
    set(&mut workbook, "A3", "7");
    assert_eq!(box_plot_values(&workbook), [1.0, 2.0, 7.0]);
}

#[test]
fn a_name_of_the_sheet_wins_over_the_one_of_the_workbook() {
    assert_eq!(box_plot_values(&box_plot_of("spread")), [10.0, 20.0]);
}

#[test]
fn a_box_plot_follows_the_cells_a_defined_name_gives_it() {
    let anchor = format!(
        r#"<xdr:twoCellAnchor>{}{}<xdr:graphicFrame><a:graphic><a:graphicData><cx:chart xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" r:id="rIdBox"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor>"#,
        marker("from", 1, 1),
        marker("to", 6, 18)
    );
    let cells: String = (1..=9)
        .map(|row| format!(r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c></row>"#))
        .collect();
    let bytes = package_with(
        &anchor,
        &cells,
        &[
            (
                "xl/workbook.xml",
                format!(
                    r#"<workbook xmlns="{MAIN}" xmlns:r="{DOC_RELS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlchart.v1.0" hidden="1">Data!$A$1:$A$9</definedName></definedNames></workbook>"#
                ),
            ),
            (
                "xl/drawings/_rels/drawing1.xml.rels",
                relationships(&[("rIdBox", "chartEx", "../charts/chartEx1.xml")]),
            ),
            (
                "xl/charts/chartEx1.xml",
                r#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chartData><cx:data id="0"><cx:numDim type="val"><cx:f>_xlchart.v1.0</cx:f></cx:numDim></cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="boxWhisker"><cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>"#.to_owned(),
            ),
        ],
    );
    let mut workbook = Workbook::open(&bytes).unwrap();
    // The frame and the box, then an outlier too.
    assert_eq!(paths(&workbook).len(), 2);
    set(&mut workbook, "A9", "400");
    assert_eq!(paths(&workbook).len(), 3);
}

#[test]
fn media_bytes_serves_only_images_a_picture_draws() {
    let workbook = Workbook::open(&package(&two_cell((1, 1), (3, 4), false))).unwrap();
    assert_eq!(workbook.media_bytes(MEDIA).unwrap(), red_png());
    assert!(workbook.media_bytes("xl/workbook.xml").is_err());
    let hidden = Workbook::open(&package(&two_cell((1, 1), (3, 4), true))).unwrap();
    assert!(hidden.media_bytes(MEDIA).is_err());
}

#[cfg(feature = "raster")]
#[test]
fn a_png_export_paints_the_picture() {
    let workbook = Workbook::open(&package(&two_cell((1, 1), (3, 4), false))).unwrap();
    let geometry = geometry(&workbook);
    let rendered = workbook
        .render_png(
            betteroffice_xlsx::PngTarget::Viewport {
                sheet: SheetId(0),
                viewport: VIEWPORT,
            },
            &betteroffice_xlsx::RenderOptions::default(),
        )
        .unwrap();
    let mut reader = png::Decoder::new(std::io::Cursor::new(rendered.bytes))
        .read_info()
        .unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let info = reader.next_frame(&mut pixels).unwrap();
    let pixel = |x: f32, y: f32| {
        let index = (y as usize * info.width as usize + x as usize) * 4;
        <[u8; 3]>::try_from(&pixels[index..index + 3]).unwrap()
    };
    let (x, y) = (
        (geometry.col_x(1) + geometry.col_x(3)) / 2.0,
        (geometry.row_y(1) + geometry.row_y(4)) / 2.0,
    );
    assert_eq!(pixel(x, y), [255, 0, 0]);
    assert_eq!(pixel(geometry.col_x(4) + 4.0, y), [255, 255, 255]);
}

fn drawn_shape(geometry: &str) -> Workbook {
    let anchor = format!(
        r#"<xdr:twoCellAnchor>{}{}<xdr:sp><xdr:spPr><a:prstGeom prst="{geometry}"/><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></xdr:spPr></xdr:sp></xdr:twoCellAnchor>"#,
        marker("from", 1, 1),
        marker("to", 3, 5)
    );
    Workbook::open(&package(&anchor)).unwrap()
}

#[test]
fn an_arc_is_filled_and_stroked_by_its_own_paths() {
    for geometry in ["arc", "leftBracket", "rightBrace"] {
        let painted: Vec<_> = paths(&drawn_shape(geometry))
            .iter()
            .map(|command| match command {
                DrawCmd::Path { fill, stroke, .. } => (&**fill != "#FFFFFF00", stroke.is_some()),
                other => panic!("{other:?}"),
            })
            .collect();
        assert_eq!(painted, [(true, false), (false, true)], "{geometry}");
    }
}

#[test]
fn an_elbow_connector_turns_at_right_angles() {
    use ooxml_drawingml::GeometryPathCommand::{Line, Move};
    let drawn = paths(&drawn_shape("bentConnector3"));
    let [DrawCmd::Path { commands, .. }] = drawn.as_slice() else {
        panic!("{drawn:?}");
    };
    let points: Vec<_> = commands
        .iter()
        .map(|command| match *command {
            Move { x, y } | Line { x, y } => (x, y),
            ref other => panic!("{other:?}"),
        })
        .collect();
    assert_eq!(points.len(), 4);
    assert!(
        points
            .windows(2)
            .all(|pair| pair[0].0 == pair[1].0 || pair[0].1 == pair[1].1),
        "{points:?}"
    );
}

#[test]
fn the_note_a_slicer_leaves_for_older_versions_is_not_drawn() {
    let anchor = |choice: &str| {
        format!(
            r#"<xdr:twoCellAnchor>{}{}<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="sle15">{choice}</mc:Choice><mc:Fallback><xdr:sp><xdr:spPr><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>This shape represents a table slicer.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent></xdr:twoCellAnchor>"#,
            marker("from", 1, 1),
            marker("to", 3, 5)
        )
    };
    let drawn = |choice: &str| {
        let workbook = Workbook::open(&package(&anchor(choice))).unwrap();
        workbook.sheet_pictures(SheetId(0)).len()
    };
    assert_eq!(drawn("<xdr:graphicFrame/>"), 0);
    assert_eq!(drawn("<xdr:sp/>"), 1);
}

#[test]
fn a_picture_in_a_cell_ends_when_its_cell_is_written() {
    let mut workbook = Workbook::open(&cell_pictures()).unwrap();
    let shown = |workbook: &Workbook| images(&workbook.display_list(&VIEWPORT).unwrap()).len();
    assert_eq!(shown(&workbook), 2);
    set(&mut workbook, "D9", "7");
    assert_eq!(shown(&workbook), 2);
    // An emptied cell gets its own picture back.
    set(&mut workbook, "B2", "");
    assert_eq!(shown(&workbook), 1);
    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(shown(&workbook), 2);
    // The value of another picture. Alone it changes neither the workbook nor the file; with a
    // change beside it, as a sort or a paste writes it, the cell counts as written.
    let cell = |a1: &str| CellRef::parse_a1(a1).unwrap();
    let write = |at: &str, cell_state| Op::SetCell {
        sheet: SheetId(0),
        at: cell(at),
        cell: cell_state,
    };
    let sheet = &workbook.model().sheets[0];
    let other = sheet.cell(cell("B3")).unwrap().clone();
    let beside = sheet.cell(cell("D9")).unwrap().clone();
    let copy = write("B2", other.into());
    for (ops, pictures) in [
        (vec![copy.clone()], 2),
        (vec![copy, write("D8", beside.into())], 1),
    ] {
        workbook
            .apply_ops(ops, CalculationOptions::default())
            .unwrap();
        assert_eq!(shown(&workbook), pictures);
    }
}

/// A picture gives way to the value a proposal puts in its cell, and to one an array fills in after
/// it was cleared, though that be the error a picture has for its value.
#[test]
fn a_picture_in_a_cell_gives_way_to_a_proposal_and_a_spilled_error() {
    let options = CalculationOptions::default();
    let mut workbook = Workbook::open(&cell_pictures()).unwrap();
    let request = ProposalRequest {
        agent_id: "agent".into(),
        note: None,
        edits: vec![ProposalEditInput {
            sheet: SheetId(0),
            cell: CellRef::parse_a1("B2").unwrap(),
            input: "42".into(),
            number_format: None,
        }],
    };
    let id = workbook.propose(request, options).unwrap().id;
    let shown = |workbook: &Workbook| images(&workbook.display_list(&VIEWPORT).unwrap()).len();
    assert_eq!(shown(&workbook), 1);
    #[cfg(feature = "raster")]
    {
        let render = betteroffice_xlsx::RenderOptions::default();
        let sheet = SheetId(0);
        let proposed = workbook.render_proposal(&id, sheet, &render, options);
        let mut accepted = Workbook::open(&cell_pictures()).unwrap();
        set(&mut accepted, "B2", "42");
        let accepted = accepted.render_sheet(sheet, &render);
        assert_eq!(proposed.unwrap(), accepted.unwrap());
    }
    assert!(workbook.reject_proposal(&id));
    assert_eq!(shown(&workbook), 2);

    for (cell, input) in [("D1", "1"), ("D2", "=VALUE(\"x\")"), ("B1", "=D1:D2")] {
        set(&mut workbook, cell, input);
    }
    assert_eq!(shown(&workbook), 2);
    set(&mut workbook, "B2", "");
    assert_eq!(shown(&workbook), 1);
}

/// Two cells with pictures hold the same value. One put over the other leaves no old picture, on
/// every way an edit takes, and a fill keeps the picture it starts from.
#[test]
fn a_picture_ends_under_another_cell_with_the_same_value() {
    let options = CalculationOptions::default();
    let cell = |a1: &str| CellRef::parse_a1(a1).unwrap();
    let range = |a1: &str| CellRange::parse_a1(a1).unwrap();
    let target = |a1: &str| RangeTarget {
        sheet_id: "sheet:0".into(),
        range: RangeAddress::A1 { a1: a1.into() },
    };
    let error = || String::from("#VALUE!");
    let input = |a1: &str, input: String| CellInput {
        cell: cell(a1),
        input,
    };
    let batch = |workbook: &mut Workbook, operation: EditOperation| {
        let request = EditRequest {
            expect_version: workbook.version(),
            source: Default::default(),
            history: EditHistory::Separate,
            calculation: Default::default(),
            steps: vec![EditStep::new(operation)],
        };
        workbook.apply_edits(&request).unwrap().unwrap();
    };
    // a sheet with a drawing moves no cells
    let mut parts = ooxml_opc::unzip_parts(&cell_pictures()).unwrap();
    for (name, bytes) in &mut parts {
        if name == "xl/worksheets/sheet1.xml" {
            let text = String::from_utf8(std::mem::take(bytes)).unwrap();
            *bytes = text.replace(r#"<drawing r:id="rIdDrawing"/>"#, "").into();
        }
    }
    let book = ooxml_opc::rezip_parts(&parts).unwrap();
    let left = |edit: &dyn Fn(&mut Workbook)| {
        let mut workbook = Workbook::open(&book).unwrap();
        edit(&mut workbook);
        images(&workbook.display_list(&VIEWPORT).unwrap()).len()
    };
    assert_eq!(left(&|_| ()), 2);
    let moved = left(&|workbook| {
        let sheet = SheetId(0);
        set(workbook, "C2", &error());
        workbook
            .move_range(sheet, range("C2"), cell("B2"), options)
            .unwrap();
    });
    assert_eq!(moved, 1);
    let filled = left(&|workbook| {
        let (source, destination) = (range("B2"), range("B2:B4"));
        workbook
            .fill_range(SheetId(0), source, destination, options)
            .unwrap();
    });
    assert_eq!(filled, 1);
    let typed = left(&|workbook| {
        let edits = [input("B2", error()), input("D9", "x".into())];
        workbook.edit_cells(SheetId(0), &edits, options).unwrap();
    });
    assert_eq!(typed, 1);
    for (operation, pictures) in [
        (
            EditOperation::MoveRange {
                source: target("C2"),
                target: target("B2"),
            },
            1,
        ),
        (
            EditOperation::FillRange {
                source: target("B2"),
                target: target("B2:B4"),
            },
            1,
        ),
        (
            EditOperation::SetCellInputs {
                target: target("B2:C2"),
                inputs: vec![vec![error(), "x".into()]],
            },
            1,
        ),
    ] {
        let shown = left(&|workbook| {
            set(workbook, "C2", &error());
            batch(workbook, operation.clone());
        });
        assert_eq!(shown, pictures, "{operation:?}");
    }
}

/// [`cell_pictures`] with another picture in B3, a number beside each, and no drawing.
fn two_cell_pictures() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&cell_pictures()).unwrap();
    for (name, bytes) in &mut parts {
        if name == "xl/worksheets/sheet1.xml" {
            let text = String::from_utf8(std::mem::take(bytes)).unwrap();
            let text = text
                .replace(r#"<drawing r:id="rIdDrawing"/>"#, "")
                .replace(r#"<c r="B2""#, r#"<c r="A2"><v>1</v></c><c r="B2""#)
                .replace(
                    r#"<c r="B3" t="e" vm="1""#,
                    r#"<c r="A3"><v>2</v></c><c r="B3" t="e" vm="2""#,
                );
            *bytes = text.into_bytes();
        }
        let twice = |text: &str, one: &str| text.replace(one, &[one, one].concat());
        if name == "xl/metadata.xml" {
            let text = String::from_utf8(std::mem::take(bytes)).unwrap();
            let entry = r#"<bk><extLst><ext><rvb i="0"/></ext></extLst></bk>"#;
            let value = r#"<bk><rc t="1" v="0"/></bk>"#;
            assert!(text.contains(entry) && text.contains(value));
            let second = value.replace("v=\"0\"", "v=\"1\"");
            *bytes = twice(&text, entry)
                .replace(value, &[value, &second].concat())
                .into_bytes();
        }
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The `vm` each of `cells` has in the saved file, which names its picture.
fn saved_pictures<const N: usize>(workbook: &Workbook, cells: [&str; N]) -> [Option<String>; N] {
    let parts = ooxml_opc::unzip_parts(&workbook.save().unwrap()).unwrap();
    let sheet = parts
        .iter()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml");
    let sheet = String::from_utf8(sheet.unwrap().1.clone()).unwrap();
    cells.map(|at| {
        let (_, rest) = sheet.split_once(&format!(r#"<c r="{at}""#))?;
        let (tag, _) = rest.split_once('>')?;
        let (_, value) = tag.split_once(r#" vm=""#)?;
        Some(value.split_once('"')?.0.to_owned())
    })
}

fn steps(workbook: &mut Workbook, steps: serde_json::Value) {
    let request = serde_json::json!({ "expectVersion": workbook.version(), "steps": steps });
    let request: EditRequest = serde_json::from_value(request).unwrap();
    workbook.apply_edits(&request).unwrap().unwrap();
}

fn on(a1: &str) -> serde_json::Value {
    serde_json::json!({ "sheetId": "sheet:0", "range": { "kind": "a1", "a1": a1 } })
}

fn bold(workbook: &mut Workbook, a1: &str) {
    let step =
        serde_json::json!([{ "op": "patchStyle", "target": on(a1), "patch": { "bold": true } }]);
    steps(workbook, step);
}

fn mark(of: &str) -> Option<String> {
    Some(of.to_owned())
}

#[test]
fn a_formatted_cell_keeps_its_picture_in_the_saved_file() {
    use serde_json::json;
    let book = two_cell_pictures();
    let both = [mark("1"), mark("2")];
    for step in [
        json!({ "op": "patchStyle", "target": on("B2"), "patch": { "bold": true } }),
        json!({ "op": "patchStyle", "target": on("B2:B3"), "patch": { "fillColor": "#FF0000" } }),
        json!({ "op": "patchStyle", "target": on("A1:C4"), "patch": { "border": { "preset": "all", "style": "solid" } } }),
        json!({ "op": "setNumberFormat", "target": on("B2"), "format": { "type": "percent" } }),
    ] {
        let mut workbook = Workbook::open(&book).unwrap();
        let source = workbook.save().unwrap();
        steps(&mut workbook, json!([step]));
        assert_ne!(workbook.save().unwrap(), source, "{step}");
        assert_eq!(saved_pictures(&workbook, ["B2", "B3"]), both, "{step}");
        // The painted format of another cell, then none of its own.
        bold(&mut workbook, "A2");
        steps(
            &mut workbook,
            json!([{ "op": "applyFormat", "target": on("B2"), "source": on("A2") }]),
        );
        assert_eq!(saved_pictures(&workbook, ["B2", "B3"]), both, "{step}");
        steps(
            &mut workbook,
            json!([{ "op": "patchStyle", "target": on("B2"), "patch": { "clear": ["bold", "borders"] } }]),
        );
        assert_eq!(saved_pictures(&workbook, ["B2", "B3"]), both, "{step}");
    }
}

#[test]
fn a_formatted_cell_keeps_its_picture_through_undo_a_save_and_a_row_above() {
    let options = CalculationOptions::default();
    let both = [mark("1"), mark("2")];
    let mut workbook = Workbook::open(&two_cell_pictures()).unwrap();
    assert_eq!(images(&workbook.display_list(&VIEWPORT).unwrap()).len(), 2);
    bold(&mut workbook, "B2:B3");
    assert_eq!(images(&workbook.display_list(&VIEWPORT).unwrap()).len(), 2);
    let mut opened = Workbook::open(&workbook.save().unwrap()).unwrap();
    bold(&mut opened, "A1:B9");
    assert_eq!(saved_pictures(&opened, ["B2", "B3"]), both);
    workbook.undo(options).unwrap();
    assert_eq!(saved_pictures(&workbook, ["B2", "B3"]), both);
    workbook.redo(options).unwrap();
    let above = Op::InsertRows {
        sheet: SheetId(0),
        at: 0,
        count: 2,
    };
    workbook.apply_ops(vec![above], options).unwrap();
    assert_eq!(saved_pictures(&workbook, ["B4", "B5"]), both);
}

/// Pictures in cells all have the same value, so a formatted cell that got another one must not
/// name its old picture, whichever way it was written and whatever else that changed.
#[test]
fn a_cell_written_over_another_keeps_no_old_picture() {
    use serde_json::json;
    let options = CalculationOptions::default();
    let cell = |a1: &str| CellRef::parse_a1(a1).unwrap();
    let after = |edit: &dyn Fn(&mut Workbook)| {
        let [formatted, plain] = [true, false].map(|formatted| {
            let mut workbook = Workbook::open(&two_cell_pictures()).unwrap();
            if formatted {
                bold(&mut workbook, "B2:B3");
            }
            edit(&mut workbook);
            saved_pictures(&workbook, ["B2", "B3"])
        });
        assert_eq!(formatted, plain);
        plain
    };
    let [first, second] = [mark("1"), mark("2")];
    let batch = |step: serde_json::Value| after(&|workbook| steps(workbook, json!([step])));
    let fill = |to: &str| json!({ "op": "fillRange", "source": on("B2"), "target": on(to) });
    // Alone the fill puts a cell of the same look over B3; with B4 it changes one more.
    assert_eq!(batch(fill("B2:B3")), [first.clone(), None]);
    assert_eq!(batch(fill("B2:B4")), [first.clone(), None]);
    let inputs =
        |to: &str, inputs| json!({ "op": "setCellInputs", "target": on(to), "inputs": inputs });
    let beside = inputs("B3:C3", json!([["#VALUE!", "x"]]));
    assert_eq!(batch(beside), [first.clone(), None]);
    // Opened and left as it was, or pasted over itself, a cell is as it was.
    let both = [first.clone(), second.clone()];
    assert_eq!(after(&|workbook| set(workbook, "B2", "#VALUE!")), both);
    assert_eq!(batch(inputs("B3", json!([["#VALUE!"]]))), both);
    let pasted = after(&|workbook| {
        let edits = ["B2", "B3"].map(|at| CellInput {
            cell: cell(at),
            input: "#VALUE!".into(),
        });
        workbook
            .edit_pasted_cells(SheetId(0), &edits, &[], options)
            .unwrap();
    });
    assert_eq!(pasted, both);
    let typed = after(&|workbook| {
        set(workbook, "B2", "typed");
        set(workbook, "A3", "typed");
    });
    assert_eq!(typed, [None, second.clone()]);
    // A cleared cell that comes back by undo has its own picture again.
    let undone = after(&|workbook| {
        set(workbook, "B2", "");
        workbook.undo(options).unwrap();
    });
    assert_eq!(undone, both);

    // Rows 2 and 3 in each other's place, as a sort writes them.
    let sorted = after(&|workbook| {
        let sheet = workbook.sheet(SheetId(0)).unwrap();
        let sorted = [("A2", "A3"), ("B2", "B3"), ("A3", "A2"), ("B3", "B2")];
        let sorted = sorted.map(|(at, from)| Op::SetCell {
            sheet: SheetId(0),
            at: cell(at),
            cell: sheet.cell(cell(from)).unwrap().clone().into(),
        });
        workbook.apply_ops(sorted.into(), options).unwrap();
    });
    assert_eq!(sorted, [None, None]);
}

/// How many pictures the screen shows, and how many the saved file does when it is opened.
fn shown_and_saved(workbook: &Workbook) -> [usize; 2] {
    let shown = |workbook: &Workbook| images(&workbook.display_list(&VIEWPORT).unwrap()).len();
    let saved = Workbook::open(&workbook.save().unwrap()).unwrap();
    [shown(workbook), shown(&saved)]
}

/// Undo brings the picture of a cell back on the screen, and formatting the cell then keeps it in
/// the file; redo ends it again. An edit before it, and one that is no step, stay as they are.
#[test]
fn undo_brings_back_the_picture_a_cell_had() {
    let options = CalculationOptions::default();
    let range = |a1: &str| CellRange::parse_a1(a1).unwrap();
    let fill = |workbook: &mut Workbook, to: &str| {
        let filled = workbook.fill_range(SheetId(0), range("B2"), range(to), options);
        filled.unwrap().applied
    };
    let typed = |workbook: &mut Workbook| set(workbook, "B2", "7");
    let filled = |workbook: &mut Workbook| assert!(fill(workbook, "B2:B4"));
    for edit in [&typed as &dyn Fn(&mut Workbook), &filled] {
        let mut workbook = Workbook::open(&cell_pictures()).unwrap();
        edit(&mut workbook);
        assert_eq!(shown_and_saved(&workbook), [1, 1]);
        for _ in 0..2 {
            workbook.undo(options).unwrap();
            assert_eq!(shown_and_saved(&workbook), [2, 2]);
            workbook.redo(options).unwrap();
            assert_eq!(shown_and_saved(&workbook), [1, 1]);
        }
        workbook.undo(options).unwrap();
        bold(&mut workbook, "B2:B3");
        assert_eq!(shown_and_saved(&workbook), [2, 2]);
    }
    let mut workbook = Workbook::open(&cell_pictures()).unwrap();
    typed(&mut workbook);
    set(&mut workbook, "B2", "8");
    workbook.undo(options).unwrap();
    assert_eq!(shown_and_saved(&workbook), [1, 1]);
    workbook.undo(options).unwrap();
    assert_eq!(shown_and_saved(&workbook), [2, 2]);

    let mut workbook = Workbook::open(&cell_pictures()).unwrap();
    set(&mut workbook, "B3", "7");
    workbook.undo(options).unwrap();
    let unrecorded = serde_json::json!({
        "expectVersion": workbook.version(),
        "history": "none",
        "steps": [{ "op": "fillRange", "source": on("B2"), "target": on("B2:B3") }],
    });
    let unrecorded: EditRequest = serde_json::from_value(unrecorded).unwrap();
    workbook.apply_edits(&unrecorded).unwrap().unwrap();
    assert_eq!(shown_and_saved(&workbook), [1, 1]);
    workbook.redo(options).unwrap();
    workbook.undo(options).unwrap();
    assert_eq!(shown_and_saved(&workbook), [1, 1]);
}

/// A copy over a picture ends it, also where both cells hold one; undo brings it back. Cells that a
/// copy repeats onto themselves keep theirs.
#[test]
fn a_copy_ends_the_pictures_it_covers_and_no_other() {
    let options = CalculationOptions::default();
    let copy = |workbook: &mut Workbook, source: &str, target: &str| {
        let step =
            serde_json::json!({ "op": "copyRange", "source": on(source), "target": on(target) });
        steps(workbook, serde_json::json!([step]));
    };
    for (source, target, left) in [
        ("B2", "B3", 1),
        ("B2:B3", "B2:B3", 2),
        ("B2:B3", "B2:B5", 2),
        ("D8:D9", "B2:B3", 0),
        ("B2:B3", "D2:D3", 2),
    ] {
        let mut workbook = Workbook::open(&cell_pictures()).unwrap();
        copy(&mut workbook, source, target);
        assert_eq!(
            shown_and_saved(&workbook),
            [left, left],
            "{source} {target}"
        );
        if workbook.undo(options).unwrap().applied {
            assert_eq!(shown_and_saved(&workbook), [2, 2], "{source} {target}");
            assert!(workbook.redo(options).unwrap().applied);
            assert_eq!(
                shown_and_saved(&workbook),
                [left, left],
                "{source} {target}"
            );
        }
    }
}

/// A picture filled over others leaves every value as it was, and is a step all the same.
#[test]
fn a_fill_over_pictures_alone_is_taken_back() {
    let options = CalculationOptions::default();
    let range = |a1: &str| CellRange::parse_a1(a1).unwrap();
    let filled = |workbook: &mut Workbook| {
        let filled = workbook.fill_range(SheetId(0), range("B2"), range("B2:B3"), options);
        assert!(filled.unwrap().applied);
    };
    let batch = |workbook: &mut Workbook| {
        let step =
            serde_json::json!({ "op": "fillRange", "source": on("B2"), "target": on("B2:B3") });
        steps(workbook, serde_json::json!([step]));
    };
    for edit in [&filled as &dyn Fn(&mut Workbook), &batch] {
        let mut workbook = Workbook::open(&cell_pictures()).unwrap();
        let version = workbook.version();
        edit(&mut workbook);
        assert_ne!(workbook.version(), version);
        for _ in 0..2 {
            assert_eq!(shown_and_saved(&workbook), [1, 1]);
            assert!(workbook.undo(options).unwrap().applied);
            assert_eq!(shown_and_saved(&workbook), [2, 2]);
            assert!(workbook.redo(options).unwrap().applied);
        }
        // Once the picture is gone, the same fill changes nothing.
        let again = workbook.fill_range(SheetId(0), range("B2"), range("B2:B3"), options);
        assert!(!again.unwrap().applied);
    }
}

/// Cells that hold a picture are not moved, alone and in a shared workbook; the cells beside them
/// are, and the workbook says which cells they are.
#[test]
fn cells_with_pictures_stay_and_are_named() {
    let options = CalculationOptions::default();
    let range = |a1: &str| CellRange::parse_a1(a1).unwrap();
    let at = |a1: &str| CellRef::parse_a1(a1).unwrap();
    let named = |workbook: &Workbook| {
        let cells = workbook
            .range_cells_json(SheetId(0), range("A2:B4"))
            .unwrap();
        let cells: Vec<Vec<serde_json::Value>> = serde_json::from_str(&cells).unwrap();
        let pictures = cells.iter().flatten();
        let pictures = pictures.filter(|cell| cell.get("isPicture").is_some());
        pictures
            .map(|cell| {
                assert_eq!(cell["isPicture"], true);
                cell["a1"].as_str().unwrap().to_owned()
            })
            .collect::<Vec<_>>()
    };
    let alone = Workbook::open(&two_cell_pictures()).unwrap();
    let shared = Workbook::open_collaborative(&two_cell_pictures(), 7).unwrap();
    for mut workbook in [alone, shared] {
        assert_eq!(named(&workbook), ["B2", "B3"]);
        let refused = workbook.move_range(SheetId(0), range("A2:B3"), at("D5"), options);
        let refused = refused.unwrap_err().to_string();
        assert!(
            refused.contains("Cells with pictures stay where they are."),
            "{refused}"
        );
        let request = serde_json::json!({
            "expectVersion": workbook.version(),
            "steps": [{ "op": "moveRange", "source": on("B2"), "target": on("D5") }],
        });
        let request: EditRequest = serde_json::from_value(request).unwrap();
        let refused = workbook.apply_edits(&request).unwrap().unwrap_err();
        let refused = serde_json::to_string(&refused).unwrap();
        assert!(
            refused.contains("Cells with pictures stay where they are."),
            "{refused}"
        );
        assert_eq!(
            saved_pictures(&workbook, ["B2", "B3"]),
            [mark("1"), mark("2")]
        );
        let beside = workbook.move_range(SheetId(0), range("A2:A3"), at("D5"), options);
        assert!(beside.unwrap().applied);
        set(&mut workbook, "B2", "7");
        assert_eq!(named(&workbook), ["B3"]);
    }
}

/// A recovered workbook shows the pictures it showed, keeps them where a cell is formatted, and
/// takes a step back as the one before it did.
#[test]
fn a_recovered_workbook_shows_the_pictures_it_had() {
    let options = CalculationOptions::default();
    let recovered = |workbook: &Workbook| {
        let checkpoint = workbook.recovery_checkpoint_with_history(0, None, true);
        let restored = Workbook::restore_recovery_checkpoint(&checkpoint.unwrap());
        restored.unwrap().0
    };
    let mut workbook = Workbook::open(&cell_pictures()).unwrap();
    assert_eq!(shown_and_saved(&recovered(&workbook)), [2, 2]);
    set(&mut workbook, "D9", "7");
    let mut unwritten = recovered(&workbook);
    assert_eq!(shown_and_saved(&unwritten), [2, 2]);
    bold(&mut unwritten, "B2:B3");
    assert_eq!(shown_and_saved(&unwritten), [2, 2]);
    set(&mut workbook, "B2", "7");
    let mut written = recovered(&workbook);
    assert_eq!(shown_and_saved(&written), [1, 1]);
    written.undo(options).unwrap();
    assert_eq!(shown_and_saved(&written), [2, 2]);
    let mut undone = recovered(&written);
    undone.redo(options).unwrap();
    assert_eq!(shown_and_saved(&undone), [1, 1]);
}

/// A picture leaves the screen with the fill that covers it, also where that changes nothing else,
/// and stays when its cell is opened, or pasted over itself.
#[test]
fn a_picture_leaves_the_screen_with_the_fill_that_covers_it() {
    let mut workbook = Workbook::open(&cell_pictures()).unwrap();
    let shown = |workbook: &Workbook| images(&workbook.display_list(&VIEWPORT).unwrap()).len();
    assert_eq!(shown(&workbook), 2);
    set(&mut workbook, "B2", "#VALUE!");
    let edits = ["B2", "B3"].map(|at| CellInput {
        cell: CellRef::parse_a1(at).unwrap(),
        input: "#VALUE!".into(),
    });
    let options = CalculationOptions::default();
    workbook
        .edit_pasted_cells(SheetId(0), &edits, &[], options)
        .unwrap();
    assert_eq!(shown(&workbook), 2);
    let range = |a1: &str| CellRange::parse_a1(a1).unwrap();
    workbook
        .fill_range(SheetId(0), range("B2"), range("B2:B3"), options)
        .unwrap();
    assert_eq!(shown(&workbook), 1);
}

/// A proposal that puts the value of a picture into a cell with one writes that cell; one that only
/// formats it, or changes nothing, does not.
#[test]
fn an_accepted_proposal_ends_the_picture_it_writes_and_keeps_the_one_it_formats() {
    let options = CalculationOptions::default();
    let edit = |a1: &str, input: &str, number_format| ProposalEditInput {
        sheet: SheetId(0),
        cell: CellRef::parse_a1(a1).unwrap(),
        input: input.into(),
        number_format,
    };
    let percent = Some(betteroffice_xlsx::NumberFormatMutation::Percent);
    let beside = Some(edit("D9", "x", None));
    for (format, beside, picture) in [
        (None, beside.clone(), None),
        (None, None, mark("1")),
        (percent, beside, mark("1")),
    ] {
        let mut workbook = Workbook::open(&two_cell_pictures()).unwrap();
        bold(&mut workbook, "B2:B3");
        let request = ProposalRequest {
            agent_id: "agent".into(),
            note: None,
            edits: [edit("B2", "#VALUE!", format)]
                .into_iter()
                .chain(beside)
                .collect(),
        };
        let id = workbook.propose(request, options).unwrap().id;
        workbook.accept_proposal(&id, false, options).unwrap();
        let saved = saved_pictures(&workbook, ["B2", "B3"]);
        assert_eq!(saved, [picture, mark("2")]);
    }
}

/// The cells an array fills have no formula of their own, and its next result may be another
/// picture with the same value.
#[test]
fn a_formatted_cell_of_an_array_does_not_name_the_picture_of_its_last_result() {
    let mut parts = ooxml_opc::unzip_parts(&two_cell_pictures()).unwrap();
    for (name, bytes) in &mut parts {
        if name == "xl/worksheets/sheet1.xml" {
            let text = String::from_utf8(std::mem::take(bytes)).unwrap();
            let array = r#"<c r="B2" t="e" vm="1"><f t="array" ref="B2:B3">D2:D3</f>"#;
            *bytes = text
                .replace(r#"<c r="B2" t="e" vm="1">"#, array)
                .into_bytes();
        }
    }
    let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let both = [mark("1"), mark("2")];
    assert_eq!(saved_pictures(&workbook, ["B2", "B3"]), both);
    let patch = serde_json::from_value(serde_json::json!({ "bold": true })).unwrap();
    let range = CellRange::parse_a1("B3").unwrap();
    workbook
        .patch_range_style(SheetId(0), range, patch, CalculationOptions::default())
        .unwrap();
    assert_eq!(saved_pictures(&workbook, ["B3"]), [None]);
}

#[test]
fn a_formatted_formula_does_not_name_the_picture_of_its_last_result() {
    let mut parts = ooxml_opc::unzip_parts(&two_cell_pictures()).unwrap();
    for (name, bytes) in &mut parts {
        if name == "xl/worksheets/sheet1.xml" {
            let text = String::from_utf8(std::mem::take(bytes)).unwrap();
            let formula = r#"<c r="B2" t="e" vm="1"><f>VALUE("x")</f>"#;
            *bytes = text
                .replace(r#"<c r="B2" t="e" vm="1">"#, formula)
                .into_bytes();
        }
    }
    let book = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut workbook = Workbook::open(&book).unwrap();
    assert_eq!(saved_pictures(&workbook, ["B2"]), [mark("1")]);
    bold(&mut workbook, "B2:B3");
    assert_eq!(saved_pictures(&workbook, ["B2", "B3"]), [None, mark("2")]);
}

/// Not every write is known in a shared workbook, so a formatted cell names no picture there, also
/// one formatted before the workbook was shared.
#[test]
fn a_shared_workbook_saves_a_formatted_cell_without_its_picture() {
    let options = CalculationOptions::default();
    let book = two_cell_pictures();
    let mut own = Workbook::open(&book).unwrap();
    bold(&mut own, "B2");
    assert_eq!(saved_pictures(&own, ["B2", "B3"]), [mark("1"), mark("2")]);
    let mut shared = Workbook::open_collaborative(&book, 7).unwrap();
    let update = own.encode_state_as_update_v1();
    shared.apply_update_v1(&update, options).unwrap();
    assert_eq!(saved_pictures(&shared, ["B2", "B3"]), [None, mark("2")]);
    bold(&mut shared, "B3");
    assert_eq!(saved_pictures(&shared, ["B2", "B3"]), [None, None]);
}

#[test]
fn the_pictures_of_a_sheet_are_kept_until_it_changes() {
    let mut workbook = Workbook::open(&cell_pictures()).unwrap();
    let first = workbook.sheet_pictures(SheetId(0));
    workbook.display_list(&VIEWPORT).unwrap();
    assert!(std::sync::Arc::ptr_eq(
        &first,
        &workbook.sheet_pictures(SheetId(0))
    ));
    set(&mut workbook, "D9", "7");
    assert!(!std::sync::Arc::ptr_eq(
        &first,
        &workbook.sheet_pictures(SheetId(0))
    ));
}

/// B2 and B3 each hold a picture as their value.
fn cell_pictures() -> Vec<u8> {
    package_with(
        "",
        r#"<row r="2"><c r="B2" t="e" vm="1"><v>#VALUE!</v></c></row><row r="3"><c r="B3" t="e" vm="1"><v>#VALUE!</v></c></row>"#,
        &[
            (
                "xl/metadata.xml",
                r#"<metadata><metadataTypes><metadataType name="XLRICHVALUE"/></metadataTypes><futureMetadata name="XLRICHVALUE"><bk><extLst><ext><rvb i="0"/></ext></extLst></bk></futureMetadata><valueMetadata><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>"#.to_owned(),
            ),
            (
                "xl/richData/rdrichvalue.xml",
                r#"<rvData><rv s="0"><v>0</v><v>5</v></rv></rvData>"#.to_owned(),
            ),
            (
                "xl/richData/rdrichvaluestructure.xml",
                r#"<rvStructures><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s></rvStructures>"#.to_owned(),
            ),
            (
                "xl/richData/richValueRel.xml",
                format!(r#"<richValueRels xmlns:r="{DOC_RELS}"><rel r:id="rId1"/></richValueRels>"#),
            ),
            (
                "xl/richData/_rels/richValueRel.xml.rels",
                relationships(&[("rId1", "image", "../media/image1.png")]),
            ),
        ],
    )
}
