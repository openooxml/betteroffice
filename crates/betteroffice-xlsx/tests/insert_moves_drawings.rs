//! Pictures and shapes follow a row or column insert or delete on save, as charts already do.
//! What a first version cannot place exactly refuses the edit instead of leaving it stale.

use std::collections::BTreeMap;

use betteroffice_xlsx::{
    CalculationOptions, DrawCmd, Op, ProtectedSheets, SheetId, Viewport, Workbook,
};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const DOC_RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DRAWING: &str = "xl/drawings/drawing1.xml";
const REFUSAL: &str =
    "xl/drawings/drawing1.xml references cells this edit would move, and it cannot be rewritten";

fn options() -> CalculationOptions {
    CalculationOptions::default()
}

fn relationships(entries: &[(&str, &str, &str)]) -> String {
    let mut xml =
        format!(r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="{RELS}">"#);
    for (id, kind, target) in entries {
        xml.push_str(&format!(
            r#"<Relationship Id="{id}" Type="{DOC_RELS}/{kind}" Target="{target}"/>"#
        ));
    }
    xml + "</Relationships>"
}

fn marker(tag: &str, col: u32, row: u32) -> String {
    format!(
        "<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>12700</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>6350</xdr:rowOff></xdr:{tag}>"
    )
}

fn picture(id: u32) -> String {
    format!(
        r#"<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{id}" name="Picture {id}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rIdImage"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/>"#
    )
}

fn shape(id: u32) -> String {
    format!(
        r#"<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{id}" name="Shape {id}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/>"#
    )
}

/// A two-cell anchor; `edit_as` is written only when given.
fn two_cell(edit_as: Option<&str>, from: (u32, u32), to: (u32, u32), id: u32) -> String {
    let edit_as = edit_as.map_or(String::new(), |mode| format!(r#" editAs="{mode}""#));
    format!(
        "<xdr:twoCellAnchor{edit_as}>{}{}{}</xdr:twoCellAnchor>",
        marker("from", from.0, from.1),
        marker("to", to.0, to.1),
        picture(id)
    )
}

fn one_cell(from: (u32, u32), id: u32) -> String {
    format!(
        r#"<xdr:oneCellAnchor>{}<xdr:ext cx="914400" cy="457200"/>{}</xdr:oneCellAnchor>"#,
        marker("from", from.0, from.1),
        shape(id)
    )
}

fn absolute(id: u32) -> String {
    format!(
        r#"<xdr:absoluteAnchor><xdr:pos x="1828800" y="914400"/><xdr:ext cx="914400" cy="457200"/>{}</xdr:absoluteAnchor>"#,
        picture(id)
    )
}

/// One sheet with values in A1:A20 and a drawing holding `anchors`.
fn package(anchors: &str) -> Vec<u8> {
    let rows = (1..=20)
        .map(|row| format!(r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c></row>"#))
        .collect::<String>();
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
                r#"<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="{MAIN}" xmlns:r="{DOC_RELS}"><sheetData>{rows}</sheetData><drawing r:id="rIdDrawing"/></worksheet>"#
            ),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            relationships(&[("rIdDrawing", "drawing", "../drawings/drawing1.xml")]),
        ),
        (
            DRAWING,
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
    parts.push((
        "xl/media/image1.png".to_owned(),
        vec![0x89, b'P', b'N', b'G', 0, 1, 2, 3],
    ));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn drawing_xml(bytes: &[u8]) -> String {
    String::from_utf8(parts(bytes)[DRAWING].clone()).unwrap()
}

fn source_drawing(anchors: &str) -> String {
    drawing_xml(&package(anchors))
}

fn insert_rows(at: u32, count: u32) -> Op {
    Op::InsertRows {
        sheet: SheetId(0),
        at,
        count,
    }
}

fn delete_rows(at: u32, count: u32) -> Op {
    Op::DeleteRows {
        sheet: SheetId(0),
        at,
        count,
    }
}

fn insert_cols(at: u32, count: u32) -> Op {
    Op::InsertCols {
        sheet: SheetId(0),
        at,
        count,
    }
}

/// Applies `op`, saves, and returns the saved drawing part; the saved file also reopens.
fn after(anchors: &str, op: Op) -> String {
    let mut workbook = Workbook::open(&package(anchors)).unwrap();
    workbook.apply_ops(vec![op], options()).unwrap();
    let saved = workbook.save().unwrap();
    Workbook::open(&saved).unwrap();
    drawing_xml(&saved)
}

#[test]
fn a_row_insert_above_moves_every_cell_anchored_drawing() {
    let anchors = [
        two_cell(None, (1, 4), (3, 8), 2),
        two_cell(Some("oneCell"), (5, 4), (7, 8), 3),
        one_cell((1, 12), 4),
        absolute(5),
    ]
    .concat();
    let expected = source_drawing(
        &[
            two_cell(None, (1, 6), (3, 10), 2),
            two_cell(Some("oneCell"), (5, 6), (7, 10), 3),
            one_cell((1, 14), 4),
            absolute(5),
        ]
        .concat(),
    );
    assert_eq!(after(&anchors, insert_rows(2, 2)), expected);
}

#[test]
fn a_column_insert_moves_anchors_at_and_right_of_it() {
    let anchors = [
        two_cell(None, (1, 4), (3, 8), 2),
        two_cell(None, (6, 4), (8, 8), 3),
    ]
    .concat();
    let expected = source_drawing(
        &[
            two_cell(None, (1, 4), (4, 8), 2),
            two_cell(None, (7, 4), (9, 8), 3),
        ]
        .concat(),
    );
    assert_eq!(after(&anchors, insert_cols(2, 1)), expected);
}

#[test]
fn a_row_insert_inside_a_two_cell_anchor_stretches_it_and_a_one_cell_mode_keeps_its_size() {
    let anchors = [
        two_cell(None, (1, 4), (3, 8), 2),
        two_cell(Some("oneCell"), (5, 4), (7, 8), 3),
    ]
    .concat();
    let expected = source_drawing(
        &[
            two_cell(None, (1, 4), (3, 9), 2),
            two_cell(Some("oneCell"), (5, 4), (7, 8), 3),
        ]
        .concat(),
    );
    assert_eq!(after(&anchors, insert_rows(6, 1)), expected);
}

#[test]
fn a_delete_over_part_of_an_anchor_pulls_its_corner_to_the_deletion_point() {
    let anchors = two_cell(None, (1, 4), (3, 8), 2);
    let expected = source_drawing(&two_cell(None, (1, 3), (3, 5), 2));
    assert_eq!(after(&anchors, delete_rows(3, 3)), expected);
}

#[test]
fn an_edit_below_every_anchor_leaves_the_drawing_untouched() {
    let anchors = [two_cell(None, (1, 4), (3, 8), 2), absolute(3)].concat();
    assert_eq!(
        after(&anchors, insert_rows(15, 2)),
        source_drawing(&anchors)
    );
}

#[test]
fn a_true_absolute_anchor_never_blocks_an_edit() {
    let anchors = absolute(2);
    assert_eq!(after(&anchors, insert_rows(0, 3)), source_drawing(&anchors));
    assert_eq!(after(&anchors, delete_rows(0, 3)), source_drawing(&anchors));
}

#[test]
fn edits_the_first_version_cannot_place_refuse_and_change_nothing() {
    let cases = [
        (
            "a picture wholly inside deleted rows",
            two_cell(None, (1, 4), (3, 6), 2),
            delete_rows(3, 5),
        ),
        (
            "a shape whose anchor cell is deleted",
            one_cell((1, 4), 2),
            delete_rows(4, 1),
        ),
        (
            "a picture an insert would push past the last row",
            two_cell(None, (1, 1_048_570), (3, 1_048_575), 2),
            insert_rows(2, 1),
        ),
    ];
    for (label, anchors, op) in cases {
        let source = package(&anchors);
        let mut workbook = Workbook::open(&source).unwrap();
        let error = workbook.apply_ops(vec![op], options()).unwrap_err();
        assert_eq!(error.to_string(), REFUSAL, "{label}");
        assert_eq!(
            drawing_xml(&workbook.save().unwrap()),
            drawing_xml(&source),
            "{label}"
        );
    }
}

#[test]
fn a_delete_cannot_flatten_a_picture_but_can_leave_a_strip() {
    let anchors = two_cell(None, (1, 4), (3, 8), 2);
    let source = package(&anchors);
    let to = marker("to", 3, 8);
    let extended = to.replace("6350", "25400").replace("12700", "31750");
    let strip = package(&anchors.replace(&to, &extended));
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 640.0,
        height: 400.0,
    };
    let delete_cols = Op::DeleteCols {
        sheet: SheetId(0),
        at: 1,
        count: 2,
    };
    for (op, rows) in [(delete_rows(4, 4), true), (delete_cols, false)] {
        let mut workbook = Workbook::open(&source).unwrap();
        let before = workbook.model().clone();
        let error = workbook.apply_ops(vec![op.clone()], options()).unwrap_err();
        assert_eq!(error.to_string(), REFUSAL);
        assert_eq!(workbook.model(), &before);
        assert_eq!(drawing_xml(&workbook.save().unwrap()), drawing_xml(&source));

        let mut workbook = Workbook::open(&strip).unwrap();
        workbook.apply_ops(vec![op], options()).unwrap();
        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        for book in [&workbook, &reopened] {
            let list = book.display_list_for(SheetId(0), &viewport).unwrap();
            let span = list.commands.iter().find_map(|command| match command {
                DrawCmd::Image { w, h, .. } => Some(if rows { *h } else { *w }),
                _ => None,
            });
            assert_eq!(span, Some(2.0));
        }
    }
}

#[test]
fn a_delete_cannot_flatten_a_shape_but_can_make_a_connector_horizontal() {
    let anchor = two_cell(None, (1, 4), (3, 8), 2);
    let source = package(&anchor.replace(&picture(2), &shape(2)));
    let mut workbook = Workbook::open(&source).unwrap();
    let error = workbook
        .apply_ops(vec![delete_rows(3, 5)], options())
        .unwrap_err();
    assert_eq!(error.to_string(), REFUSAL);
    assert_eq!(drawing_xml(&workbook.save().unwrap()), drawing_xml(&source));

    let connector = r#"<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="2" name="Line"/>
        <xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr/></xdr:cxnSp><xdr:clientData/>"#;
    let diagonal = anchor.replace(&picture(2), connector);
    let horizontal = two_cell(None, (1, 3), (3, 3), 2).replace(&picture(2), connector);
    assert_eq!(
        after(&diagonal, delete_rows(3, 5)),
        source_drawing(&horizontal)
    );
}

#[test]
fn a_cell_anchored_picture_that_does_not_move_stays_through_every_edit() {
    let anchors = two_cell(Some("absolute"), (1, 4), (3, 8), 2);
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 640.0,
        height: 400.0,
    };
    let place = |book: &Workbook| {
        let list = book.display_list_for(SheetId(0), &viewport).unwrap();
        list.commands.into_iter().find_map(|command| match command {
            DrawCmd::Image { x, y, w, h, .. } => Some((x, y, w, h)),
            _ => None,
        })
    };
    let source = Workbook::open(&package(&anchors)).unwrap();
    assert!(place(&source).is_some());
    for op in [
        insert_rows(2, 1),
        insert_rows(6, 1),
        insert_rows(9, 1),
        insert_cols(0, 1),
        insert_cols(4, 1),
        delete_rows(2, 1),
        delete_rows(4, 5),
    ] {
        let mut workbook = Workbook::open(&package(&anchors)).unwrap();
        workbook.apply_ops(vec![op], options()).unwrap();
        assert_eq!(place(&workbook), place(&source));
        let saved = workbook.save().unwrap();
        assert_eq!(drawing_xml(&saved), source_drawing(&anchors));
        assert_eq!(place(&Workbook::open(&saved).unwrap()), place(&source));
        workbook.undo(options()).unwrap();
        assert_eq!(place(&workbook), place(&source));
        let undone = workbook.save().unwrap();
        assert_eq!(drawing_xml(&undone), source_drawing(&anchors));
        assert_eq!(place(&Workbook::open(&undone).unwrap()), place(&source));
    }
}

#[test]
fn a_pinned_object_stays_beside_one_that_moves() {
    let pinned = two_cell(Some("absolute"), (1, 4), (3, 8), 2);
    let anchors = [pinned.clone(), one_cell((5, 6), 3)].concat();
    let expected = [pinned, one_cell((5, 8), 3)].concat();
    assert_eq!(
        after(&anchors, insert_rows(2, 2)),
        source_drawing(&expected)
    );
}

/// The edit moves the cells such an object shows, and a save keeps their old names.
#[test]
fn a_pinned_object_that_shows_cells_refuses_edits_at_or_before_its_end() {
    let pinned = two_cell(Some("absolute"), (1, 4), (3, 8), 2);
    let linked = shape(2).replace(r#"textlink="""#, r#"textlink="$B$5""#);
    let camera = picture(2).replace(
        "<xdr:cNvPicPr/>",
        r#"<xdr:cNvPicPr><a:extLst><a:ext uri="{84589F7E-364E-4C9E-8A38-B11213B215E9}"><a14:cameraTool xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" cellRange="$A$1:$B$5"/></a:ext></a:extLst></xdr:cNvPicPr>"#,
    );
    for object in [linked, camera.clone()] {
        assert_ne!(object, shape(2));
        assert_ne!(object, picture(2));
        let anchors = pinned.replace(&picture(2), &object);
        for op in [
            insert_rows(2, 1),
            insert_rows(8, 1),
            delete_rows(6, 1),
            insert_cols(0, 1),
        ] {
            let mut workbook = Workbook::open(&package(&anchors)).unwrap();
            let error = workbook.apply_ops(vec![op], options()).unwrap_err();
            assert_eq!(error.to_string(), REFUSAL);
        }
        assert_eq!(after(&anchors, insert_rows(9, 1)), source_drawing(&anchors));
    }
    let shown = pinned.replace(&picture(2), &camera);
    for (anchors, refused) in [(&shown, true), (&pinned, false)] {
        let mut workbook = Workbook::open(&package(anchors)).unwrap();
        let id = format!("{DRAWING}#0");
        workbook
            .move_picture(
                SheetId(0),
                &id,
                64.0,
                0.0,
                options(),
                ProtectedSheets::Refuse,
            )
            .unwrap();
        let applied = workbook.apply_ops(vec![insert_rows(2, 1)], options());
        assert_eq!(applied.is_err(), refused);
        workbook
            .apply_ops(vec![insert_rows(15, 1)], options())
            .unwrap();
    }
    let unlinked = pinned.replace(&picture(2), &shape(2));
    assert_eq!(
        after(&unlinked, insert_rows(2, 1)),
        source_drawing(&unlinked)
    );
}

#[test]
fn undo_restores_the_source_drawing_and_redo_moves_it_again() {
    let anchors = [two_cell(None, (1, 4), (3, 8), 2), one_cell((1, 12), 3)].concat();
    let mut workbook = Workbook::open(&package(&anchors)).unwrap();
    workbook
        .apply_ops(vec![insert_rows(2, 2)], options())
        .unwrap();
    let moved = drawing_xml(&workbook.save().unwrap());
    assert_ne!(moved, source_drawing(&anchors));
    workbook.undo(options()).unwrap();
    assert_eq!(
        drawing_xml(&workbook.save().unwrap()),
        source_drawing(&anchors)
    );
    workbook.redo(options()).unwrap();
    assert_eq!(drawing_xml(&workbook.save().unwrap()), moved);
}

#[test]
fn successive_edits_compose() {
    let anchors = two_cell(None, (1, 4), (3, 8), 2);
    let mut workbook = Workbook::open(&package(&anchors)).unwrap();
    workbook
        .apply_ops(vec![insert_rows(0, 3), insert_cols(0, 1)], options())
        .unwrap();
    workbook
        .apply_ops(vec![delete_rows(0, 1)], options())
        .unwrap();
    assert_eq!(
        drawing_xml(&workbook.save().unwrap()),
        source_drawing(&two_cell(None, (2, 6), (4, 10), 2))
    );
}

/// `package(anchors)` with a second sheet relating to the same drawing part.
fn shared_package(anchors: &str) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&package(anchors)).unwrap();
    for (name, bytes) in &mut parts {
        let text = String::from_utf8(std::mem::take(bytes)).unwrap_or_default();
        *bytes = match name.as_str() {
            "xl/workbook.xml" => text.replace(
                "</sheets>",
                r#"<sheet name="Copy" sheetId="2" r:id="rId2"/></sheets>"#,
            ),
            "xl/_rels/workbook.xml.rels" => text.replace(
                "</Relationships>",
                &format!(
                    r#"<Relationship Id="rId2" Type="{DOC_RELS}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#
                ),
            ),
            "[Content_Types].xml" => text.replace(
                "</Types>",
                r#"<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#,
            ),
            _ => text,
        }
        .into_bytes();
        if name == "xl/media/image1.png" {
            *bytes = vec![0x89, b'P', b'N', b'G', 0, 1, 2, 3];
        }
    }
    let sheet = parts
        .iter()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .unwrap()
        .1
        .clone();
    let rels = parts
        .iter()
        .find(|(name, _)| name == "xl/worksheets/_rels/sheet1.xml.rels")
        .unwrap()
        .1
        .clone();
    parts.push(("xl/worksheets/sheet2.xml".to_owned(), sheet));
    parts.push(("xl/worksheets/_rels/sheet2.xml.rels".to_owned(), rels));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn a_drawing_two_sheets_share_refuses_an_edit_on_either() {
    let anchors = two_cell(None, (1, 4), (3, 8), 2);
    let source = shared_package(&anchors);
    for sheet in [0, 1] {
        let mut workbook = Workbook::open(&source).unwrap();
        let error = workbook
            .apply_ops(
                vec![Op::InsertRows {
                    sheet: SheetId(sheet),
                    at: 2,
                    count: 1,
                }],
                options(),
            )
            .unwrap_err();
        assert_eq!(error.to_string(), REFUSAL, "sheet {sheet}");
        assert_eq!(drawing_xml(&workbook.save().unwrap()), drawing_xml(&source));
    }
}

/// Op by op the corner lands on the deletion point; a save mapping source rows through the
/// composed edits would put it on the next source row instead, so the delete is refused.
#[test]
fn a_delete_after_an_insert_that_the_save_could_not_reproduce_refuses() {
    let anchors = two_cell(None, (1, 4), (3, 8), 2);
    let mut workbook = Workbook::open(&package(&anchors)).unwrap();
    workbook
        .apply_ops(vec![insert_rows(5, 3)], options())
        .unwrap();
    let error = workbook
        .apply_ops(vec![delete_rows(3, 3)], options())
        .unwrap_err();
    assert_eq!(error.to_string(), REFUSAL);
    assert_eq!(
        drawing_xml(&workbook.save().unwrap()),
        source_drawing(&two_cell(None, (1, 4), (3, 11), 2))
    );
}

#[test]
fn an_insert_that_only_moves_a_picture_is_kept_and_undone() {
    let anchors = two_cell(None, (4, 1), (6, 3), 2);
    let mut workbook = Workbook::open(&package(&anchors)).unwrap();
    let before = workbook.model().clone();
    workbook
        .apply_ops(vec![insert_cols(3, 2)], options())
        .unwrap();
    assert_eq!(workbook.model(), &before);
    assert_eq!(
        drawing_xml(&workbook.save().unwrap()),
        source_drawing(&two_cell(None, (6, 1), (8, 3), 2))
    );
    workbook.undo(options()).unwrap();
    assert_eq!(
        drawing_xml(&workbook.save().unwrap()),
        source_drawing(&anchors)
    );
}

/// An `mc:AlternateContent` wrapper whose Choice and Fallback hold the given markup.
fn alternate(choice: &str, fallback: &str) -> String {
    format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"#
    )
}

#[test]
fn both_branches_of_an_alternate_content_drawing_move_alike() {
    let anchors = [
        alternate(
            &two_cell(Some("oneCell"), (1, 4), (3, 8), 2),
            &two_cell(Some("oneCell"), (1, 4), (3, 8), 3),
        ),
        one_cell((5, 6), 4),
    ]
    .concat();
    let expected = source_drawing(
        &[
            alternate(
                &two_cell(Some("oneCell"), (1, 6), (3, 10), 2),
                &two_cell(Some("oneCell"), (1, 6), (3, 10), 3),
            ),
            one_cell((5, 8), 4),
        ]
        .concat(),
    );
    assert_eq!(after(&anchors, insert_rows(2, 2)), expected);
    let columns = source_drawing(
        &[
            alternate(
                &two_cell(Some("oneCell"), (2, 4), (4, 8), 2),
                &two_cell(Some("oneCell"), (2, 4), (4, 8), 3),
            ),
            one_cell((6, 6), 4),
        ]
        .concat(),
    );
    assert_eq!(after(&anchors, insert_cols(0, 1)), columns);
}

#[test]
fn an_alternate_content_drawing_it_cannot_read_still_refuses_every_edit() {
    let cases = [
        (
            "branches on different cells",
            alternate(
                &two_cell(None, (1, 4), (3, 8), 2),
                &two_cell(None, (1, 5), (3, 8), 3),
            ),
        ),
        (
            "two anchors in one branch",
            alternate(
                &[
                    two_cell(None, (1, 4), (3, 8), 2),
                    two_cell(None, (1, 4), (3, 8), 3),
                ]
                .concat(),
                &two_cell(None, (1, 4), (3, 8), 4),
            ),
        ),
        (
            "something besides an anchor",
            alternate(
                r#"<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Loose"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>"#,
                &two_cell(None, (1, 4), (3, 8), 3),
            ),
        ),
    ];
    for (label, anchors) in cases {
        let source = package(&anchors);
        let mut workbook = Workbook::open(&source).unwrap();
        let error = workbook
            .apply_ops(vec![insert_rows(15, 1)], options())
            .unwrap_err();
        assert_eq!(error.to_string(), REFUSAL, "{label}");
        assert_eq!(
            drawing_xml(&workbook.save().unwrap()),
            drawing_xml(&source),
            "{label}"
        );
    }
}

#[test]
fn an_alternate_content_object_wholly_inside_deleted_rows_refuses() {
    let anchors = alternate(
        &two_cell(None, (1, 4), (3, 6), 2),
        &two_cell(None, (1, 4), (3, 6), 3),
    );
    let source = package(&anchors);
    let mut workbook = Workbook::open(&source).unwrap();
    let error = workbook
        .apply_ops(vec![delete_rows(3, 5)], options())
        .unwrap_err();
    assert_eq!(error.to_string(), REFUSAL);
    assert_eq!(
        after(&anchors, delete_rows(0, 2)),
        source_drawing(&alternate(
            &two_cell(None, (1, 2), (3, 4), 2),
            &two_cell(None, (1, 2), (3, 4), 3),
        ))
    );
}

#[cfg(feature = "unstable-track-moves")]
fn move_cols(col: u32, count: u32, before: u32) -> Op {
    Op::MoveCols {
        sheet: SheetId(0),
        col,
        count,
        before,
    }
}

#[cfg(feature = "unstable-track-moves")]
#[test]
fn a_track_move_carries_a_column_anchored_picture_to_its_new_column() {
    // anchored entirely in column A, which the move puts before E
    let anchors = two_cell(None, (0, 0), (0, 0), 2);
    let mut workbook = Workbook::open(&package(&anchors)).unwrap();
    workbook
        .apply_ops(vec![move_cols(0, 1, 4)], options())
        .unwrap();
    let saved = workbook.save().unwrap();
    Workbook::open(&saved).unwrap();
    assert_eq!(
        drawing_xml(&saved),
        source_drawing(&two_cell(None, (3, 0), (3, 0), 2))
    );
}

#[cfg(feature = "unstable-track-moves")]
#[test]
fn a_move_after_a_source_shift_lands_the_picture_with_its_shifted_cell() {
    let anchors = [
        two_cell(None, (0, 0), (0, 0), 2),
        two_cell(None, (1, 0), (1, 0), 3),
    ]
    .concat();
    let mut workbook = Workbook::open(&package(&anchors)).unwrap();
    workbook
        .apply_ops(vec![insert_cols(1, 1), move_cols(0, 1, 4)], options())
        .unwrap();
    let saved = workbook.save().unwrap();
    Workbook::open(&saved).unwrap();
    // the insert at B pushed B's anchor right; the move then put A after D,
    // so A's anchor lands on D and B's closes back up to C
    assert_eq!(
        drawing_xml(&saved),
        source_drawing(
            &[
                two_cell(None, (3, 0), (3, 0), 2),
                two_cell(None, (1, 0), (1, 0), 3),
            ]
            .concat()
        )
    );
}
