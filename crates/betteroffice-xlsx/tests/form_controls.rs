//! A form control is stored in a drawing, in its sheet, in a part with its properties and in a VML
//! drawing. A row or column edit moves all of them, and the links follow their cells.

use betteroffice_xlsx::{CalculationOptions, Op, SheetId, Workbook};

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const DATA: SheetId = SheetId(0);
const OTHER: SheetId = SheetId(1);
const REFUSAL: &str =
    "xl/drawings/drawing1.xml references cells this edit would move, and it cannot be rewritten";

#[derive(Clone)]
struct Control {
    kind: &'static str,
    edit_as: &'static str,
    /// Left, top, right and bottom.
    cells: [u32; 4],
    links: Vec<(&'static str, &'static str)>,
}

/// A check box that moves with its cells, a drop-down that also sizes with them, and an option
/// button in a group that does neither, each the way Excel writes it.
fn controls() -> Vec<Control> {
    vec![
        Control {
            kind: "Checkbox",
            edit_as: "oneCell",
            cells: [4, 9, 6, 11],
            links: vec![("Link", "$B$5")],
        },
        Control {
            kind: "Drop",
            edit_as: "twoCell",
            cells: [4, 12, 6, 16],
            links: vec![("Link", "Data!$B$7"), ("Range", "Other!$A$1:$A$5")],
        },
        Control {
            kind: "Radio",
            edit_as: "absolute",
            cells: [7, 1, 8, 2],
            links: vec![("Link", "$C$3"), ("Group", "$C$3")],
        },
    ]
}

fn escaped(link: &str) -> String {
    link.replace('&', "&amp;").replace('\'', "&apos;")
}

fn corner(prefix: &str, tag: &str, col: u32, row: u32) -> String {
    format!(
        "<{prefix}{tag}><xdr:col>{col}</xdr:col><xdr:colOff>190500</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>53340</xdr:rowOff></{prefix}{tag}>"
    )
}

impl Control {
    fn corners(&self, prefix: &str) -> String {
        let [left, top, right, bottom] = self.cells;
        corner(prefix, "from", left, top) + &corner(prefix, "to", right, bottom)
    }

    fn drawn(&self, id: usize, fallback: &str) -> String {
        let (corners, edit_as) = (self.corners("xdr:"), self.edit_as);
        format!(
            r#"<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><xdr:twoCellAnchor editAs="{edit_as}">{corners}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{id}" name="Control {id}" hidden="1"><a:extLst><a:ext uri="{{63B3BB69-23CF-44E3-9099-C40C66FF867C}}"><a14:compatExt spid="_x0000_s{id}"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></mc:Choice>{fallback}</mc:AlternateContent>"#
        )
    }

    fn in_sheet(&self, id: usize) -> String {
        let moves = match self.edit_as {
            "twoCell" => r#" moveWithCells="1" sizeWithCells="1""#,
            "oneCell" => r#" moveWithCells="1""#,
            _ => "",
        };
        let corners = self.corners("");
        format!(
            r#"<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="x14"><control shapeId="{id}" r:id="c{id}" name="Control {id}"><controlPr defaultSize="0" autoPict="0"><anchor{moves}>{corners}</anchor></controlPr></control></mc:Choice></mc:AlternateContent>"#
        )
    }

    fn properties(&self) -> String {
        let links: String = self
            .links
            .iter()
            .map(|(name, link)| format!(r#" fmla{name}="{}""#, escaped(link)))
            .collect();
        let kind = self.kind;
        format!(
            r#"<formControlPr xmlns="{X14}" objectType="{kind}" checked="Checked"{links} noThreeD="1"/>"#
        )
    }

    fn vml(&self, id: usize) -> String {
        let keeps = match self.edit_as {
            "twoCell" => "",
            "oneCell" => "<x:SizeWithCells/>",
            _ => "<x:MoveWithCells/><x:SizeWithCells/>",
        };
        let [left, top, right, bottom] = self.cells;
        let links: String = self
            .links
            .iter()
            .map(|(name, link)| format!("<x:Fmla{name}>{}</x:Fmla{name}>", escaped(link)))
            .collect();
        let kind = self.kind;
        let element = if kind == "Drop" { "rect" } else { "shape" };
        format!(
            "<v:{element} id=\"Control_x0020_{id}\" o:spid=\"_x0000_s{id}\" type=\"#_x0000_t201\" style='position:absolute;\n  margin-left:481.8pt'><v:textbox><div>Go<br></div></v:textbox><x:ClientData ObjectType=\"{kind}\">{keeps}<x:Anchor>\n    {left}, 25, {top}, 7, {right}, 1, {bottom}, 17</x:Anchor><x:FmlaMacro>[0]!Go</x:FmlaMacro><x:Checked>1</x:Checked>{links}</x:ClientData></v:{element}>"
        )
    }
}

/// The package with `controls` on its first sheet and a note on the cell in column B at `note`.
fn file(controls: &[Control], note: u32, fallback: &str) -> Vec<(String, Vec<u8>)> {
    let rels = |entries: &[(String, &str, String)]| {
        let entries: String = entries
            .iter()
            .map(|(id, kind, target)| {
                format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
            })
            .collect();
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{entries}</Relationships>"#
        )
    };
    let named =
        |id: &str, kind: &'static str, target: &str| (id.to_owned(), kind, target.to_owned());
    let ids = || (1025..).zip(controls);
    let rows: String = (1..=20)
        .map(|row| format!(r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c><c r="B{row}"><v>{row}</v></c></row>"#))
        .collect();
    let sheet = |tail: &str| {
        format!(
            r#"<worksheet xmlns="{MAIN}" xmlns:r="{REL}" xmlns:xdr="{XDR}" xmlns:x14="{X14}" xmlns:mc="{MC}"><sheetData>{rows}</sheetData>{tail}</worksheet>"#
        )
    };
    let held: String = ids().map(|(id, control)| control.in_sheet(id)).collect();
    let drawn: String = ids()
        .map(|(id, control)| control.drawn(id, fallback))
        .collect();
    let shapes: String = ids().map(|(id, control)| control.vml(id)).collect();
    let mut sheet_rels = vec![
        named("d1", "drawing", "../drawings/drawing1.xml"),
        named("v1", "vmlDrawing", "../drawings/vmlDrawing1.vml"),
        named("n1", "comments", "../comments1.xml"),
    ];
    sheet_rels.extend(ids().map(|(id, _)| {
        (
            format!("c{id}"),
            "ctrlProp",
            format!("../ctrlProps/ctrlProp{id}.xml"),
        )
    }));
    let types: String = [
        ("xl/workbook.xml", "spreadsheetml.sheet.main"),
        ("xl/worksheets/sheet1.xml", "spreadsheetml.worksheet"),
        ("xl/worksheets/sheet2.xml", "spreadsheetml.worksheet"),
        ("xl/comments1.xml", "spreadsheetml.comments"),
        ("xl/drawings/drawing1.xml", "drawing"),
    ]
    .iter()
    .map(|(part, kind)| {
        format!(r#"<Override PartName="/{part}" ContentType="application/vnd.openxmlformats-officedocument.{kind}+xml"/>"#)
    })
    .collect();
    let (note_row, below) = (note - 1, note + 3);
    let mut parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>{types}</Types>"#
            ),
        ),
        (
            "_rels/.rels".to_owned(),
            rels(&[named("r1", "officeDocument", "xl/workbook.xml")]),
        ),
        (
            "xl/workbook.xml".to_owned(),
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="Data" sheetId="1" r:id="s1"/><sheet name="Other" sheetId="2" r:id="s2"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels".to_owned(),
            rels(&[
                named("s1", "worksheet", "worksheets/sheet1.xml"),
                named("s2", "worksheet", "worksheets/sheet2.xml"),
            ]),
        ),
        (
            "xl/worksheets/sheet1.xml".to_owned(),
            sheet(&format!(
                r#"<drawing r:id="d1"/><legacyDrawing r:id="v1"/><mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="x14"><controls>{held}</controls></mc:Choice></mc:AlternateContent>"#
            )),
        ),
        ("xl/worksheets/sheet2.xml".to_owned(), sheet("")),
        (
            "xl/worksheets/_rels/sheet1.xml.rels".to_owned(),
            rels(&sheet_rels),
        ),
        (
            "xl/comments1.xml".to_owned(),
            format!(
                r#"<comments xmlns="{MAIN}"><authors><author>A</author></authors><commentList><comment ref="B{note}" authorId="0"><text><t>n</t></text></comment></commentList></comments>"#
            ),
        ),
        (
            "xl/drawings/drawing1.xml".to_owned(),
            format!(
                r#"<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{drawn}</xdr:wsDr>"#
            ),
        ),
        (
            "xl/drawings/vmlDrawing1.vml".to_owned(),
            format!(
                "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">{shapes}<v:shape id=\"_x0000_s2000\" type=\"#_x0000_t202\"><x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>2, 15, {note_row}, 2, 4, 15, {below}, 4</x:Anchor><x:Row>{note_row}</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>"
            ),
        ),
    ];
    for (id, control) in ids() {
        parts.push((
            format!("xl/ctrlProps/ctrlProp{id}.xml"),
            control.properties(),
        ));
    }
    parts
        .into_iter()
        .map(|(name, text)| (name, text.into_bytes()))
        .collect()
}

/// Everything the package holds about its controls: whole parts, and the sheet's `controls`.
fn held(parts: &[(String, Vec<u8>)]) -> Vec<(String, String)> {
    let mut held: Vec<(String, String)> = parts
        .iter()
        .filter(|(name, _)| {
            name.starts_with("xl/drawings/drawing")
                || name.ends_with(".vml")
                || name.contains("ctrlProps/")
                || name.ends_with("sheet1.xml")
        })
        .map(|(name, bytes)| {
            let text = String::from_utf8(bytes.clone()).unwrap();
            let controls = text
                .split_once("<controls>")
                .map(|(_, rest)| rest.split_once("</controls>").unwrap().0.to_owned());
            (name.clone(), controls.unwrap_or(text))
        })
        .collect();
    held.sort();
    held
}

fn open(parts: &[(String, Vec<u8>)]) -> Workbook {
    Workbook::open(&ooxml_opc::rezip_parts(parts).unwrap()).unwrap()
}

fn saved(book: &Workbook) -> Vec<(String, String)> {
    held(&ooxml_opc::unzip_parts(&book.save().unwrap()).unwrap())
}

fn rows(sheet: SheetId, at: u32) -> Op {
    Op::InsertRows {
        sheet,
        at,
        count: 1,
    }
}

fn options() -> CalculationOptions {
    CalculationOptions::default()
}

#[test]
fn all_places_of_a_control_follow_every_edit_and_back() {
    let moved = |cells: [[u32; 4]; 3], links: [&[(&'static str, &'static str)]; 3]| {
        let mut controls = controls();
        for (control, (cells, links)) in controls.iter_mut().zip(cells.into_iter().zip(links)) {
            control.cells = cells;
            control.links = links.to_vec();
        }
        controls
    };
    let cells = [[4, 9, 6, 11], [4, 12, 6, 16], [7, 1, 8, 2]];
    let check: &[_] = &[("Link", "$B$5")];
    let list: &[_] = &[("Link", "Data!$B$7"), ("Range", "Other!$A$1:$A$5")];
    let option: &[_] = &[("Link", "$C$3"), ("Group", "$C$3")];
    let name = |sheet, name: &str| Op::RenameSheet {
        sheet,
        name: name.into(),
    };
    let delete = |at, count| Op::DeleteRows {
        sheet: DATA,
        at,
        count,
    };
    let cases: Vec<(&str, Vec<Op>, Vec<Control>, u32)> = vec![
        (
            "a row above",
            vec![rows(DATA, 1)],
            moved(
                [[4, 10, 6, 12], [4, 13, 6, 17], [7, 1, 8, 2]],
                [
                    &[("Link", "$B$6")],
                    &[("Link", "Data!$B$8"), ("Range", "Other!$A$1:$A$5")],
                    &[("Link", "$C$4"), ("Group", "$C$4")],
                ],
            ),
            5,
        ),
        (
            "a row inside the list",
            vec![rows(DATA, 14)],
            moved(
                [[4, 9, 6, 11], [4, 12, 6, 17], [7, 1, 8, 2]],
                [check, list, option],
            ),
            4,
        ),
        (
            "a row inside the check box",
            vec![rows(DATA, 10)],
            moved(
                [[4, 9, 6, 11], [4, 13, 6, 17], [7, 1, 8, 2]],
                [check, list, option],
            ),
            4,
        ),
        ("a row below", vec![rows(DATA, 18)], controls(), 4),
        (
            "a column before",
            vec![Op::InsertCols {
                sheet: DATA,
                at: 2,
                count: 1,
            }],
            moved(
                [[5, 9, 7, 11], [5, 12, 7, 16], [7, 1, 8, 2]],
                [check, list, &[("Link", "$D$3"), ("Group", "$D$3")]],
            ),
            4,
        ),
        (
            "a row in the list's source",
            vec![rows(OTHER, 2)],
            moved(
                cells,
                [
                    check,
                    &[("Link", "Data!$B$7"), ("Range", "Other!$A$1:$A$6")],
                    option,
                ],
            ),
            4,
        ),
        (
            "the linked row deleted",
            vec![delete(4, 1)],
            moved(
                [[4, 8, 6, 10], [4, 11, 6, 15], [7, 1, 8, 2]],
                [
                    &[("Link", "#REF!")],
                    &[("Link", "Data!$B$6"), ("Range", "Other!$A$1:$A$5")],
                    option,
                ],
            ),
            4,
        ),
        (
            "both sheets renamed",
            vec![name(DATA, "Q1 & Q2"), name(OTHER, "It's")],
            moved(
                cells,
                [
                    check,
                    &[("Link", "'Q1 & Q2'!$B$7"), ("Range", "'It''s'!$A$1:$A$5")],
                    option,
                ],
            ),
            4,
        ),
        (
            "the cells of the list's source deleted",
            vec![Op::DeleteRows {
                sheet: OTHER,
                at: 0,
                count: 5,
            }],
            moved(
                cells,
                [
                    check,
                    &[("Link", "Data!$B$7"), ("Range", "Other!#REF!")],
                    option,
                ],
            ),
            4,
        ),
        (
            "the list's source removed",
            vec![Op::RemoveSheet { index: 1 }],
            moved(
                cells,
                [check, &[("Link", "Data!$B$7"), ("Range", "#REF!")], option],
            ),
            4,
        ),
    ];
    // a sheet with the name of a VML element is a sheet
    for (fallback, other) in [
        ("<mc:Fallback/>", "Other"),
        ("", "Other"),
        ("<mc:Fallback/>", "ClientData"),
    ] {
        let named = |mut parts: Vec<(String, Vec<u8>)>| {
            for (_, part) in &mut parts {
                let text = String::from_utf8(std::mem::take(part)).unwrap();
                *part = text.replace("Other", other).into_bytes();
            }
            parts
        };
        let source = named(file(&controls(), 4, fallback));
        for (case, ops, expected, note) in &cases {
            let mut book = open(&source);
            book.apply_ops(ops.clone(), options()).expect(case);
            let expected = held(&named(file(expected, *note, fallback)));
            assert_eq!(saved(&book), expected, "{case}");
            let reopened = Workbook::open(&book.save().unwrap()).unwrap();
            assert_eq!(saved(&reopened), expected, "{case}, opened again");
            book.undo(options()).unwrap();
            assert_eq!(saved(&book), held(&source), "{case}, undone");
            book.redo(options()).unwrap();
            assert_eq!(saved(&book), expected, "{case}, redone");
        }
    }
}

#[test]
fn a_list_from_a_defined_name_keeps_it_while_its_linked_cell_follows() {
    let list = |top: u32, link: &'static str| {
        vec![Control {
            kind: "List",
            edit_as: "oneCell",
            cells: [4, top, 6, top + 4],
            links: vec![("Range", "ClientData"), ("Link", link)],
        }]
    };
    let mut book = open(&file(&list(9, "$B$5"), 4, "<mc:Fallback/>"));
    book.apply_ops(vec![rows(DATA, 1)], options()).unwrap();
    let expected = held(&file(&list(10, "$B$6"), 5, "<mc:Fallback/>"));
    assert_eq!(saved(&book), expected);
}

#[test]
fn what_is_not_known_to_be_a_form_control_refuses_as_before() {
    let source = file(&controls(), 4, "<mc:Fallback/>");
    let with = |path: &str, from: &str, to: &str| {
        let mut parts = source.clone();
        let (_, part) = parts.iter_mut().find(|(name, _)| name == path).unwrap();
        let text = String::from_utf8(part.clone()).unwrap();
        assert!(text.contains(from), "{path} {from}");
        *part = text.replacen(from, to, 1).into_bytes();
        parts
    };
    let (sheet, vml) = ("xl/worksheets/sheet1.xml", "xl/drawings/vmlDrawing1.vml");
    for (case, parts) in [
        (
            "an ActiveX control",
            with(
                "xl/worksheets/_rels/sheet1.xml.rels",
                "/ctrlProp\"",
                "/control\"",
            ),
        ),
        (
            "other cells in the sheet",
            with(sheet, "<xdr:row>11</xdr:row>", "<xdr:row>12</xdr:row>"),
        ),
        (
            "other cells in the VML drawing",
            with(vml, " 4, 25, 9, 7,", " 4, 25, 8, 7,"),
        ),
        (
            "another mode in the VML drawing",
            with(vml, "<x:SizeWithCells/><x:Anchor>", "<x:Anchor>"),
        ),
        (
            "no shape in the VML drawing",
            with(vml, "_x0000_s1025", "_x0000_s3025"),
        ),
        (
            "something behind the empty branch",
            with(
                "xl/drawings/drawing1.xml",
                "<mc:Fallback/>",
                "<mc:Fallback/><mc:Choice/>",
            ),
        ),
    ] {
        let mut book = open(&parts);
        let error = book
            .apply_ops(vec![rows(DATA, 1)], options())
            .expect_err(case);
        assert_eq!(error.to_string(), REFUSAL, "{case}");
        assert_eq!(saved(&book), held(&parts), "{case}");
    }
}

#[test]
fn deleting_every_row_under_a_control_is_refused() {
    let mut book = open(&file(&controls(), 4, "<mc:Fallback/>"));
    let all = Op::DeleteRows {
        sheet: DATA,
        at: 11,
        count: 7,
    };
    let error = book.apply_ops(vec![all], options()).unwrap_err();
    assert_eq!(error.to_string(), REFUSAL);
}
