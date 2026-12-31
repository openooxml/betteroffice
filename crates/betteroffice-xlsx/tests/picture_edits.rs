use std::collections::{BTreeMap, BTreeSet};

use base64::{Engine as _, engine::general_purpose::STANDARD};
use betteroffice_xlsx::{CalculationOptions, DrawCmd, Op, Rect, SheetId, Viewport, Workbook};
use ooxml_fidelity::{XmlElement, parse_part};
use ooxml_opc::{parse_content_types, rezip_parts, unzip_parts};
use serde_json::{Value, json};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CHART: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const DRAW: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const TYPES: &str = "[Content_Types].xml";
const SHEET: &str = "xl/worksheets/sheet1.xml";
const SHEET_RELS: &str = "xl/worksheets/_rels/sheet1.xml.rels";
const DRAWING: &str = "xl/drawings/drawing1.xml";
const DRAWING_RELS: &str = "xl/drawings/_rels/drawing1.xml.rels";
const PX: i64 = 9525;

type Parts = Vec<(String, Vec<u8>)>;
type Check<T = ()> = Result<T, Box<dyn std::error::Error>>;
type Drawn = (Vec<u8>, Rect);

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Source {
    NoDrawing,
    EmptyDrawing,
    Pictures,
    Charts,
}

#[derive(Clone, Copy, Debug)]
struct Case {
    source: Source,
    prefix: &'static str,
    ext: &'static str,
}

/// Where a picture is expected, in the terms of a hand-written one-cell anchor.
#[derive(Clone, Debug)]
struct Expected {
    id: String,
    image: u8,
    ext: &'static str,
    at: [i64; 4],
    size: [i64; 2],
}

#[derive(Clone, Copy, Debug)]
enum Step {
    Add(&'static str, u8, [i64; 2]),
    Move(&'static str, [i64; 4]),
    Resize(&'static str, [i64; 2]),
    Remove(&'static str),
    InsertRows(u32, u32),
    DeleteRows(u32, u32),
    InsertCols(u32, u32),
    DeleteCols(u32, u32),
    RowHeight(u32),
    Undo,
    Redo,
    Reopen,
}

impl Step {
    fn moves_cells(self) -> bool {
        matches!(
            self,
            Step::InsertRows(..)
                | Step::DeleteRows(..)
                | Step::InsertCols(..)
                | Step::DeleteCols(..)
        )
    }
}

const ALT: &str = "Tom & \"Ann\" <logo>";
const FIRST: &str = "xl/drawings/drawing1.xml#0";
const SECOND: &str = "xl/drawings/drawing1.xml#1";

fn cases() -> Vec<Case> {
    let mut cases = Vec::new();
    for source in [
        Source::NoDrawing,
        Source::EmptyDrawing,
        Source::Pictures,
        Source::Charts,
    ] {
        for (prefix, ext) in [("xdr:", "png"), ("xdr:", "jpeg"), ("", "png")] {
            cases.push(Case {
                source,
                prefix,
                ext,
            });
        }
    }
    cases
}

fn sequences(source: Source) -> Vec<(&'static str, Vec<Step>)> {
    use Step::*;
    let mut all = vec![
        ("add", vec![Add("a", 3, [2, 5])]),
        ("add-undo", vec![Add("a", 3, [2, 5]), Undo]),
        ("add-undo-redo", vec![Add("a", 3, [2, 5]), Undo, Redo]),
        (
            "add-same-image-twice",
            vec![Add("a", 3, [2, 5]), Add("b", 3, [6, 9])],
        ),
        (
            "add-two-images",
            vec![Add("a", 3, [2, 5]), Add("b", 4, [6, 9])],
        ),
        ("add-remove", vec![Add("a", 3, [2, 5]), Remove("a")]),
        (
            "add-remove-undo",
            vec![Add("a", 3, [2, 5]), Remove("a"), Undo],
        ),
        (
            "add-twice-remove-one",
            vec![Add("a", 3, [2, 5]), Add("b", 3, [6, 9]), Remove("a")],
        ),
        (
            "add-move",
            vec![Add("a", 3, [2, 5]), Move("a", [3, 7, 40, 12])],
        ),
        (
            "add-move-undo",
            vec![Add("a", 3, [2, 5]), Move("a", [3, 7, 40, 12]), Undo],
        ),
        (
            "add-resize",
            vec![Add("a", 3, [2, 5]), Resize("a", [150, 90])],
        ),
        (
            "add-rows-above",
            vec![Add("a", 3, [2, 5]), InsertRows(1, 3)],
        ),
        (
            "add-rows-inside",
            vec![Add("a", 3, [2, 5]), InsertRows(6, 2)],
        ),
        (
            "add-delete-above",
            vec![Add("a", 3, [2, 5]), DeleteRows(1, 2)],
        ),
        (
            "add-delete-covering",
            vec![Add("a", 3, [2, 5]), DeleteRows(4, 12)],
        ),
        ("add-row-height", vec![Add("a", 3, [2, 5]), RowHeight(6)]),
        (
            "add-reopen-add",
            vec![Add("a", 3, [2, 5]), Reopen, Add("b", 4, [6, 9])],
        ),
        ("row-height-add", vec![RowHeight(6), Add("a", 3, [2, 5])]),
        ("add-cols-left", vec![Add("a", 3, [2, 5]), InsertCols(0, 2)]),
        (
            "add-delete-cols-left",
            vec![Add("a", 3, [2, 5]), DeleteCols(0, 1)],
        ),
    ];
    if source != Source::Charts {
        all.push((
            "add-delete-cols-covering",
            vec![Add("a", 3, [2, 5]), DeleteCols(2, 1)],
        ));
    }
    if source == Source::Pictures {
        all.extend([
            ("move-source", vec![Move(FIRST, [3, 20, 40, 12])]),
            ("move-source-undo", vec![Move(FIRST, [3, 20, 40, 12]), Undo]),
            ("resize-source", vec![Resize(FIRST, [150, 90])]),
            ("remove-source", vec![Remove(FIRST)]),
            ("remove-source-undo", vec![Remove(FIRST), Undo]),
            ("remove-both", vec![Remove(FIRST), Remove(SECOND)]),
            (
                "remove-source-then-move-other",
                vec![Remove(FIRST), Move(SECOND, [3, 20, 40, 12])],
            ),
            (
                "remove-source-add",
                vec![Remove(FIRST), Add("a", 3, [2, 5])],
            ),
            (
                "move-source-rows-above",
                vec![Move(FIRST, [3, 20, 40, 12]), InsertRows(1, 3)],
            ),
            (
                "move-source-cols-left",
                vec![Move(FIRST, [3, 20, 40, 12]), InsertCols(0, 2)],
            ),
        ]);
        let mut returns = vec![
            Remove(SECOND),
            Move(FIRST, [1, 25, 2, 1]),
            InsertRows(18, 3),
            DeleteRows(17, 2),
            Move(FIRST, [1, 17, 2, 1]),
        ];
        let mut meets = vec![
            Remove(SECOND),
            InsertRows(18, 3),
            Move(FIRST, [1, 20, 2, 1]),
            DeleteRows(17, 3),
        ];
        all.push(("move-source-rows-move-back", returns.clone()));
        all.push(("move-source-delete-meets-start", meets.clone()));
        all.push((
            "move-source-delete-rest-move-back",
            vec![
                Remove(SECOND),
                Move(FIRST, [1, 3, 2, 1]),
                DeleteRows(17, (1 << 20) - 17),
                Move(FIRST, [1, 17, 2, 1]),
            ],
        ));
        returns.push(Undo);
        all.push(("move-source-rows-move-back-undo", returns.clone()));
        returns.extend([Undo; 4]);
        all.push(("move-source-rows-move-back-undo-all", returns));
        meets.extend([Undo; 4]);
        all.push(("move-source-delete-meets-start-undo-all", meets));
    }
    all
}

fn image(ext: &str, id: u8) -> Vec<u8> {
    if ext == "jpeg" {
        let mut bytes = b"\xff\xd8\xff\xe0\x00\x10JFIF\0\x01\x01\0\0\x01\0\x01\0\0".to_vec();
        bytes.extend_from_slice(b"\xff\xfe\0\x03");
        bytes.push(id);
        bytes.extend_from_slice(b"\xff\xdb\0\x43\0");
        bytes.extend([1; 64]);
        bytes.extend_from_slice(b"\xff\xc0\0\x0b\x08\0\x01\0\x01\x01\x01\x11\0");
        for table in [0, 0x10] {
            bytes.extend([0xff, 0xc4, 0, 20, table, 1]);
            bytes.extend([0; 16]);
        }
        bytes.extend_from_slice(b"\xff\xda\0\x08\x01\x01\0\0\x3f\0\x3f\xff\xd9");
        return bytes;
    }
    let mut bytes = Vec::new();
    let mut encoder = png::Encoder::new(&mut bytes, 1, 1);
    encoder.set_color(png::ColorType::Rgb);
    encoder.set_depth(png::BitDepth::Eight);
    let mut writer = encoder.write_header().unwrap();
    writer.write_image_data(&[id * 50, 32, 180]).unwrap();
    writer.finish().unwrap();
    bytes
}

fn relationship(id: &str, kind: &str, target: &str) -> String {
    format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
}

fn rels(entries: &str) -> Vec<u8> {
    format!(r#"<Relationships xmlns="{RELS}">{entries}</Relationships>"#).into_bytes()
}

fn picture_anchor(picture: &Expected, id: usize) -> String {
    let [col, row, x, y] = picture.at;
    let [cx, cy] = picture.size;
    let image = picture.image;
    format!(
        r#"<xdr:oneCellAnchor><xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>{x}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{y}</xdr:rowOff></xdr:from><xdr:ext cx="{cx}" cy="{cy}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{id}" name="Picture {id}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="img{image}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>"#
    )
}

impl Case {
    fn existing(self) -> Vec<Expected> {
        if self.source != Source::Pictures {
            return Vec::new();
        }
        [(FIRST, 1, 1), (SECOND, 2, 5)]
            .map(|(id, image, col)| Expected {
                id: id.into(),
                image,
                ext: self.ext,
                at: [col, 17, 2 * PX, PX],
                size: [96 * PX, 48 * PX],
            })
            .to_vec()
    }

    fn package(self, pictures: &[Expected], drawing: bool) -> Parts {
        let mime = "application/vnd.openxmlformats-officedocument";
        let mut types = format!(
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="{mime}.spreadsheetml.sheet.main+xml"/><Override PartName="/{SHEET}" ContentType="{mime}.spreadsheetml.worksheet+xml"/>"#
        );
        let mut parts: Parts = vec![
            (
                "_rels/.rels".into(),
                rels(&relationship("book", "officeDocument", "xl/workbook.xml")),
            ),
            (
                "xl/workbook.xml".into(),
                format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#).into_bytes(),
            ),
            (
                "xl/_rels/workbook.xml.rels".into(),
                rels(&relationship("rId1", "worksheet", "worksheets/sheet1.xml")),
            ),
        ];
        let element = if drawing {
            r#"<drawing r:id="art"/>"#
        } else {
            ""
        };
        parts.push((
            SHEET.into(),
            format!(r#"<worksheet xmlns="{MAIN}" xmlns:r="{REL}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="30"><c r="J30"><v>2</v></c></row></sheetData><printOptions gridLines="1"/>{element}<extLst/></worksheet>"#).into_bytes(),
        ));
        if drawing {
            let mut anchors = String::new();
            let mut entries = String::new();
            let mut media = BTreeSet::new();
            let mut extensions = BTreeSet::new();
            if self.source == Source::Charts {
                anchors += &format!(
                    r#"<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>18</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>24</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="7" name="Chart 7"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="{CHART}"><c:chart xmlns:c="{CHART}" r:id="chart1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"#
                );
                entries += &relationship("chart1", "chart", "../charts/chart1.xml");
                types += &format!(
                    r#"<Override PartName="/xl/charts/chart1.xml" ContentType="{mime}.drawingml.chart+xml"/>"#
                );
                parts.push((
                    "xl/charts/chart1.xml".into(),
                    format!(r#"<c:chartSpace xmlns:c="{CHART}"><c:chart><c:plotArea><c:pieChart><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>"#).into_bytes(),
                ));
            }
            for (index, picture) in pictures.iter().enumerate() {
                anchors += &picture_anchor(picture, index + 1);
                let (id, ext) = (picture.image, picture.ext);
                if media.insert(id) {
                    let target = format!("../media/image{id}.{ext}");
                    entries += &relationship(&format!("img{id}"), "image", &target);
                    parts.push((format!("xl/media/image{id}.{ext}"), image(ext, id)));
                }
                extensions.insert(ext);
            }
            for ext in extensions {
                types += &format!(r#"<Default Extension="{ext}" ContentType="image/{ext}"/>"#);
            }
            types +=
                &format!(r#"<Override PartName="/{DRAWING}" ContentType="{mime}.drawing+xml"/>"#);
            let declaration = format!("xmlns:{}", self.prefix);
            let binding = declaration.trim_end_matches(':');
            parts.push((
                SHEET_RELS.into(),
                rels(&relationship("art", "drawing", "../drawings/drawing1.xml")),
            ));
            parts.push((
                DRAWING.into(),
                format!(r#"<xdr:wsDr {binding}="{DRAW}" xmlns:a="{A}" xmlns:r="{REL}">{anchors}</xdr:wsDr>"#)
                    .replace("xdr:", self.prefix)
                    .into_bytes(),
            ));
            parts.push((DRAWING_RELS.into(), rels(&entries)));
        }
        parts.push((TYPES.into(), (types + "</Types>").into_bytes()));
        parts
    }
}

fn op(value: Value) -> Check<Op> {
    let kind = value["type"].to_string();
    serde_json::from_value(value).map_err(|error| format!("{kind}: {error}").into())
}

fn one_cell(at: [i64; 4], size: [i64; 2]) -> Value {
    json!({
        "kind": "oneCell",
        "from": { "col": at[0], "colOff": at[2], "row": at[1], "rowOff": at[3] },
        "extent": { "cx": size[0], "cy": size[1] },
    })
}

/// The hand-computed result of one step; undo and redo pick from `history`.
fn follow(expected: &mut Vec<Expected>, step: Step, ext: &'static str) {
    let find = |expected: &[Expected], id: &str| {
        expected
            .iter()
            .position(|picture| picture.id == id)
            .expect("a step names a picture that exists")
    };
    match step {
        Step::Add(id, image, [col, row]) => expected.push(Expected {
            id: id.into(),
            image,
            ext,
            at: [col, row, 0, 0],
            size: [120 * PX, 80 * PX],
        }),
        Step::Move(id, [col, row, x, y]) => {
            let index = find(expected, id);
            expected[index].at = [col, row, x * PX, y * PX];
        }
        Step::Resize(id, [w, h]) => {
            let index = find(expected, id);
            expected[index].size = [w * PX, h * PX];
        }
        Step::Remove(id) => {
            let index = find(expected, id);
            expected.remove(index);
        }
        Step::InsertRows(at, count) | Step::InsertCols(at, count) => {
            let axis = usize::from(matches!(step, Step::InsertRows(..)));
            for picture in expected {
                if picture.at[axis] >= i64::from(at) {
                    picture.at[axis] += i64::from(count);
                }
            }
        }
        Step::DeleteRows(at, count) | Step::DeleteCols(at, count) => {
            let axis = usize::from(matches!(step, Step::DeleteRows(..)));
            let (at, end) = (i64::from(at), i64::from(at + count));
            for picture in expected {
                if picture.at[axis] >= end {
                    picture.at[axis] -= end - at;
                } else if picture.at[axis] >= at {
                    picture.at[axis] = at;
                    picture.at[axis + 2] = 0;
                }
            }
        }
        Step::RowHeight(_) | Step::Undo | Step::Redo | Step::Reopen => {}
    }
}

fn step_op(step: Step, before: &[Expected], after: &[Expected], asset: &str) -> Check<Op> {
    let anchor = |pictures: &[Expected], id: &str| {
        let picture = pictures.iter().find(|picture| picture.id == id).unwrap();
        one_cell(picture.at, picture.size)
    };
    let sheet = SheetId(0);
    match step {
        Step::Add(id, number, _) => {
            let picture = after.iter().find(|picture| picture.id == id).unwrap();
            op(json!({
                "type": "addPicture",
                "sheet": 0,
                "picture": id,
                "anchor": anchor(after, id),
                "contentType": format!("image/{}", picture.ext),
                "data": STANDARD.encode(image(picture.ext, number)),
                "altText": ALT,
            }))
        }
        Step::Move(id, _) | Step::Resize(id, _) => op(json!({
            "type": "setPictureAnchor",
            "sheet": 0,
            "picture": id,
            "part": asset,
            "from": anchor(before, id),
            "to": anchor(after, id),
        })),
        Step::Remove(id) => op(json!({
            "type": "removePicture",
            "sheet": 0,
            "picture": id,
            "part": asset,
            "from": anchor(before, id),
        })),
        Step::InsertRows(at, count) => Ok(Op::InsertRows { sheet, at, count }),
        Step::DeleteRows(at, count) => Ok(Op::DeleteRows { sheet, at, count }),
        Step::InsertCols(at, count) => Ok(Op::InsertCols { sheet, at, count }),
        Step::DeleteCols(at, count) => Ok(Op::DeleteCols { sheet, at, count }),
        Step::RowHeight(row) => Ok(Op::SetRowHeight {
            sheet,
            row,
            height: Some(61.5),
        }),
        Step::Undo | Step::Redo | Step::Reopen => unreachable!(),
    }
}

fn drawn(book: &Workbook) -> Check<Vec<(String, Drawn)>> {
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 5000.0,
        height: 5000.0,
    };
    let mut found = Vec::new();
    for command in book.display_list_for(SheetId(0), &viewport)?.commands {
        if let DrawCmd::Image {
            asset_id,
            x,
            y,
            w,
            h,
            ..
        } = command
        {
            let bytes = book.media_bytes(&asset_id)?;
            found.push((asset_id.to_string(), (bytes, Rect { x, y, w, h })));
        }
    }
    Ok(found)
}

fn same_pictures(what: &str, actual: &Workbook, wanted: &Workbook) -> Check {
    let (actual, wanted) = (drawn(actual)?, drawn(wanted)?);
    let near = |a: Rect, b: Rect| {
        [(a.x, b.x), (a.y, b.y), (a.w, b.w), (a.h, b.h)]
            .iter()
            .all(|(a, b)| (a - b).abs() <= 0.01)
    };
    let rects = |list: &[(String, Drawn)]| list.iter().map(|(_, (_, r))| *r).collect::<Vec<_>>();
    if actual.len() != wanted.len() {
        return Err(format!("{what}: {} pictures, not {}", actual.len(), wanted.len()).into());
    }
    for ((_, a), (_, b)) in actual.iter().zip(&wanted) {
        if a.0 != b.0 {
            return Err(format!("{what}: another image at {:?}", a.1).into());
        }
        if !near(a.1, b.1) {
            let (actual, wanted) = (rects(&actual), rects(&wanted));
            return Err(format!("{what}: drawn at {actual:?}, not {wanted:?}").into());
        }
    }
    Ok(())
}

fn resolve(path: &str, target: &str) -> String {
    if let Some(absolute) = target.strip_prefix('/') {
        return absolute.into();
    }
    let base = path.split_once("_rels/").map_or("", |(base, _)| base);
    let mut dirs: Vec<_> = base.split_terminator('/').collect();
    for step in target.split('/') {
        if step == ".." {
            dirs.pop();
        } else if step != "." {
            dirs.push(step);
        }
    }
    dirs.join("/")
}

fn described<'a>(element: &'a XmlElement, found: &mut Vec<(&'a str, Option<&'a str>)>) {
    if element.local == "cNvPr"
        && let Some(id) = element.attribute("", "id")
    {
        found.push((id, element.attribute("", "descr")));
    }
    for child in element.element_children() {
        described(child, found);
    }
}

/// Every relationship resolves, every part has a content type and an owner, ids are unique, and the
/// sheet points at one drawing at its place in the schema when it has something to draw.
fn sound(parts: &Parts, drawing: bool) -> Check {
    let names: BTreeSet<&str> = parts.iter().map(|(path, _)| path.as_str()).collect();
    if names.len() != parts.len() {
        return Err("two parts share a name".into());
    }
    let types = parse_content_types(parts)?;
    let mut reached = BTreeSet::new();
    let mut art = None;
    for (path, bytes) in parts {
        if path == TYPES {
            continue;
        }
        let kind = types
            .content_type_for(path)
            .ok_or_else(|| format!("{path} has no content type"))?;
        let wanted = match path.rsplit_once('.').map(|(_, ext)| ext) {
            Some("png") => Some("image/png"),
            Some("jpeg") => Some("image/jpeg"),
            Some("xml") if path.starts_with("xl/drawings/") => {
                Some("application/vnd.openxmlformats-officedocument.drawing+xml")
            }
            _ => None,
        };
        if wanted.is_some_and(|wanted| wanted != kind) {
            return Err(format!("{path} is declared {kind}").into());
        }
        if path.ends_with(".rels") {
            let mut ids = BTreeSet::new();
            let root = parse_part(bytes, path, &Default::default())?;
            for entry in root.element_children() {
                let id = entry.attribute("", "Id").ok_or("relationship without Id")?;
                let target = entry.attribute("", "Target").ok_or("no Target")?;
                let target = resolve(path, target);
                if !ids.insert(id.to_owned()) {
                    return Err(format!("{path} repeats {id}").into());
                }
                let kind = entry.attribute("", "Type").ok_or("no Type")?;
                let wanted = match target.split('/').nth(1) {
                    Some("drawings") => "/drawing",
                    Some("media") => "/image",
                    _ => "",
                };
                if !kind.ends_with(wanted) {
                    return Err(format!("{path} calls {target} {kind}").into());
                }
                if path == SHEET_RELS && wanted == "/drawing" {
                    art = Some(id.to_owned());
                }
                if !names.contains(target.as_str()) {
                    return Err(format!("{path} points at missing {target}").into());
                }
                reached.insert(target);
            }
        }
    }
    for path in &names {
        if !path.ends_with(".rels") && *path != TYPES && !reached.contains(*path) {
            return Err(format!("{path} is left behind").into());
        }
    }
    let part = |wanted: &str| parts.iter().find(|(path, _)| path == wanted);
    let (_, sheet) = part(SHEET).ok_or("no sheet part")?;
    let root = parse_part(sheet, SHEET, &Default::default())?;
    let order: Vec<_> = root
        .element_children()
        .map(|child| child.local.clone())
        .collect();
    let at = |name: &str| order.iter().position(|child| child == name);
    match (at("drawing"), drawing) {
        (Some(at_drawing), true) => {
            if at("printOptions") > Some(at_drawing) || at("extLst").is_some_and(|x| x < at_drawing)
            {
                return Err(format!("drawing out of order: {order:?}").into());
            }
            let element = root.element_children().nth(at_drawing).unwrap();
            if element.attribute(REL, "id") != art.as_deref() {
                return Err(format!("drawing does not name relationship {art:?}").into());
            }
        }
        (None, false) => {}
        (found, _) => return Err(format!("drawing {found:?} in {order:?}").into()),
    }
    if order.iter().filter(|child| *child == "drawing").count() > 1 {
        return Err("two drawing elements".into());
    }
    if let Some((_, bytes)) = part(DRAWING) {
        let root = parse_part(bytes, DRAWING, &Default::default())?;
        if root.local != "wsDr" || root.namespace != DRAW {
            return Err(format!("{DRAWING} holds {}", root.local).into());
        }
        if let Some(anchor) = root.element_children().find(|anchor| {
            anchor.element_children().last().map(|x| x.local.as_str()) != Some("clientData")
        }) {
            return Err(format!("{} does not end with clientData", anchor.local).into());
        }
        let mut objects = Vec::new();
        described(&root, &mut objects);
        let mut ids = BTreeSet::new();
        for (id, _) in objects {
            if !ids.insert(id) {
                return Err(format!("two drawing objects share id {id}").into());
            }
        }
    }
    Ok(())
}

fn part_map(parts: &Parts) -> BTreeMap<&str, &[u8]> {
    parts
        .iter()
        .map(|(path, bytes)| (path.as_str(), bytes.as_slice()))
        .collect()
}

/// Parts an edit of pictures has no business in are byte for byte what a save without it writes.
fn others_untouched(saved: &Parts, plain: &Parts) -> Check {
    let saved = part_map(saved);
    for (path, bytes) in part_map(plain) {
        let own = path == TYPES
            || path == SHEET
            || path == SHEET_RELS
            || path.starts_with("xl/drawings/")
            || path.starts_with("xl/media/");
        if !own && saved.get(path) != Some(&bytes) {
            return Err(format!("{path} changed").into());
        }
    }
    Ok(())
}

/// The save of a workbook that was edited and put back, which is what a picture edit is compared to.
fn plain_save(bytes: &[u8], steps: &[Step]) -> Check<Parts> {
    let options = CalculationOptions::default;
    let mut book = Workbook::open(bytes)?;
    book.apply_ops(vec![step_op(Step::RowHeight(40), &[], &[], "")?], options())?;
    book.undo(options())?;
    for step in steps {
        if step.moves_cells() || matches!(step, Step::RowHeight(_)) {
            book.apply_ops(vec![step_op(*step, &[], &[], "")?], options())?;
        }
    }
    Ok(unzip_parts(&book.save()?)?)
}

fn run(case: Case, steps: &[Step]) -> Check {
    let options = CalculationOptions::default;
    let has_drawing = case.source != Source::NoDrawing;
    let source = rezip_parts(&case.package(&case.existing(), has_drawing))?;
    let mut book = Workbook::open(&source)?;
    let mut expected = case.existing();
    let mut done: Vec<Vec<Expected>> = Vec::new();
    let mut undone: Vec<Vec<Expected>> = Vec::new();
    let mut seen = vec![drawn(&book)?];
    for &step in steps {
        match step {
            Step::Undo => {
                if !book.undo(options())?.applied {
                    return Err("nothing to undo".into());
                }
                undone.push(expected);
                expected = done.pop().ok_or("the steps undo too often")?;
            }
            Step::Redo => {
                if !book.redo(options())?.applied {
                    return Err("nothing to redo".into());
                }
                done.push(expected);
                expected = undone.pop().ok_or("the steps redo too often")?;
            }
            Step::Reopen => {
                book = Workbook::open(&book.save()?)?;
                done.clear();
                undone.clear();
                seen = vec![drawn(&book)?];
            }
            _ => {
                let before = expected.clone();
                follow(&mut expected, step, case.ext);
                let asset = match step {
                    Step::Move(id, _) | Step::Resize(id, _) | Step::Remove(id) => {
                        let index = before.iter().position(|picture| picture.id == id);
                        drawn(&book)?[index.unwrap()].0.clone()
                    }
                    _ => String::new(),
                };
                let depth = book.history_state().undo_depth;
                book.apply_ops(vec![step_op(step, &before, &expected, &asset)?], options())?;
                if book.history_state().undo_depth != depth + 1 {
                    return Err(format!("{step:?} is not one undo step").into());
                }
                done.push(before);
                undone.clear();
                seen.truncate(done.len());
                seen.push(drawn(&book)?);
            }
        }
        if matches!(step, Step::Undo | Step::Redo) && drawn(&book)? != seen[done.len()] {
            return Err(format!("{step:?} does not bring back what was drawn").into());
        }
    }

    let mut wanted = Workbook::open(&rezip_parts(&case.package(&expected, true))?)?;
    for step in steps {
        if matches!(step, Step::RowHeight(_)) {
            wanted.apply_ops(vec![step_op(*step, &[], &[], "")?], options())?;
        }
    }
    same_pictures("after the edits", &book, &wanted)?;
    let bare = rezip_parts(&case.package(&[], has_drawing))?;
    let plain = plain_save(&bare, steps)?;
    let saved = book.save()?;
    if done.is_empty() || !steps.iter().any(|step| step.moves_cells()) {
        kept_anchors(case, &unzip_parts(&saved)?, &expected)?;
    }
    check_saved(&saved, &plain, &expected, &wanted, has_drawing)
}

/// Objects of the drawing that were not edited, or were put back, keep their markup.
fn kept_anchors(case: Case, saved: &Parts, expected: &[Expected]) -> Check {
    let xml = |parts: &Parts| {
        let part = parts.iter().find(|(path, _)| path == DRAWING);
        part.map(|(_, bytes)| String::from_utf8_lossy(bytes).into_owned())
            .unwrap_or_default()
    };
    let mut kept: Vec<_> = case
        .existing()
        .iter()
        .enumerate()
        .filter(|(_, own)| {
            expected
                .iter()
                .any(|p| p.id == own.id && p.at == own.at && p.size == own.size)
        })
        .map(|(index, own)| picture_anchor(own, index + 1).replace("xdr:", case.prefix))
        .collect();
    if case.source == Source::Charts {
        let source = xml(&case.package(&[], true));
        let start = source.find(&format!("<{}twoCellAnchor", case.prefix));
        let end = source.find(&format!("</{}wsDr", case.prefix));
        kept.push(source[start.ok_or("no chart")?..end.ok_or("no end")?].into());
    }
    let drawing = xml(saved);
    match kept
        .iter()
        .find(|anchor| !drawing.contains(anchor.as_str()))
    {
        Some(lost) => Err(format!("changed an object nobody edited: {lost}").into()),
        None => Ok(()),
    }
}

fn check_saved(
    bytes: &[u8],
    plain: &Parts,
    expected: &[Expected],
    wanted: &Workbook,
    has_drawing: bool,
) -> Check {
    let saved = unzip_parts(bytes)?;
    sound(&saved, has_drawing || !expected.is_empty())?;
    others_untouched(&saved, plain)?;
    let images: BTreeSet<_> = expected.iter().map(|picture| picture.image).collect();
    let media = saved
        .iter()
        .filter(|(path, _)| path.starts_with("xl/media/"))
        .count();
    if media != images.len() {
        return Err(format!("{media} media parts for {} images", images.len()).into());
    }
    let xml = saved
        .iter()
        .find(|(path, _)| path.starts_with("xl/drawings/") && path.ends_with(".xml"))
        .map(|(_, bytes)| String::from_utf8_lossy(bytes).into_owned())
        .unwrap_or_default();
    let authored = expected.iter().filter(|p| !p.id.contains('#')).count();
    let written = xml.matches(r#"twoCellAnchor editAs="oneCell""#).count();
    let mut objects = Vec::new();
    let root = match xml.as_str() {
        "" => None,
        xml => Some(parse_part(xml.as_bytes(), DRAWING, &Default::default())?),
    };
    if let Some(root) = &root {
        described(root, &mut objects);
    }
    let kept = objects.iter().filter(|(_, d)| *d == Some(ALT)).count();
    if (written, kept) != (authored, authored) {
        return Err(format!("{authored} added, {written} anchors, {kept} alt texts").into());
    }
    same_pictures("after save and reopen", &Workbook::open(bytes)?, wanted)
}

#[test]
fn picture_edits_draw_save_and_undo() {
    let mut failures = Vec::new();
    let mut ran = 0;
    for case in cases() {
        for (name, steps) in sequences(case.source) {
            ran += 1;
            if let Err(error) = run(case, &steps) {
                failures.push(format!("{case:?} {name}: {error}"));
            }
        }
    }
    assert!(
        failures.is_empty(),
        "{} of {ran} cases failed:\n{}",
        failures.len(),
        failures.join("\n")
    );
}

/// The expected drawings are themselves readable: a picture written by hand is drawn where it says.
#[test]
fn hand_written_pictures_are_drawn() {
    for case in cases() {
        let picture = Expected {
            id: "a".into(),
            image: 3,
            ext: case.ext,
            at: [0, 0, 4 * PX, 6 * PX],
            size: [120 * PX, 80 * PX],
        };
        let book = Workbook::open(&rezip_parts(&case.package(&[picture], true)).unwrap()).unwrap();
        let drawn = drawn(&book).unwrap();
        assert_eq!(drawn.len(), 1, "{case:?}");
        let (bytes, rect) = &drawn[0].1;
        assert_eq!(bytes, &image(case.ext, 3), "{case:?}");
        assert!((rect.w - 120.0).abs() < 0.01 && (rect.h - 80.0).abs() < 0.01);
    }
}

#[test]
fn damaged_saves_are_noticed() {
    let case = Case {
        source: Source::Pictures,
        prefix: "xdr:",
        ext: "png",
    };
    let expected = case.existing();
    let good = case.package(&expected, true);
    let wanted = Workbook::open(&rezip_parts(&good).unwrap()).unwrap();
    let check = |parts: &Parts| {
        check_saved(
            &rezip_parts(parts).unwrap(),
            &good,
            &expected,
            &wanted,
            true,
        )
    };
    check(&good).unwrap();
    kept_anchors(case, &good, &expected).unwrap();
    let mut renamed = good.clone();
    let (_, drawing) = renamed
        .iter_mut()
        .find(|(path, _)| path == DRAWING)
        .unwrap();
    *drawing = String::from_utf8_lossy(drawing)
        .replace("Picture 2", "Other 2")
        .into_bytes();
    assert!(kept_anchors(case, &renamed, &expected).is_err());

    let first = "xl/media/image1.png";
    let png = r#"<Default Extension="png" ContentType="image/png"/>"#;
    let replaced = [
        (DRAWING_RELS, r#"Id="img2""#, r#"Id="img1""#, "repeats img1"),
        (TYPES, png, "", "image1.png"),
        (TYPES, "image/png", "image/jpeg", "is declared image/jpeg"),
        (TYPES, ".drawing+xml", ".chart+xml", "is declared"),
        (SHEET_RELS, "/drawing\"", "/chart\"", "calls"),
        (DRAWING_RELS, "/image\"", "/drawing\"", "calls"),
        (SHEET, r#"r:id="art""#, r#"r:id="part""#, "does not name"),
        (DRAWING, "</xdr:wsDr>", "", ""),
        (DRAWING, "<xdr:clientData/>", "", "clientData"),
        (DRAWING, r#"cNvPr id="2""#, r#"cNvPr id="1""#, "share id 1"),
        (SHEET, r#"<drawing r:id="art"/>"#, "", "drawing None"),
        (
            SHEET,
            r#"<drawing r:id="art"/><extLst/>"#,
            r#"<extLst/><drawing r:id="art"/>"#,
            "out of order",
        ),
        (
            DRAWING,
            "<xdr:colOff>19050<",
            "<xdr:colOff>28575<",
            "drawn at",
        ),
        (
            DRAWING,
            r#"r:embed="img2""#,
            r#"r:embed="img1""#,
            "another image",
        ),
        (
            "xl/workbook.xml",
            r#"name="Data""#,
            r#"name="Dato""#,
            "changed",
        ),
    ];
    for (path, from, to, complaint) in replaced {
        let mut parts = good.clone();
        let part = parts.iter_mut().find(|(name, _)| name == path).unwrap();
        let xml = String::from_utf8(part.1.clone()).unwrap();
        assert!(xml.contains(from), "{path} holds no {from}");
        part.1 = xml.replace(from, to).into_bytes();
        let error = check(&parts).expect_err(complaint).to_string();
        assert!(error.contains(complaint), "{complaint}: {error}");
    }

    let mut missing = good.clone();
    missing.retain(|(name, _)| name != first);
    let error = check(&missing).expect_err("a lost image").to_string();
    assert!(error.contains("points at missing"), "{error}");

    let mut extra = good.clone();
    extra.push(("xl/media/image9.png".into(), image("png", 4)));
    let error = check(&extra).expect_err("a leftover image").to_string();
    assert!(error.contains("left behind"), "{error}");
}
