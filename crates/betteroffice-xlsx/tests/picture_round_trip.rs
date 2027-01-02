use std::collections::{BTreeMap, BTreeSet};

use betteroffice_xlsx::{
    CellRef, CellState, CellValue, DrawCmd, Error, ImageCrop, ImageTurn, Op, Rect, SheetId,
    Viewport, Workbook,
};
use ooxml_fidelity::parse_part;
use ooxml_opc::{parse_content_types, rezip_parts, unzip_parts};

use Anchor::*;
use Layout::*;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CHART: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const TYPES: &str = "[Content_Types].xml";
const BOOK: &str = "xl/workbook.xml";
const BOOK_RELS: &str = "xl/_rels/workbook.xml.rels";
const DRAWING: &str = "xl/drawings/drawing1.xml";
const DRAWING_RELS: &str = "xl/drawings/_rels/drawing1.xml.rels";
const FIRST: &str = "xl/worksheets/sheet1.xml";
const SECOND: &str = "xl/worksheets/sheet2.xml";
const THIRD: &str = "xl/worksheets/sheet3.xml";
const FIRST_RELS: &str = "xl/worksheets/_rels/sheet1.xml.rels";

type Parts = [(String, Vec<u8>)];
type Check<T = ()> = Result<T, Box<dyn std::error::Error>>;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Anchor {
    TwoImplicit,
    TwoAsTwo,
    TwoAsOne,
    TwoAsAbsolute,
    OneCell,
    Absolute,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Layout {
    Single,
    Three,
    BetweenCharts,
    SharedMedia,
    SharedDrawing,
    Group,
    Alternate,
    Linked,
    Hyperlink,
    Crop,
    Transform,
    Hidden,
}

#[derive(Clone, Copy)]
struct Case {
    anchor: Anchor,
    layout: Layout,
    prefix: &'static str,
    ext: &'static str,
    by_part: bool,
}

const BASE: Case = Case {
    anchor: TwoImplicit,
    layout: Single,
    prefix: "xdr:",
    ext: "png",
    by_part: false,
};

fn fixtures() -> Vec<Case> {
    let mut cases = vec![BASE];
    for anchor in [TwoAsTwo, TwoAsOne, TwoAsAbsolute, OneCell, Absolute] {
        cases.push(Case { anchor, ..BASE });
    }
    for layout in [
        Three,
        BetweenCharts,
        SharedMedia,
        SharedDrawing,
        Group,
        Alternate,
        Linked,
        Hyperlink,
        Crop,
        Transform,
        Hidden,
    ] {
        cases.push(Case { layout, ..BASE });
    }
    for prefix in ["other:", ""] {
        cases.push(Case { prefix, ..BASE });
    }
    for (ext, by_part) in [("png", true), ("jpeg", false), ("jpeg", true)] {
        cases.push(Case {
            ext,
            by_part,
            ..BASE
        });
    }
    cases
}

fn media(ext: &str, id: u8) -> Vec<u8> {
    if ext == "jpeg" {
        let mut bytes = b"\xff\xd8\xff\xe0\x00\x10JFIF\0\x01\x01\0\0\x01\0\x01\0\0".to_vec();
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
    writer.write_image_data(&[id * 70, 32, 180]).unwrap();
    writer.finish().unwrap();
    bytes
}

fn relationship(id: &str, kind: &str, target: &str) -> String {
    let mode = if target.starts_with("https:") {
        r#" TargetMode="External""#
    } else {
        ""
    };
    format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"{mode}/>"#)
}

fn rels(entries: &str) -> Vec<u8> {
    format!(r#"<Relationships xmlns="{RELS}">{entries}</Relationships>"#).into_bytes()
}

/// Column and row offsets of a picture's first and last corner.
const FROM: [u32; 2] = [12_700, 6_350];
const TO: [u32; 2] = [6_350, 3_175];

fn marker(tag: &str, col: u32, row: u32, [x, y]: [u32; 2]) -> String {
    format!(
        "<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>{x}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{y}</xdr:rowOff></xdr:{tag}>"
    )
}

fn anchor(kind: Anchor, col: u32, object: &str) -> String {
    let from = marker("from", col, 4, FROM);
    let both = from.clone() + &marker("to", col + 3, 8, TO);
    let ext = r#"<xdr:ext cx="914400" cy="457200"/>"#;
    let pos = r#"<xdr:pos x="900000" y="400000"/>"#;
    let (tag, mode, geometry) = match kind {
        OneCell => ("oneCellAnchor", "", from + ext),
        Absolute => ("absoluteAnchor", "", format!("{pos}{ext}")),
        TwoImplicit => ("twoCellAnchor", "", both),
        TwoAsTwo => ("twoCellAnchor", r#" editAs="twoCell""#, both),
        TwoAsOne => ("twoCellAnchor", r#" editAs="oneCell""#, both),
        TwoAsAbsolute => ("twoCellAnchor", r#" editAs="absolute""#, both),
    };
    format!("<xdr:{tag}{mode}>{geometry}{object}<xdr:clientData/></xdr:{tag}>")
}

fn picture(layout: Layout, id: u8) -> String {
    let image = if layout == SharedMedia { 1 } else { id };
    let attr = if layout == Linked { "link" } else { "embed" };
    let (hidden, link, crop, transform) = match layout {
        Hidden => (r#" hidden="1""#, "", "", ""),
        Hyperlink => ("", r#"<a:hlinkClick r:id="url"/>"#, "", ""),
        Crop => ("", "", r#"<a:srcRect l="15000" b="5000"/>"#, ""),
        // Rotation and flip are kept in the file but not drawn.
        Transform => ("", "", "", r#"<a:xfrm rot="5400000" flipH="1"/>"#),
        _ => ("", "", "", ""),
    };
    let pic = format!(
        r#"<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{id}" name="Picture {id}"{hidden}>{link}</xdr:cNvPr><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:{attr}="img{image}"/>{crop}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>{transform}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>"#
    );
    if layout == Group {
        format!(
            r#"<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="9" name="Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>{pic}</xdr:grpSp>"#
        )
    } else {
        pic
    }
}

fn chart(id: u8) -> String {
    format!(
        r#"<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="{id}" name="Chart {id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="{CHART}"><c:chart xmlns:c="{CHART}" r:id="chart{id}"/></a:graphicData></a:graphic></xdr:graphicFrame>"#
    )
}

impl Case {
    fn drawing(self) -> Vec<u8> {
        let pic = |id, col| anchor(self.anchor, col, &picture(self.layout, id));
        let first = pic(1, 1);
        let anchors = match self.layout {
            Three => first + &pic(2, 5) + &pic(3, 9),
            SharedMedia => first + &pic(2, 5),
            BetweenCharts => {
                anchor(self.anchor, 5, &chart(2)) + &first + &anchor(self.anchor, 9, &chart(3))
            }
            Alternate => format!(
                r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">{first}</mc:Choice><mc:Fallback>{first}</mc:Fallback></mc:AlternateContent>"#
            ),
            _ => first,
        };
        let declaration = format!("xmlns:{}", self.prefix);
        let binding = declaration.trim_end_matches(':');
        format!(
            r#"<xdr:wsDr {binding}="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{REL}">{anchors}</xdr:wsDr>"#
        )
        .replace("xdr:", self.prefix)
        .into_bytes()
    }

    fn media_path(self, id: u8) -> String {
        format!("xl/media/image{id}.{}", self.ext)
    }

    fn package(self) -> Vec<(String, Vec<u8>)> {
        let mime = "application/vnd.openxmlformats-officedocument";
        let override_type = |path: &str, kind: &str| {
            format!(r#"<Override PartName="/{path}" ContentType="{mime}.{kind}+xml"/>"#)
        };
        let mut types = String::from(
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
        );
        let book = format!(
            r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId2"/></sheets></workbook>"#
        );
        let root = relationship("book", "officeDocument", BOOK);
        let sheets = relationship("rId1", "worksheet", "worksheets/sheet1.xml")
            + &relationship("rId2", "worksheet", "worksheets/sheet2.xml");
        let mut parts = vec![
            ("_rels/.rels".into(), rels(&root)),
            (BOOK.into(), book.into_bytes()),
            (BOOK_RELS.into(), rels(&sheets)),
            (DRAWING.into(), self.drawing()),
        ];
        for (path, kind) in [
            (BOOK, "spreadsheetml.sheet.main"),
            (FIRST, "spreadsheetml.worksheet"),
            (SECOND, "spreadsheetml.worksheet"),
            (DRAWING, "drawing"),
        ] {
            types += &override_type(path, kind);
        }
        for (sheet, path) in [(1, FIRST), (2, SECOND)] {
            let drawing = if sheet == 1 || self.layout == SharedDrawing {
                let rel = relationship("art", "drawing", "../drawings/drawing1.xml");
                let path = format!("xl/worksheets/_rels/sheet{sheet}.xml.rels");
                parts.push((path, rels(&rel)));
                r#"<drawing r:id="art"/>"#
            } else {
                ""
            };
            let xml = format!(
                r#"<worksheet xmlns="{MAIN}" xmlns:r="{REL}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="16"><c r="J16"><v>2</v></c></row></sheetData><printOptions gridLines="1"/>{drawing}<extLst/></worksheet>"#
            );
            parts.push((path.into(), xml.into_bytes()));
        }
        let mut entries = String::new();
        if self.layout == BetweenCharts {
            for id in [2, 3] {
                let path = format!("xl/charts/chart{id}.xml");
                types += &override_type(&path, "drawingml.chart");
                let target = format!("../charts/chart{id}.xml");
                entries += &relationship(&format!("chart{id}"), "chart", &target);
                let xml = format!(
                    r#"<c:chartSpace xmlns:c="{CHART}"><c:chart><c:plotArea><c:pieChart><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>{id}</c:v></c:pt></c:numLit></c:val></c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>"#
                );
                parts.push((path, xml.into_bytes()));
            }
        }
        let ext = self.ext;
        if self.layout == Hyperlink {
            entries += &relationship("url", "hyperlink", "https://example.org/");
        }
        if self.layout == Linked {
            entries += &relationship("img1", "image", "https://example.org/image.png");
        } else {
            if !self.by_part {
                types += &format!(r#"<Default Extension="{ext}" ContentType="image/{ext}"/>"#);
            }
            let count = if self.layout == Three { 3 } else { 1 };
            for id in 1..=count {
                let path = self.media_path(id);
                if self.by_part {
                    types +=
                        &format!(r#"<Override PartName="/{path}" ContentType="image/{ext}"/>"#);
                }
                let target = format!("../media/image{id}.{ext}");
                entries += &relationship(&format!("img{id}"), "image", &target);
                parts.push((path, media(ext, id)));
            }
        }
        parts.push((DRAWING_RELS.into(), rels(&entries)));
        parts.push((TYPES.into(), (types + "</Types>").into_bytes()));
        parts
    }
}

fn operations() -> Vec<(&'static str, Option<Op>)> {
    let sheet = SheetId(0);
    let insert = |at, count| Some(Op::InsertRows { sheet, at, count });
    let delete = |at, count| Some(Op::DeleteRows { sheet, at, count });
    let columns = |at, count| Some(Op::InsertCols { sheet, at, count });
    let delete_columns = |at, count| Some(Op::DeleteCols { sheet, at, count });
    let cell = Op::SetCell {
        sheet,
        at: CellRef::new(0, 0),
        cell: CellState {
            value: CellValue::Number { value: 42.0 },
            ..CellState::default()
        },
    };
    let rename = |name| Some(Op::RenameSheet { sheet, name });
    let hide = |row, hidden| Some(Op::SetRowVisibility { sheet, row, hidden });
    let height = |row, height| Some(Op::SetRowHeight { sheet, row, height });
    let add = |index, name| Some(Op::AddSheet { index, name });
    vec![
        ("none", None),
        ("cell", Some(cell)),
        ("insert-above", insert(2, 2)),
        ("insert-inside", insert(6, 2)),
        ("insert-at-last-row", insert(8, 2)),
        ("insert-after-last-row", insert(9, 2)),
        ("insert-below", insert(12, 2)),
        ("delete-above", delete(2, 1)),
        ("delete-first-corner", delete(3, 3)),
        ("delete-inside", delete(6, 1)),
        ("delete-below", delete(12, 1)),
        ("delete-covering", delete(3, 7)),
        ("delete-last-corner", delete(7, 3)),
        ("delete-to-last-corner", delete(4, 4)),
        ("columns-left", columns(0, 2)),
        ("columns-inside", columns(2, 2)),
        ("columns-at-last-column", columns(4, 2)),
        ("columns-after-last-column", columns(5, 2)),
        ("delete-columns-left", delete_columns(0, 1)),
        ("delete-columns-first-corner", delete_columns(1, 1)),
        ("delete-columns-last-corner", delete_columns(4, 1)),
        ("delete-to-last-column", delete_columns(1, 3)),
        ("rename", rename("Renamed".into())),
        ("hide-row", hide(6, true)),
        ("height", height(6, Some(33.0))),
        ("add", add(2, "New".into())),
        ("remove", Some(Op::RemoveSheet { index: 0 })),
    ]
}

fn refuses(case: Case, op: &Op) -> bool {
    // Shared drawings refuse these edits: a limit of today, not a goal.
    if case.layout == SharedDrawing {
        return matches!(
            op,
            Op::InsertRows { .. }
                | Op::DeleteRows { .. }
                | Op::InsertCols { .. }
                | Op::DeleteCols { .. }
        );
    }
    let (deleted, from, to) = match op {
        Op::DeleteRows { at, count, .. } => (*at..at.saturating_add(*count), 4, 8),
        Op::DeleteCols { at, count, .. } => (*at..at.saturating_add(*count), 1, 4),
        _ => return false,
    };
    match case.anchor {
        Absolute | TwoAsAbsolute => false,
        OneCell => deleted.contains(&from),
        // Both corners would land on one cell, which leaves no height or width.
        TwoImplicit | TwoAsTwo => deleted.contains(&from) && deleted.contains(&(to - 1)),
        _ => deleted.contains(&from) && deleted.contains(&to),
    }
}

fn deleted(op: Option<&Op>, point: [u32; 2]) -> bool {
    let (axis, at, count) = match op {
        Some(Op::DeleteRows { at, count, .. }) => (1, at, count),
        Some(Op::DeleteCols { at, count, .. }) => (0, at, count),
        _ => return false,
    };
    (*at..at.saturating_add(*count)).contains(&point[axis])
}

fn shift(op: Option<&Op>, point: &mut [u32]) {
    let (axis, at, count, delete) = match op {
        Some(Op::InsertRows { at, count, .. }) => (1, *at, *count, false),
        Some(Op::DeleteRows { at, count, .. }) => (1, *at, *count, true),
        Some(Op::InsertCols { at, count, .. }) => (0, *at, *count, false),
        Some(Op::DeleteCols { at, count, .. }) => (0, *at, *count, true),
        _ => return,
    };
    let n = point[axis];
    if n >= at {
        point[axis] = if delete {
            at.max(n.saturating_sub(count))
        } else {
            n + count
        };
    }
}

fn expected_markers(kind: Anchor, op: Option<&Op>, source: &[u32]) -> Vec<u32> {
    // Row height and visibility keep markers fixed, resizing pictures that should keep their size.
    let mut result = source.to_vec();
    if matches!(kind, Absolute | TwoAsAbsolute) {
        return result;
    }
    let width = if kind == OneCell { 2 } else { 4 };
    for pair in result.chunks_exact_mut(width) {
        let from = [pair[0], pair[1]];
        shift(op, pair);
        if kind == TwoAsOne {
            // An editAs="oneCell" picture keeps its span, so its size follows unequal rows.
            for (axis, start) in from.into_iter().enumerate() {
                pair[axis + 2] = pair[axis] + (pair[axis + 2] - start);
            }
        } else if width == 4 {
            shift(op, &mut pair[2..]);
        }
    }
    result
}

fn masked(bytes: &[u8], prefix: &str) -> Check<(String, Vec<u32>)> {
    let from = format!("<{prefix}from>");
    let to = format!("<{prefix}to>");
    let col = format!("</{prefix}col>");
    let row = format!("</{prefix}row>");
    let mut marker = false;
    let mut text = String::new();
    let mut numbers = Vec::new();
    for token in std::str::from_utf8(bytes)?.split_inclusive('>') {
        let start = token.find('<').ok_or("invalid drawing token")?;
        let tag = &token[start..];
        if tag == from || tag == to {
            marker = true;
        }
        if marker && (tag == col || tag == row) {
            numbers.push(token[..start].parse()?);
            text.push_str(tag);
            marker = tag != row;
        } else {
            text.push_str(token);
        }
    }
    Ok((text, numbers))
}

fn identical(path: &str, expected: &[u8], actual: &[u8]) -> Check {
    if actual != expected {
        let pairs = expected.iter().zip(actual);
        let i = pairs.take_while(|(a, b)| a == b).count();
        let (want, got) = (expected.get(i), actual.get(i));
        return Err(format!("{path} byte {i}, expected {want:?}, got {got:?}").into());
    }
    Ok(())
}

fn check_drawing(case: Case, op: Option<&Op>, source: &[u8], saved: &[u8]) -> Check {
    let (before, numbers) = masked(source, case.prefix)?;
    let expected = expected_markers(case.anchor, op, &numbers);
    if expected == numbers {
        return identical(DRAWING, source, saved);
    }
    let (after, actual) = masked(saved, case.prefix)?;
    // A deleted first corner keeps its old offset, which the masked text still compares.
    identical(DRAWING, before.as_bytes(), after.as_bytes())?;
    if expected != actual {
        return Err(format!("markers expected {expected:?}, got {actual:?}").into());
    }
    Ok(())
}

fn resolve(path: &str, target: &str) -> Check<String> {
    let base = path.split_once("_rels/").ok_or("invalid rels path")?.0;
    let base = if target.starts_with('/') { "" } else { base };
    let mut dirs: Vec<_> = base.split_terminator('/').collect();
    for step in target.split('/') {
        match step {
            "" | "." => {}
            ".." => {
                dirs.pop().ok_or("relationship escapes package")?;
            }
            name => dirs.push(name),
        }
    }
    Ok(dirs.join("/"))
}

fn expected_sheets(op: Option<&Op>) -> Vec<(&str, &'static str)> {
    let mut sheets = vec![("Data", FIRST), ("Other", SECOND)];
    match op {
        Some(Op::RemoveSheet { .. }) => return vec![("Other", SECOND)],
        Some(Op::RenameSheet { name, .. }) => sheets[0].0 = name,
        Some(Op::AddSheet { name, .. }) => sheets.push((name, THIRD)),
        _ => {}
    }
    sheets
}

type Relationships = BTreeMap<(String, String), (String, String, Option<String>)>;

fn relationships(parts: &Parts) -> Check<Relationships> {
    let mut found = BTreeMap::new();
    for (path, bytes) in parts.iter().filter(|(path, _)| path.ends_with(".rels")) {
        let root = parse_part(bytes, path, &Default::default())?;
        for rel in root.element_children() {
            let id = rel.attribute("", "Id").ok_or("missing relationship id")?;
            let kind = rel
                .attribute("", "Type")
                .ok_or("missing relationship Type")?;
            let target = rel.attribute("", "Target").ok_or("missing Target")?;
            let mode = rel.attribute("", "TargetMode").map(str::to_owned);
            let target = if mode.as_deref() == Some("External") {
                target.to_owned()
            } else {
                resolve(path, target)?
            };
            found.insert(
                (path.clone(), id.to_owned()),
                (kind.to_owned(), target, mode),
            );
        }
    }
    Ok(found)
}

fn structure(parts: &Parts, source: &Parts, case: Case, op: Option<&Op>) -> Check {
    let types = parse_content_types(parts)?;
    let original = parse_content_types(source)?;
    let worksheet = format!("{REL}/worksheet");
    let mut targets = BTreeMap::new();
    for (path, bytes) in parts {
        if path == TYPES {
            let root = parse_part(bytes, path, &Default::default())?;
            for entry in root.element_children() {
                if entry.local != "Override" {
                    continue;
                }
                let part = entry.attribute("", "PartName").ok_or("missing PartName")?;
                let target = part.strip_prefix('/').unwrap_or(part);
                if !parts.iter().any(|(name, _)| name == target) {
                    return Err(format!("{TYPES} override for missing part {target}").into());
                }
            }
            continue;
        }
        let expected = original
            .content_type_for(if path == THIRD { FIRST } else { path })
            .ok_or_else(|| format!("no source content type for {path}"))?;
        let actual = types
            .content_type_for(path)
            .ok_or_else(|| format!("missing content type for {path}"))?;
        if actual != expected {
            return Err(format!("{path} content type expected {expected}, got {actual}").into());
        }
        if path.ends_with(".rels") {
            let root = parse_part(bytes, path, &Default::default())?;
            let mut ids = BTreeSet::new();
            for rel in root.element_children() {
                let id = rel.attribute("", "Id").ok_or("missing relationship id")?;
                if !ids.insert(id) {
                    return Err(format!("{path} duplicate relationship {id}").into());
                }
                if rel.attribute("", "TargetMode") != Some("External") {
                    let target = rel.attribute("", "Target").ok_or("missing Target")?;
                    let target = resolve(path, target)?;
                    if !parts.iter().any(|(name, _)| *name == target) {
                        return Err(format!("{path} missing target {target}").into());
                    }
                    if path == BOOK_RELS && rel.attribute("", "Type") == Some(worksheet.as_str()) {
                        targets.insert(id.to_owned(), target);
                    }
                }
            }
        }
        if path.starts_with("xl/worksheets/") && path.ends_with(".xml") {
            let root = parse_part(bytes, path, &Default::default())?;
            let mut found = false;
            let mut data = false;
            let mut tail = false;
            for child in root.element_children() {
                data |= child.is(MAIN, "sheetData");
                if child.is(MAIN, "drawing") {
                    if !data || tail || found || child.attribute(REL, "id") != Some("art") {
                        return Err(format!("{path} misplaced or invalid drawing").into());
                    }
                    found = true;
                } else if matches!(
                    child.local.as_str(),
                    "legacyDrawing"
                        | "legacyDrawingHF"
                        | "picture"
                        | "oleObjects"
                        | "controls"
                        | "webPublishItems"
                        | "tableParts"
                        | "extLst"
                ) {
                    tail = true;
                } else if found {
                    return Err(format!("{path} drawing before {}", child.local).into());
                }
            }
            if found != (path == FIRST || (path == SECOND && case.layout == SharedDrawing)) {
                return Err(format!("{path} unexpected drawing presence {found}").into());
            }
        }
    }
    let (_, bytes) = parts
        .iter()
        .find(|(path, _)| path == BOOK)
        .ok_or("missing workbook")?;
    let root = parse_part(bytes, BOOK, &Default::default())?;
    let sheets = root.child(MAIN, "sheets").ok_or("missing sheets")?;
    let mut actual = Vec::new();
    let mut ids = BTreeSet::new();
    for sheet in sheets.element_children().filter(|s| s.is(MAIN, "sheet")) {
        let name = sheet.attribute("", "name").ok_or("missing sheet name")?;
        let id = sheet.attribute(REL, "id").ok_or("missing sheet r:id")?;
        let target = targets
            .get(id)
            .ok_or_else(|| format!("{name} undeclared sheet relationship {id}"))?;
        actual.push((name, target.as_str()));
        let number = sheet.attribute("", "sheetId").ok_or("missing sheetId")?;
        if !ids.insert(number.parse::<u32>()?) {
            return Err(format!("{name} repeats a sheetId").into());
        }
    }
    let view = root
        .child(MAIN, "bookViews")
        .and_then(|views| views.child(MAIN, "workbookView"));
    if let Some(tab) = view.and_then(|view| view.attribute("", "activeTab"))
        && tab != "0"
    {
        return Err(format!("saved activeTab {tab}").into());
    }
    let expected = expected_sheets(op);
    if actual != expected {
        return Err(format!("sheet targets expected {expected:?}, got {actual:?}").into());
    }
    let saved_rels = relationships(parts)?;
    let office = format!("{REL}/officeDocument");
    if !saved_rels
        .iter()
        .any(|((path, _), (kind, _, _))| path == "_rels/.rels" && kind == &office)
    {
        return Err("missing officeDocument relationship in _rels/.rels".into());
    }
    for ((path, id), want) in relationships(source)? {
        if let Some(actual) = saved_rels.get(&(path.clone(), id.clone()))
            && actual != &want
        {
            let error = format!("{path} relationship {id} expected {want:?}, got {actual:?}");
            return Err(error.into());
        }
    }
    Ok(())
}

type Image = (String, Rect, ImageCrop, Option<Rect>);

fn close(a: Rect, b: Rect) -> bool {
    [a.x - b.x, a.y - b.y, a.w - b.w, a.h - b.h]
        .iter()
        .all(|gap| gap.abs() <= 0.01)
}

/// Where the pictures belong: the expected markers on default cells of 64 by 20 pixels.
fn expected_rects(case: Case, op: Option<&Op>, source: &Parts) -> Check<Vec<Rect>> {
    let px = |emu: f32| emu / 9_525.0;
    let (w, h) = (px(914_400.0), px(457_200.0));
    if case.anchor == Absolute {
        let (x, y) = (px(900_000.0), px(400_000.0));
        return Ok(vec![Rect { x, y, w, h }]);
    }
    let (_, drawing) = source
        .iter()
        .find(|(path, _)| path == DRAWING)
        .ok_or("missing drawing")?;
    let markers = expected_markers(case.anchor, op, &masked(drawing, case.prefix)?.1);
    let height = |row: u32| match op {
        Some(Op::SetRowVisibility { row: at, .. }) if *at == row => 0.0,
        Some(Op::SetRowHeight { row: at, .. }) if *at == row => 44.0,
        _ => 20.0,
    };
    let corner = |marker: &[u32], [x, y]: [u32; 2]| {
        let top: f32 = (0..marker[1]).map(height).sum();
        (marker[0] as f32 * 64.0 + px(x as f32), top + px(y as f32))
    };
    let size = if case.anchor == OneCell { 2 } else { 4 };
    let place = |marker: &[u32]| {
        let (x, y) = corner(marker, FROM);
        let (w, h) = if size == 2 {
            (w, h)
        } else {
            let (right, bottom) = corner(&marker[2..], TO);
            (right - x, bottom - y)
        };
        Rect { x, y, w, h }
    };
    let mut rects: Vec<_> = markers.chunks_exact(size).map(place).collect();
    if case.layout == BetweenCharts {
        rects = vec![rects[1]];
    }
    if case.layout == Alternate {
        // The choice and the fallback hold the same picture, drawn once.
        rects.truncate(1);
    }
    Ok(rects)
}

fn visible(case: Case, book: &Workbook, source: &Parts, op: Option<&Op>) -> Check<Vec<Vec<Image>>> {
    let removed = matches!(op, Some(Op::RemoveSheet { .. }));
    let count = match case.layout {
        _ if removed && case.layout != SharedDrawing => 0,
        Hidden | Linked | Group => 0,
        SharedMedia => 2,
        Three => 3,
        _ => 1,
    };
    let assets: Vec<_> = (1..=count)
        .map(|id| case.media_path(if case.layout == SharedMedia { 1 } else { id }))
        .collect();
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: if count > 1 { 1100.0 } else { 400.0 },
        height: 240.0,
    };
    let crop = if case.layout == Crop {
        ImageCrop {
            left: 0.15,
            bottom: 0.05,
            ..ImageCrop::default()
        }
    } else {
        ImageCrop::default()
    };
    let sheets = expected_sheets(op);
    let actual = &book.model().sheets;
    if actual.len() != sheets.len() {
        return Err(format!("expected {} sheets, got {}", sheets.len(), actual.len()).into());
    }
    if book.active_sheet() != SheetId(0) {
        return Err(format!("active sheet is {:?}", book.active_sheet()).into());
    }
    let mut pictures = Vec::new();
    for (i, (sheet, (name, path))) in actual.iter().zip(sheets).enumerate() {
        if sheet.name != name {
            return Err(format!("expected sheet {name}, got {}", sheet.name).into());
        }
        let edit = if path == FIRST { op } else { None };
        if path != THIRD {
            let a1 = match edit {
                Some(Op::SetCell { cell, .. }) => cell.value.clone(),
                _ => CellValue::Number { value: 1.0 },
            };
            let j16 = CellValue::Number { value: 2.0 };
            for (mut point, value) in [([0, 0], a1), ([9, 15], j16)] {
                let gone = deleted(edit, point);
                shift(edit, &mut point);
                let at = CellRef::new(point[1], point[0]);
                let got = sheet.cell(at).map(|cell| &cell.value);
                let want = if gone { None } else { Some(&value) };
                if got != want {
                    return Err(format!("{name} {at:?} expected {want:?}, got {got:?}").into());
                }
            }
        }
        let expected = if path == FIRST || (path == SECOND && case.layout == SharedDrawing) {
            assets.as_slice()
        } else {
            &[]
        };
        let list = book.display_list_for(SheetId(i as u32), &viewport)?;
        let mut images: Vec<Image> = Vec::new();
        for cmd in list.commands {
            let DrawCmd::Image {
                asset_id,
                x,
                y,
                w,
                h,
                crop: drawn,
                turn,
                clip,
            } = cmd
            else {
                continue;
            };
            let rect = turn.bounds(Rect { x, y, w, h });
            let turned = ImageTurn {
                rotation_deg: 90.0,
                flip_h: true,
                flip_v: false,
            };
            if turn.is_none() == (case.layout == Transform) || !(turn.is_none() || turn == turned) {
                return Err(format!("{name} unexpected turn {turn:?}").into());
            }
            if images.iter().any(|image| image.1 == rect) {
                return Err(format!("{name} duplicate picture rect {rect:?}").into());
            }
            if drawn != crop {
                return Err(format!("{name} expected crop {crop:?}, got {drawn:?}").into());
            }
            images.push((asset_id.to_string(), rect, drawn, clip));
        }
        let rects = if expected.is_empty() {
            Vec::new()
        } else {
            expected_rects(case, edit, source)?
        };
        // Every picture lies inside the viewport, so its clip is its own rectangle.
        let placed = images.len() == rects.len()
            && images.iter().zip(&rects).all(|(image, rect)| {
                close(image.1, *rect) && image.3.is_some_and(|clip| close(clip, *rect))
            });
        if !placed || expected.iter().ne(images.iter().map(|image| &image.0)) {
            let error = format!("{name} expected {expected:?} at {rects:?}, drew {images:?}");
            return Err(error.into());
        }
        pictures.push(images);
    }
    for (path, bytes) in source {
        if assets.contains(path) {
            identical(path, bytes, &book.media_bytes(path)?)?;
        }
    }
    Ok(pictures)
}

fn same_image(a: &Image, b: &Image) -> bool {
    a.0 == b.0
        && close(a.1, b.1)
        && a.2 == b.2
        && match (a.3, b.3) {
            (Some(a), Some(b)) => close(a, b),
            (None, None) => true,
            _ => false,
        }
}

// Adding or removing a sheet writes which sheet is active, and changes nothing else in it.
fn check_marked_active(path: &str, source: &[u8], actual: &[u8]) -> Check {
    let view = r#"<sheetViews><sheetView workbookViewId="0" tabSelected="1"/></sheetViews>"#;
    let expected =
        std::str::from_utf8(source)?.replacen("<sheetData>", &format!("{view}<sheetData>"), 1);
    identical(path, expected.as_bytes(), actual)
}

fn after_cells(bytes: &[u8]) -> Check<&[u8]> {
    let (_, rest) = std::str::from_utf8(bytes)?
        .split_once("</sheetData>")
        .ok_or("missing sheetData")?;
    Ok(rest.as_bytes())
}

fn check_package(
    case: Case,
    source: &Parts,
    saved: &[u8],
    op: Option<&Op>,
    live: &[Vec<Image>],
) -> Check {
    let parts = unzip_parts(saved)?;
    structure(&parts, source, case, op)?;
    let removed = matches!(op, Some(Op::RemoveSheet { .. }));
    let added = matches!(op, Some(Op::AddSheet { .. }));
    let sheets_changed = removed || added || matches!(op, Some(Op::RenameSheet { .. }));
    let mut remaining: BTreeMap<_, _> = parts.iter().map(|(p, b)| (p.as_str(), b)).collect();
    if added {
        remaining.remove(THIRD).ok_or("missing added worksheet")?;
    }
    for (path, bytes) in source {
        let path = path.as_str();
        let owned = path.starts_with("xl/drawings/")
            || path.starts_with("xl/charts/")
            || path.starts_with("xl/media/");
        let pruned = matches!(path, FIRST | FIRST_RELS) || (owned && case.layout != SharedDrawing);
        if removed && pruned {
            continue;
        }
        let actual = remaining
            .remove(path)
            .ok_or_else(|| format!("missing {path}"))?;
        match path {
            TYPES | "_rels/.rels" | BOOK_RELS => {}
            BOOK if sheets_changed => {}
            FIRST if op.is_some() && !sheets_changed => {
                identical(path, after_cells(bytes)?, after_cells(actual)?)?
            }
            DRAWING => check_drawing(case, op, bytes, actual)?,
            FIRST if added => check_marked_active(path, bytes, actual)?,
            SECOND if removed => check_marked_active(path, bytes, actual)?,
            _ => identical(path, bytes, actual)?,
        }
    }
    if let Some(path) = remaining.keys().next() {
        return Err(format!("unexpected part {path}").into());
    }
    let book = Workbook::open(saved)?;
    let reopened = visible(case, &book, source, op)?;
    // Only the reopened book must not serve undrawn media; the live book keeps it for undo.
    for (path, _) in source {
        let drawn = reopened.iter().flatten().any(|image| &image.0 == path);
        if path.starts_with("xl/media/") && !drawn && book.media_bytes(path).is_ok() {
            return Err(format!("unexpectedly serves {path}").into());
        }
    }
    for (i, (before, after)) in live.iter().zip(reopened).enumerate() {
        let same = before.iter().zip(&after).all(|(a, b)| same_image(a, b));
        if before.len() != after.len() || !same {
            return Err(format!("sheet {i} live {before:?}, reopened {after:?}").into());
        }
    }
    Ok(())
}

fn run(case: Case, source: &Parts, bytes: &[u8], op: Option<&Op>) -> Check {
    let mut book = Workbook::open(bytes)?;
    let save = |book: &Workbook, suffix: &str, applied: Option<&Op>| -> Check {
        let live = visible(case, book, source, applied)
            .map_err(|error| format!("{suffix} live {error}"))?;
        let saved = book.save()?;
        if applied.is_none() && suffix.is_empty() {
            identical("package", bytes, &saved)?;
        }
        check_package(case, source, &saved, applied, &live)
            .map_err(|error| format!("{suffix} save {error}").into())
    };
    let Some(edit) = op else {
        return save(&book, "", None);
    };
    let options = Default::default();
    if refuses(case, edit) {
        let state = |b: &Workbook| (b.version(), b.history_state(), b.active_sheet());
        let before = (state(&book), book.model().clone());
        let result = book.apply_ops(vec![edit.clone()], options);
        let reason =
            format!("{DRAWING} references cells this edit would move, and it cannot be rewritten");
        if !matches!(&result, Err(Error::InvalidOperation(message)) if message == &reason) {
            return Err(format!("expected drawing refusal, got {result:?}").into());
        }
        if before.0 != state(&book) || &before.1 != book.model() {
            return Err("refusal changed workbook state".into());
        }
        return save(&book, "", None);
    }
    if !book.apply_ops(vec![edit.clone()], options)?.applied {
        return Err("edit did not apply".into());
    }
    save(&book, "", op)?;
    if !book.undo(options)?.applied {
        return Err("undo did not apply".into());
    }
    save(&book, "-undo", None)?;
    if !book.redo(options)?.applied {
        return Err("redo did not apply".into());
    }
    save(&book, "-redo", op)
}

#[test]
fn existing_pictures_round_trip() {
    let mut failures = Vec::new();
    for case in fixtures() {
        let source = case.package();
        let bytes = rezip_parts(&source).unwrap();
        let prefix = case.prefix.trim_end_matches(':');
        let xml = if prefix.is_empty() { "default" } else { prefix };
        let via = if case.by_part { "override" } else { "default" };
        for (action, op) in operations() {
            let name = format!(
                "{:?}-{:?}-{xml}-{}-{via}-{action}",
                case.anchor, case.layout, case.ext
            );
            if let Err(error) = run(case, &source, &bytes, op.as_ref()) {
                failures.push(format!("{name} {error}"));
            }
        }
    }
    let count = failures.len();
    failures.truncate(20);
    assert_eq!(count, 0, "{count} failures\n{}", failures.join("\n"));
}

#[test]
fn detects_damaged_packages() {
    let source = BASE.package();
    let op = Op::InsertRows {
        sheet: SheetId(0),
        at: 2,
        count: 2,
    };
    let mut book = Workbook::open(&rezip_parts(&source).unwrap()).unwrap();
    book.apply_ops(vec![op.clone()], Default::default())
        .unwrap();
    let live = visible(BASE, &book, &source, Some(&op)).unwrap();
    let saved = book.save().unwrap();
    let check = |bytes: &[u8]| check_package(BASE, &source, bytes, Some(&op), &live);
    check(&saved).unwrap();
    for (part, from, to, reason) in [
        (DRAWING_RELS, "image1.png", "gone.png", "missing target"),
        (TYPES, r#""png""#, r#""gif""#, "missing content type"),
        (TYPES, "image/png", "text/plain", "content type expected"),
        (BOOK, "rId1", "gone", "undeclared sheet relationship gone"),
        (BOOK_RELS, "sheet1.xml", "sheet2.xml", "sheet targets"),
        ("xl/media/image1.png", "", "", "image1.png byte"),
        (DRAWING, "Picture 1", "Picture 2", "drawing1.xml byte"),
        (FIRST, "gridLines", "headings", "sheet1.xml byte"),
        (
            DRAWING,
            "<xdr:row>6</xdr:row>",
            "<xdr:row>7</xdr:row>",
            "markers expected",
        ),
        (
            "_rels/.rels",
            "officeDocument",
            "worksheet",
            "officeDocument",
        ),
    ] {
        let mut parts = unzip_parts(&saved).unwrap();
        let (_, data) = parts.iter_mut().find(|(path, _)| path == part).unwrap();
        if from.is_empty() {
            data[0] ^= 1;
        } else if part == BOOK_RELS {
            let xml = std::str::from_utf8(data).unwrap();
            *data = xml
                .replace(from, "swap.xml")
                .replace(to, from)
                .replace("swap.xml", to)
                .into_bytes();
        } else {
            let xml = std::str::from_utf8(data).unwrap();
            *data = xml.replace(from, to).into_bytes();
        }
        let error = check(&rezip_parts(&parts).unwrap()).unwrap_err();
        assert!(error.to_string().contains(reason), "{part} {error}");
    }
    let mut moved = live.clone();
    moved[0][0].1.x += 1.0;
    let error = check_package(BASE, &source, &saved, Some(&op), &moved).unwrap_err();
    assert!(error.to_string().contains("live"), "{error}");
}
