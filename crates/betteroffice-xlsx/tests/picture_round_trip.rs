use std::collections::{BTreeMap, BTreeSet, HashSet};
use std::path::PathBuf;

use betteroffice_xlsx::{
    CellRef, CellState, CellValue, DrawCmd, Error, Op, SheetId, Viewport, Workbook,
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

fn marker(tag: &str, col: u32, row: u32) -> String {
    format!(
        "<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>12700</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>6350</xdr:rowOff></xdr:{tag}>"
    )
}

fn anchor(kind: Anchor, col: u32, object: &str) -> String {
    let from = marker("from", col, 4);
    let both = from.clone() + &marker("to", col + 3, 8);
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
        let root = relationship("book", "officeDocument", "xl/workbook.xml");
        let sheets = relationship("rId1", "worksheet", "worksheets/sheet1.xml")
            + &relationship("rId2", "worksheet", "worksheets/sheet2.xml");
        let mut parts = vec![
            ("_rels/.rels".into(), rels(&root)),
            ("xl/workbook.xml".into(), book.into_bytes()),
            ("xl/_rels/workbook.xml.rels".into(), rels(&sheets)),
            (DRAWING.into(), self.drawing()),
        ];
        for (path, kind) in [
            ("xl/workbook.xml", "spreadsheetml.sheet.main"),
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
        ("delete-inside", delete(6, 1)),
        ("delete-below", delete(12, 1)),
        ("delete-covering", delete(3, 7)),
        ("columns-left", columns(0, 2)),
        ("columns-inside", columns(2, 2)),
        ("columns-at-last-column", columns(4, 2)),
        ("columns-after-last-column", columns(5, 2)),
        ("rename", rename("Renamed".into())),
        ("hide-row", hide(6, true)),
        ("height", height(6, Some(33.0))),
        ("add", add(2, "New".into())),
        ("remove", Some(Op::RemoveSheet { index: 0 })),
    ]
}

fn refuses(case: Case, op: &Op) -> bool {
    let reaches = match op {
        Op::InsertRows { at, .. } | Op::DeleteRows { at, .. } => *at <= 8,
        Op::InsertCols { at, .. } => *at <= 4,
        _ => return false,
    };
    case.layout == SharedDrawing
        || (case.anchor == TwoAsAbsolute && reaches)
        || (case.anchor != Absolute
            && matches!(
                op,
                Op::DeleteRows {
                    at: 3,
                    count: 7,
                    ..
                }
            ))
}

fn expected_markers(kind: Anchor, op: Option<&Op>, source: &[u32]) -> Vec<u32> {
    let mut result = source.to_vec();
    let (axis, at, count, delete) = match op {
        Some(Op::InsertRows { at, count, .. }) => (1, *at, *count, false),
        Some(Op::DeleteRows { at, count, .. }) => (1, *at, *count, true),
        Some(Op::InsertCols { at, count, .. }) => (0, *at, *count, false),
        _ => return result,
    };
    if matches!(kind, Absolute | TwoAsAbsolute) {
        return result;
    }
    let shift = |n: u32| {
        if n < at {
            n
        } else if delete {
            at.max(n.saturating_sub(count))
        } else {
            n + count
        }
    };
    let width = if kind == OneCell { 2 } else { 4 };
    for pair in result.chunks_exact_mut(width) {
        let from = pair[axis];
        pair[axis] = shift(from);
        if kind == TwoAsOne {
            pair[axis + 2] = pair[axis] + (pair[axis + 2] - from);
        } else if width == 4 {
            pair[axis + 2] = shift(pair[axis + 2]);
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

fn structure(parts: &Parts, case: Case) -> Check {
    let types = parse_content_types(parts)?;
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
        } else if path.ends_with(".rels") {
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
                }
            }
        } else if types.content_type_for(path).is_none_or(str::is_empty) {
            return Err(format!("missing content type for {path}").into());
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
    Ok(())
}

fn visible(case: Case, book: &Workbook, source: &Parts, removed: bool) -> Check {
    let count = match case.layout {
        _ if removed && case.layout != SharedDrawing => 0,
        Hidden | Linked | Group | Alternate => 0,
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
    for (i, sheet) in book.model().sheets.iter().enumerate() {
        let expected = if i == 0 || (i == 1 && !removed && case.layout == SharedDrawing) {
            assets.as_slice()
        } else {
            &[]
        };
        let list = book.display_list_for(SheetId(i as u32), &viewport)?;
        let actual: Vec<_> = list
            .commands
            .iter()
            .filter_map(|cmd| match cmd {
                DrawCmd::Image { asset_id, .. } => Some(asset_id.to_string()),
                _ => None,
            })
            .collect();
        if expected != actual.as_slice() {
            return Err(format!("{} expected {expected:?}, drew {actual:?}", sheet.name).into());
        }
    }
    for (path, bytes) in source {
        if assets.contains(path) {
            identical(path, bytes, &book.media_bytes(path)?)?;
        } else if path.starts_with("xl/media/") && book.media_bytes(path).is_ok() {
            return Err(format!("unexpectedly serves {path}").into());
        }
    }
    Ok(())
}

/// Undoing a sheet removal keeps the other sheet active.
fn undo_remove_keeps_other_sheet_active(path: &str, source: &[u8], actual: &[u8]) -> Check {
    let (tag, view) = match path {
        "xl/workbook.xml" => (
            "<sheets>",
            r#"<bookViews><workbookView activeTab="1"/></bookViews>"#,
        ),
        SECOND => (
            "<sheetData>",
            r#"<sheetViews><sheetView workbookViewId="0" tabSelected="1"/></sheetViews>"#,
        ),
        _ => return identical(path, source, actual),
    };
    let mut expected = std::str::from_utf8(source)?.to_owned();
    let at = expected
        .find(tag)
        .ok_or_else(|| format!("{path} missing {tag}"))?;
    expected.insert_str(at, view);
    identical(path, expected.as_bytes(), actual)
}

fn check_package(
    case: Case,
    source: &Parts,
    saved: &[u8],
    op: Option<&Op>,
    undo_remove: bool,
) -> Check {
    let parts = unzip_parts(saved)?;
    structure(&parts, case)?;
    let removed = matches!(op, Some(Op::RemoveSheet { .. }));
    let added = matches!(op, Some(Op::AddSheet { .. }));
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
            TYPES | "_rels/.rels" | "xl/_rels/workbook.xml.rels" => {}
            FIRST | SECOND | "xl/workbook.xml" if op.is_some() => {}
            DRAWING => check_drawing(case, op, bytes, actual)?,
            "xl/workbook.xml" | SECOND if undo_remove => {
                undo_remove_keeps_other_sheet_active(path, bytes, actual)?
            }
            _ => identical(path, bytes, actual)?,
        }
    }
    if let Some(path) = remaining.keys().next() {
        return Err(format!("unexpected part {path}").into());
    }
    let book = Workbook::open(saved)?;
    let expected = 2 + usize::from(added) - usize::from(removed);
    let actual = book.model().sheets.len();
    if actual != expected {
        return Err(format!("expected {expected} sheets, got {actual}").into());
    }
    visible(case, &book, source, removed)
}

struct Output {
    dir: Option<PathBuf>,
    seen: HashSet<Vec<u8>>,
}

fn run(
    case: Case,
    source: &Parts,
    bytes: &[u8],
    name: &str,
    op: Option<&Op>,
    out: &mut Output,
) -> Check {
    let mut book = Workbook::open(bytes)?;
    let mut save = |book: &Workbook, suffix: &str, applied: Option<&Op>| -> Check {
        let saved = book.save()?;
        if let Some(dir) = &out.dir
            && out.seen.insert(saved.clone())
        {
            std::fs::write(dir.join(format!("{name}{suffix}.xlsx")), &saved)?;
        }
        if applied.is_none() && suffix.is_empty() {
            identical("package", bytes, &saved)?;
        }
        let undo_remove = suffix == "-undo" && matches!(op, Some(Op::RemoveSheet { .. }));
        check_package(case, source, &saved, applied, undo_remove)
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
    let mut out = Output {
        dir: std::env::var_os("PICTURE_ROUND_TRIP_OUT")
            .filter(|dir| !dir.is_empty())
            .map(PathBuf::from),
        seen: HashSet::new(),
    };
    if let Some(dir) = &out.dir {
        std::fs::create_dir_all(dir).unwrap();
    }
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
            if let Err(error) = run(case, &source, &bytes, &name, op.as_ref(), &mut out) {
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
    let saved = book.save().unwrap();
    let check = |bytes: &[u8]| check_package(BASE, &source, bytes, Some(&op), false);
    check(&saved).unwrap();
    for (part, from, to, reason) in [
        (DRAWING_RELS, "image1.png", "gone.png", "missing target"),
        (TYPES, r#""png""#, r#""gif""#, "missing content type"),
        ("xl/media/image1.png", "", "", "image1.png byte"),
        (DRAWING, "Picture 1", "Picture 2", "drawing1.xml byte"),
        (
            DRAWING,
            "<xdr:row>6</xdr:row>",
            "<xdr:row>7</xdr:row>",
            "markers expected",
        ),
    ] {
        let mut parts = unzip_parts(&saved).unwrap();
        let (_, data) = parts.iter_mut().find(|(path, _)| path == part).unwrap();
        if from.is_empty() {
            data[0] ^= 1;
        } else {
            let xml = std::str::from_utf8(data).unwrap();
            *data = xml.replace(from, to).into_bytes();
        }
        let error = check(&rezip_parts(&parts).unwrap()).unwrap_err();
        assert!(error.to_string().contains(reason), "{part} {error}");
    }
}
