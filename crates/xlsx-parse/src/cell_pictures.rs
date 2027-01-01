//! Pictures that are the value of a cell ("Place in Cell"): the cell holds
//! `#VALUE!` and its `vm` attribute leads to the image through `xl/metadata.xml`
//! and the `xl/richData` parts.

use std::collections::{BTreeSet, HashMap};
use std::sync::Arc;

use quick_xml::events::Event;
use xlsx_model::{
    AnchorCell, AnchorEditAs, CellRef, ChartAnchor, MAX_COLS, MAX_ROWS, PictureContent,
    SheetPicture,
};

use crate::MAX_CHART_ANCHORS;
use crate::chart::{NS_RELATIONSHIPS, directory_of, parse_relationships, type_is};
use crate::tree::{Element, parse_tree};
use crate::xml::{attr, find_part, local_name, next_event, reader, resolve_part_path};

const METADATA: &str = "xl/metadata.xml";
const VALUES: &str = "xl/richData/rdrichvalue.xml";
const STRUCTURES: &str = "xl/richData/rdrichvaluestructure.xml";
const RELATIONS: &str = "xl/richData/richValueRel.xml";
const RELATION_TARGETS: &str = "xl/richData/_rels/richValueRel.xml.rels";
/// The parts that lead from a cell to its picture.
pub const CELL_PICTURE_PARTS: [&str; 5] =
    [METADATA, VALUES, STRUCTURES, RELATIONS, RELATION_TARGETS];

/// The image parts cells of this workbook may hold.
pub fn cell_picture_media(parts: &[(String, Vec<u8>)]) -> Vec<String> {
    let media: BTreeSet<Arc<str>> = metadata_images(parts)
        .unwrap_or_default()
        .into_iter()
        .flatten()
        .collect();
    media.iter().map(|part| part.to_string()).collect()
}

/// The image parts the cells of the sheet stored at `sheet_path` hold. `parts`
/// must carry the sheet and [`CELL_PICTURE_PARTS`].
pub fn sheet_cell_media(parts: &[(String, Vec<u8>)], sheet_path: &str) -> Vec<String> {
    let media: BTreeSet<Arc<str>> = cells_with_images(parts, sheet_path)
        .into_iter()
        .map(|(_, media)| media)
        .collect();
    media.iter().map(|part| part.to_string()).collect()
}

fn cells_with_images(parts: &[(String, Vec<u8>)], sheet_path: &str) -> Vec<(CellRef, Arc<str>)> {
    let images = metadata_images(parts).unwrap_or_default();
    let Some(sheet) = find_part(parts, sheet_path).filter(|_| !images.is_empty()) else {
        return Vec::new();
    };
    cells_with_metadata(sheet)
        .into_iter()
        .filter_map(|(cell, metadata)| {
            let media = images.get(metadata.checked_sub(1)?)?.clone()?;
            Some((cell, media))
        })
        .collect()
}

/// The pictures in the cells of the sheet stored at `sheet_path`. `parts` must
/// carry the sheet, [`CELL_PICTURE_PARTS`] and [`sheet_cell_media`].
pub fn sheet_cell_pictures(parts: &[(String, Vec<u8>)], sheet_path: &str) -> Vec<SheetPicture> {
    let mut pictures = Vec::new();
    for (cell, media) in cells_with_images(parts, sheet_path) {
        let Some(size) = find_part(parts, &media).and_then(image_size) else {
            continue;
        };
        pictures.push(SheetPicture {
            content: PictureContent::CellImage {
                media: media.to_string(),
                size,
            },
            drawing: String::new(),
            anchor_index: 0,
            anchor: cell_anchor(cell),
            handle: None,
        });
    }
    pictures
}

fn cell_anchor(cell: CellRef) -> ChartAnchor {
    let corner = |row, col| AnchorCell {
        col,
        col_off: 0,
        row,
        row_off: 0,
    };
    ChartAnchor::TwoCell {
        from: corner(cell.row, cell.col),
        to: corner(cell.row + 1, cell.col + 1),
        edit_as: AnchorEditAs::TwoCell,
    }
}

/// The cells with a `vm` attribute, and its value.
fn cells_with_metadata(sheet: &[u8]) -> Vec<(CellRef, usize)> {
    let mut cells = Vec::new();
    if memchr::memmem::find(sheet, b"vm").is_none() {
        return cells;
    }
    let mut reader = reader(sheet);
    let mut depth = 0;
    let mut row = None;
    let mut col = 0;
    while let Ok(event) = next_event(&mut reader, &mut depth) {
        match event {
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"row" => {
                let number = attr(&e, b"r")
                    .ok()
                    .flatten()
                    .and_then(|number| number.parse::<u32>().ok()?.checked_sub(1));
                let next = row.map_or(0, |row| row + 1);
                row = Some(number.unwrap_or(next).min(MAX_ROWS));
                col = 0;
            }
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"c" => {
                let cell = match attr(&e, b"r") {
                    Ok(Some(at)) => CellRef::parse_a1(&at).ok(),
                    _ => row.map(|row| CellRef::new(row, col)),
                };
                let Some(cell) = cell else {
                    continue;
                };
                col = cell.col + 1;
                let Some(metadata) = attr(&e, b"vm")
                    .ok()
                    .flatten()
                    .and_then(|metadata| metadata.parse().ok())
                else {
                    continue;
                };
                if cell.row + 1 < MAX_ROWS && cell.col + 1 < MAX_COLS {
                    cells.push((cell, metadata));
                }
                if cells.len() >= MAX_CHART_ANCHORS {
                    break;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    cells
}

/// The image each `valueMetadata` record leads to, `None` for another value.
fn metadata_images(parts: &[(String, Vec<u8>)]) -> Option<Vec<Option<Arc<str>>>> {
    let tree = |name: &str| parse_tree(find_part(parts, name)?).ok();
    let (metadata, values, structures, relations) = (
        tree(METADATA)?,
        tree(VALUES)?,
        tree(STRUCTURES)?,
        tree(RELATIONS)?,
    );
    let targets: HashMap<String, Arc<str>> =
        parse_relationships(find_part(parts, RELATION_TARGETS)?)
            .ok()?
            .into_iter()
            .filter(|(_, kind, _)| type_is(kind, "image"))
            .map(|(id, _, target)| {
                let path = resolve_part_path(directory_of(RELATIONS), &target);
                (id, path.into())
            })
            .collect();
    let rich_type = metadata
        .child("metadataTypes")?
        .child_elements()
        .position(|kind| kind.attribute(None, "name") == Some("XLRICHVALUE"))?
        + 1;
    let rich: Vec<Option<usize>> = metadata
        .child_elements()
        .find(|child| {
            child.local_name() == "futureMetadata"
                && child.attribute(None, "name") == Some("XLRICHVALUE")
        })?
        .child_elements()
        .map(|block| index(descendant(block, "rvb")?, "i"))
        .collect();
    // Where a value of each structure holds the image.
    let image_keys: Vec<Option<usize>> = structures
        .child_elements()
        .map(|structure| {
            (structure.attribute(None, "t") == Some("_localImage"))
                .then(|| {
                    structure.child_elements().position(|key| {
                        key.attribute(None, "n") == Some("_rvRel:LocalImageIdentifier")
                    })
                })
                .flatten()
        })
        .collect();
    let relations: Vec<&Element> = relations.child_elements().collect();
    let images: Vec<Option<Arc<str>>> = values
        .child_elements()
        .map(|value| {
            let key = (*image_keys.get(index(value, "s")?)?)?;
            let relation: usize = value
                .child_elements()
                .nth(key)?
                .text_content()
                .trim()
                .parse()
                .ok()?;
            let id = relations
                .get(relation)?
                .attribute_ns(NS_RELATIONSHIPS, "id")?;
            targets.get(id).cloned()
        })
        .collect();
    Some(
        metadata
            .child("valueMetadata")?
            .child_elements()
            .map(|block| {
                let record = block
                    .child_elements()
                    .find(|record| index(record, "t") == Some(rich_type))?;
                images.get((*rich.get(index(record, "v")?)?)?)?.clone()
            })
            .collect(),
    )
}

fn index(element: &Element, name: &str) -> Option<usize> {
    element.attribute(None, name)?.trim().parse().ok()
}

fn descendant<'a>(element: &'a Element, local: &str) -> Option<&'a Element> {
    element.child_elements().find_map(|child| {
        if child.local_name() == local {
            Some(child)
        } else {
            descendant(child, local)
        }
    })
}

/// The pixel size of a PNG, GIF, BMP or JPEG.
fn image_size(bytes: &[u8]) -> Option<(u32, u32)> {
    let size = if bytes.starts_with(b"\x89PNG\r\n\x1a\n") {
        let field = |at: usize| Some(u32::from_be_bytes(bytes.get(at..at + 4)?.try_into().ok()?));
        (field(16)?, field(20)?)
    } else if bytes.starts_with(b"GIF8") {
        let field = |at: usize| Some(u16::from_le_bytes(bytes.get(at..at + 2)?.try_into().ok()?));
        (field(6)?.into(), field(8)?.into())
    } else if bytes.starts_with(b"BM") {
        let field = |at: usize| Some(i32::from_le_bytes(bytes.get(at..at + 4)?.try_into().ok()?));
        (field(18)?.unsigned_abs(), field(22)?.unsigned_abs())
    } else if bytes.starts_with(&[0xff, 0xd8]) {
        jpeg_size(bytes)?
    } else {
        return None;
    };
    (size.0 > 0 && size.1 > 0).then_some(size)
}

fn jpeg_size(bytes: &[u8]) -> Option<(u32, u32)> {
    let mut at = 2;
    loop {
        while *bytes.get(at)? == 0xff && *bytes.get(at + 1)? == 0xff {
            at += 1;
        }
        if *bytes.get(at)? != 0xff {
            return None;
        }
        let marker = *bytes.get(at + 1)?;
        let field = |at: usize| Some(u16::from_be_bytes(bytes.get(at..at + 2)?.try_into().ok()?));
        if matches!(marker, 0xc0..=0xcf) && !matches!(marker, 0xc4 | 0xc8 | 0xcc) {
            return Some((field(at + 7)?.into(), field(at + 5)?.into()));
        }
        at += 2 + usize::from(field(at + 2)?);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
    const DOC_RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    fn png(width: u32, height: u32) -> Vec<u8> {
        let mut bytes = b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR".to_vec();
        bytes.extend(width.to_be_bytes());
        bytes.extend(height.to_be_bytes());
        bytes
    }

    fn parts() -> Vec<(String, Vec<u8>)> {
        let text = |name: &str, text: String| (name.to_owned(), text.into_bytes());
        vec![
            text(
                "xl/worksheets/sheet1.xml",
                r#"<worksheet><sheetData><row r="2"><c r="B2" t="e" vm="1"><v>#VALUE!</v></c><c r="C2" t="e" vm="2"><v>#VALUE!</v></c><c r="D2" t="e"><v>#N/A</v></c></row></sheetData></worksheet>"#.into(),
            ),
            text(
                METADATA,
                r#"<metadata><metadataTypes><metadataType name="OTHER"/><metadataType name="XLRICHVALUE"/></metadataTypes><futureMetadata name="XLRICHVALUE"><bk><extLst><ext><rvb i="1"/></ext></extLst></bk><bk><extLst><ext><rvb i="0"/></ext></extLst></bk></futureMetadata><valueMetadata><bk><rc t="2" v="0"/></bk><bk><rc t="2" v="1"/></bk></valueMetadata></metadata>"#.into(),
            ),
            text(
                VALUES,
                r#"<rvData><rv s="1"><v>0</v></rv><rv s="0"><v>5</v><v>0</v></rv></rvData>"#.into(),
            ),
            text(
                STRUCTURES,
                r#"<rvStructures><s t="_localImage"><k n="CalcOrigin" t="i"/><k n="_rvRel:LocalImageIdentifier" t="i"/></s><s t="_error"><k n="errorType" t="i"/></s></rvStructures>"#.into(),
            ),
            text(
                RELATIONS,
                format!(r#"<richValueRels xmlns:r="{DOC_RELS}"><rel r:id="rId1"/></richValueRels>"#),
            ),
            text(
                RELATION_TARGETS,
                format!(r#"<Relationships xmlns="{RELS}"><Relationship Id="rId1" Type="{DOC_RELS}/image" Target="../media/image1.png"/></Relationships>"#),
            ),
            ("xl/media/image1.png".into(), png(30, 20)),
        ]
    }

    #[test]
    fn a_picture_placed_in_a_cell_is_found_through_its_metadata() {
        let parts = parts();
        assert_eq!(cell_picture_media(&parts), ["xl/media/image1.png"]);
        let pictures = sheet_cell_pictures(&parts, "xl/worksheets/sheet1.xml");
        assert_eq!(pictures.len(), 1);
        assert_eq!(
            pictures[0].content,
            PictureContent::CellImage {
                media: "xl/media/image1.png".into(),
                size: (30, 20)
            }
        );
        assert_eq!(pictures[0].anchor, cell_anchor(CellRef::new(1, 1)));
    }

    #[test]
    fn a_sheet_names_only_the_images_of_its_own_cells() {
        let mut parts = parts();
        parts.push((
            "xl/worksheets/sheet2.xml".into(),
            br#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#.to_vec(),
        ));
        assert_eq!(
            sheet_cell_media(&parts, "xl/worksheets/sheet1.xml"),
            ["xl/media/image1.png"]
        );
        assert!(sheet_cell_media(&parts, "xl/worksheets/sheet2.xml").is_empty());
    }

    #[test]
    fn a_cell_without_a_reference_is_counted_from_the_previous_one() {
        let sheet = br#"<worksheet><sheetData><row><c vm="1"/></row><row><c r="C2"/><c vm="2"/></row></sheetData></worksheet>"#;
        assert_eq!(
            cells_with_metadata(sheet),
            [(CellRef::new(0, 0), 1), (CellRef::new(1, 3), 2)]
        );
    }

    #[test]
    fn image_sizes_are_read_from_their_headers() {
        assert_eq!(image_size(&png(7, 9)), Some((7, 9)));
        assert_eq!(image_size(b"GIF89a\x05\0\x06\0"), Some((5, 6)));
        let jpeg = [
            0xff, 0xd8, 0xff, 0xe0, 0, 4, 1, 2, 0xff, 0xc0, 0, 11, 8, 0, 3, 0, 4, 1,
        ];
        assert_eq!(image_size(&jpeg), Some((4, 3)));
        assert_eq!(image_size(&jpeg[..12]), None);
        assert_eq!(image_size(b"<svg/>"), None);
    }
}
