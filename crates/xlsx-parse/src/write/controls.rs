//! A form control (a check box, button, list or scroll bar) is stored in four places: a shape in
//! the sheet's drawing, its `controlPr` in the sheet, a part with its properties and a shape in
//! the sheet's VML drawing. The drawing, the sheet and the VML each name the cells it sits on. A
//! row or column edit moves all three by the rules drawing anchors follow.

use std::collections::{HashMap, HashSet};
use std::ops::Range;

use memchr::memmem;
use quick_xml::events::Event;
use xlsx_model::{AnchorCell, AnchorEditAs, ChartAnchor};

use super::annotations::{Edit, Refusal, numbers, splice, xml_reader};
use crate::axis::SheetAxes;
use crate::drawing_anchors::followed;
use crate::package::{
    PreservedPackage, PreservedSheet, XmlTemplate, parse_relationships, relationship_part_path,
};
use crate::tree::Element;
use crate::xml::{attr, resolve_part_name};

/// The form controls of a sheet by shape id, each with the cells it sits on, or `None` when the
/// sheet and the VML drawing do not agree on them. ActiveX controls and embedded objects are not
/// among them.
pub(crate) type FormControls = HashMap<u32, Option<ChartAnchor>>;

/// Whether `object`, an anchor in a drawing, is one of `controls` on the same cells.
pub(crate) fn is_form_control(
    object: &Element,
    anchor: &ChartAnchor,
    controls: &FormControls,
) -> bool {
    let shape = object
        .child_elements()
        .find(|child| child.local_name() == "sp")
        .and_then(|shape| crate::drawing_objects::descendant(shape, "compatExt", 0))
        .and_then(|shape| shape_id(shape.attribute(None, "spid")?));
    let place = shape.and_then(|shape| controls.get(&shape).copied().flatten());
    place.is_some_and(|place| place == cells_only(*anchor))
}

pub(crate) fn form_controls(package: &PreservedPackage, sheet: &PreservedSheet) -> FormControls {
    let relationships = package
        .part_bytes(&relationship_part_path(&sheet.path))
        .and_then(|bytes| parse_relationships(bytes).ok())
        .unwrap_or_default();
    let of_type = |kind: &'static str| relationships.iter().filter(move |it| it.has_type(kind));
    let properties: HashSet<&str> = of_type("ctrlProp").filter_map(|it| it.id()).collect();
    if properties.is_empty() {
        return FormControls::new();
    }
    let base = sheet.path.rsplit_once('/').map_or("", |(base, _)| base);
    let drawn: HashMap<u32, ChartAnchor> = of_type("vmlDrawing")
        .filter_map(|it| package.part_bytes(&resolve_part_name(base, it.target()?)))
        .filter_map(|bytes| in_vml(std::str::from_utf8(bytes).ok()?).ok())
        .flatten()
        .map(|control| (control.shape, control.anchor))
        .collect();
    let fragments = sheet.template.children.iter().map(|child| &child.bytes);
    fragments
        .filter(|bytes| holds_controls(bytes))
        .filter_map(|bytes| in_sheet(std::str::from_utf8(bytes).ok()?).ok())
        .flatten()
        .filter(|control| properties.contains(control.relationship.as_str()))
        .map(|control| {
            let same = drawn.get(&control.shape) == Some(&control.anchor);
            (control.shape, same.then_some(control.anchor))
        })
        .collect()
}

/// `template` with the cells of its form controls moved.
pub(super) fn followed_controls(
    template: &XmlTemplate,
    controls: &FormControls,
    part: &str,
    axes: Option<&SheetAxes>,
) -> Result<Option<XmlTemplate>, crate::ParseError> {
    let Some(axes) = axes.filter(|axes| !axes.is_identity() && !controls.is_empty()) else {
        return Ok(None);
    };
    let mut patched = None;
    for (index, child) in template.children.iter().enumerate() {
        if !holds_controls(&child.bytes) {
            continue;
        }
        let moved = || {
            let source = std::str::from_utf8(&child.bytes).map_err(|_| Refusal::Unreadable)?;
            let mut held = in_sheet(source)?;
            held.retain(|control| controls.contains_key(&control.shape));
            moved(source, held, axes)
        };
        if let Some(bytes) = moved().map_err(|refusal| refusal.in_part(part))? {
            patched.get_or_insert_with(|| template.clone()).children[index].bytes = bytes;
        }
    }
    Ok(patched)
}

/// A VML drawing with the cells of its form controls moved.
pub(super) fn follow_vml(bytes: &[u8], axes: &SheetAxes) -> Result<Option<Vec<u8>>, Refusal> {
    const KIND: &[u8] = b"ObjectType=";
    let note = |kind: &[u8]| kind.get(1..5) == Some(b"Note");
    if memmem::find_iter(bytes, KIND).all(|at| note(&bytes[at + KIND.len()..])) {
        return Ok(None);
    }
    let source = std::str::from_utf8(bytes).map_err(|_| Refusal::Unreadable)?;
    moved(source, in_vml(source)?, axes)
}

fn holds_controls(fragment: &[u8]) -> bool {
    memmem::find(fragment, b"controlPr").is_some()
}

struct Control {
    shape: u32,
    /// The relationship to its properties; empty in a VML drawing.
    relationship: String,
    anchor: ChartAnchor,
    /// Where the column and row of both corners are written.
    cells: [Range<usize>; 4],
}

impl Control {
    fn new(
        shape: u32,
        relationship: String,
        edit_as: AnchorEditAs,
        corners: [(Range<usize>, u32); 4],
    ) -> Self {
        let [(a, left), (b, top), (c, right), (d, bottom)] = corners;
        let corner = |col, row| AnchorCell {
            col,
            row,
            ..AnchorCell::default()
        };
        Self {
            shape,
            relationship,
            anchor: ChartAnchor::TwoCell {
                from: corner(left, top),
                to: corner(right, bottom),
                edit_as,
            },
            cells: [a, b, c, d],
        }
    }
}

fn cells_only(mut anchor: ChartAnchor) -> ChartAnchor {
    if let ChartAnchor::TwoCell { from, to, .. } = &mut anchor {
        for corner in [from, to] {
            (corner.col_off, corner.row_off) = (0, 0);
        }
    }
    anchor
}

fn shape_id(name: &str) -> Option<u32> {
    name.strip_prefix("_x0000_s")?.parse().ok()
}

fn moved(
    source: &str,
    controls: Vec<Control>,
    axes: &SheetAxes,
) -> Result<Option<Vec<u8>>, Refusal> {
    let mut edits: Vec<Edit> = Vec::new();
    for control in controls {
        let place = followed(&control.anchor, axes).ok_or(Refusal::PushedOffSheet)?;
        if place == control.anchor {
            continue;
        }
        if let ChartAnchor::TwoCell { from, to, .. } = place {
            let cells = [from.col, from.row, to.col, to.row].map(|index| index.to_string());
            edits.extend(control.cells.into_iter().zip(cells));
        }
    }
    Ok(splice(source, edits))
}

/// The controls of a worksheet's `controls`, in a namespace wrapper or not.
fn in_sheet(source: &str) -> Result<Vec<Control>, Refusal> {
    let (mut reader, offset) = xml_reader(source);
    let mut found = Vec::new();
    let mut control: Option<(u32, String)> = None;
    let mut edit_as = None;
    let mut corners: Vec<(Range<usize>, u32)> = Vec::new();
    let mut field = None;
    loop {
        let start = offset + reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|_| Refusal::Unreadable)?;
        let end = offset + reader.buffer_position() as usize;
        match event {
            Event::Start(element) => match element.local_name().as_ref() {
                b"control" => {
                    let text = |name| attr(&element, name).map_err(|_| Refusal::Unreadable);
                    let shape = text(b"shapeId")?.and_then(|id| id.parse().ok());
                    control = Some((
                        shape.ok_or(Refusal::Unreadable)?,
                        text(b"id")?.unwrap_or_default(),
                    ));
                }
                b"anchor" if control.is_some() => {
                    let on = |name| {
                        let value = attr(&element, name).map_err(|_| Refusal::Unreadable)?;
                        Ok::<_, Refusal>(matches!(value.as_deref(), Some("1" | "true")))
                    };
                    edit_as = Some(match (on(b"moveWithCells")?, on(b"sizeWithCells")?) {
                        (false, _) => AnchorEditAs::Absolute,
                        (true, false) => AnchorEditAs::OneCell,
                        (true, true) => AnchorEditAs::TwoCell,
                    });
                }
                b"col" | b"row" if edit_as.is_some() => field = Some(end),
                _ => {}
            },
            Event::End(element) => match element.local_name().as_ref() {
                b"col" | b"row" => {
                    if let Some(content) = field.take() {
                        let [number] = numbers::<1>(source, content..start)?;
                        corners.push(number);
                    }
                }
                b"anchor" => {
                    if let (Some(edit_as), Some((shape, relationship))) =
                        (edit_as.take(), control.take())
                    {
                        let corners: [_; 4] = std::mem::take(&mut corners)
                            .try_into()
                            .map_err(|_| Refusal::Unreadable)?;
                        found.push(Control::new(shape, relationship, edit_as, corners));
                    }
                }
                _ => {}
            },
            Event::Eof => return Ok(found),
            _ => {}
        }
    }
}

/// The form controls of a VML drawing, without its notes, pictures and embedded objects.
fn in_vml(source: &str) -> Result<Vec<Control>, Refusal> {
    let (mut reader, offset) = xml_reader(source);
    // VML from older writers leaves tags such as `<br>` open
    reader.config_mut().check_end_names = false;
    let mut found = Vec::new();
    let mut shape = None;
    let mut control = false;
    let mut moves = true;
    let mut sizes = true;
    let mut field = None;
    let mut cells = None;
    loop {
        let start = offset + reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|_| Refusal::Unreadable)?;
        let end = offset + reader.buffer_position() as usize;
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                let text = |name: &[u8]| attr(element, name).ok().flatten();
                match element.local_name().as_ref() {
                    b"ClientData" => {
                        let kind = text(b"ObjectType");
                        control = !matches!(kind.as_deref(), None | Some("Note" | "Pict"));
                        (moves, sizes, cells) = (true, true, None);
                    }
                    // present, these say that the control does not
                    b"MoveWithCells" => moves = false,
                    b"SizeWithCells" => sizes = false,
                    b"Anchor" if control => field = Some(end),
                    // a drop-down is a `v:rect`, the others are a `v:shape`
                    _ => {
                        let names = [text(b"spid"), text(b"id")];
                        let named = names.iter().flatten().find_map(|name| shape_id(name));
                        shape = named.or(shape);
                    }
                }
            }
            Event::End(element) => match element.local_name().as_ref() {
                b"Anchor" => cells = field.take().map(|content| content..start),
                b"ClientData" if std::mem::take(&mut control) => {
                    let (shape, Some(cells)) = (shape.take().unwrap_or_default(), cells.take())
                    else {
                        continue;
                    };
                    let Ok([left, _, top, _, right, _, bottom, _]) = numbers::<8>(source, cells)
                    else {
                        continue;
                    };
                    let edit_as = match (moves, sizes) {
                        (false, _) => AnchorEditAs::Absolute,
                        (true, false) => AnchorEditAs::OneCell,
                        (true, true) => AnchorEditAs::TwoCell,
                    };
                    let corners = [left, top, right, bottom];
                    found.push(Control::new(shape, String::new(), edit_as, corners));
                }
                _ => {}
            },
            Event::Eof => return Ok(found),
            _ => {}
        }
    }
}
