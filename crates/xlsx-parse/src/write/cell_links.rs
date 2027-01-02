//! A shape whose text is a cell's, a picture of a range and a form control name their cells in a
//! drawing part, a control property part or a VML drawing, which the model does not hold. A save
//! writes those names where the cells are now. A link whose cells are all deleted becomes `#REF!`,
//! as Excel writes it: the shape keeps the text it showed last, and the control its state.

use std::collections::HashSet;

use memchr::memmem;
use quick_xml::escape::unescape;
use quick_xml::events::{BytesStart, Event};
use xlsx_model::CellRef;
use xlsx_model::sheet_qualifier::{is_path_qualifier, parse_sheet_token};

use super::annotations::{
    Anchors, Edit, Follower, Refusal, SheetAxesByName, attribute_span, splice, xml_reader,
};
use super::fragment_rename::{SheetEdits, xml_writable};
use crate::ParseError;
use crate::axis::SheetAxes;
use crate::chart::{chart_user_shapes_path, sheet_drawing_paths};
use crate::package::{PreservedPackage, parse_relationships, relationship_part_path};
use crate::xml::{attribute_text, resolve_part_name};

const CHART_SHAPES: &[u8] = b"chartUserShapes";
/// The attributes that name cells in a drawing and in the properties of a control.
const ATTRIBUTES: [&str; 6] = [
    "textlink",
    "cellRange",
    "fmlaLink",
    "fmlaRange",
    "fmlaTxbx",
    "fmlaGroup",
];
/// The elements that name cells in a VML drawing; the last is a picture's or an object's.
const ELEMENTS: [&str; 5] = [
    "FmlaLink",
    "FmlaRange",
    "FmlaTxbx",
    "FmlaGroup",
    VML_PICTURE,
];
const VML_PICTURE: &str = "FmlaPict";

/// Whether a part holds a link that is not empty.
#[doc(hidden)]
pub fn names_cells(part: &[u8]) -> bool {
    let after = |name: &'static str| {
        memmem::find_iter(part, name).map(move |at| part.get(at + name.len()..).unwrap_or(&[]))
    };
    let attributes = ATTRIBUTES.into_iter().flat_map(after);
    let mut elements = ELEMENTS.into_iter().flat_map(after);
    attributes
        .into_iter()
        .any(|rest| matches!(rest, [b'=', quote, next, ..] if quote != next))
        || elements.any(|rest| rest.first() == Some(&b'>'))
}

/// A part that names cells, and whether its sheet relates to it as a VML drawing.
#[derive(Clone, Debug)]
pub(crate) struct LinkedPart {
    path: String,
    vml: bool,
}

/// Per source sheet, its drawings, the shapes laid over its charts and the parts of its controls
/// that name cells.
pub(crate) fn linked_parts(package: &PreservedPackage) -> Vec<Vec<LinkedPart>> {
    let part = |path: &str| package.part_bytes(path);
    let sheets = package.sheets.iter().zip(&package.original_workbook.sheets);
    sheets
        .map(|(source, sheet)| {
            let rels = part(&relationship_part_path(&source.path));
            let drawings = rels
                .and_then(|rels| sheet_drawing_paths(rels, &source.path).ok())
                .unwrap_or_default();
            let base = source.path.rsplit_once('/').map_or("", |(base, _)| base);
            let controls = rels
                .and_then(|rels| parse_relationships(rels).ok())
                .into_iter()
                .flatten()
                .filter_map(|it| {
                    let vml = it.has_type("vmlDrawing");
                    let path = (vml || it.has_type("ctrlProp")).then(|| it.target())??;
                    let path = resolve_part_name(base, path);
                    Some(LinkedPart { path, vml })
                });
            let shapes = sheet.charts.iter().filter_map(|chart| {
                let rels = part(&relationship_part_path(&chart.part))?;
                rels.windows(CHART_SHAPES.len())
                    .find(|at| *at == CHART_SHAPES)?;
                chart_user_shapes_path(&chart.part, part(&chart.part)?, rels)
            });
            let parts = drawings.into_iter().chain(shapes);
            let parts = parts.map(|path| LinkedPart { path, vml: false });
            parts
                .chain(controls)
                .filter(|linked| part(&linked.path).is_some_and(names_cells))
                .collect()
        })
        .collect()
}

/// The [`linked_parts`] whose links move with the row and column edits of `sheet_axes` and the
/// sheet names of `renames`, patched from what `read` gives for them. Only a row or column edit
/// can fail, on a link that does not read.
pub(super) fn followed<'p>(
    package: &PreservedPackage,
    origins: &[Option<usize>],
    sheet_axes: &[Option<SheetAxes>],
    sheets: &SheetAxesByName<'_>,
    renames: &SheetEdits,
    read: impl Fn(&str) -> Option<&'p [u8]>,
) -> Result<Vec<(String, Vec<u8>)>, ParseError> {
    let moved = sheet_axes.iter().flatten().any(|axes| !axes.is_identity());
    if !moved && renames.is_empty() {
        return Ok(Vec::new());
    }
    let mut seen = HashSet::new();
    let mut patched = Vec::new();
    for (index, origin) in origins.iter().enumerate() {
        let linked = origin.and_then(|origin| package.linked_parts().get(origin));
        let links = Links {
            cells: Follower {
                axes: sheet_axes.get(index).and_then(Option::as_ref),
                sheets,
            },
            renames,
            moved,
        };
        for LinkedPart { path, vml } in linked.into_iter().flatten() {
            let Some(bytes) = read(path).filter(|_| seen.insert(path)) else {
                continue;
            };
            match links.follow(bytes, *vml) {
                Ok(followed) => patched.extend(followed.map(|bytes| (path.clone(), bytes))),
                Err(refusal) if moved => return Err(refusal.in_part(path)),
                Err(_) => {}
            }
        }
    }
    Ok(patched)
}

struct Links<'a> {
    cells: Follower<'a>,
    renames: &'a SheetEdits,
    moved: bool,
}

impl Links<'_> {
    fn follow(&self, part: &[u8], vml: bool) -> Result<Option<Vec<u8>>, Refusal> {
        let source = std::str::from_utf8(part).map_err(|_| Refusal::Unreadable)?;
        let (mut reader, offset) = xml_reader(source);
        // VML from older writers leaves tags such as `<br>` open
        reader.config_mut().check_end_names = !vml;
        let mut picture = false;
        let mut edits: Vec<Edit> = Vec::new();
        let mut text: Option<usize> = None;
        loop {
            let start = offset + reader.buffer_position() as usize;
            let event = reader.read_event().map_err(|_| Refusal::Unreadable)?;
            let end = offset + reader.buffer_position() as usize;
            match event {
                Event::Start(ref element) | Event::Empty(ref element) => {
                    if !vml {
                        self.attributes(source, element, &mut edits)?;
                    } else if element.local_name().as_ref() == b"ClientData" {
                        let kind = attribute_span(source, element, b"ObjectType")?;
                        picture = kind.is_some_and(|(_, kind)| kind == "Pict");
                    }
                    let opens = vml && matches!(event, Event::Start(_));
                    text = opens.then_some(end);
                }
                Event::End(element) => {
                    let name = element.local_name();
                    let Some(content) = text.take() else {
                        continue;
                    };
                    let Some(name) = ELEMENTS.iter().find(|it| it.as_bytes() == name.as_ref())
                    else {
                        continue;
                    };
                    // the other links of a picture are an ActiveX control's, kept as they are
                    if picture != (*name == VML_PICTURE) {
                        continue;
                    }
                    let link = unescape(source[content..start].trim());
                    let link = link.map_err(|_| Refusal::Unreadable)?;
                    let now = match self.current(&link) {
                        // what an embedded object is drawn from need not be a cell
                        Err(_) if *name == VML_PICTURE => continue,
                        now => now?,
                    };
                    if now != link {
                        edits.push((content..start, attribute_text(&now)));
                    }
                }
                Event::Eof => return Ok(splice(source, edits)),
                _ => {}
            }
        }
    }

    fn attributes(
        &self,
        source: &str,
        element: &BytesStart<'_>,
        edits: &mut Vec<Edit>,
    ) -> Result<(), Refusal> {
        let [shape, picture, control @ ..] = &ATTRIBUTES;
        let names = match element.local_name().as_ref() {
            b"cameraTool" => std::slice::from_ref(picture),
            b"formControlPr" => &control[..],
            _ => std::slice::from_ref(shape),
        };
        for name in names {
            let Some((span, link)) = attribute_span(source, element, name.as_bytes())? else {
                continue;
            };
            let link = unescape(link).map_err(|_| Refusal::Unreadable)?;
            let now = self.current(&link)?;
            if now != link {
                edits.push((span, attribute_text(&now)));
            }
        }
        Ok(())
    }

    /// `link` with its cells where they are now. One into another workbook stays, and so does one
    /// whose sheet has a name that XML cannot hold.
    fn current(&self, link: &str) -> Result<String, Refusal> {
        const DELETED: &str = "#REF!";
        let elsewhere = link.trim_start_matches('\'').starts_with('[')
            || parse_sheet_token(link, 0).is_some_and(|sheet| is_path_qualifier(&sheet.name));
        if link.is_empty() || elsewhere {
            return Ok(link.to_owned());
        }
        let mut now = link.to_owned();
        if !self.renames.is_empty() {
            let (renamed, used) = self.renames.apply(link).ok_or(Refusal::Unreadable)?;
            let written = |&at: &usize| xml_writable(&self.renames.renamed[at].1);
            if !used.iter().all(written) {
                return Ok(now);
            }
            now = renamed;
        }
        if self.moved && !now.contains(DELETED) {
            let still = Anchors {
                before: CellRef::new(0, 0),
                after: CellRef::new(0, 0),
            };
            if let Some(moved) = self.cells.formula(&now, still)? {
                // the sheet of a deleted cell stays in front of it
                let sheet = now.rfind('!').filter(|_| moved == DELETED);
                now = now[..sheet.map_or(0, |at| at + 1)].to_owned() + &moved;
            }
        }
        Ok(now)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn now(link: &str, renames: &[(&str, &str)]) -> Option<String> {
        let mut axes = SheetAxes::default();
        axes.rows.insert(1, 1);
        axes.rows.delete(9, 2);
        let sheets: SheetAxesByName<'_> =
            vec![("Data", Some(&axes)), ("R&D", None), ("It's", Some(&axes))];
        let renames = SheetEdits {
            renamed: renames
                .iter()
                .map(|(from, to)| (from.to_string(), to.to_string()))
                .collect(),
            ..SheetEdits::default()
        };
        let links = Links {
            cells: Follower {
                axes: Some(&axes),
                sheets: &sheets,
            },
            renames: &renames,
            moved: true,
        };
        links.current(link).ok()
    }

    #[test]
    fn a_link_follows_its_cells_and_ends_with_them() {
        for (link, expected) in [
            ("$B$5", "$B$6"),
            ("B5", "B6"),
            ("Data!$B$5", "Data!$B$6"),
            ("$A$1", "$A$1"),
            ("$A$4:$B$5", "$A$5:$B$6"),
            ("$B$8:$B$12", "$B$9:$B$11"),
            ("$B$9", "#REF!"),
            ("Data!$B$9:$C$10", "Data!#REF!"),
            ("Data!#REF!", "Data!#REF!"),
            ("'R&D'!$B$5", "'R&D'!$B$5"),
            ("[1]Data!$B$5", "[1]Data!$B$5"),
            ("'[Q1 2026.xlsx]Data'!$B$5", "'[Q1 2026.xlsx]Data'!$B$5"),
            (
                r"'C:\Files\[Q1.xlsx]Data'!$B$5",
                r"'C:\Files\[Q1.xlsx]Data'!$B$5",
            ),
            ("Total", "Total"),
            ("#REF!", "#REF!"),
            ("", ""),
        ] {
            assert_eq!(now(link, &[]).as_deref(), Some(expected), "{link}");
        }
        let swap = [("Data", "R&D"), ("R&D", "Data")];
        for (link, renames, expected) in [
            ("Old!$B$5", &[("Old", "Data")][..], "Data!$B$6"),
            ("Old!$B$5", &[("Old", "It's")][..], "'It''s'!$B$6"),
            ("Data!$B$5", &swap[..], "'R&D'!$B$5"),
            ("'R&D'!$B$5", &swap[..], "Data!$B$6"),
            ("Old!$B$5", &[("Old", "a\u{b}b")][..], "Old!$B$5"),
            ("Old!$B$9", &[("Old", "It's")][..], "'It''s'!#REF!"),
            ("Old!#REF!", &[("Old", "It's")][..], "'It''s'!#REF!"),
        ] {
            assert_eq!(now(link, renames).as_deref(), Some(expected), "{renames:?}");
        }
        assert_eq!(now("SUM(", &[]), None);
    }

    #[test]
    fn an_empty_link_names_no_cells() {
        assert!(names_cells(br#"<xdr:sp macro="" textlink="$B$5">"#));
        assert!(names_cells(b"<a14:cameraTool cellRange='A1'/>"));
        assert!(!names_cells(br#"<xdr:sp macro="" textlink="">"#));
        assert!(!names_cells(b"textlink"));
        assert!(names_cells(
            br#"<formControlPr objectType="List" fmlaRange="A1:A3"/>"#
        ));
        assert!(names_cells(b"<x:FmlaLink>$B$5</x:FmlaLink>"));
        assert!(!names_cells(b"<x:FmlaMacro>[0]!Run</x:FmlaMacro>"));
    }
}
