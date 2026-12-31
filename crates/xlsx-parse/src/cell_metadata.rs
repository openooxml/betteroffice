//! The cell metadata entries that mark a formula as one that spills by itself.

use std::cell::OnceCell;
use std::collections::HashSet;

use quick_xml::events::Event;

use crate::ParseError;
use crate::package::PreservedPackage;
use crate::read::is_truthy;
use crate::xml::{attr, next_event, reader};

const DYNAMIC_ARRAY: &str = "XLDAPR";

/// upper bound on elements read from the entries of a metadata part.
const MAX_ELEMENTS: usize = 262_144;

/// The `cm` values of a package that name a dynamic array, read when the first
/// cell with one is written anew.
pub(crate) struct DynamicArrayMarks<'a> {
    part: Option<&'a [u8]>,
    entries: OnceCell<HashSet<usize>>,
}

impl<'a> DynamicArrayMarks<'a> {
    pub(crate) fn new(package: &'a PreservedPackage) -> Self {
        Self::of_part(package.cell_metadata())
    }

    pub(crate) fn of_part(part: Option<&'a [u8]>) -> Self {
        Self {
            part,
            entries: OnceCell::new(),
        }
    }

    pub(crate) fn contains(&self, mark: &str) -> bool {
        let entries = self
            .entries
            .get_or_init(|| self.part.map_or_else(HashSet::new, dynamic_entries));
        mark.trim()
            .parse()
            .is_ok_and(|mark| entries.contains(&mark))
    }
}

/// A part that does not parse, or has more than [`MAX_ELEMENTS`], marks nothing.
fn dynamic_entries(part: &[u8]) -> HashSet<usize> {
    read_entries(part).unwrap_or_default()
}

#[derive(Clone, Copy, PartialEq)]
enum Section {
    Types,
    DynamicArrays,
    Cells,
    Other,
}

fn read_entries(part: &[u8]) -> Result<HashSet<usize>, ParseError> {
    let mut reader = reader(part);
    let mut depth = 0;
    let mut section = Section::Other;
    let mut elements = 0;
    let mut types = Vec::new();
    let mut dynamic = Vec::new();
    let mut cells: Vec<Vec<(usize, usize)>> = Vec::new();
    loop {
        let element = match next_event(&mut reader, &mut depth)? {
            Event::Start(element) => element,
            Event::Eof if depth == 0 => break,
            Event::Eof => return Err(ParseError::Malformed("cell metadata is cut off".into())),
            _ => continue,
        };
        if depth > 2 && section != Section::Other {
            elements += 1;
            if elements > MAX_ELEMENTS {
                return Err(ParseError::Malformed("too many metadata entries".into()));
            }
        }
        let name = element.local_name();
        match (depth, section, name.as_ref()) {
            (2, _, b"metadataTypes") => section = Section::Types,
            (2, _, b"cellMetadata") => section = Section::Cells,
            (2, _, b"futureMetadata")
                if attr(&element, b"name")?.as_deref() == Some(DYNAMIC_ARRAY) =>
            {
                section = Section::DynamicArrays;
            }
            (2, ..) => section = Section::Other,
            (3, Section::Types, b"metadataType") => {
                types.push(attr(&element, b"name")?.as_deref() == Some(DYNAMIC_ARRAY));
            }
            (3, Section::DynamicArrays, b"bk") => dynamic.push(false),
            (3, Section::Cells, b"bk") => cells.push(Vec::new()),
            (4, Section::Cells, b"rc") => {
                let index = |name| -> Result<usize, ParseError> {
                    Ok(attr(&element, name)?
                        .and_then(|value| value.trim().parse().ok())
                        .unwrap_or(usize::MAX))
                };
                if let Some(records) = cells.last_mut() {
                    records.push((index(b"t")?, index(b"v")?));
                }
            }
            (_, Section::DynamicArrays, b"dynamicArrayProperties") => {
                if let Some(entry) = dynamic.last_mut() {
                    *entry = attr(&element, b"fDynamic")?
                        .as_deref()
                        .is_some_and(is_truthy);
                }
            }
            _ => {}
        }
    }
    let marks = |&(kind, value): &(usize, usize)| {
        kind.checked_sub(1).and_then(|kind| types.get(kind)) == Some(&true)
            && dynamic.get(value) == Some(&true)
    };
    Ok(cells
        .iter()
        .enumerate()
        .filter(|(_, records)| !records.is_empty() && records.iter().all(marks))
        .map(|(index, _)| index + 1)
        .collect())
}

#[cfg(test)]
mod tests {
    use super::*;

    /// One dynamic array in five elements, and `more` cell entries that name nothing.
    fn part(more: usize) -> String {
        format!(
            r#"<metadata><metadataTypes><metadataType name="XLDAPR"/></metadataTypes><futureMetadata name="XLDAPR"><bk><dynamicArrayProperties fDynamic="1"/></bk></futureMetadata><cellMetadata><bk><rc t="1" v="0"/></bk>{}</cellMetadata></metadata>"#,
            "<bk/>".repeat(more)
        )
    }

    #[test]
    fn a_part_with_too_many_entries_marks_nothing() {
        let largest = part(MAX_ELEMENTS - 5);
        assert_eq!(dynamic_entries(largest.as_bytes()), HashSet::from([1]));
        let larger = part(MAX_ELEMENTS - 4);
        assert!(dynamic_entries(larger.as_bytes()).is_empty());
    }

    #[test]
    fn a_part_that_is_cut_off_marks_nothing() {
        let whole = part(0);
        assert_eq!(dynamic_entries(whole.as_bytes()), HashSet::from([1]));
        let cut = whole.strip_suffix("</metadata>").unwrap();
        assert!(dynamic_entries(cut.as_bytes()).is_empty());
    }
}
