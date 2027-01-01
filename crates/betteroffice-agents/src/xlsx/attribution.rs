use std::collections::{BTreeMap, HashMap};

use betteroffice_xlsx::{CellRead, CellRef, CellValue, ReadRequest, SheetId, Workbook};
use docx_parse::relationships::{
    RelationshipMap, RelationshipTarget, office_document_path, parse_relationships,
    resolve_relationship_target,
};
use docx_parse::serializer::s13::element_span;
use docx_parse::xml::{ParseBudget, ParseLimits, XmlElement, parse_xml};
use serde_json::json;
use xlsx_parse::SheetAxes;

use super::XlsxAgentWorkbook;
use super::comments::ambiguous;
use super::proposals::target;
use crate::attribution::{changed, cut};
use crate::proposals::AcceptResult;
use crate::{DocumentToolError, Result};

/// What the saved file says about a cell.
#[derive(Clone)]
pub(super) struct Note {
    /// Of the comment, for good: it never names another one.
    pub id: String,
    pub place: Place,
    pub says: Says,
    /// The number of the structure when it was made.
    pub structure: i64,
    pub author: String,
    pub date: String,
    pub text: String,
}

#[derive(Clone)]
pub(super) enum Says {
    /// What an accepted proposal did to a cell, for as long as the cell holds this.
    Change(Content),
    Reply,
    /// Whether the thread is resolved.
    Resolved(bool),
}

#[derive(Clone)]
pub(super) enum Place {
    /// In the opened file, by the index of its sheet there.
    Opened(usize, CellRef),
    /// In a row, column or sheet made since, for as long as the structure stays the same.
    Made(SheetId, CellRef),
    /// In a thread of the opened file, wherever that is, by the index of its sheet there and the
    /// ID of its first comment.
    Thread(usize, String),
}

/// Where the cells of the opened file are now.
pub(super) struct Places<'a> {
    origins: &'a [Option<usize>],
    axes: &'a [Option<SheetAxes>],
    pub structure: i64,
}

impl<'a> Places<'a> {
    pub(super) fn of(book: &'a Workbook) -> Result<Self> {
        let (origins, axes, structure) = book.opened_places()?;
        Ok(Self {
            origins,
            axes,
            structure,
        })
    }

    fn opened(&self, sheet: SheetId, cell: CellRef) -> Option<Place> {
        let index = sheet.0 as usize;
        let origin = (*self.origins.get(index)?)?;
        let axes = self.axes.get(index)?.as_ref()?;
        let row = axes.rows.source(cell.row)?;
        let cell = CellRef::new(row, axes.cols.source(cell.col)?);
        Some(Place::Opened(origin, cell))
    }

    /// The index in the opened file of the sheet that is `sheet` now.
    pub(super) fn origin(&self, sheet: SheetId) -> Option<usize> {
        *self.origins.get(sheet.0 as usize)?
    }

    fn sheet(&self, origin: usize) -> Option<SheetId> {
        let index = self.origins.iter().position(|one| *one == Some(origin))?;
        Some(SheetId(index as u32))
    }

    fn now(&self, note: &Note) -> Option<(SheetId, CellRef)> {
        let (origin, cell) = match note.place {
            Place::Opened(origin, cell) => (origin, cell),
            Place::Made(sheet, cell) => {
                return (note.structure == self.structure).then_some((sheet, cell));
            }
            Place::Thread(..) => return None,
        };
        let sheet = self.sheet(origin)?;
        let axes = self.axes.get(sheet.0 as usize)?.as_ref()?;
        let row = axes.rows.current(cell.row)?;
        let cell = CellRef::new(row, axes.cols.current(cell.col)?);
        Some((sheet, cell))
    }

    /// Whether a cell with `content` still holds what `note` tells of. A new structure rewrites
    /// formulas, and then nothing tells the one of the proposal from another.
    fn stands(&self, note: &Note, content: &Content) -> bool {
        let Says::Change(holds) = &note.says else {
            return true;
        };
        content == holds && (content.0.is_none() || note.structure == self.structure)
    }
}

/// The formula of a cell, or its value where it has none.
type Content = (Option<String>, CellValue);

fn content(book: &Workbook, sheet: SheetId, cell: CellRef) -> Content {
    let held = book.sheet(sheet).ok().and_then(|sheet| sheet.cell(cell));
    held.map_or_else(Default::default, |held| match &held.formula {
        Some(formula) => (Some(formula.clone()), CellValue::Empty),
        None => (None, held.value.clone()),
    })
}

impl XlsxAgentWorkbook {
    /// Accepts a proposal and leaves a comment of its author on every cell it changed, in the
    /// files [`Self::export`] writes. A comment stands as long as its cell holds what the proposal
    /// typed there, moves with it, and joins the thread it has already. On a formula, and in a row,
    /// column or sheet made since the workbook was opened, it stands until rows, columns, sheets,
    /// merged cells, links, filters or names change.
    /// A cell with a plain note is refused, because Excel keeps either a note or comments. `date`
    /// has an offset, such as `2024-01-31T09:30:00Z`, and is written in UTC.
    pub fn accept_attributed(&mut self, id: &str, date: &str) -> Result<AcceptResult> {
        let date = docx_edit::compare::normalize_date(date)
            .map_err(|message| DocumentToolError::new("INVALID_ARGUMENT", message))?;
        if self.workbook.is_collaborative() {
            return Err(DocumentToolError::new(
                "SHARED_FILE",
                "Comments are not available while other people edit the file: only this copy \
                 would get them.",
            ));
        }
        let proposal = self.review(id)?.fresh()?;
        let keys = self.workbook.sheet_ids();
        let known = Places::of(&self.workbook)?;
        let (mut notes, mut places) = (Vec::new(), Vec::new());
        for change in &proposal.changes {
            let (sheet, _) = self.catalog().resolve(&change.sheet)?;
            let cell = CellRef::parse_a1(&change.a1).map_err(DocumentToolError::engine)?;
            places.push((sheet, cell));
            notes.push(Note {
                id: String::new(),
                place: known
                    .opened(sheet, cell)
                    .unwrap_or(Place::Made(sheet, cell)),
                says: Says::Change(content(&self.workbook, sheet, cell)),
                structure: known.structure,
                author: proposal.author.clone(),
                date: date.clone(),
                text: String::new(),
            });
        }
        // A file that cannot take the comments is refused before anything changes.
        let file = identifier(&[&commented(&self.workbook, &notes)?]);
        let mut result = self.accept(id)?;
        let ranges = places
            .iter()
            .map(|&(sheet, cell)| target(&keys, sheet, cell));
        let read = self.workbook.read_cells(&ReadRequest {
            ranges: ranges.collect(),
            include: Vec::new(),
        })??;
        let after = read.ranges.iter().flat_map(|range| &range.cells).flatten();
        let mut fixed = Vec::new();
        let told_of = places.into_iter().zip(&proposal.changes).zip(after);
        for (mut note, (((sheet, cell), change), after)) in notes.into_iter().zip(told_of) {
            let holds = content(&self.workbook, sheet, cell);
            if !matches!(&note.says, Says::Change(before) if *before == holds) {
                if holds.0.is_some() || matches!(note.place, Place::Made(..)) {
                    fixed.push(change.reference.as_str());
                }
                note.text = told(&change.before, after);
                let says = format!("{} {} {holds:?} {}", sheet.0, cell.to_a1(), note.text);
                note.id = self.new_id(&file, &says);
                note.says = Says::Change(holds);
                self.notes.push(note);
            }
        }
        if !fixed.is_empty() {
            result.hint = Some(format!(
                "The comments on {} stand until rows, columns, sheets, merged cells, links, filters or \
                 names change.",
                fixed.join(", ")
            ));
        }
        self.comments = Default::default();
        Ok(result)
    }
}

/// The notes of a sheet, each with its number among all.
#[derive(Default)]
struct Noted<'a> {
    /// By row and column.
    changes: BTreeMap<(u32, u32), (usize, CellRef, &'a Note)>,
    /// Each with the ID of its thread.
    answers: Vec<(usize, &'a str, &'a Note)>,
}

/// Saves `book` with those of `notes` that still stand, and of the changes of a cell with the last.
pub(super) fn commented(book: &Workbook, notes: &[Note]) -> Result<Vec<u8>> {
    let bytes = book.save()?;
    if notes.is_empty() {
        return Ok(bytes);
    }
    let places = Places::of(book)?;
    let mut sheets: BTreeMap<u32, Noted<'_>> = BTreeMap::new();
    for (number, note) in notes.iter().enumerate() {
        if let Place::Thread(origin, thread) = &note.place {
            if let Some(sheet) = places.sheet(*origin) {
                let held = sheets.entry(sheet.0).or_default();
                held.answers.push((number, thread, note));
            }
        } else if let Some((sheet, cell)) = places.now(note)
            && places.stands(note, &content(book, sheet, cell))
        {
            let held = sheets.entry(sheet.0).or_default();
            let at = (cell.row, cell.col);
            held.changes.insert(at, (number, cell, note));
        }
    }
    if sheets.is_empty() {
        return Ok(bytes);
    }
    let parts = ooxml_opc::unzip_parts(&bytes).map_err(DocumentToolError::engine)?;
    let mut package = Package { parts };
    let main = office_document_path(
        &package.parts,
        &mut ParseBudget::new(&ParseLimits::default()),
    )
    .map_err(DocumentToolError::engine)?;
    for (sheet, notes) in sheets {
        let name = &book.model().sheets[sheet as usize].name;
        package.comment(&main, (sheet, name), &notes)?;
    }
    ooxml_opc::rezip_parts_preserving(&package.parts, &bytes).map_err(DocumentToolError::engine)
}

fn told(before: &CellRead, after: &CellRead) -> String {
    let empty = |read: &CellRead| read.formula.is_none() && read.value == CellValue::Empty;
    let formula = |read: &CellRead| read.formula.as_ref().map(|formula| format!("={formula}"));
    let shown = |read: &CellRead| formula(read).unwrap_or_else(|| read.display_text.clone());
    let said = |old: &str, new: &str| match (empty(before), empty(after)) {
        (true, false) => format!("Added \"{}\"", cut(new, 0)),
        (false, true) => format!("Removed \"{}\"", cut(old, 0)),
        _ => changed(old, new),
    };
    let (old, new) = (shown(before), shown(after));
    let hidden = |read: &CellRead, shown: &str| shown.is_empty() && !empty(read);
    if old != new && !hidden(before, &old) && !hidden(after, &new) {
        return said(&old, &new);
    }
    // A number format can show two values alike, or nothing.
    let stored = |read: &CellRead| {
        formula(read).unwrap_or_else(|| match &read.value {
            CellValue::Empty => String::new(),
            CellValue::Number { value } => value.to_string(),
            CellValue::Text { value } => value.clone(),
            CellValue::Bool { value } => value.to_string().to_uppercase(),
            CellValue::Error { value } => value.as_str().to_owned(),
        })
    };
    said(&stored(before), &stored(after))
}

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const DOC: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const THREADS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
const THREADED: &str = "http://schemas.microsoft.com/office/2017/10/relationships";
const REVISION: &str = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
const VML: [(&str, &str); 3] = [
    ("v", "urn:schemas-microsoft-com:vml"),
    ("o", "urn:schemas-microsoft-com:office:office"),
    ("x", "urn:schemas-microsoft-com:office:excel"),
];
const DECLARATION: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
/// What stands behind `legacyDrawing` in a worksheet.
const BEHIND: [&str; 9] = [
    "legacyDrawingHF",
    "drawingHF",
    "picture",
    "oleObjects",
    "controls",
    "webPublishItems",
    "tableParts",
    "extLst",
    "AlternateContent",
];
/// What Excel writes for versions that know notes only.
const OLDER: &str = "[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\nComment:\n    ";

pub(super) struct Package {
    pub(super) parts: Vec<(String, Vec<u8>)>,
}

impl Package {
    fn text(&self, path: &str) -> Result<Option<&str>> {
        let part = self.parts.iter().find(|(name, _)| name == path);
        part.map(|(_, bytes)| std::str::from_utf8(bytes).map_err(|_| unreadable(path)))
            .transpose()
    }

    fn set(&mut self, path: &str, xml: String) {
        match self.parts.iter_mut().find(|(name, _)| name == path) {
            Some((_, bytes)) => *bytes = xml.into_bytes(),
            None => self.parts.push((path.to_owned(), xml.into_bytes())),
        }
    }

    /// Adds `add` at the end of the last `list` element of the part at `path`. `add` gets the
    /// prefix that the element has.
    fn append(&mut self, path: &str, list: &str, add: impl FnOnce(&str) -> String) -> Result<()> {
        let xml = self.text(path)?.ok_or_else(|| unreadable(path))?;
        let whole = appended(xml, list, add).ok_or_else(|| unreadable(path))?;
        self.set(path, whole);
        Ok(())
    }

    fn free(&self, stem: &str, end: &str) -> String {
        let taken = |path: &String| self.parts.iter().any(|(name, _)| name == path);
        let mut paths = (1..).map(|number| format!("{stem}{number}{end}"));
        paths.find(|path| !taken(path)).unwrap_or_default()
    }

    pub(super) fn relations(&self, part: &str) -> Result<RelationshipMap> {
        let path = xlsx_parse::relationship_part_of(part);
        let xml = self.text(&path)?.unwrap_or_default();
        parse_relationships(
            xml.as_bytes(),
            &path,
            &mut ParseBudget::new(&ParseLimits::default()),
        )
        .map_err(DocumentToolError::engine)
    }

    fn relate(&mut self, part: &str, kind: &str, target: &str) -> Result<String> {
        let known = self.relations(part)?;
        let mut ids = (1..).map(|number| format!("rId{number}"));
        let id = ids.find(|id| !known.contains_key(id)).unwrap_or_default();
        let path = xlsx_parse::relationship_part_of(part);
        if self.text(&path)?.is_none_or(|xml| xml.trim().is_empty()) {
            let root = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#;
            self.set(&path, format!("{DECLARATION}{root}"));
        }
        self.append(&path, "Relationships", |prefix| {
            format!(r#"<{prefix}Relationship Id="{id}" Type="{kind}" Target="/{target}"/>"#)
        })?;
        Ok(id)
    }

    fn declare(&mut self, path: &str, kind: &str) -> Result<()> {
        self.append("[Content_Types].xml", "Types", |prefix| {
            format!(r#"<{prefix}Override PartName="/{path}" ContentType="{kind}"/>"#)
        })
    }

    fn comment(&mut self, main: &str, sheet: (u32, &str), notes: &Noted<'_>) -> Result<()> {
        let part = self.sheet_part(main, sheet.1)?;
        let relations = self.relations(&part)?;
        let related = |kind: &str| {
            let found = (relations.values()).find(|one| one.relationship_type.ends_with(kind))?;
            inside(&part, found)
        };
        let (threads, plain) = (related("/threadedComment"), related("/comments"));
        let opened = self.threads(threads.as_deref())?;
        let mut open: HashMap<_, _> = (opened.iter())
            .map(|(cell, id)| (cell.to_a1(), id.clone()))
            .collect();
        let held = self.noted(plain.as_deref())?;
        let blocked: Vec<_> = (notes.changes.values())
            .map(|(_, cell, _)| cell.to_a1())
            .filter(|cell| held.contains(cell) && !open.contains_key(cell))
            .collect();
        if !blocked.is_empty() {
            return Err(DocumentToolError {
                details: Some(json!({ "sheet": sheet.1, "cells": blocked })),
                ..DocumentToolError::new(
                    "NOTE_IN_CELL",
                    format!(
                        "{} already has a note, and Excel keeps either a note or comments. Accept \
                         without comments, or remove the note first.",
                        blocked.join(", ")
                    ),
                )
            });
        }
        let (mut written, mut first, mut resolved) = (Vec::new(), Vec::new(), Vec::new());
        for &(number, at, note) in notes.changes.values() {
            let parent = open.get(&at.to_a1()).cloned();
            if parent.is_none() {
                open.insert(at.to_a1(), note.id.clone());
                first.push((at, note));
            }
            written.push((at, number, note, parent));
        }
        for &(number, thread, note) in &notes.answers {
            // A thread goes with its cell, and its answers with it.
            let roots: Vec<_> = opened.iter().filter(|(_, id)| id == thread).collect();
            let at = match roots[..] {
                [] => continue,
                [(at, _)] => *at,
                _ => {
                    let cells = roots.iter().map(|(at, _)| (sheet.1, *at));
                    return Err(ambiguous(thread, cells));
                }
            };
            match note.says {
                Says::Resolved(done) => resolved.push((thread, done)),
                _ => written.push((at, number, note, Some(thread.to_owned()))),
            }
        }
        written.sort_by_key(|(at, number, ..)| (at.row, at.col, *number));
        let mut threaded = String::new();
        for (at, _, note, parent) in written {
            let person = self.person(main, &note.author)?;
            let under = parent.map_or_else(String::new, |id| format!(r#" parentId="{id}""#));
            threaded += &format!(
                r#"<threadedComment ref="{}" dT="{}" personId="{person}" id="{}"{under}><text>{}</text></threadedComment>"#,
                at.to_a1(),
                note.date.trim_end_matches('Z'),
                note.id,
                escaped(&note.text)
            );
        }
        let threads = match threads {
            _ if threaded.is_empty() => threads,
            Some(path) => {
                let binds = format!(r#"xmlns="{THREADS}""#);
                self.append(&path, "ThreadedComments", |prefix| match prefix {
                    "" => threaded,
                    _ => {
                        threaded.replace("<threadedComment ", &format!("<threadedComment {binds} "))
                    }
                })?;
                Some(path)
            }
            None => {
                let path = self.free("xl/threadedComments/threadedComment", ".xml");
                let xml =
                    format!(r#"<ThreadedComments xmlns="{THREADS}">{threaded}</ThreadedComments>"#);
                self.set(&path, format!("{DECLARATION}{xml}"));
                self.declare(&path, "application/vnd.ms-excel.threadedcomments+xml")?;
                self.relate(&part, &format!("{THREADED}/threadedComment"), &path)?;
                Some(path)
            }
        };
        if let Some(path) = threads {
            for (thread, done) in resolved {
                self.mark(&path, thread, done)?;
            }
        }
        if first.is_empty() {
            return Ok(());
        }
        self.notes(&part, plain, &first)?;
        self.shapes(&part, sheet.0, &first)
    }

    /// Sets the thread that the comment `id` starts to resolved or open.
    fn mark(&mut self, path: &str, id: &str, done: bool) -> Result<()> {
        let root = self.root(path)?;
        let index = root.child_elements().position(|one| {
            one.local_name() == "threadedComment" && one.attribute(None, "id") == Some(id)
        });
        let xml = self.text(path)?.unwrap_or_default();
        let whole = index.and_then(|index| {
            let span = element_span(xml, &[index as u32])?;
            let end = span.start + tag_end(&xml[span.clone()])?;
            let mut tag = without(&xml[span.start..end], "done")?;
            if done {
                let at = tag.trim_end_matches('/').trim_end().len();
                tag.insert_str(at, r#" done="1""#);
            }
            Some([&xml[..span.start], &tag, &xml[end..]].concat())
        });
        let whole = whole.ok_or_else(|| unreadable(path))?;
        self.set(path, whole);
        Ok(())
    }

    pub(super) fn sheet_part(&self, main: &str, name: &str) -> Result<String> {
        let book = self.root(main)?;
        let sheets = book.child_by_local_name("sheets");
        let sheet = sheets
            .into_iter()
            .flat_map(|sheets| sheets.children_by_local_name("sheet"))
            .find(|sheet| sheet.attribute(None, "name") == Some(name));
        let id = sheet.and_then(relation_id);
        let relations = self.relations(main)?;
        let target = id.and_then(|id| inside(main, relations.get(id)?));
        target.ok_or_else(|| unreadable(main))
    }

    pub(super) fn root(&self, path: &str) -> Result<XmlElement> {
        let xml = self.text(path)?.ok_or_else(|| unreadable(path))?;
        let parsed = parse_xml(
            xml.as_bytes(),
            path,
            &mut ParseBudget::new(&ParseLimits::default()),
        )
        .map_err(DocumentToolError::engine)?;
        parsed
            .roots
            .into_iter()
            .next()
            .ok_or_else(|| unreadable(path))
    }

    /// The cells with a thread, each with the id of its first comment.
    fn threads(&self, path: Option<&str>) -> Result<Vec<(CellRef, String)>> {
        let Some(path) = path else {
            return Ok(Vec::new());
        };
        let root = self.root(path)?;
        let comments = root.children_by_local_name("threadedComment");
        Ok(comments
            .filter(|comment| comment.attribute(None, "parentId").is_none())
            .filter_map(|comment| {
                let cell = CellRef::parse_a1(comment.attribute(None, "ref")?).ok()?;
                Some((cell, comment.attribute(None, "id")?.to_owned()))
            })
            .collect())
    }

    /// The cells with a note, those that stand for a thread too.
    fn noted(&self, path: Option<&str>) -> Result<Vec<String>> {
        let Some(path) = path else {
            return Ok(Vec::new());
        };
        let root = self.root(path)?;
        let list = root.child_by_local_name("commentList");
        let comments = list
            .into_iter()
            .flat_map(|list| list.children_by_local_name("comment"));
        Ok(comments
            .filter_map(|comment| comment.attribute(None, "ref").map(str::to_owned))
            .collect())
    }

    /// The id of `author` among the people of the workbook, who is added to them if nobody has
    /// that name. A name alone does not make somebody the owner of an account.
    fn person(&mut self, main: &str, author: &str) -> Result<String> {
        let relations = self.relations(main)?;
        let people = (relations.values()).find(|one| one.relationship_type.ends_with("/person"));
        let path = match people.and_then(|people| inside(main, people)) {
            Some(path) => path,
            None => {
                let path = self.free("xl/persons/person", ".xml");
                self.set(
                    &path,
                    format!(r#"{DECLARATION}<personList xmlns="{THREADS}"/>"#),
                );
                self.declare(&path, "application/vnd.ms-excel.person+xml")?;
                self.relate(main, &format!("{THREADED}/person"), &path)?;
                path
            }
        };
        let root = self.root(&path)?;
        let people = || root.children_by_local_name("person");
        let known = people().find(|person| {
            let named = person.attribute(None, "displayName") == Some(author);
            named && person.attribute(None, "providerId").unwrap_or("None") == "None"
        });
        let known = known.and_then(|person| person.attribute(None, "id").map(str::to_owned));
        if let Some(known) = known {
            return Ok(known);
        }
        let others = (2..).map(|number: u32| identifier(&["person", author, &number.to_string()]));
        let mut free = std::iter::once(identifier(&["person", author])).chain(others);
        let taken =
            |id: &String| people().any(|one| one.attribute(None, "id") == Some(id.as_str()));
        let id = free.find(|id| !taken(id)).unwrap_or_default();
        let name = escaped(author);
        self.append(&path, "personList", |prefix| {
            format!(
                r#"<{prefix}person displayName="{name}" id="{id}" userId="{name}" providerId="None"/>"#
            )
        })?;
        Ok(id)
    }

    /// The notes that stand for the threads in versions without them.
    fn notes(
        &mut self,
        part: &str,
        path: Option<String>,
        first: &[(CellRef, &Note)],
    ) -> Result<()> {
        let path = match path {
            Some(path) => path,
            None => {
                let path = self.free("xl/comments", ".xml");
                let xml = format!(
                    r#"<comments xmlns="{MAIN}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr" xmlns:xr="{REVISION}"><authors/><commentList/></comments>"#
                );
                self.set(&path, format!("{DECLARATION}{xml}"));
                let kind =
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
                self.declare(&path, kind)?;
                self.relate(part, &format!("{DOC}/comments"), &path)?;
                path
            }
        };
        let root = self.root(&path)?;
        let binds = match root.attribute(None, "xmlns:xr") {
            Some(_) => String::new(),
            None => format!(r#" xmlns:xr="{REVISION}""#),
        };
        let authors = root.child_by_local_name("authors");
        let before = authors.map_or(0, |list| list.child_elements().count());
        self.append(&path, "authors", |p| {
            (first.iter())
                .map(|(_, note)| format!("<{p}author>tc={}</{p}author>", note.id))
                .collect()
        })?;
        self.append(&path, "commentList", |p| {
            let comment = |(index, (cell, note)): (usize, &(CellRef, &Note))| {
                format!(
                    r#"<{p}comment ref="{}" authorId="{}" shapeId="0"{binds} xr:uid="{}"><{p}text><{p}t xml:space="preserve">{OLDER}{}</{p}t></{p}text></{p}comment>"#,
                    cell.to_a1(),
                    before + index,
                    note.id,
                    escaped(&note.text)
                )
            };
            first.iter().enumerate().map(comment).collect()
        })
    }

    /// The boxes of the notes, without which Excel does not show them.
    fn shapes(&mut self, part: &str, sheet: u32, first: &[(CellRef, &Note)]) -> Result<()> {
        let xml = self.text(part)?.ok_or_else(|| unreadable(part))?;
        let place = behind_cells(xml).ok_or_else(|| unreadable(part))?;
        let path = match place {
            Boxes::Named(id) => {
                let relations = self.relations(part)?;
                let target = relations.get(&id).and_then(|one| inside(part, one));
                target.ok_or_else(|| unreadable(part))?
            }
            Boxes::Free(at) => {
                let path = self.free("xl/drawings/vmlDrawing", ".vml");
                let id = self.relate(part, &format!("{DOC}/vmlDrawing"), &path)?;
                let xml = self.text(part)?.unwrap_or_default();
                let (_, prefix) = last_tag(xml, "worksheet").ok_or_else(|| unreadable(part))?;
                let drawing = format!(r#"<{prefix}legacyDrawing xmlns:r="{DOC}" r:id="{id}"/>"#);
                let whole = [&xml[..at], &drawing, &xml[at..]].concat();
                self.set(part, whole);
                let block = sheet + 1;
                self.set(&path, format!(
                    r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="{block}"/></o:shapelayout></xml>"#
                ));
                let types = self.text("[Content_Types].xml")?.unwrap_or_default();
                if !types.contains(r#"Extension="vml""#) {
                    self.append("[Content_Types].xml", "Types", |prefix| {
                        format!(r#"<{prefix}Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>"#)
                    })?;
                }
                path
            }
        };
        let xml = self.text(&path)?.ok_or_else(|| unreadable(&path))?;
        let numbers = xml.split("_x0000_s").skip(1).filter_map(|rest| {
            let digits = rest
                .find(|c: char| !c.is_ascii_digit())
                .unwrap_or(rest.len());
            rest[..digits].parse::<u32>().ok()
        });
        let last = numbers.max().unwrap_or((sheet + 1) * 1024);
        // Some writers bind the prefixes on each shape and not on the root.
        let root = xml
            .split_once("<xml")
            .and_then(|(_, rest)| rest.split_once('>'));
        let root = root.map_or("", |(tag, _)| tag);
        let binds: String = VML
            .iter()
            .filter(|(prefix, _)| !root.contains(&format!("xmlns:{prefix}=")))
            .map(|(prefix, name)| format!(r#" xmlns:{prefix}="{name}""#))
            .collect();
        let mut shapes = String::new();
        if !xml.contains(r#"id="_x0000_t202""#) {
            shapes += &format!(
                r#"<v:shapetype{binds} id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>"#
            );
        }
        for (number, (cell, ..)) in (last + 1..).zip(first) {
            let CellRef { row, col, .. } = *cell;
            let (top, offset) = (row.saturating_sub(1), if row == 0 { 2 } else { 10 });
            shapes += &format!(
                r##"<v:shape{binds} id="_x0000_s{number}" type="#_x0000_t202" style="position:absolute;margin-left:60pt;margin-top:1.5pt;width:108pt;height:60pt;z-index:1;visibility:hidden" fillcolor="infoBackground [80]" strokecolor="none [81]" o:insetmode="auto"><v:fill color2="infoBackground [80]"/><v:shadow color="none [81]" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{}, 15, {top}, {offset}, {}, 15, {}, 16</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row><x:Column>{col}</x:Column></x:ClientData></v:shape>"##,
                (col + 1).min(xlsx_model::MAX_COLS - 1),
                (col + 3).min(xlsx_model::MAX_COLS - 1),
                (top + 3).min(xlsx_model::MAX_ROWS - 1),
            );
        }
        self.append(&path, "xml", |_| shapes)
    }
}

pub(super) fn unreadable(part: &str) -> DocumentToolError {
    DocumentToolError::engine(format!("{part} cannot be read or take a comment"))
}

pub(super) fn inside(
    part: &str,
    relation: &docx_parse::relationships::Relationship,
) -> Option<String> {
    match resolve_relationship_target(part, relation) {
        Ok(RelationshipTarget::Internal(path)) => Some(path),
        _ => None,
    }
}

fn relation_id(element: &XmlElement) -> Option<&str> {
    let mut named = element
        .attributes
        .iter()
        .filter(|(name, _)| name.ends_with(":id"));
    named.next().map(|(_, id)| id.as_str())
}

/// Where the name in the last tag of the element `name` in `xml` stands, and its prefix with the
/// colon.
fn last_tag<'a>(xml: &'a str, name: &str) -> Option<(usize, &'a str)> {
    let ends = |at: usize| xml[at + name.len()..].starts_with(['>', '/', ' ', '\t', '\r', '\n']);
    let mut found = xml.rmatch_indices(name).filter(|(at, _)| ends(*at));
    found.find_map(|(at, _)| {
        let (_, prefix) = xml[..at].rsplit_once('<')?;
        let prefix = prefix.strip_prefix('/').unwrap_or(prefix);
        let named = prefix.strip_suffix(':').unwrap_or(prefix);
        let plain = |c: char| c.is_alphanumeric() || matches!(c, '_' | '-' | '.');
        let is_tag = prefix.is_empty() || prefix != named && named.chars().all(plain);
        is_tag.then_some((at, prefix))
    })
}

fn appended(xml: &str, list: &str, add: impl FnOnce(&str) -> String) -> Option<String> {
    let (_, prefix) = last_tag(xml, list)?;
    let (name, add) = (format!("{prefix}{list}"), add(prefix));
    if let Some(at) = xml.rfind(&format!("</{name}")) {
        return Some([&xml[..at], &add, &xml[at..]].concat());
    }
    let at = xml.rfind(&format!("<{name}"))?;
    let end = at + xml[at..].find("/>")?;
    Some([&xml[..end], ">", &add, "</", &name, ">", &xml[end + 2..]].concat())
}

enum Boxes {
    Named(String),
    Free(usize),
}

/// Where a worksheet names the drawing of its notes, or where that name goes.
fn behind_cells(xml: &str) -> Option<Boxes> {
    let (at, _) = last_tag(xml, "sheetData")?;
    let start = at + xml[at..].find('>')? + 1;
    let tail = format!("<r>{}", &xml[start..]);
    let mut place = start;
    for index in 0.. {
        let Some(span) = element_span(&tail, &[index]) else {
            break;
        };
        let element = &tail[span.clone()];
        let tag = &element[1..element.find('>')?];
        let name = tag.split([' ', '\t', '\r', '\n', '/']).next()?;
        let name = name.rsplit(':').next()?;
        if name == "legacyDrawing" {
            let (_, id) = tag.split_once(":id=")?;
            let quote = id.chars().next()?;
            return Some(Boxes::Named(id[1..].split(quote).next()?.to_owned()));
        }
        if !BEHIND.contains(&name) {
            place = start + span.end - "<r>".len();
        }
    }
    Some(Boxes::Free(place))
}

fn escaped(text: &str) -> String {
    let mut whole = String::with_capacity(text.len());
    for c in text.chars() {
        match c {
            '&' => whole.push_str("&amp;"),
            '<' => whole.push_str("&lt;"),
            '>' => whole.push_str("&gt;"),
            '"' => whole.push_str("&quot;"),
            '\n' | '\t' => whole.push(c),
            c if c.is_control() || matches!(c, '\u{fffe}' | '\u{ffff}') => whole.push(' '),
            c => whole.push(c),
        }
    }
    whole
}

/// Where the first tag of `element` ends, before its `>`.
fn tag_end(element: &str) -> Option<usize> {
    let mut quote = None;
    let end = element.char_indices().find(|(_, c)| {
        match quote {
            Some(open) if open == *c => quote = None,
            None if matches!(c, '"' | '\'') => quote = Some(*c),
            None if *c == '>' => return true,
            _ => {}
        }
        false
    });
    end.map(|(at, _)| at)
}

/// `tag` without its attribute `name`, and whole if it has none.
fn without(tag: &str, name: &str) -> Option<String> {
    let blank = |c: char| c.is_ascii_whitespace();
    let mut at = tag.find(blank).unwrap_or(tag.len());
    loop {
        let rest = tag[at..].trim_start_matches(blank);
        if rest.is_empty() || rest == "/" {
            return Some(tag.to_owned());
        }
        let (key, value) = rest.split_once('=')?;
        let value = value.trim_start_matches(blank);
        let quote = value.chars().next().filter(|c| matches!(c, '"' | '\''))?;
        let end = tag.len() - value.len() + value[1..].find(quote)? + 2;
        if key.trim_end_matches(blank) == name {
            return Some([&tag[..at], &tag[end..]].concat());
        }
        at = end;
    }
}

/// A GUID that says nothing but which `parts` it was made from, so equal files stay equal.
pub(super) fn identifier<T: AsRef<[u8]> + ?Sized>(parts: &[&T]) -> String {
    let mut hash = 0x6c62_272e_07bb_0142_62b8_2175_6295_c58d_u128;
    for byte in (parts.iter()).flat_map(|part| part.as_ref().iter().copied().chain([0xff])) {
        hash = (hash ^ u128::from(byte)).wrapping_mul((1 << 88) + 0x13b);
    }
    let text = format!("{hash:032X}");
    let [a, b, c, d, e] = [0..8, 8..12, 12..16, 16..20, 20..32].map(|at| &text[at]);
    format!("{{{a}-{b}-{c}-{d}-{e}}}")
}
