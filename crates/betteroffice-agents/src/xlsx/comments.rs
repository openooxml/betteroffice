use std::collections::{HashMap, HashSet};
use std::sync::{Mutex, MutexGuard, PoisonError};

use betteroffice_xlsx::{CellRef, ReadRequest, SheetId, Workbook};
use docx_parse::xml::XmlElement;
use serde::Serialize;

use super::attribution::{
    Note, Package, Place, Places, Says, commented, identifier, inside, unreadable,
};
use super::proposals::target;
use super::{Anchor, XlsxAgentWorkbook};
use crate::comments::{Written, list, quote, threads, unknown};
use crate::{
    CommentBy, CommentList, CommentOptions, CommentReply, CommentThread, DocumentToolError, Result,
};

/// What a comment is about.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentPlace {
    pub anchor: Anchor,
    /// What the cell shows.
    pub quote: String,
    pub quote_truncated: bool,
    /// A plain note, which has no date and no replies and is never resolved.
    pub note: bool,
}

/// The cell a comment is on, and whether it is a note.
type Cell = (SheetId, CellRef, bool);

/// The comments of one state of the workbook.
pub(super) struct Held {
    version: String,
    threads: Vec<CommentThread<Cell>>,
}

impl Package {
    /// Adds the parts of `bytes` that `wanted` names.
    fn take(&mut self, bytes: &[u8], wanted: impl Fn(&str) -> bool) -> Result<()> {
        let parts = ooxml_opc::unzip_parts_where(bytes, u64::MAX, wanted);
        self.parts.extend(parts.map_err(DocumentToolError::engine)?);
        Ok(())
    }

    /// The first part that `part` has a relation of `kind` to.
    fn related(&self, part: &str, kind: &str) -> Result<Option<String>> {
        let relations = self.relations(part)?;
        let found = (relations.values()).find(|one| one.relationship_type.ends_with(kind));
        Ok(found.and_then(|one| inside(part, one)))
    }
}

fn attribute(element: &XmlElement, name: &str) -> Option<String> {
    element.attribute(None, name).map(str::to_owned)
}

fn of_threads(
    root: &XmlElement,
    people: &HashMap<String, String>,
    sheet: SheetId,
) -> Vec<Written<Cell>> {
    let comments = root.children_by_local_name("threadedComment");
    let written = comments.filter_map(|comment| {
        let cell = CellRef::parse_a1(comment.attribute(None, "ref")?).ok()?;
        let person = comment
            .attribute(None, "personId")
            .and_then(|id| people.get(id));
        let text = comment
            .child_by_local_name("text")
            .map(XmlElement::text_content);
        Some(Written {
            parent: attribute(comment, "parentId"),
            comment: CommentReply {
                id: attribute(comment, "id")?,
                author: person.cloned().unwrap_or_default(),
                date: attribute(comment, "dT"),
                text: text.unwrap_or_default(),
            },
            resolved: matches!(comment.attribute(None, "done"), Some("1" | "true")),
            place: (sheet, cell, false),
        })
    });
    written.collect()
}

fn of_notes(root: &XmlElement, sheet: SheetId) -> Vec<Written<Cell>> {
    let list = |name, of| {
        let list = root.child_by_local_name(name).into_iter();
        list.flat_map(move |list| list.children_by_local_name(of))
    };
    let authors: Vec<_> = list("authors", "author")
        .map(XmlElement::text_content)
        .collect();
    let written = list("commentList", "comment").filter_map(|note| {
        let cell = CellRef::parse_a1(note.attribute(None, "ref")?).ok()?;
        let author = note
            .attribute(None, "authorId")
            .and_then(|at| at.parse::<usize>().ok());
        let runs = note.child_by_local_name("text")?.child_elements();
        let text = runs.filter_map(|run| match run.local_name() {
            "t" => Some(run.text_content()),
            "r" => run.child_by_local_name("t").map(XmlElement::text_content),
            _ => None,
        });
        Some(Written {
            parent: None,
            comment: CommentReply {
                id: format!("note:{}:{}", sheet.0, cell.to_a1()),
                author: author
                    .and_then(|at| authors.get(at).cloned())
                    .unwrap_or_default(),
                date: None,
                text: text.collect(),
            },
            resolved: false,
            place: (sheet, cell, true),
        })
    });
    written.collect()
}

/// The comments of `bytes`, which `book` was saved as, sheet by sheet and row by row.
fn read(book: &Workbook, bytes: &[u8]) -> Result<Vec<CommentThread<Cell>>> {
    let mut package = Package { parts: Vec::new() };
    package.take(bytes, |path| path.ends_with(".rels"))?;
    let main = package.related("", "/officeDocument")?;
    let main = main.ok_or_else(|| unreadable("_rels/.rels"))?;
    package.take(bytes, |path| path == main)?;
    let mut sheets = Vec::new();
    for sheet in &book.model().sheets {
        let part = package.sheet_part(&main, &sheet.name)?;
        let threads = package.related(&part, "/threadedComment")?;
        sheets.push((threads, package.related(&part, "/comments")?));
    }
    let people = package.related(&main, "/person")?;
    let wanted: HashSet<&String> = (sheets.iter())
        .flat_map(|(threads, notes)| [threads, notes])
        .chain([&people])
        .flatten()
        .collect();
    let known: Vec<String> = wanted.into_iter().cloned().collect();
    package.take(bytes, |path| known.iter().any(|one| one == path))?;
    let people = people.map(|path| package.root(&path)).transpose()?;
    let people: HashMap<_, _> = (people.iter())
        .flat_map(|root| root.children_by_local_name("person"))
        .filter_map(|one| Some((attribute(one, "id")?, attribute(one, "displayName")?)))
        .collect();
    let mut all = Vec::new();
    for (index, (commented, noted)) in sheets.into_iter().enumerate() {
        let sheet = SheetId(index as u32);
        let written = match commented {
            Some(path) => of_threads(&package.root(&path)?, &people, sheet),
            None => Vec::new(),
        };
        let mut found = threads(written);
        // Beside each thread stands a note for versions that know notes only.
        let cells: HashSet<_> = found.iter().map(|thread| thread.place.1).collect();
        if let Some(path) = noted {
            let notes = of_notes(&package.root(&path)?, sheet).into_iter();
            found.extend(threads(
                notes
                    .filter(|note| !cells.contains(&note.place.1))
                    .collect(),
            ));
        }
        found.sort_by_key(|thread| (thread.place.1.row, thread.place.1.col));
        all.extend(found);
    }
    Ok(all)
}

pub(super) fn ambiguous<'a>(
    id: &str,
    cells: impl Iterator<Item = (&'a str, CellRef)>,
) -> DocumentToolError {
    let cells: Vec<_> = cells
        .map(|(sheet, cell)| format!("{sheet}!{}", cell.to_a1()))
        .collect();
    let message = format!(
        "The file has the comment ID {id} more than once, on {}. Try the ID of another comment of \
         the thread.",
        cells.join(" and ")
    );
    DocumentToolError::new("AMBIGUOUS_COMMENT", message)
}

impl XlsxAgentWorkbook {
    fn commented(&self) -> Result<MutexGuard<'_, Option<Held>>> {
        let mut held = self.comments.lock().unwrap_or_else(PoisonError::into_inner);
        let version = self.workbook.version().to_string();
        if held.as_ref().is_none_or(|held| held.version != version) {
            let bytes = commented(&self.workbook, &self.notes)?;
            let threads = read(&self.workbook, &bytes)?;
            *held = Some(Held { version, threads });
        }
        Ok(held)
    }

    /// An ID that no other comment has. `file` stands for the workbook as it is written with the
    /// comment in its place and without an ID, and `says` for what is not in there yet, and for
    /// which of the comments without an ID it is: two copies of one file give two comments
    /// different ones. The number is not used again, also after going back to a checkpoint.
    pub(super) fn new_id(&mut self, file: &str, says: &str) -> String {
        self.made += 1;
        identifier(&[self.source.as_str(), file, &self.made.to_string(), says])
    }

    /// The thread that has the comment `id`: the index of its sheet in the opened file, and the ID
    /// of its first comment.
    fn thread_of(&self, id: &str) -> Result<(usize, String)> {
        let unsupported = |message: &str| DocumentToolError::new("UNSUPPORTED", message);
        let held = self.commented()?;
        let threads = held.as_ref().map_or(&[][..], |held| &held.threads);
        let mut found: Vec<_> = (threads.iter())
            .filter(|thread| thread.id == id || thread.replies.iter().any(|one| one.id == id))
            .collect();
        if let [thread] = found[..] {
            // An answer names its thread by the sheet and the first comment.
            let same =
                |one: &&CommentThread<Cell>| one.id == thread.id && one.place.0 == thread.place.0;
            found = threads.iter().filter(same).collect();
        }
        let thread = match found[..] {
            [] => return Err(unknown(id)),
            [thread] => thread,
            _ => {
                let sheets = &self.workbook.model().sheets;
                let cells = found.iter().map(|thread| {
                    let (sheet, cell, _) = thread.place;
                    (sheets[sheet.0 as usize].name.as_str(), cell)
                });
                let first = found[0].id.as_str();
                let twice = match found.iter().all(|one| one.id == first) {
                    true => first,
                    false => id,
                };
                return Err(ambiguous(twice, cells));
            }
        };
        let (sheet, _, note) = thread.place;
        if note {
            return Err(unsupported(
                "This is a plain note, which takes no reply and is never resolved.",
            ));
        }
        if self.notes.iter().any(|note| note.id == thread.id) {
            return Err(unsupported(
                "This thread is not in the opened file yet. Export the workbook and open it again \
                 to answer.",
            ));
        }
        let origin = Places::of(&self.workbook)?.origin(sheet);
        Ok((origin.ok_or_else(|| unknown(id))?, thread.id.clone()))
    }

    /// Takes an answer if the file that holds it can be written and gives it back when it is read.
    fn answer(&mut self, id: &str, says: Says, text: &str, by: &CommentBy) -> Result<String> {
        if self.workbook.is_collaborative() {
            return Err(DocumentToolError::new(
                "SHARED_FILE",
                "Comments are not available while other people edit the file: only this copy \
                 would get them.",
            ));
        }
        let (origin, first) = self.thread_of(id)?;
        let done = match says {
            Says::Resolved(done) => Some(done),
            _ => None,
        };
        let note = Note {
            id: String::new(),
            place: Place::Thread(origin, first.clone()),
            says,
            structure: Places::of(&self.workbook)?.structure,
            author: by.author.clone(),
            date: by.date()?,
            text: text.to_owned(),
        };
        let mut notes = [&self.notes[..], &[note]].concat();
        let mut file = commented(&self.workbook, &notes)?;
        let mut id = String::new();
        if let (None, Some(note)) = (done, notes.last_mut()) {
            id = self.new_id(&identifier(&[&file]), "");
            note.id.clone_from(&id);
            file = commented(&self.workbook, &notes)?;
        }
        let threads = read(&self.workbook, &file)?;
        let there = threads.iter().any(|thread| {
            thread.id == first
                && match done {
                    Some(done) => thread.resolved == done,
                    None => thread.replies.iter().any(|reply| reply.id == id),
                }
        });
        if !there {
            return Err(DocumentToolError::new(
                "UNSUPPORTED",
                "The file does not hold the first comment of this thread, so nothing can be added \
                 to it.",
            ));
        }
        let version = self.workbook.version().to_string();
        self.notes = notes;
        self.comments = Mutex::new(Some(Held { version, threads }));
        Ok(id)
    }

    /// Replies in the thread of the comment `id`, in the files [`Self::export`] writes, and gives
    /// the ID of the reply. It goes where its thread goes. A thread that
    /// [`Self::accept_attributed`] starts takes answers once the exported file is opened.
    pub fn reply_to_comment(&mut self, id: &str, text: &str, by: &CommentBy) -> Result<String> {
        by.check(text)?;
        self.answer(id, Says::Reply, text, by)
    }

    /// Resolves the thread of the comment `id` or opens it again, as [`Self::reply_to_comment`]
    /// replies. Excel does not say who did it.
    pub fn resolve_comment(&mut self, id: &str, resolved: bool, by: &CommentBy) -> Result<()> {
        by.check("resolved")?;
        self.answer(id, Says::Resolved(resolved), "", by)?;
        Ok(())
    }

    /// The comments and notes of the workbook as [`Self::export`] writes them, sheet by sheet and
    /// row by row.
    pub fn comments(&self, options: &CommentOptions) -> Result<CommentList<CommentPlace>> {
        let held = self.commented()?;
        let all = held
            .as_ref()
            .map_or(Vec::new(), |held| held.threads.clone());
        let (found, end) = options.page(all)?;
        let asked = &found[options.offset..end];
        let keys = self.workbook.sheet_ids();
        let cells = self.workbook.read_cells(&ReadRequest {
            ranges: (asked.iter())
                .map(|one| target(&keys, one.place.0, one.place.1))
                .collect(),
            include: Vec::new(),
        })??;
        let catalog = self.catalog();
        let placed = asked.iter().zip(&cells.ranges).map(|(thread, read)| {
            let (sheet, cell, note) = thread.place;
            let shown = read.cells.iter().flatten().next();
            let (quote, quote_truncated) = quote(shown.map_or("", |cell| &cell.display_text))?;
            Ok(thread.placed(CommentPlace {
                anchor: Anchor {
                    sheet: catalog.id(sheet)?,
                    range: cell.to_a1(),
                },
                quote,
                quote_truncated,
                note,
            }))
        });
        list(
            self.workbook.version().to_string(),
            options.offset,
            found.len(),
            placed,
        )
    }
}
