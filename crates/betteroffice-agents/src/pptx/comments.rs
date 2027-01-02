use std::collections::{BTreeSet, HashMap};

use betteroffice_pptx::{CommentFlavor, EditCtx, ShapeSnapshot, ShapeTarget, SlideSnapshot};
use docx_parse::xml::{ParseBudget, ParseLimits, XmlElement, parse_xml};
use pptx_parse::{PptxPackage, relationship_types};
use serde::{Deserialize, Serialize};

use super::reading::shapes;
use super::{Anchor, Position, PptxAgentPresentation};
use crate::comments::{Written, list, quote, threads, unknown};
use crate::{
    CommentBy, CommentList, CommentOptions, CommentReply, CommentThread, DocumentToolError, Result,
};

/// What a comment is about.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentPlace {
    /// One-based.
    pub slide: usize,
    pub slide_id: String,
    /// The shape the comment is on. Absent for a comment on the whole slide, which is all that
    /// decks with legacy comments have, when the shape is gone, in a session that was restored
    /// without its file, on a copied slide whose original was deleted before
    /// [`attach_pptx`](crate::attach_pptx) took the deck, and when the part of the file that names
    /// the shape is damaged.
    pub anchor: Option<Anchor>,
    /// The text of that shape, a line for each paragraph.
    pub quote: String,
    pub quote_truncated: bool,
}

/// The shapes the comments of the file name, by slide part and comment.
#[derive(Default)]
pub(super) struct Marks(HashMap<(String, String), Option<u32>>);

impl Marks {
    /// A part that cannot be read costs the shapes of its comments and nothing else: the deck is
    /// open, and its comments are known without them.
    pub(super) fn read(package: &PptxPackage, bytes: &[u8]) -> Self {
        let parts = parts(package);
        if parts.is_empty() {
            return Self::default();
        }
        let of_comments = |path: &str| parts.iter().any(|(_, part)| path == *part);
        let held = ooxml_opc::unzip_parts_where(bytes, u64::MAX, of_comments);
        let held: HashMap<_, _> = held.unwrap_or_default().into_iter().collect();
        let of_file = package.comments.iter();
        let mut marks: HashMap<_, _> = of_file
            .map(|comment| ((comment.slide_part_path.clone(), comment.id.clone()), None))
            .collect();
        for (slide, path) in parts {
            let limits = ParseLimits::default();
            let parsed = held
                .get(path)
                .map(|xml| parse_xml(xml, path, &mut ParseBudget::new(&limits)));
            let Some(Ok(parsed)) = parsed else { continue };
            let comments = parsed
                .root()
                .into_iter()
                .flat_map(|root| root.children_by_local_name("cm"));
            for comment in comments {
                if let Some(id) = comment.attribute(None, "id") {
                    marks.insert((slide.to_owned(), id.to_owned()), shape(comment));
                }
            }
        }
        Self(marks)
    }

    fn knows(&self, package: &PptxPackage) -> bool {
        let slides: BTreeSet<_> = parts(package).into_iter().map(|(slide, _)| slide).collect();
        let of_file = package
            .comments
            .iter()
            .filter(|comment| comment.parent_id.is_none());
        of_file
            .filter(|comment| slides.contains(comment.slide_part_path.as_str()))
            .all(|comment| {
                let key = (comment.slide_part_path.clone(), comment.id.clone());
                self.0.contains_key(&key)
            })
    }

    /// The ID in the file of the shape that a comment of this session is on.
    fn shape(&self, package: &PptxPackage, id: &str) -> Option<u32> {
        let (index, source) = id.strip_prefix("comment:")?.split_once(':')?;
        let comment = package.comments.get(index.parse::<usize>().ok()?)?;
        let key = (comment.slide_part_path.clone(), comment.id.clone());
        (comment.id == source).then(|| self.0.get(&key).copied().flatten())?
    }
}

/// The slides with modern comments, each with the part that holds them.
fn parts(package: &PptxPackage) -> Vec<(&str, &str)> {
    let slides = package.slides.iter().filter_map(|slide| {
        let relationships = package.relationships.get(&slide.part_path)?;
        let comments = relationships
            .iter()
            .find(|relationship| relationship.is_type(relationship_types::MODERN_COMMENTS))?;
        Some((
            slide.part_path.as_str(),
            comments.resolved_target.as_deref()?,
        ))
    });
    slides.collect()
}

/// The shape that a comment names: a group, or the one in it, comes last.
fn shape(comment: &XmlElement) -> Option<u32> {
    let marks = ["deMkLst", "txMkLst"]
        .iter()
        .find_map(|name| comment.child_by_local_name(name))?;
    let ids = marks
        .child_elements()
        .filter(|mark| mark.local_name() != "sldMk");
    let ids = ids.filter_map(|mark| mark.attribute(None, "id")?.parse().ok());
    ids.last()
}

fn text(shape: &ShapeSnapshot) -> String {
    let stories = all(shape).flat_map(|shape| &shape.text_stories);
    let lines = stories
        .flat_map(|story| &story.paragraphs)
        .map(|paragraph| {
            let runs = paragraph
                .runs
                .iter()
                .map(|run| run.text.replace('\n', "\x0b"));
            runs.collect::<String>()
        });
    lines.collect::<Vec<_>>().join("\n")
}

fn all(shape: &ShapeSnapshot) -> Box<dyn Iterator<Item = &ShapeSnapshot> + '_> {
    Box::new(std::iter::once(shape).chain(shape.children.iter().flat_map(all)))
}

const EMU_PER_POINT: f64 = 12_700.0;

/// A comment on a slide.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct NewComment {
    /// The ID of its slide.
    pub slide: String,
    pub author: String,
    /// Made from the name when absent. Those of an account with that name are not taken.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub initials: Option<String>,
    pub text: String,
    /// With an offset, such as `2024-01-31T09:30:00Z`. Written in UTC.
    pub date: String,
    /// The top left corner of the slide when absent.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub position: Option<Position>,
}

impl PptxAgentPresentation {
    /// The comments of the deck with their replies, slide by slide, the oldest first.
    pub fn comments(&self, options: &CommentOptions) -> Result<CommentList<CommentPlace>> {
        let deck = &self.presentation;
        let ids = deck.slide_ids()?;
        let numbers: HashMap<&str, usize> = (ids.iter().enumerate())
            .map(|(index, id)| (id.as_str(), index))
            .collect();
        let written = deck.comments()?.into_iter().map(|comment| Written {
            parent: comment.parent_id,
            comment: CommentReply {
                id: comment.id,
                author: comment.author,
                date: comment.created,
                text: comment.text,
            },
            resolved: comment.resolved,
            place: comment.slide_id,
        });
        let mut found = threads(written.collect());
        found.sort_by_key(|thread| numbers.get(thread.place.as_str()).copied());
        let (found, end) = options.page(found)?;
        let asked = &found[options.offset..end];
        let wanted: BTreeSet<&String> = asked.iter().map(|thread| &thread.place).collect();
        let wanted: Vec<String> = wanted.into_iter().cloned().collect();
        let read = self.selected(&wanted)?;
        let slides: HashMap<&str, &SlideSnapshot> = (read.slides.iter())
            .map(|slide| (slide.id.as_str(), slide))
            .collect();
        let named = self.named(asked)?;
        let placed = asked.iter().zip(named).map(|(thread, named)| {
            let slide_id = &thread.place;
            let slide = slides.get(slide_id.as_str());
            let mut same = slide
                .into_iter()
                .flat_map(|slide| shapes(slide))
                .filter(|shape| named.is_some_and(|id| shape.source_id == id));
            let shape = same.next().filter(|_| same.next().is_none());
            let (quote, quote_truncated) = quote(&shape.map(text).unwrap_or_default())?;
            Ok(thread.placed(CommentPlace {
                slide: numbers.get(slide_id.as_str()).map_or(0, |index| index + 1),
                slide_id: slide_id.clone(),
                anchor: shape.map(|shape| {
                    Anchor::Shape(ShapeTarget {
                        slide_id: slide_id.clone(),
                        shape_id: shape.id.clone(),
                    })
                }),
                quote,
                quote_truncated,
            }))
        });
        list(
            read.version.to_string(),
            options.offset,
            found.len(),
            placed,
        )
    }

    /// The first comment of the thread that has the comment `id`.
    fn thread_of(&self, id: &str) -> Result<String> {
        let comments = self.presentation.comments()?;
        let found = comments.iter().find(|comment| comment.id == id);
        let parent = found.ok_or_else(|| unknown(id))?.parent_id.as_deref();
        let live = parent.filter(|id| comments.iter().any(|comment| comment.id == *id));
        Ok(live.unwrap_or(id).to_owned())
    }

    /// Starts a thread on a slide, and gives the ID of its comment. IDs and author entries are
    /// those of [`Self::reply_comment`].
    pub fn add_comment(&mut self, request: &NewComment) -> Result<String> {
        let by = CommentBy {
            author: request.author.clone(),
            date: request.date.clone(),
        };
        by.check(&request.text)?;
        let deck = &self.presentation;
        if !deck.slide_ids()?.contains(&request.slide) {
            let error = DocumentToolError::new("UNKNOWN_SLIDE", "No such slide.");
            return Err(error.at("/slide".to_owned()));
        }
        let place = request
            .position
            .as_ref()
            .map_or([0.0; 2], |at| [at.x, at.y]);
        if place
            .iter()
            .any(|at| !(-100_000.0..=100_000.0).contains(at))
        {
            let message = "position must lie within 100000 points of the slide's corner.";
            let error = DocumentToolError::new("INVALID_ARGUMENT", message);
            return Err(error.at("/position".to_owned()));
        }
        let initials = request.initials.as_deref();
        if initials.is_some_and(|initials| initials.encode_utf16().count() > 32) {
            let message = "initials must have at most 32 characters.";
            let error = DocumentToolError::new("INVALID_ARGUMENT", message);
            return Err(error.at("/initials".to_owned()));
        }
        // Half a unit goes up, as in the npm package.
        let [x, y] = place.map(|at| (at * EMU_PER_POINT + 0.5).floor() as i64);
        let (author, date) = (&by.author, by.date()?);
        let initials = self.initials(author, "", initials)?;
        let (context, text) = (EditCtx::local(&**author), &request.text);
        let added = deck.add_comment(
            &context,
            &request.slide,
            author,
            &initials,
            text,
            &date,
            x,
            y,
        )?;
        Ok(added.comment_id)
    }

    /// Replies in the thread of the comment `id`, and gives the ID of the reply. IDs hold for this
    /// handle: one that opens the exported file lists them anew. Beside an account with the name
    /// of the author the reply has an author entry of its own, with other initials.
    pub fn reply_comment(&mut self, id: &str, text: &str, by: &CommentBy) -> Result<String> {
        by.check(text)?;
        let first = self.thread_of(id)?;
        let (initials, date) = (self.initials(&by.author, &first, None)?, by.date()?);
        let deck = &self.presentation;
        let context = EditCtx::local(&*by.author);
        let reply = deck.reply_to_comment(&context, &first, &by.author, &initials, text, &date)?;
        Ok(reply.comment_id)
    }

    /// Resolves the thread of the comment `id` or opens it again. PowerPoint does not say who did
    /// it. A deck with legacy comments has no way to say it and is refused.
    pub fn resolve_comment(&mut self, id: &str, resolved: bool, by: &CommentBy) -> Result<()> {
        by.check("resolved")?;
        let first = self.thread_of(id)?;
        let deck = &self.presentation;
        if deck.comment_flavor()? == CommentFlavor::Legacy {
            return Err(DocumentToolError::new(
                "UNSUPPORTED",
                "This deck has legacy comments, which cannot be resolved.",
            ));
        }
        deck.set_comment_status(&EditCtx::local(&*by.author), &first, resolved)?;
        Ok(())
    }

    /// The shape in the file that each comment is on.
    fn named(&self, threads: &[CommentThread<String>]) -> Result<Vec<Option<u32>>> {
        let package = self.presentation.package();
        let mut marks = self
            .marks
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner);
        // A session restored without its file has no marks, and its comments no shapes.
        if package.has_parts() && !marks.knows(package) {
            *marks = Marks::read(package, &self.presentation.save()?);
        }
        let origins = self.presentation.comment_origins()?;
        let ids = threads.iter().map(|thread| {
            let of_file = origins.get(&thread.id).unwrap_or(&thread.id);
            marks.shape(package, of_file)
        });
        Ok(ids.collect())
    }
}
