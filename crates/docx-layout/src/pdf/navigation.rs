use std::collections::{HashMap, HashSet};
use std::sync::Arc;

use ooxml_pdf::{Document, LinkTarget, Op, OutlineItem, Point, Rect};

use super::geometry::{BoxPx, PT};
use super::tags::{LinkAt, LinkPart, LinkTo};
use super::{PdfWarning, PdfWarningKind, warning};
use crate::display_list::{DocAttrs, MAX_FIELD_INSTRUCTION_CHARS};

struct Destination {
    page: u32,
    point: Point,
}

impl Destination {
    fn new(page: u32, x: f64, y: f64) -> Self {
        Self {
            page,
            point: Point {
                x: x as f32 * PT,
                y: y as f32 * PT,
            },
        }
    }

    fn emit(&self, document: &mut Document, pages: &HashMap<u32, usize>, name: &str) -> bool {
        let Some(&index) = pages.get(&self.page) else {
            return false;
        };
        let page = &mut document.pages[index];
        page.ops.push(Op::Dest {
            name: name.to_owned(),
            point: Point {
                x: self.point.x.clamp(0.0, page.width),
                y: self.point.y.clamp(0.0, page.height),
            },
        });
        true
    }
}

struct Heading {
    level: u8,
    title: String,
    destination: Destination,
}

struct Bookmark {
    name: Arc<str>,
    destination: Option<Destination>,
}

struct Link {
    source: u32,
    /// `None` once its letters have left the page.
    rect: Option<Rect>,
    bookmark: usize,
}

#[doc(hidden)]
#[derive(Default)]
pub struct Navigation {
    names: HashMap<Arc<str>, usize>,
    bookmarks: Vec<Bookmark>,
    headings: Vec<Heading>,
    levels: HashMap<String, u8>,
    /// The paragraphs of the text and its tables. Those of a text box are not among them.
    paragraphs: HashSet<String>,
    /// By paragraph and instruction; `None` where fields of one instruction lead to different places.
    fields: HashMap<String, HashMap<String, Option<usize>>>,
    links: Vec<Link>,
    pages: HashMap<u32, usize>,
}

impl Navigation {
    fn intern(&mut self, name: &str) -> usize {
        if let Some(&index) = self.names.get(name) {
            return index;
        }
        let index = self.bookmarks.len();
        let name: Arc<str> = name.into();
        self.names.insert(Arc::clone(&name), index);
        self.bookmarks.push(Bookmark {
            name,
            destination: None,
        });
        index
    }

    pub fn bookmark(&mut self, name: &str, page: u32, x: f64, y: f64) {
        let index = self.intern(name);
        self.bookmarks[index].destination = Some(Destination::new(page, x, y));
    }

    pub fn paragraph(&mut self, key: &str) {
        self.paragraphs.insert(key.to_owned());
    }

    pub(super) fn has_paragraph(&self, key: &str) -> bool {
        self.paragraphs.contains(key)
    }

    pub(super) fn level(&self, key: &str) -> Option<u8> {
        self.levels.get(key).copied()
    }

    pub fn heading(&mut self, key: &str, level: u8, title: String, page: u32, x: f64, y: f64) {
        self.levels.insert(key.to_owned(), level);
        self.headings.push(Heading {
            level,
            title,
            destination: Destination::new(page, x, y),
        });
    }

    pub fn field(&mut self, key: &str, instruction: &str, name: Option<&str>) {
        let bookmark = name.map(|name| self.intern(name));
        let shown = instruction.chars().take(MAX_FIELD_INSTRUCTION_CHARS);
        self.fields
            .entry(key.to_owned())
            .or_default()
            .entry(shown.collect())
            .and_modify(|known| {
                if *known != bookmark {
                    *known = None;
                }
            })
            .or_insert(bookmark);
    }

    fn field_bookmark(&self, attrs: &DocAttrs) -> Option<usize> {
        let key = attrs.block_key.as_deref()?;
        let fields = self.fields.get(key).or_else(|| {
            let (key, part) = key.rsplit_once(":part")?;
            part.parse::<u32>().ok()?;
            self.fields.get(key)
        })?;
        *fields.get(attrs.field.as_ref()?.instruction.as_deref()?)?
    }

    pub(super) fn painted(&mut self, page: u32) {
        self.pages.insert(page, self.pages.len());
    }

    pub(super) fn field_link(
        &mut self,
        source: u32,
        attrs: &DocAttrs,
        frame: BoxPx,
    ) -> Option<LinkPart> {
        let bookmark = self.field_bookmark(attrs)?;
        (frame.w > 0.0 && frame.h > 0.0).then(|| self.link_to(source, bookmark, frame))
    }

    pub(super) fn link(&mut self, source: u32, name: &str, frame: BoxPx) -> LinkPart {
        let bookmark = self.intern(name);
        self.link_to(source, bookmark, frame)
    }

    fn link_to(&mut self, source: u32, bookmark: usize, frame: BoxPx) -> LinkPart {
        self.links.push(Link {
            source,
            rect: Some(frame.rect()),
            bookmark,
        });
        LinkPart {
            to: LinkTo::Bookmark(bookmark),
            at: LinkAt::Later(self.links.len() - 1),
        }
    }

    pub(super) fn leave_out(&mut self, link: usize) {
        self.links[link].rect = None;
    }

    /// Adds the links, destinations and headings. Returns the page and the operation of each link,
    /// where it has any.
    pub(super) fn finish(
        self,
        document: &mut Document,
        warnings: &mut Vec<PdfWarning>,
    ) -> Vec<Option<(u32, usize)>> {
        let mut places = vec![None; self.links.len()];
        let mut missing = HashSet::new();
        let mut emitted = HashSet::new();
        for (link, place) in self.links.into_iter().zip(&mut places) {
            let Some(&page) = self.pages.get(&link.source) else {
                continue;
            };
            let bookmark = &self.bookmarks[link.bookmark];
            let name = format!("b{}", link.bookmark);
            if emitted.contains(&link.bookmark)
                || bookmark
                    .destination
                    .as_ref()
                    .is_some_and(|dest| dest.emit(document, &self.pages, &name))
            {
                emitted.insert(link.bookmark);
                let Some(rect) = link.rect else { continue };
                *place = Some((page as u32, document.pages[page].ops.len()));
                document.pages[page].ops.push(Op::Link {
                    rects: vec![rect],
                    target: LinkTarget::Dest(name),
                });
            } else if missing.insert((link.source, link.bookmark)) {
                warnings.push(warning(
                    Some(link.source),
                    PdfWarningKind::DestinationMissing {
                        name: bookmark.name.to_string(),
                    },
                ));
            }
        }

        let mut path = Vec::<(u8, usize)>::new();
        for (index, heading) in self.headings.into_iter().enumerate() {
            while path
                .last()
                .is_some_and(|&(level, _)| level >= heading.level)
            {
                path.pop();
            }
            let dest = format!("h{index}");
            if !heading.destination.emit(document, &self.pages, &dest) {
                continue;
            }
            let mut children = &mut document.outline;
            for &(_, parent) in &path {
                children = &mut children[parent].children;
            }
            path.push((heading.level, children.len()));
            children.push(OutlineItem {
                title: heading.title,
                dest,
                children: Vec::new(),
            });
        }
        places
    }
}
