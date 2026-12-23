use std::collections::HashMap;

use pptx_parse::RunProperties;
use serde::{Deserialize, Serialize};
use yrs::types::text::YChange;
use yrs::types::{Attrs, Delta};
use yrs::{Any, In, Map, Out, ReadTxn, Text, TextRef, Transact, TransactionMut};

use crate::story::story_ref;
use crate::{
    DeckSession, EditError, EditResult, META, ShapeSnapshot, SlideSnapshot, StorySnapshot,
};

pub(crate) const FILLED: &str = "linksFilled";
pub(crate) const EMPTY_FIELDS: &str = "emptyFieldLinks";
const LIMIT: usize = 2048;

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
pub struct Link(Option<String>, Option<String>, bool, bool);

impl Link {
    pub(crate) fn from_run(run: &RunProperties) -> Option<Self> {
        if run.hyperlink_relationship_id.is_none() && run.hyperlink_action.is_none() {
            return None;
        }
        let mark = Self(
            run.hyperlink_relationship_id.clone(),
            run.hyperlink_action.clone(),
            run.hyperlink_text_color.unwrap_or(false),
            run.underline_no_fill,
        );
        (mark.has_target() && mark.valid()).then_some(mark)
    }

    pub(crate) fn has_target(&self) -> bool {
        self.0.iter().chain(&self.1).any(|s| !s.is_empty())
    }

    fn valid(&self) -> bool {
        (self.0.is_some() || self.1.is_some())
            && self
                .0
                .as_ref()
                .is_none_or(|id| !id.contains([':', '/', '\\']))
            && self
                .1
                .as_ref()
                .is_none_or(|action| !action.contains(':') || action.starts_with("ppaction://"))
            && self
                .0
                .iter()
                .chain(&self.1)
                .all(|s| crate::model::validate_xml_text(s).is_ok())
            && self.encoded().len() <= LIMIT
    }

    fn encoded(&self) -> String {
        serde_json::to_string(self).unwrap()
    }

    pub(crate) fn attribute(&self) -> Any {
        self.encoded().into()
    }

    pub(crate) fn with_color(mark: &Any, color: Option<&str>, previous: Option<&str>) -> Any {
        let Some(color) = color else {
            return mark.clone();
        };
        if previous.is_some_and(|old| {
            old.trim_start_matches('#')
                .eq_ignore_ascii_case(color.trim_start_matches('#'))
        }) {
            return mark.clone();
        }
        let Some(mut link) = Self::decode(mark) else {
            return mark.clone();
        };
        link.2 = true;
        link.attribute()
    }

    pub(crate) fn keeps_color(&self) -> bool {
        self.2
    }

    pub(crate) fn decode(value: &Any) -> Option<Self> {
        let Any::String(json) = value else {
            return None;
        };
        if json.len() > LIMIT {
            return None;
        }
        serde_json::from_str::<Self>(json).ok().filter(Self::valid)
    }

    pub fn target(&self) -> (Option<&str>, Option<&str>) {
        (self.0.as_deref(), self.1.as_deref())
    }

    pub(crate) fn same_target(a: &Any, b: &Any) -> bool {
        a == b
            || matches!((Self::decode(a), Self::decode(b)),
                (Some(left), Some(right)) if left.target() == right.target())
    }

    pub fn appearance(&self) -> (bool, bool) {
        (!self.keeps_color(), !self.3)
    }

    pub(crate) fn apply(&self, run: &mut RunProperties) {
        run.hyperlink_relationship_id.clone_from(&self.0);
        run.hyperlink_action.clone_from(&self.1);
        run.hyperlink_text_color = Some(self.2);
        run.underline_no_fill = self.3;
    }
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct ParagraphLinks {
    pub(crate) spans: Vec<(usize, Option<Link>)>,
    pub(crate) fields: Vec<Option<Link>>,
}

impl ParagraphLinks {
    pub fn spans(&self) -> &[(usize, Option<Link>)] {
        &self.spans
    }

    pub fn fields(&self) -> &[Option<Link>] {
        &self.fields
    }

    fn push(&mut self, len: usize, link: Option<Link>) {
        if len == 0 {
            return;
        }
        match self.spans.last_mut() {
            Some((length, previous)) if *previous == link => *length += len,
            _ => self.spans.push((len, link)),
        }
    }

    fn finish(mut self) -> Self {
        if self.spans.iter().all(|(_, mark)| mark.is_none()) {
            self.spans.clear();
        }
        if self.fields.iter().all(Option::is_none) {
            self.fields.clear();
        }
        self
    }

    pub(crate) fn overrides(&self, source: &pptx_parse::TextParagraph) -> bool {
        let mut spans = self.spans.iter();
        let mut remaining = 0;
        let mut mark = None;
        for run in &source.runs {
            let mut bytes = run.text.len();
            let link = Link::from_run(&run.properties);
            while bytes > 0 {
                if remaining == 0 {
                    let Some((len, next)) = spans.next() else {
                        return false;
                    };
                    remaining = *len;
                    mark = next.as_ref();
                }
                if mark.is_some() && mark != link.as_ref() {
                    return true;
                }
                let used = bytes.min(remaining);
                bytes -= used;
                remaining -= used;
            }
        }
        (remaining > 0 && mark.is_some()) || spans.any(|(_, mark)| mark.is_some())
    }

    pub(crate) fn characters(&self, text: &str) -> Vec<Option<Any>> {
        let mut at = 0;
        let mut values = Vec::new();
        for (len, link) in &self.spans {
            let value = link.as_ref().map(Link::attribute);
            values.extend(text[at..at + len].chars().map(|_| value.clone()));
            at += len;
        }
        if values.is_empty() {
            values.resize(text.chars().count(), None);
        }
        values
    }
}

pub(crate) fn apply_links(
    story: &TextRef,
    txn: &mut TransactionMut<'_>,
    ranges: Vec<(u32, u32, Any)>,
) {
    let mut cursor = 0;
    let mut deltas: Vec<Delta<In>> = Vec::with_capacity(ranges.len() * 2);
    for (start, end, value) in ranges {
        if start > cursor {
            deltas.push(Delta::Retain(start - cursor, None));
        }
        let attrs = Attrs::from([("link".into(), value)]);
        deltas.push(Delta::Retain(end - start, Some(Box::new(attrs))));
        cursor = end;
    }
    if !deltas.is_empty() {
        story.apply_delta(txn, deltas);
    }
}

pub(crate) fn story_links<T: ReadTxn>(story: &TextRef, txn: &T) -> EditResult<Vec<ParagraphLinks>> {
    let mut paragraphs = Vec::new();
    let mut links = ParagraphLinks::default();
    for diff in story.diff(txn, YChange::identity) {
        match diff.insert {
            Out::Any(Any::String(text)) => {
                let mark = diff.attributes.as_ref().and_then(|a| a.get("link"));
                links.push(
                    text.len(),
                    mark.and_then(Link::decode).filter(Link::has_target),
                );
            }
            Out::YMap(map) => {
                links.fields = field_links(&map, txn)?;
                paragraphs.push(std::mem::take(&mut links).finish());
            }
            _ => {}
        }
    }
    Ok(paragraphs)
}

pub(crate) fn field_links<T: ReadTxn>(map: &yrs::MapRef, txn: &T) -> EditResult<Vec<Option<Link>>> {
    let Some(value) = map.get(txn, EMPTY_FIELDS) else {
        return Ok(Vec::new());
    };
    if let Out::Any(Any::String(json)) = value
        && let Ok(fields) = serde_json::from_str::<Vec<Option<Link>>>(&json)
        && fields.iter().flatten().all(Link::valid)
    {
        return Ok(fields
            .into_iter()
            .map(|link| link.filter(Link::has_target))
            .collect());
    }
    Err(EditError::InvalidState("invalid slide number links".into()))
}

pub(crate) fn filled<T: ReadTxn>(txn: &T) -> bool {
    matches!(
        txn.get_map(META).and_then(|meta| meta.get(txn, FILLED)),
        Some(Out::Any(Any::Bool(true)))
    )
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct SlideLinks(Option<HashMap<String, Vec<ParagraphLinks>>>);

impl SlideLinks {
    pub fn known(&self) -> bool {
        self.0.is_some()
    }

    pub(crate) fn depends_on_slides(&self, has_slide_relationship: impl Fn() -> bool) -> bool {
        let Some(stories) = &self.0 else {
            return false;
        };
        let internal = std::cell::LazyCell::new(has_slide_relationship);
        stories.values().flatten().any(|paragraph| {
            let text = paragraph.spans.iter().map(|(_, link)| link);
            text.chain(&paragraph.fields).flatten().any(|link| {
                let (id, action) = link.target();
                action == Some("ppaction://hlinksldjump") || (id.is_some() && *internal)
            })
        })
    }

    pub fn paragraph(&self, story: &str, index: usize) -> Option<&ParagraphLinks> {
        self.0.as_ref()?.get(story)?.get(index)
    }

    pub(crate) fn collect<T: ReadTxn>(txn: &T, slide: &SlideSnapshot) -> EditResult<Self> {
        if !filled(txn) {
            return Ok(Self::default());
        }
        let mut stories = HashMap::new();
        visit(&slide.shapes, &mut |_, story| {
            let id = &story.id;
            let links = story_links(&story_ref(txn, id)?, txn)?;
            if links
                .iter()
                .any(|p| !p.spans.is_empty() || !p.fields.is_empty())
            {
                stories.insert(id.to_owned(), links);
            }
            Ok(())
        })?;
        Ok(Self(Some(stories)))
    }
}

impl DeckSession {
    #[doc(hidden)]
    pub fn slide_links(&self, slide: &SlideSnapshot) -> EditResult<SlideLinks> {
        SlideLinks::collect(&self.doc.transact(), slide)
    }
}

pub(crate) fn visit(
    shapes: &[ShapeSnapshot],
    callback: &mut impl FnMut(&ShapeSnapshot, &StorySnapshot) -> EditResult<()>,
) -> EditResult<()> {
    for shape in shapes {
        for story in &shape.text_stories {
            callback(shape, story)?;
        }
        visit(&shape.children, callback)?;
    }
    Ok(())
}
