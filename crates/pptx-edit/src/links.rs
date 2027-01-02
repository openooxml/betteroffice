use std::collections::HashMap;

use ooxml_drawingml::json::{OldText, ReadOldText, TextReader, from_text, to_text};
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

impl OldText for Link {
    fn write_text(&self, out: &mut String) {
        let Self(id, action, keep_color, no_fill) = self;
        let fields: [&dyn OldText; 4] = [id, action, keep_color, no_fill];
        fields.write_text(out);
    }
}

impl ReadOldText for Link {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        let mut link = Self(None, None, false, false);
        let mut index = 0;
        r.list(|r| {
            match index {
                0 => link.0 = Option::read(r)?,
                1 => link.1 = Option::read(r)?,
                2 => link.2 = bool::read(r)?,
                3 => link.3 = bool::read(r)?,
                _ => return Err("too many link fields".into()),
            }
            index += 1;
            Ok(())
        })?;
        if index != 4 {
            return Err("too few link fields".into());
        }
        Ok(link)
    }
}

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
            && to_text(self).len() <= LIMIT
    }

    pub(crate) fn attribute(&self) -> Any {
        to_text(self).into()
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
        from_text::<Self>(json).ok().filter(Self::valid)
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
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct ParagraphLinks {
    pub(crate) spans: Vec<(usize, Option<Link>)>,
    fields: Vec<Option<Link>>,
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
        && let Ok(fields) = from_text::<Vec<Option<Link>>>(&json)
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

#[cfg(test)]
mod tests {
    use yrs::Doc;

    use super::*;

    #[test]
    fn stored_links_match_serde() {
        for text in [
            r#"["rId7",null,false,true]"#,
            r#"[null,"ppaction:\/\/hlinksldjump",true,false]"#,
            r#"[ "אَ\uD83D\uDC69", "a\"\\\n", false, false ]"#,
            r#"["",null,true,true]"#,
            r#"[null,null,false,true]"#,
            r#"["\ud800",null,false,true]"#,
            r#"["rId7",null,true]"#,
            r#"["rId7",null,false,true,null]"#,
            r#"["rId7",null,0,true]"#,
            r#"["rId7",null,false,null]"#,
            r#"["rId7",null,false,true] []"#,
            r#"{"0":"rId7","1":null,"2":false,"3":true}"#,
            "null",
        ] {
            let expected = serde_json::from_str::<Link>(text).ok();
            assert_eq!(from_text::<Link>(text).ok(), expected, "{text}");
            if let Some(link) = expected {
                assert_eq!(to_text(&link), serde_json::to_string(&link).unwrap());
            }
            let list = format!(r#"[null,{text},null,["last",null,true,false]]"#);
            let expected = serde_json::from_str::<Vec<Option<Link>>>(&list).ok();
            assert_eq!(from_text::<Vec<Option<Link>>>(&list).ok(), expected);
            if let Some(fields) = expected {
                assert_eq!(to_text(&fields), serde_json::to_string(&fields).unwrap());
            }
        }
    }

    #[test]
    fn links_of_empty_fields_are_stored_with_their_holes() {
        let text = concat!(
            r#"[null,["rId7",null,false,true],"#,
            r#"[null,"ppaction://hlinksldjump",true,false]]"#
        );
        let fields: Vec<Option<Link>> = from_text(text).unwrap();
        let jump = Link(None, Some("ppaction://hlinksldjump".into()), true, false);
        assert!(fields[0].is_none());
        assert_eq!(fields[2].as_ref(), Some(&jump));
        assert_eq!(to_text(&fields), text);
    }

    #[test]
    fn marks_limit_both_raw_and_encoded_bytes() {
        let short = Link(Some("é".into()), None, false, true);
        let text = to_text(&short);
        for size in [LIMIT - 1, LIMIT, LIMIT + 1] {
            let padding = " ".repeat(size - text.len());
            let raw = Any::from(format!("{padding}{text}"));
            assert_eq!(Link::decode(&raw).is_some(), size <= LIMIT);
            let id = format!("é{}", "a".repeat(padding.len()));
            let mark = Link(Some(id), None, false, true);
            assert_eq!(to_text(&mark).len(), size);
            assert_eq!(mark.valid(), size <= LIMIT);
        }
    }

    #[test]
    fn empty_field_links_keep_holes_and_limit_each_link_separately() {
        let doc = Doc::new();
        let marker = doc.get_or_insert_map("marker");
        let mut txn = doc.transact_mut();
        let first = Link(Some("x".repeat(1500)), None, false, true);
        let last = Link(None, Some("y".repeat(1500)), true, false);
        let empty = Link(Some(String::new()), None, false, false);
        let fields = [None, Some(first.clone()), Some(empty), Some(last.clone())];
        let text = to_text(&fields);
        assert!(text.len() > LIMIT);
        marker.insert(&mut txn, EMPTY_FIELDS, text);
        assert_eq!(
            field_links(&marker, &txn).unwrap(),
            [None, Some(first), None, Some(last)]
        );

        let oversized = Link(Some("a".repeat(LIMIT)), None, false, false);
        for invalid in [
            to_text(&[Some(oversized)]),
            r#"[null,["a/b",null,true,true]]"#.into(),
            r#"[[null,"https://a",true,true]]"#.into(),
            r#"[["\u0000",null,false,false]]"#.into(),
            r#"[[null,null,false,false]]"#.into(),
            r#"[["rId7",null,false]]"#.into(),
        ] {
            marker.insert(&mut txn, EMPTY_FIELDS, invalid);
            assert!(matches!(
                field_links(&marker, &txn),
                Err(EditError::InvalidState(message)) if message == "invalid slide number links"
            ));
        }
    }
}
