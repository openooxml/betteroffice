use std::cell::OnceCell;
use std::sync::Arc;

use ooxml_drawingml::{Theme, resolve_color_value_to_hex_with_theme};
use pptx_parse::{RunProperties, TextBody};
#[cfg(feature = "engine")]
use yrs::In;
use yrs::branch::{Branch, BranchPtr};
use yrs::types::Attrs;
#[cfg(feature = "engine")]
use yrs::types::Delta;
use yrs::types::text::{Diff, YChange};
use yrs::updates::{decoder::Decode, encoder::Encode};
use yrs::{
    Any, Assoc, IndexedSequence, Map, MapPrelim, MapRef, Out, ReadTxn, StickyIndex, Text,
    TextPrelim, TextRef, Transact, TransactionMut, WriteTxn,
};
#[cfg(feature = "engine")]
use yrs::{ClientID, ID, StateVector};

use crate::links::{self, Link};
use crate::model::validate_xml_text;
use crate::{
    CaretAnchor, DeckSession, EditError, EditResult, KIND, PARA_ID, PILCROW_KIND,
    ParagraphSnapshot, ParagraphSource, STORIES, StorySnapshot, TextCaps, TextReceipt,
    TextRunSnapshot, TextStyle, TextStylePatch,
};

const UNDERLINE_TYPES: [&str; 18] = [
    "none",
    "words",
    "sng",
    "dbl",
    "heavy",
    "dotted",
    "dottedHeavy",
    "dash",
    "dashHeavy",
    "dashLong",
    "dashLongHeavy",
    "dotDash",
    "dotDashHeavy",
    "dotDotDash",
    "dotDotDashHeavy",
    "wavy",
    "wavyHeavy",
    "wavyDbl",
];

const ALIGNMENTS: [&str; 7] = ["l", "ctr", "r", "just", "justLow", "dist", "thaiDist"];

/// The values land in schema-typed attributes, so junk must fail the edit
/// rather than the file.
#[allow(clippy::too_many_arguments)]
pub(crate) fn validate_style_values(
    font_family: Option<&str>,
    underline: Option<&str>,
    strike: Option<&str>,
    color: Option<&str>,
    font_size_pt: Option<f64>,
    spacing_pt: Option<f64>,
    baseline_pct: Option<f64>,
    kern_pt: Option<f64>,
) -> EditResult<()> {
    if let Some(font_family) = font_family {
        validate_xml_text(font_family)?;
    }
    if let Some(underline) = underline
        && !UNDERLINE_TYPES.contains(&underline)
    {
        return Err(EditError::InvalidText(format!(
            "unrecognized underline type {underline:?}"
        )));
    }
    if let Some(strike) = strike
        && !["noStrike", "sngStrike", "dblStrike"].contains(&strike)
    {
        return Err(EditError::InvalidText(format!(
            "unrecognized strike type {strike:?}"
        )));
    }
    if let Some(color) = color {
        let rgb = color.strip_prefix('#').unwrap_or(color);
        if rgb.len() != 6 || !rgb.bytes().all(|byte| byte.is_ascii_hexdigit()) {
            return Err(EditError::InvalidText(format!(
                "color {color:?} must be a six-digit hex value"
            )));
        }
    }
    if let Some(size) = font_size_pt
        && (!size.is_finite() || !(1.0..=4_000.0).contains(&size))
    {
        return Err(EditError::InvalidText(format!(
            "font size {size}pt is outside the 1-4000pt range"
        )));
    }
    if let Some(spacing) = spacing_pt
        && (!spacing.is_finite() || !(-4_000.0..=4_000.0).contains(&spacing))
    {
        return Err(EditError::InvalidText(format!(
            "letter spacing {spacing}pt is outside the -4000-4000pt range"
        )));
    }
    if let Some(kern) = kern_pt
        && (!kern.is_finite() || !(0.0..=4_000.0).contains(&kern))
    {
        return Err(EditError::InvalidText(format!(
            "kerning threshold {kern}pt is outside the 0-4000pt range"
        )));
    }
    if let Some(baseline) = baseline_pct
        && (!baseline.is_finite()
            || !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&(baseline * 1000.0)))
    {
        return Err(EditError::InvalidText(
            "baseline exceeds the signed percentage range".into(),
        ));
    }
    Ok(())
}

fn validate_insertion(text: &str, style: &TextStyle) -> EditResult<()> {
    validate_xml_text(text)?;
    validate_style_values(
        style.font_family.as_deref(),
        style.underline.as_deref(),
        style.strike.as_deref(),
        style.color.as_deref(),
        style.font_size_pt,
        style.spacing_pt,
        style.baseline_pct,
        style.kern_pt,
    )
}

/// Reads a paragraph's new bullet, a start other than 1 opening its own list.
pub(crate) fn checked_bullet(bullet: &pptx_parse::Bullet) -> EditResult<pptx_parse::Bullet> {
    use pptx_parse::Bullet;
    let mut bullet = bullet.clone();
    match &mut bullet {
        Bullet::None => {}
        Bullet::Character { value } => {
            if value.trim().is_empty() || value.chars().count() > 8 {
                return Err(EditError::InvalidText(
                    "a bullet needs 1 to 8 characters".to_owned(),
                ));
            }
            crate::model::validate_xml_text(value)?;
        }
        Bullet::AutoNumber {
            scheme,
            start_at,
            restart,
        } => {
            if !NUMBER_SCHEMES.contains(&scheme.as_str()) {
                return Err(EditError::InvalidText(format!(
                    "unrecognized numbering scheme {scheme:?}"
                )));
            }
            if !(1..=32_767).contains(start_at) {
                return Err(EditError::InvalidText(format!(
                    "a list cannot start at {start_at}"
                )));
            }
            *restart |= *start_at != 1;
        }
    }
    Ok(bullet)
}

fn set_margins(marker: &MapRef, txn: &mut TransactionMut<'_>, margins: Option<(i64, i64)>) {
    for (key, value) in [
        ("marginLeft", margins.map(|(left, _)| left)),
        ("indent", margins.map(|(_, indent)| indent)),
    ] {
        match value {
            Some(value) => {
                marker.insert(txn, key, value as f64);
            }
            None => {
                marker.remove(txn, key);
            }
        }
    }
}

pub(crate) fn validate_alignment(alignment: Option<&str>) -> EditResult<()> {
    if let Some(alignment) = alignment
        && !ALIGNMENTS.contains(&alignment)
    {
        return Err(EditError::InvalidText(format!(
            "unrecognized paragraph alignment {alignment:?}"
        )));
    }
    Ok(())
}

pub(crate) fn seed_story(
    stories: &MapRef,
    txn: &mut TransactionMut<'_>,
    story_id: &str,
    body: &TextBody,
    theme: Option<&Theme>,
    links: bool,
) -> EditResult<()> {
    let story = stories.insert(txn, story_id, TextPrelim::new(""));
    if body.paragraphs.is_empty() {
        append_pilcrow(&story, txn, &format!("para:{story_id}:0"), None, 0, None);
        return Ok(());
    }
    if links
        && body
            .paragraphs
            .iter()
            .flat_map(|p| &p.runs)
            .any(|run| Link::from_run(&run.properties).is_some())
    {
        if !links::filled(txn) {
            txn.get_or_insert_map(crate::META)
                .insert(txn, links::FILLED, true);
        }
        return seed_linked_story(&story, txn, story_id, body, theme);
    }
    for (paragraph_index, paragraph) in body.paragraphs.iter().enumerate() {
        for run in &paragraph.runs {
            if !run.text.is_empty() {
                let style = style_from_run_properties(&run.properties, theme);
                let index = story.len(txn);
                insert_styled_text(&story, txn, index, &run.text, &style, false, None);
            }
        }
        let bullet_json = paragraph
            .properties
            .bullet
            .as_ref()
            .map(serde_json::to_string)
            .transpose()
            .map_err(|error| EditError::Json(error.to_string()))?;
        append_pilcrow(
            &story,
            txn,
            &format!("para:{story_id}:{paragraph_index}"),
            paragraph.properties.alignment.as_deref(),
            paragraph.properties.level,
            bullet_json.as_deref(),
        );
    }
    Ok(())
}

fn seed_linked_story(
    story: &TextRef,
    txn: &mut TransactionMut<'_>,
    story_id: &str,
    body: &TextBody,
    theme: Option<&Theme>,
) -> EditResult<()> {
    // Prepending keeps yrs from walking all preceding format markers for each run.
    for (index, paragraph) in body.paragraphs.iter().enumerate().rev() {
        let marker =
            story.insert_embed_with_attributes(txn, 0, MapPrelim::default(), Attrs::default());
        let properties = &paragraph.properties;
        set_pilcrow(
            &marker,
            txn,
            &format!("para:{story_id}:{index}"),
            properties.alignment.as_deref(),
            properties.level,
            properties
                .bullet
                .as_ref()
                .map(serde_json::to_string)
                .transpose()
                .map_err(|error| EditError::Json(error.to_string()))?
                .as_deref(),
        );
        let mut fields = Vec::new();
        for run in paragraph.runs.iter().rev() {
            let link = Link::from_run(&run.properties);
            if run.text.is_empty() {
                if run.field_type.as_deref() == Some("slidenum") {
                    fields.push(link);
                }
                continue;
            }
            let style = style_from_run_properties(&run.properties, theme);
            insert_styled_text(story, txn, 0, &run.text, &style, false, None);
            set_link(story, txn, 0, &run.text, link.as_ref().map(Link::attribute));
        }
        if fields.iter().any(Option::is_some) {
            fields.reverse();
            marker.insert(
                txn,
                links::EMPTY_FIELDS,
                serde_json::to_string(&fields).unwrap(),
            );
        }
    }
    Ok(())
}

pub(crate) fn seed_plain_story(
    stories: &MapRef,
    txn: &mut TransactionMut<'_>,
    story_id: &str,
    paragraph_id: &str,
    text: &str,
    style: &TextStyle,
) -> TextRef {
    let story = stories.insert(txn, story_id, TextPrelim::new(""));
    if !text.is_empty() {
        insert_styled_text(&story, txn, 0, text, style, false, None);
    }
    append_pilcrow(&story, txn, paragraph_id, None, 0, None);
    story
}

pub(crate) fn import_source_numbering_restarts(
    doc: &yrs::Doc,
    package: &pptx_parse::PptxPackage,
) -> EditResult<()> {
    let source = crate::doc_with_client_id(crate::BOOTSTRAP_CLIENT_ID);
    crate::deck::seed_doc(&source, package, "")?;
    let source_txn = source.transact();
    let source_stories = crate::deck::required_map(&source_txn, STORIES)?;
    let mut restarts = std::collections::HashMap::new();
    for (_, value) in source_stories.iter(&source_txn) {
        let Out::YText(story) = value else { continue };
        for diff in story.diff(&source_txn, YChange::identity) {
            let Out::YMap(map) = diff.insert else {
                continue;
            };
            let (Some(id), Some(json)) = (
                map_string(&map, &source_txn, PARA_ID),
                map_string(&map, &source_txn, "bulletJson"),
            ) else {
                continue;
            };
            let mut bullet: pptx_parse::Bullet =
                serde_json::from_str(&json).map_err(|error| EditError::Json(error.to_string()))?;
            if let pptx_parse::Bullet::AutoNumber {
                restart: restart @ true,
                ..
            } = &mut bullet
            {
                *restart = false;
                restarts.insert(id, (bullet, json));
            }
        }
    }
    if restarts.is_empty() {
        return Ok(());
    }
    let mut txn = doc.transact_mut_with(crate::MIGRATE_ORIGIN);
    let stories = crate::deck::required_map(&txn, STORIES)?;
    let mut updates = Vec::new();
    for (story_id, value) in stories.iter(&txn) {
        let Out::YText(story) = value else { continue };
        for diff in story.diff(&txn, YChange::identity) {
            let Out::YMap(map) = diff.insert else {
                continue;
            };
            let Some(id) = map_string(&map, &txn, PARA_ID) else {
                continue;
            };
            let Some((legacy, source)) = restarts.get(&id) else {
                continue;
            };
            let current = map_string(&map, &txn, "bulletJson")
                .and_then(|json| serde_json::from_str::<pptx_parse::Bullet>(&json).ok());
            if current.as_ref() == Some(legacy) {
                updates.push(((story_id.to_owned(), id), map, source.clone()));
            }
        }
    }
    updates.sort_by(|left, right| left.0.cmp(&right.0));
    for (_, map, json) in updates {
        map.insert(&mut txn, "bulletJson", json);
    }
    Ok(())
}

/// A paragraph's own properties, kept on the pilcrow that ends it.
const PARAGRAPH_PROPERTY_KEYS: [&str; 6] = [
    "alignment",
    "level",
    "bulletJson",
    "marginLeft",
    "indent",
    "preservedXml",
];
const NUMBER_SCHEMES: [&str; 16] = [
    "alphaLcParenBoth",
    "alphaUcParenBoth",
    "alphaLcParenR",
    "alphaUcParenR",
    "alphaLcPeriod",
    "alphaUcPeriod",
    "arabicParenBoth",
    "arabicParenR",
    "arabicPeriod",
    "arabicPlain",
    "romanLcParenBoth",
    "romanUcParenBoth",
    "romanLcParenR",
    "romanUcParenR",
    "romanLcPeriod",
    "romanUcPeriod",
];
const EMU_PER_POINT: f64 = 12_700.0;

fn append_pilcrow(
    story: &TextRef,
    txn: &mut TransactionMut<'_>,
    paragraph_id: &str,
    alignment: Option<&str>,
    level: u32,
    bullet_json: Option<&str>,
) {
    let index = story.len(txn);
    let pilcrow =
        story.insert_embed_with_attributes(txn, index, MapPrelim::default(), Attrs::default());
    set_pilcrow(&pilcrow, txn, paragraph_id, alignment, level, bullet_json);
}

fn set_pilcrow(
    pilcrow: &MapRef,
    txn: &mut TransactionMut<'_>,
    paragraph_id: &str,
    alignment: Option<&str>,
    level: u32,
    bullet_json: Option<&str>,
) {
    pilcrow.insert(txn, KIND, PILCROW_KIND);
    pilcrow.insert(txn, PARA_ID, paragraph_id);
    pilcrow.insert(txn, "level", level as f64);
    if let Some(alignment) = alignment {
        pilcrow.insert(txn, "alignment", alignment);
    }
    if let Some(bullet_json) = bullet_json {
        pilcrow.insert(txn, "bulletJson", bullet_json);
    }
}

fn replacement_bullet(enabled: bool) -> EditResult<String> {
    let bullet = if enabled {
        pptx_parse::Bullet::Character {
            value: "•".into()
        }
    } else {
        pptx_parse::Bullet::None
    };
    serde_json::to_string(&bullet).map_err(|error| EditError::Json(error.to_string()))
}

fn styled_characters<'a>(
    runs: impl Iterator<Item = (&'a str, &'a TextStyle)>,
) -> Vec<(char, &'a TextStyle)> {
    runs.flat_map(|(text, style)| text.chars().map(move |character| (character, style)))
        .collect()
}

enum TextInsertion<'a> {
    Typing,
    #[cfg(feature = "engine")]
    Input(Option<Any>, u32),
    WithEastAsian {
        family: Option<&'a str>,
        inherit_strike: bool,
        link: Option<Any>,
    },
}

/// What splitting a story's paragraphs needs of the source file. Inserting text does not change it.
struct StorySource {
    slide: crate::DeckSnapshot,
    fields: Vec<String>,
    xml: OnceCell<Vec<String>>,
}

/// What a paragraph break at one place writes.
struct ParagraphBreak {
    index: u32,
    has_fields: bool,
    properties: MapRef,
    own_xml: Option<String>,
    inherited: Option<(MapRef, String)>,
    attrs: Attrs,
}

impl ParagraphBreak {
    fn fill(&self, txn: &mut TransactionMut<'_>, pilcrow: &MapRef, paragraph_id: String) {
        pilcrow.insert(txn, KIND, PILCROW_KIND);
        pilcrow.insert(txn, PARA_ID, paragraph_id);
        pilcrow.insert(txn, "level", 0_f64);
        if self.has_fields {
            pilcrow.insert(txn, "hasFields", true);
        }
        // The new pilcrow ends the leading half: it takes the paragraph's own
        // properties, as the marker keeps them for the trailing half.
        for key in PARAGRAPH_PROPERTY_KEYS {
            if let Some(Out::Any(value)) = self.properties.get(&*txn, key) {
                pilcrow.insert(txn, key, value);
            }
        }
        if let Some(xml) = &self.own_xml {
            pilcrow.insert(txn, "preservedXml", xml.as_str());
        }
    }

    fn inherit(&self, txn: &mut TransactionMut<'_>, target: &MapRef) {
        let Some((_, sources)) = &self.inherited else {
            return;
        };
        for key in PARAGRAPH_PROPERTY_KEYS {
            match self.properties.get(&*txn, key) {
                Some(Out::Any(value)) => {
                    target.insert(txn, key, value);
                }
                _ => {
                    target.remove(txn, key);
                }
            }
        }
        target.insert(txn, "sourceParagraphs", sources.as_str());
    }
}

/// How the lines of one insertion into plain text look. A line with text and the break behind it can
/// still change what the next break finds; then every break and every line repeats what came before.
/// The same holds for empty lines in front of the first text.
#[cfg(feature = "engine")]
#[derive(Default)]
struct RepeatedLines {
    paragraph: Option<ParagraphBreak>,
    /// Formatting of the text, in the order in which it is applied.
    text: Option<Vec<(Arc<str>, Any)>>,
}

#[cfg(all(test, feature = "engine"))]
thread_local! {
    /// Makes an insertion of several lines find out the look of each one anew.
    pub(crate) static LINE_BY_LINE: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

#[cfg(feature = "engine")]
impl RepeatedLines {
    /// How many of `lines` from `next` on can go in together, in front of the line that follows them.
    /// That line goes in first: it finds what it would find behind them if the line in front of it is
    /// empty exactly when the one in front of `next` is.
    fn count(&self, lines: &[&str], next: usize) -> usize {
        #[cfg(test)]
        if LINE_BY_LINE.get() {
            return 0;
        }
        if self.paragraph.is_none() {
            return 0;
        }
        let known = (next..lines.len() - 1)
            .take_while(|&line| lines[line].is_empty() || self.text.is_some())
            .count();
        let alike =
            |count: &usize| lines[next + count - 1].is_empty() == lines[next - 1].is_empty();
        (0..=known).rev().find(alike).unwrap_or(0)
    }
}

fn paragraph_offsets(story: &StorySnapshot) -> Vec<u32> {
    story
        .paragraphs
        .iter()
        .scan(0, |offset, paragraph| {
            let start = *offset;
            *offset += paragraph
                .runs
                .iter()
                .map(|run| run.text.encode_utf16().count() as u32)
                .sum::<u32>()
                + 1;
            Some(start)
        })
        .collect()
}

impl DeckSession {
    pub fn story(&self, story_id: &str) -> EditResult<StorySnapshot> {
        let txn = self.doc.transact();
        let story = story_ref(&txn, story_id)?;
        snapshot_story(&story, &txn, story_id)
    }

    pub fn anchor_caret(&self, story_id: &str, index: u32) -> EditResult<CaretAnchor> {
        let txn = self.doc.transact();
        let story = story_ref(&txn, story_id)?;
        let length = final_pilcrow_index(&story, &txn)?;
        if index > length {
            return Err(EditError::OutOfBounds { index, length });
        }
        let position = if index == 0 {
            StickyIndex::from_type(&txn, &story, Assoc::Before)
        } else {
            story
                .sticky_index(&txn, index, Assoc::After)
                .ok_or(EditError::OutOfBounds { index, length })?
        };
        Ok(CaretAnchor {
            story_id: story_id.to_owned(),
            position,
        })
    }

    /// The units of a story from `from` on by their ids, in runs of client, clock and length.
    /// `None` for a story that is too long to be read at every change.
    #[cfg(feature = "engine")]
    pub(crate) fn unit_runs(
        &self,
        story_id: &str,
        from: u32,
    ) -> EditResult<Option<Vec<(u64, u32, u32)>>> {
        const LONGEST: u32 = 5_000;
        let txn = self.doc.transact();
        let story = story_ref(&txn, story_id)?;
        let length = final_pilcrow_index(&story, &txn)?;
        if length.saturating_sub(from) > LONGEST {
            return Ok(None);
        }
        let mut runs: Vec<(u64, u32, u32)> = Vec::new();
        for index in from..=length {
            let unit = story.sticky_index(&txn, index, Assoc::After);
            let id = *unit
                .as_ref()
                .and_then(StickyIndex::id)
                .ok_or(EditError::OutOfBounds { index, length })?;
            match runs.last_mut() {
                Some((client, clock, run))
                    if *client == id.client.get() && *clock + *run == id.clock =>
                {
                    *run += 1;
                }
                _ => runs.push((id.client.get(), id.clock, 1)),
            }
        }
        Ok(Some(runs))
    }

    /// Where the unit `index` of `runs` stands now, and `None` once it is gone.
    #[cfg(feature = "engine")]
    pub(crate) fn unit_place(
        &self,
        story_id: &str,
        runs: &[(u64, u32, u32)],
        mut index: u32,
    ) -> Option<u32> {
        let id = runs.iter().find_map(|&(client, clock, run)| {
            if index < run {
                return Some(ID::new(ClientID::new(client), clock + index));
            }
            index -= run;
            None
        })?;
        let place = self.resolve_caret_anchor(&CaretAnchor {
            story_id: story_id.to_owned(),
            position: StickyIndex::from_id(id, Assoc::After),
        })?;
        let txn = self.doc.transact();
        let unit = story_ref(&txn, story_id)
            .ok()?
            .sticky_index(&txn, place, Assoc::After)?;
        (unit.id() == Some(&id)).then_some(place)
    }

    /// The first and the last unit of `from..to`, each as a place that stays with it.
    #[cfg(feature = "engine")]
    pub(crate) fn range_ends(
        &self,
        story_id: &str,
        from: u32,
        to: u32,
    ) -> EditResult<[StickyIndex; 2]> {
        let txn = self.doc.transact();
        let story = story_ref(&txn, story_id)?;
        let length = final_pilcrow_index(&story, &txn)?;
        let index = from.max(to);
        let end = |at, assoc| {
            story
                .sticky_index(&txn, at, assoc)
                .filter(|_| from < to && to <= length)
                .ok_or(EditError::OutOfBounds { index, length })
        };
        Ok([end(from, Assoc::After)?, end(to, Assoc::Before)?])
    }

    /// What stands of a range that had these `ends` when the document was at `seen`. Where the
    /// first or the last unit is gone, what others have put in its place since is not part of it.
    /// What this session has put right beside it is, as far as `within` reaches.
    #[cfg(feature = "engine")]
    pub(crate) fn standing_range(
        &self,
        story_id: &str,
        ends: [StickyIndex; 2],
        seen: &StateVector,
        within: (u32, u32),
    ) -> Option<(u32, u32)> {
        let [from, to] = ends.map(|position| {
            self.resolve_caret_anchor(&CaretAnchor {
                story_id: story_id.to_owned(),
                position,
            })
        });
        let (mut from, mut to) = (from?, to?);
        let txn = self.doc.transact();
        let story = story_ref(&txn, story_id).ok()?;
        let put_since = |index, own| {
            let unit = story.sticky_index(&txn, index, Assoc::After);
            unit.as_ref().and_then(StickyIndex::id).is_some_and(|id| {
                (id.client.get() == self.client_id) == own && id.clock >= seen.get(&id.client)
            })
        };
        while from < to && put_since(from, false) {
            from += 1;
        }
        while from < to && put_since(to - 1, false) {
            to -= 1;
        }
        while from > within.0 && put_since(from - 1, true) {
            from -= 1;
        }
        while to < within.1 && put_since(to, true) {
            to += 1;
        }
        Some((from, to))
    }

    pub fn resolve_caret_anchor(&self, anchor: &CaretAnchor) -> Option<u32> {
        let txn = self.doc.transact();
        let story = story_ref(&txn, &anchor.story_id).ok()?;
        self.story_owners.owner(&txn, &anchor.story_id).ok()??;
        let offset = anchor.position.get_offset(&txn)?;
        let expected = BranchPtr::from(<TextRef as AsRef<Branch>>::as_ref(&story));
        if offset.branch != expected {
            return None;
        }
        let length = final_pilcrow_index(&story, &txn).ok()?;
        Some(offset.index.min(length))
    }

    pub fn set_story_paragraphs(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        paragraphs: &[crate::TextParagraphDraft],
    ) -> EditResult<StorySnapshot> {
        if paragraphs.is_empty() || paragraphs.len() > 100 {
            return Err(EditError::InvalidText("supply 1 to 100 paragraphs".into()));
        }
        let mut length = 0;
        for paragraph in paragraphs {
            if paragraph.runs.len() > 64 {
                return Err(EditError::InvalidText(
                    "supply up to 64 runs per paragraph".into(),
                ));
            }
            if paragraph
                .alignment
                .as_deref()
                .is_some_and(|alignment| !ALIGNMENTS.contains(&alignment))
            {
                return Err(EditError::InvalidText(
                    "unrecognized paragraph alignment".into(),
                ));
            }
            for run in &paragraph.runs {
                validate_xml_text(&run.text)?;
                if run.text.contains('\r') {
                    return Err(EditError::InvalidText(
                        "run text must use line feeds for soft line breaks".into(),
                    ));
                }
                let style = &run.style;
                validate_style_values(
                    style.font_family.as_deref(),
                    style.underline.as_deref(),
                    style.strike.as_deref(),
                    style.color.as_deref(),
                    style.font_size_pt,
                    style.spacing_pt,
                    style.baseline_pct,
                    style.kern_pt,
                )?;
                length += run.text.encode_utf16().count();
            }
        }
        if length > 16_000 {
            return Err(EditError::InvalidText(
                "text exceeds the 16000-character limit".into(),
            ));
        }
        let previous = self.story(story_id)?;
        let old_count = previous.paragraphs.len();
        let new_count = paragraphs.len();
        let old_text: Vec<_> = previous
            .paragraphs
            .iter()
            .map(|paragraph| {
                styled_characters(
                    paragraph
                        .runs
                        .iter()
                        .map(|run| (run.text.as_str(), &run.style)),
                )
            })
            .collect();
        let draft_text: Vec<_> = paragraphs
            .iter()
            .map(|paragraph| {
                styled_characters(
                    paragraph
                        .runs
                        .iter()
                        .map(|run| (run.text.as_str(), &run.style)),
                )
            })
            .collect();
        let bullets = paragraphs
            .iter()
            .map(|paragraph| paragraph.bullet.map(replacement_bullet).transpose())
            .collect::<EditResult<Vec<_>>>()?;
        let equal = |old: usize, draft: usize| {
            old_text[old] == draft_text[draft]
                && paragraphs[draft]
                    .alignment
                    .as_ref()
                    .is_none_or(|alignment| {
                        previous.paragraphs[old].alignment.as_ref() == Some(alignment)
                    })
                && bullets[draft].as_ref().is_none_or(|bullet| {
                    previous.paragraphs[old].bullet_json.as_ref() == Some(bullet)
                })
        };
        if old_count == new_count && (0..old_count).all(|index| equal(index, index)) {
            return self.story(story_id);
        }
        let shared = old_count.min(new_count);
        let prefix = (0..shared - 1)
            .take_while(|&index| equal(index, index))
            .count();
        let suffix = (0..shared - prefix)
            .take_while(|&index| equal(old_count - 1 - index, new_count - 1 - index))
            .count();
        let old_middle = old_count - prefix - suffix;
        let new_middle = new_count - prefix - suffix;
        let old_starts = paragraph_offsets(&previous);
        if old_middle > new_middle {
            let fields =
                crate::target::field_paragraphs(&self.package, &self.snapshot()?, story_id);
            let txn = self.doc.transact();
            let story = story_ref(&txn, story_id)?;
            let properties = paragraph_projections(&story, &txn, story_id);
            let first = prefix + new_middle - usize::from(suffix == 0);
            let end = old_count - suffix + usize::from(suffix > 0);
            if properties[first..end].iter().any(|(_, map, _)| {
                map_string(map, &txn, PARA_ID).is_some_and(|id| fields.contains(&id))
                    || matches!(map.get(&txn, "hasFields"), Some(Out::Any(Any::Bool(true))))
            }) {
                let start = old_starts[prefix + new_middle] - u32::from(suffix == 0);
                return Err(EditError::ParagraphBoundary {
                    start,
                    end: start + 1,
                });
            }
        }
        let mut templates = vec![None; new_count];
        if new_middle > old_middle {
            let (range, template) = if suffix > 0 {
                let template = if prefix + old_middle > 0 {
                    &previous.paragraphs[prefix + old_middle - 1]
                } else {
                    &previous.paragraphs[old_count - suffix]
                };
                (prefix + old_middle..prefix + new_middle, template)
            } else {
                (
                    old_count - 1..new_count - 1,
                    &previous.paragraphs[old_count - 1],
                )
            };
            for slot in &mut templates[range] {
                *slot = Some(template.clone());
            }
        } else if old_middle > new_middle && suffix == 0 {
            templates[new_count - 1] = Some(previous.paragraphs[new_count - 1].clone());
        }
        if templates.iter().any(Option::is_some) {
            let source_xml = self.source_paragraph_xml(story_id)?;
            let source_prefix = format!("para:{story_id}:");
            for template in templates.iter_mut().flatten() {
                if template.preserved_xml.is_none() {
                    template.preserved_xml = template
                        .id
                        .strip_prefix(&source_prefix)
                        .and_then(|index| index.parse::<usize>().ok())
                        .and_then(|index| source_xml.get(index).cloned());
                }
            }
        }
        self.with_undo_capture(|| {
            if new_middle > old_middle {
                let index = if suffix > 0 {
                    old_starts[old_count - suffix]
                } else {
                    previous.length - 1
                };
                for _ in 0..new_middle - old_middle {
                    self.insert_paragraph_break(context, story_id, index)?;
                }
            } else if old_middle > new_middle {
                for index in (prefix + new_middle..old_count - suffix).rev() {
                    let start = old_starts[index];
                    let end = old_starts
                        .get(index + 1)
                        .copied()
                        .unwrap_or(previous.length)
                        - 1;
                    if start != end {
                        self.delete_text(context, story_id, start, end)?;
                    }
                    let marker = if suffix > 0 { start } else { start - 1 };
                    self.remove_replacement_paragraph(context, story_id, marker, suffix == 0)?;
                }
            }
            let (current, east_asian_fonts, marks) = {
                let txn = self.doc.transact();
                let story = story_ref(&txn, story_id)?;
                (
                    snapshot_story(&story, &txn, story_id)?,
                    story_east_asian_fonts(&story, &txn),
                    links::story_links(&story, &txn)?,
                )
            };
            if current.paragraphs.len() != new_count {
                return Err(EditError::InvalidState(
                    "story replacement produced an unexpected paragraph count".into(),
                ));
            }
            let starts = paragraph_offsets(&current);
            for (index, template) in templates.iter().enumerate() {
                let Some(template) = template else { continue };
                self.set_replacement_properties(context, story_id, starts[index], template)?;
                if current.paragraphs[index].alignment != template.alignment {
                    self.set_paragraph_alignment(
                        context,
                        story_id,
                        starts[index],
                        starts[index],
                        template.alignment.as_deref(),
                    )?;
                }
            }
            for (index, (paragraph, draft)) in
                current.paragraphs.iter().zip(&draft_text).enumerate().rev()
            {
                let old = styled_characters(
                    paragraph
                        .runs
                        .iter()
                        .map(|run| (run.text.as_str(), &run.style)),
                );
                if old == *draft {
                    continue;
                }
                let text_prefix = old
                    .iter()
                    .zip(draft)
                    .take_while(|(a, b)| a.0 == b.0)
                    .count();
                let text_suffix = old[text_prefix..]
                    .iter()
                    .rev()
                    .zip(draft[text_prefix..].iter().rev())
                    .take_while(|(a, b)| a.0 == b.0)
                    .count();
                let styled_prefix = old[..text_prefix]
                    .iter()
                    .zip(draft)
                    .take_while(|(a, b)| a == b)
                    .count();
                let styled_suffix = old[old.len() - text_suffix..]
                    .iter()
                    .rev()
                    .zip(draft.iter().rev())
                    .take_while(|(a, b)| a == b)
                    .count();
                let mut offset = starts[index]
                    + old[..styled_prefix]
                        .iter()
                        .map(|(character, _)| character.len_utf16() as u32)
                        .sum::<u32>();
                let old_middle = &old[styled_prefix..old.len() - styled_suffix];
                let middle = &draft[styled_prefix..draft.len() - styled_suffix];
                let removed = old_middle
                    .iter()
                    .map(|(character, _)| character.len_utf16() as u32)
                    .sum::<u32>();
                let old_fonts: Vec<_> = paragraph
                    .runs
                    .iter()
                    .zip(&east_asian_fonts[index])
                    .flat_map(|(run, family)| {
                        std::iter::repeat_n(family.as_deref(), run.text.chars().count())
                    })
                    .collect();
                let ranges = replacement_links(
                    &marks[index],
                    &old,
                    draft,
                    text_prefix..old.len() - text_suffix,
                    styled_prefix..draft.len() - styled_suffix,
                    offset,
                );
                if removed > 0 {
                    self.delete_text(context, story_id, offset, offset + removed)?;
                }
                let replacement_font = |position: usize| {
                    let target = styled_prefix + position;
                    let source = if target < text_prefix {
                        target
                    } else if target >= draft.len() - text_suffix {
                        old.len() - (draft.len() - target)
                    } else {
                        return None;
                    };
                    old_fonts[source]
                        .filter(|_| old[source].1.font_family == draft[target].1.font_family)
                };
                let mut cursor = 0;
                while cursor < middle.len() {
                    let style = middle[cursor].1;
                    let font = replacement_font(cursor);
                    let count = middle[cursor..]
                        .iter()
                        .enumerate()
                        .take_while(|(index, (_, candidate))| {
                            *candidate == style && replacement_font(cursor + *index) == font
                        })
                        .count();
                    let text: String = middle[cursor..cursor + count]
                        .iter()
                        .map(|(character, _)| *character)
                        .collect();
                    let mode = TextInsertion::WithEastAsian {
                        family: font,
                        inherit_strike: false,
                        link: None,
                    };
                    self.insert_text_with_style(context, story_id, offset, &text, (style, mode))?;
                    offset += text.encode_utf16().count() as u32;
                    cursor += count;
                }
                if !ranges.is_empty() {
                    let mut txn = self.transact_for(context);
                    let story = self.story_mut(&txn, story_id)?;
                    links::apply_links(&story, &mut txn, ranges);
                }
            }
            let current = self.story(story_id)?;
            let starts = paragraph_offsets(&current);
            for (index, paragraph) in paragraphs.iter().enumerate() {
                if let Some(alignment) = paragraph.alignment.as_deref()
                    && current.paragraphs[index].alignment.as_deref() != Some(alignment)
                {
                    self.set_paragraph_alignment(
                        context,
                        story_id,
                        starts[index],
                        starts[index],
                        Some(alignment),
                    )?;
                }
                if let Some(bullet) = &bullets[index]
                    && current.paragraphs[index].bullet_json.as_ref() != Some(bullet)
                {
                    let mut properties = current.paragraphs[index].clone();
                    properties.bullet_json = Some(bullet.clone());
                    if paragraph.bullet == Some(false) {
                        (properties.margin_left, properties.indent) = (None, None);
                    }
                    self.set_replacement_properties(context, story_id, starts[index], &properties)?;
                }
            }
            self.story(story_id)
        })
    }

    fn set_replacement_properties(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        paragraph_start: u32,
        properties: &ParagraphSnapshot,
    ) -> EditResult<()> {
        let mut txn = self.transact_for(context);
        let story = self.story_mut(&txn, story_id)?;
        let marker = selected_pilcrows(&story, &txn, story_id, paragraph_start, paragraph_start)
            .pop()
            .ok_or_else(|| EditError::InvalidState("missing replacement paragraph".into()))?;
        let level = f64::from(properties.level);
        if map_number(&marker, &txn, "level") != Some(level) {
            marker.insert(&mut txn, "level", level);
        }
        for (key, value) in [
            ("bulletJson", properties.bullet_json.as_deref()),
            ("preservedXml", properties.preserved_xml.as_deref()),
        ] {
            if map_string(&marker, &txn, key).as_deref() != value {
                if let Some(value) = value {
                    marker.insert(&mut txn, key, value);
                } else {
                    marker.remove(&mut txn, key);
                }
            }
        }
        set_margins(
            &marker,
            &mut txn,
            properties.margin_left.zip(properties.indent),
        );
        if properties.source_paragraphs.is_empty() {
            marker.remove(&mut txn, "sourceParagraphs");
        }
        Ok(())
    }

    fn source_paragraph_xml(&self, story_id: &str) -> EditResult<Vec<String>> {
        self.source_paragraph_xml_from_snapshot(&self.snapshot()?, story_id)
    }

    /// Reads only the slide that shows the story.
    fn story_source(&self, story_id: &str) -> EditResult<StorySource> {
        let owner = self.story_owners.owner(&self.doc.transact(), story_id)?;
        let slide_ids: Vec<_> = owner.into_iter().map(|(slide_id, _)| slide_id).collect();
        let slide = crate::deck::snapshot_selected_slides(
            &self.doc,
            &self.package,
            &slide_ids,
            &mut Default::default(),
        )?;
        Ok(StorySource {
            fields: crate::target::field_paragraphs(&self.package, &slide, story_id),
            slide,
            xml: OnceCell::new(),
        })
    }

    fn story_source_xml<'a>(
        &self,
        source: &'a StorySource,
        story_id: &str,
    ) -> EditResult<&'a Vec<String>> {
        if let Some(xml) = source.xml.get() {
            return Ok(xml);
        }
        let xml = self.source_paragraph_xml_from_snapshot(&source.slide, story_id)?;
        Ok(source.xml.get_or_init(|| xml))
    }

    pub(crate) fn source_paragraph_xml_from_snapshot(
        &self,
        snapshot: &crate::DeckSnapshot,
        story_id: &str,
    ) -> EditResult<Vec<String>> {
        fn find_shape<'a>(
            shapes: &'a [crate::ShapeSnapshot],
            story_id: &str,
        ) -> Option<&'a crate::ShapeSnapshot> {
            shapes.iter().find_map(|shape| {
                if shape.text_stories.iter().any(|story| story.id == story_id) {
                    Some(shape)
                } else {
                    find_shape(&shape.children, story_id)
                }
            })
        }
        for slide in &snapshot.slides {
            let Some(shape) = find_shape(&slide.shapes, story_id) else {
                continue;
            };
            let Some(part) = &slide.source_part_path else {
                return Ok(Vec::new());
            };
            // A shape that no file holds has no path, also when its slide was copied.
            let path = shape.id.rsplit_once(":shape:").and_then(|(_, path)| {
                let steps = path.split('.').map(|step| step.parse().ok());
                steps.collect::<Option<Vec<usize>>>()
            });
            let Some(path) = path else {
                return Ok(Vec::new());
            };
            let target = match crate::table::source_cell(shape, story_id) {
                Some([row, cell]) => pptx_parse::TextTarget::TableCell { row, cell },
                None => crate::save::text_target(story_id, &shape.id)?,
            };
            return pptx_parse::text_paragraph_xml(&self.package, part, &path, &target)
                .map_err(|error| EditError::Write(error.to_string()));
        }
        Ok(Vec::new())
    }

    pub fn insert_text(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        index: u32,
        text: &str,
        style: &TextStyle,
    ) -> EditResult<TextReceipt> {
        self.insert_text_with_style(
            context,
            story_id,
            index,
            text,
            (style, TextInsertion::Typing),
        )
    }

    fn typing_mark(
        &self,
        story_id: &str,
        diffs: &[Diff<YChange>],
        index: u32,
        color: Option<&str>,
    ) -> Option<Any> {
        link_in_range(diffs, index, index, color).or_else(|| {
            let state = self.typing_link.borrow();
            let (story, end, mark) = state.as_ref()?;
            if story != story_id || *end != index {
                return None;
            }
            link_in_range(diffs, index.checked_sub(1)?, index, None).filter(|left| left == mark)
        })
    }

    fn deleted_text(&self, story_id: &str, start: u32, end: u32, text: &str) {
        let mut state = self.typing_link.borrow_mut();
        if let Some((story, at, _)) = state.as_mut()
            && story.as_str() == story_id
            && *at == end
            && text != "\n"
            && text.chars().count() == 1
        {
            *at = start;
        } else {
            *state = None;
        }
    }

    #[cfg(feature = "engine")]
    pub(crate) fn replace_input(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        range: std::ops::Range<u32>,
        text: &str,
        style: &TextStyle,
        color_chosen: bool,
    ) -> EditResult<TextReceipt> {
        let (start, end) = (range.start, range.end);
        validate_insertion(text, style)?;
        if start == end && text == "\n" {
            return self.insert_paragraph_break(context, story_id, start);
        }
        let (start, end, link, joins, linked) = {
            let txn = self.doc.transact();
            let story = story_ref(&txn, story_id)?;
            check_text_bounds(&story, &txn, start, end)?;
            let diffs = story.diff(&txn, YChange::identity);
            let (start, end) = whole_characters(&diffs, start, end);
            let joins = markers_in(&diffs)
                .iter()
                .any(|(at, _)| (start..end).contains(at));
            let link = if start == end {
                self.typing_mark(story_id, &diffs, start, style.color.as_deref())
            } else {
                link_in_range(&diffs, start, end, None)
            };
            let link = link.map(|mark| {
                if color_chosen {
                    Link::with_color(&mark, style.color.as_deref(), None)
                } else {
                    mark
                }
            });
            (start, end, link, joins, link_beside(&diffs, start, end))
        };
        if !joins && !text.contains('\n') {
            let mode = TextInsertion::Input(link, end);
            return self.insert_text_with_style(context, story_id, start, text, (style, mode));
        }
        let stage = self.stage()?;
        if joins {
            stage.delete_text_joining_paragraphs(context, story_id, start, end)?;
        } else if end > start {
            stage.delete_text(context, story_id, start, end)?;
        }
        let insert = |offset: u32, line: &str| {
            if line.is_empty() {
                return Ok(offset);
            }
            let mode = TextInsertion::Input(link.clone(), offset);
            stage
                .insert_text_with_style(context, story_id, offset, line, (style, mode))
                .map(|receipt| receipt.end)
        };
        let lines: Vec<_> = text.split('\n').collect();
        let ids: Vec<_> = lines[1..].iter().map(|_| stage.next_id("para")).collect();
        let mut offset = insert(start, lines[0])?;
        let source = stage.story_source(story_id)?;
        let mut repeated = RepeatedLines::default();
        let first_text = lines.iter().position(|line| !line.is_empty());
        let mut behind_text = false;
        let mut next = 1;
        while next < lines.len() {
            let last = next + repeated.count(&lines, next);
            let id = Some(ids[last - 1].clone());
            let paragraph =
                stage.insert_paragraph_break_from(context, &source, story_id, (offset, id))?;
            let at = offset + 1;
            let end = insert(at, lines[last])?;
            if last > next {
                let together = (&lines[next - 1..last], &ids[next - 1..last - 1]);
                let length =
                    stage.insert_repeated_lines(context, story_id, offset, together, &repeated)?;
                if first_text == Some(last) {
                    repeated.paragraph = None;
                }
                offset = end + length;
                next = last + 1;
                continue;
            }
            offset = end;
            // Links, joined paragraphs and fields leave marks that make one line unlike the next.
            let plain = !linked && !joins && !paragraph.has_fields && paragraph.inherited.is_none();
            let settled = plain
                && match first_text {
                    Some(text) if next >= text => behind_text,
                    _ => next > 1,
                };
            behind_text |= !lines[next - 1].is_empty();
            repeated.paragraph = None;
            if settled {
                if offset > at {
                    let txn = stage.doc.transact();
                    let mut attrs = attributes_at(&story_ref(&txn, story_id)?, &txn, at);
                    let keys = style_values(style).map(|(key, _)| key);
                    let keys = keys.into_iter().chain([EAST_ASIAN_FONT_FAMILY]);
                    repeated.text = Some(keys.filter_map(|key| attrs.remove_entry(key)).collect());
                }
                repeated.paragraph = Some(paragraph);
            }
            next += 1;
        }
        let (_, update) = stage.staged_update(&self.doc.transact().state_vector())?;
        self.adopt(&stage, update, crate::staging::Adoption::Typing)?;
        Ok(TextReceipt {
            story_id: story_id.to_owned(),
            start,
            end: offset,
            text: text.to_owned(),
        })
    }

    pub(crate) fn replace_text(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        start: u32,
        end: u32,
        text: &str,
        style: &TextStyle,
    ) -> EditResult<()> {
        let (family, link) = if !text.is_empty() {
            let txn = self.doc.transact();
            let diffs = story_ref(&txn, story_id)?.diff(&txn, YChange::identity);
            let (start, end) = whole_characters(&diffs, start, end);
            let family = font_at(&diffs, start)
                .filter(|_| start < end)
                .filter(|(latin, _)| *latin == style.font_family.as_deref())
                .and_then(|(_, east_asian)| east_asian)
                .map(str::to_owned);
            let color = style.color.as_deref();
            let link = link_in_range(&diffs, start, end, color)
                .map(|mark| Link::with_color(&mark, color, color_at(&diffs, start)));
            (family, link)
        } else {
            (None, None)
        };
        let start = self.delete_text(context, story_id, start, end)?.start;
        if !text.is_empty() {
            let mode = TextInsertion::WithEastAsian {
                family: family.as_deref(),
                inherit_strike: true,
                link,
            };
            self.insert_text_with_style(context, story_id, start, text, (style, mode))?;
        }
        Ok(())
    }

    fn insert_text_with_style(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        mut index: u32,
        text: &str,
        insertion: (&TextStyle, TextInsertion<'_>),
    ) -> EditResult<TextReceipt> {
        let (style, mode) = insertion;
        validate_insertion(text, style)?;
        let inherited_strikes = if style.strike.as_deref() == Some("noStrike") {
            self.inherited_story_strikes(story_id)?
        } else {
            Vec::new()
        };
        let mut txn = self.transact_for(context);
        let story = self.story_mut(&txn, story_id)?;
        let final_pilcrow = final_pilcrow_index(&story, &txn)?;
        if index > final_pilcrow {
            return Err(EditError::OutOfBounds {
                index,
                length: final_pilcrow,
            });
        }
        #[cfg(feature = "engine")]
        if let TextInsertion::Input(_, end) = &mode
            && *end > index
        {
            story.remove_range(&mut txn, index, *end - index);
            self.typing_link.take();
        }
        let length = text.encode_utf16().count() as u32;
        if !text.is_empty() {
            let mut style = style.clone();
            let diffs = story.diff(&txn, YChange::identity);
            (index, _) = whole_characters(&diffs, index, index);
            let clear_strike = style.strike.as_deref() == Some("noStrike") && {
                let paragraph = markers_in(&diffs)
                    .iter()
                    .position(|(offset, _)| *offset >= index)
                    .unwrap();
                !inherited_strikes[paragraph]
                    && strike_beside(&diffs, index).as_deref() != Some("noStrike")
            };
            if clear_strike {
                style.strike = None;
            }
            let typing_font = || {
                inserted_east_asian_font(
                    font_at(&diffs, index.saturating_sub(1)),
                    style.font_family.as_deref(),
                    || uses_east_asian_slot(text),
                )
            };
            let (east_asian, inherit_strike, link) = match mode {
                TextInsertion::Typing => {
                    let color = style.color.as_deref();
                    let link = if context.origin == crate::EditOrigin::Local {
                        self.typing_mark(story_id, &diffs, index, color)
                    } else {
                        link_in_range(&diffs, index, index, color)
                    };
                    (typing_font(), true, link)
                }
                #[cfg(feature = "engine")]
                TextInsertion::Input(mark, _) => (typing_font(), true, mark),
                TextInsertion::WithEastAsian {
                    family,
                    inherit_strike,
                    link,
                } => (family, inherit_strike, link),
            };
            insert_styled_text(
                &story,
                &mut txn,
                index,
                text,
                &style,
                inherit_strike && !clear_strike,
                east_asian,
            );
            set_link(&story, &mut txn, index, text, link.clone());
            if context.origin == crate::EditOrigin::Local {
                self.typing_link
                    .replace(link.map(|mark| (story_id.to_owned(), index + length, mark)));
            }
        }
        Ok(TextReceipt {
            story_id: story_id.to_owned(),
            start: index,
            end: index + length,
            text: text.to_owned(),
        })
    }

    pub fn delete_text(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        start: u32,
        end: u32,
    ) -> EditResult<TextReceipt> {
        let mut txn = self.transact_for(context);
        let story = self.story_mut(&txn, story_id)?;
        check_text_bounds(&story, &txn, start, end)?;
        let diffs = story.diff(&txn, YChange::identity);
        let (start, end) = whole_characters(&diffs, start, end);
        let mut markers = markers_in(&diffs).into_iter();
        if markers.any(|(index, _)| start <= index && index < end) {
            return Err(EditError::ParagraphBoundary { start, end });
        }
        let text = text_in_range(&diffs, start, end);
        if end > start {
            story.remove_range(&mut txn, start, end - start);
            if context.origin == crate::EditOrigin::Local {
                self.deleted_text(story_id, start, end, &text);
            }
        }
        Ok(TextReceipt {
            story_id: story_id.to_owned(),
            start,
            end,
            text,
        })
    }

    pub fn delete_text_joining_paragraphs(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        start: u32,
        end: u32,
    ) -> EditResult<TextReceipt> {
        if start == end {
            return self.delete_text(context, story_id, start, end);
        }
        let source = self.story_source(story_id)?;
        let fields = &source.fields;
        let source_xml = self.story_source_xml(&source, story_id)?;
        let mut txn = self.transact_for(context);
        let story = self.story_mut(&txn, story_id)?;
        check_text_bounds(&story, &txn, start, end)?;
        let final_index = final_pilcrow_index(&story, &txn)?;
        if start <= final_index && final_index < end {
            return Err(EditError::ParagraphBoundary { start, end });
        }
        let diffs = story.diff(&txn, YChange::identity);
        let (start, end) = whole_characters(&diffs, start, end);
        let markers = markers_in(&diffs);
        let first = markers
            .iter()
            .position(|(index, _)| *index >= start)
            .unwrap();
        let last = markers.iter().position(|(index, _)| *index >= end).unwrap();
        let properties = paragraph_projections(&story, &txn, story_id);
        if first != last {
            if properties[first..=last].iter().any(|(_, map, _)| {
                map_string(map, &txn, PARA_ID).is_some_and(|id| fields.contains(&id))
                    || matches!(map.get(&txn, "hasFields"), Some(Out::Any(Any::Bool(true))))
            }) {
                return Err(EditError::ParagraphBoundary { start, end });
            }
            let mut sources = Vec::new();
            for (_, map, joined_sources) in &properties[first..=last] {
                let paragraph_sources = if joined_sources.is_empty() {
                    let id = map_string(map, &txn, PARA_ID).unwrap_or_default();
                    let xml = map_string(map, &txn, "preservedXml").or_else(|| {
                        let index = id
                            .strip_prefix(&format!("para:{story_id}:"))?
                            .parse::<usize>()
                            .ok()?;
                        source_xml.get(index).cloned()
                    });
                    vec![ParagraphSource { id, xml }]
                } else {
                    joined_sources.clone()
                };
                for source in paragraph_sources {
                    if !sources
                        .iter()
                        .any(|previous: &ParagraphSource| previous.id == source.id)
                    {
                        sources.push(source);
                    }
                }
            }
            let source_json = serde_json::to_string(&sources)
                .map_err(|error| EditError::Json(error.to_string()))?;
            let values: Vec<_> = properties[first]
                .1
                .iter(&txn)
                .filter_map(|(key, value)| match value {
                    Out::Any(value) if key != "joinPosition" => Some((key.to_owned(), value)),
                    _ => None,
                })
                .collect();
            let position = story
                .sticky_index(&txn, markers[first].0, Assoc::After)
                .unwrap();
            let supersedes = paragraph_join_records(&story, &txn, &markers)
                .into_iter()
                .filter_map(|(offset, key, _)| {
                    let index = markers.iter().position(|(index, _)| *index >= offset)?;
                    (first <= index && index <= last).then(|| Any::String(key.into()))
                })
                .collect();
            let marker = &markers.last().unwrap().1;
            let join_id = self.next_free_id("join", marker, &txn);
            let record = marker.insert(&mut txn, join_id, MapPrelim::default());
            for (key, value) in values {
                record.insert(&mut txn, key, value);
            }
            record.insert(
                &mut txn,
                "joinPosition",
                Any::Buffer(position.encode_v1().into()),
            );
            record.insert(&mut txn, "joinSupersedes", Any::Array(supersedes));
            record.insert(&mut txn, "sourceParagraphs", source_json);
        }
        let text = text_in_range(&diffs, start, end);
        if end > start {
            story.remove_range(&mut txn, start, end - start);
            if context.origin == crate::EditOrigin::Local {
                self.deleted_text(story_id, start, end, &text);
            }
        }
        Ok(TextReceipt {
            story_id: story_id.to_owned(),
            start,
            end,
            text,
        })
    }

    pub fn format_text(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        start: u32,
        end: u32,
        patch: &TextStylePatch,
    ) -> EditResult<TextReceipt> {
        validate_style_values(
            patch.font_family.as_deref(),
            patch.underline.as_deref(),
            patch.strike.as_deref(),
            patch.color.as_deref(),
            patch.font_size_pt,
            patch.spacing_pt,
            patch.baseline_pct,
            None,
        )?;
        let inherited_strikes = if patch.strike.as_deref() == Some("noStrike") {
            self.inherited_story_strikes(story_id)?
        } else {
            Vec::new()
        };
        let mut txn = self.transact_for(context);
        let story = self.story_mut(&txn, story_id)?;
        check_text_bounds(&story, &txn, start, end)?;
        let diffs = story.diff(&txn, YChange::identity);
        let (start, end) = whole_characters(&diffs, start, end);
        let text = text_in_range(&diffs, start, end);
        if let Some(color) = patch.color.as_deref() {
            let ranges = link_color_changes(&story, &txn, start, end, color);
            links::apply_links(&story, &mut txn, ranges);
        }
        for (paragraph_index, segment_start, segment_end) in
            paragraph_text_segments(&story, &txn, start, end)
        {
            for (key, value) in patch_values(patch) {
                if let Some(value) = value {
                    let value = if key == "strike"
                        && patch.strike.as_deref() == Some("noStrike")
                        && !inherited_strikes[paragraph_index]
                    {
                        Any::Null
                    } else {
                        value
                    };
                    let attrs = Attrs::from([(Arc::from(key), value)]);
                    story.format(&mut txn, segment_start, segment_end - segment_start, attrs);
                }
            }
            if let Some(family) = patch.font_family.as_deref() {
                let diffs = story.diff(&txn, YChange::identity);
                let segment_text = text_in_range(&diffs, segment_start, segment_end);
                if uses_east_asian_slot(&segment_text) {
                    let attrs =
                        Attrs::from([(Arc::from(EAST_ASIAN_FONT_FAMILY), Any::from(family))]);
                    story.format(&mut txn, segment_start, segment_end - segment_start, attrs);
                }
            }
        }
        Ok(TextReceipt {
            story_id: story_id.to_owned(),
            start,
            end,
            text,
        })
    }

    /// Sets `a:pPr@algn` on every paragraph the range touches; `None` clears
    /// the value so the placeholder cascade applies again.
    pub fn set_paragraph_alignment(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        start: u32,
        end: u32,
        alignment: Option<&str>,
    ) -> EditResult<TextReceipt> {
        validate_alignment(alignment)?;
        let mut txn = self.transact_for(context);
        let story = self.story_mut(&txn, story_id)?;
        check_text_bounds(&story, &txn, start, end)?;
        let diffs = story.diff(&txn, YChange::identity);
        let text = text_in_range(&diffs, start, end);
        let pilcrows = selected_pilcrows(&story, &txn, story_id, start, end);
        for pilcrow in pilcrows {
            match alignment {
                Some(alignment) => {
                    pilcrow.insert(&mut txn, "alignment", alignment);
                }
                None => {
                    pilcrow.remove(&mut txn, "alignment");
                }
            }
        }
        Ok(TextReceipt {
            story_id: story_id.to_owned(),
            start,
            end,
            text,
        })
    }

    /// Gives every paragraph the range touches a numbered or character bullet, with room for the
    /// marker where the paragraph has none, or none at all. `None` restores the inherited bullet.
    pub fn set_paragraph_bullet(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        start: u32,
        end: u32,
        bullet: Option<&pptx_parse::Bullet>,
    ) -> EditResult<TextReceipt> {
        self.mark_paragraphs(context, story_id, start, end, bullet, true)
    }

    /// [`Self::set_paragraph_bullet`]; without `keep_fields` the caller looks after the fields.
    pub(crate) fn mark_paragraphs(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        start: u32,
        end: u32,
        bullet: Option<&pptx_parse::Bullet>,
        keep_fields: bool,
    ) -> EditResult<TextReceipt> {
        // Peers on the previous release save the marker without its indent and font.
        if self.is_collaborative() {
            return Err(EditError::CollaborativeStructureOperation);
        }
        let bullet = bullet.map(checked_bullet).transpose()?;
        let json = bullet
            .as_ref()
            .map(serde_json::to_string)
            .transpose()
            .map_err(|error| EditError::Json(error.to_string()))?;
        let (slide_id, shape_id) =
            crate::proposal_diff::story_owner(&self.doc.transact(), story_id)?
                .ok_or_else(|| EditError::StoryNotFound(story_id.to_owned()))?;
        let lines = self.story(story_id)?;
        let margins = self.with_story_cascade(&slide_id, &shape_id, story_id, |cascade, _| {
            let mut owns = crate::paragraph::OwnParagraphs::default();
            lines
                .paragraphs
                .iter()
                .enumerate()
                .map(|(index, paragraph)| {
                    let own = owns.of(&lines.id, paragraph);
                    let inherited = cascade.story_properties(index, paragraph.level, None, &own);
                    let left = inherited.margin_left.unwrap_or_default();
                    let indent = inherited.indent.unwrap_or_default();
                    match (&bullet, indent < 0) {
                        (None, _) => None,
                        (Some(pptx_parse::Bullet::None), true) => Some(((left + indent).max(0), 0)),
                        (Some(pptx_parse::Bullet::None), false) | (Some(_), true) => None,
                        (Some(_), false) => {
                            let size = paragraph
                                .runs
                                .iter()
                                .find_map(|run| run.style.font_size_pt)
                                .or_else(|| inherited.default_run?.font_size_pt)
                                .unwrap_or(18.0);
                            let room = (size * 1.5 * EMU_PER_POINT).round() as i64;
                            Some((left + room, -room))
                        }
                    }
                })
                .collect::<Vec<_>>()
        })?;
        let source = self.story_source(story_id)?;
        let (text, changes) = {
            let txn = self.doc.transact();
            let story = story_ref(&txn, story_id)?;
            check_text_bounds(&story, &txn, start, end)?;
            let selected = selected_pilcrows(&story, &txn, story_id, start, end);
            let first = paragraph_projections(&story, &txn, story_id)
                .iter()
                .position(|(_, pilcrow, _)| selected.first() == Some(pilcrow))
                .unwrap_or_default();
            let mut changes = Vec::new();
            let wanted = lines.paragraphs.iter().zip(margins).skip(first);
            for (pilcrow, (line, margins)) in selected.into_iter().zip(wanted) {
                if line.bullet_json == json && line.margin_left.zip(line.indent) == margins {
                    continue;
                }
                if keep_fields
                    && map_string(&pilcrow, &txn, PARA_ID)
                        .is_some_and(|id| source.fields.contains(&id))
                    && !crate::target::keeps_fields(
                        &self.package,
                        &source.slide,
                        story_id,
                        &line.id,
                    )
                {
                    return Err(EditError::InvalidText(
                        "saving the marker would lose a field of its paragraph".to_owned(),
                    ));
                }
                changes.push((pilcrow, margins));
            }
            let diffs = story.diff(&txn, YChange::identity);
            (text_in_range(&diffs, start, end), changes)
        };
        if !changes.is_empty() {
            if bullet.is_some() {
                self.raise_version()?;
            }
            let mut txn = self.transact_for(context);
            for (pilcrow, margins) in changes {
                match &json {
                    Some(json) => {
                        pilcrow.insert(&mut txn, "bulletJson", json.as_str());
                    }
                    None => {
                        pilcrow.remove(&mut txn, "bulletJson");
                    }
                }
                set_margins(&pilcrow, &mut txn, margins);
            }
            drop(txn);
            self.drop_history_when_shared();
        }
        Ok(TextReceipt {
            story_id: story_id.to_owned(),
            start,
            end,
            text,
        })
    }

    pub fn insert_paragraph_break(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        index: u32,
    ) -> EditResult<TextReceipt> {
        let source = self.story_source(story_id)?;
        let paragraph =
            self.insert_paragraph_break_from(context, &source, story_id, (index, None))?;
        let index = paragraph.index;
        Ok(TextReceipt {
            story_id: story_id.to_owned(),
            start: index,
            end: index + 1,
            text: "\n".to_owned(),
        })
    }

    fn insert_paragraph_break_from(
        &self,
        context: &crate::EditCtx,
        source: &StorySource,
        story_id: &str,
        (index, paragraph_id): (u32, Option<String>),
    ) -> EditResult<ParagraphBreak> {
        let (story, paragraph) = {
            let txn = self.doc.transact();
            let story = self.story_mut(&txn, story_id)?;
            let final_pilcrow = final_pilcrow_index(&story, &txn)?;
            if index > final_pilcrow {
                return Err(EditError::OutOfBounds {
                    index,
                    length: final_pilcrow,
                });
            }
            let (offset, properties, sources) = paragraph_projections(&story, &txn, story_id)
                .into_iter()
                .find(|(offset, _, _)| *offset >= index)
                .unwrap();
            let has_fields = map_string(&properties, &txn, PARA_ID)
                .is_some_and(|id| source.fields.contains(&id))
                || matches!(
                    properties.get(&txn, "hasFields"),
                    Some(Out::Any(Any::Bool(true)))
                );
            let marker = paragraph_markers(&story, &txn)
                .into_iter()
                .find(|(position, _)| *position == offset)
                .unwrap()
                .1;
            let inherited = if marker == properties {
                None
            } else {
                let sources = serde_json::to_string(&sources)
                    .map_err(|error| EditError::Json(error.to_string()))?;
                Some((marker, sources))
            };
            // A properties-only template keeps source run languages and links out of new text.
            let own_xml = map_string(&properties, &txn, "preservedXml")
                .or_else(|| sources.first().and_then(|source| source.xml.clone()))
                .or_else(|| {
                    let stored = crate::table::storage_key(&txn, story_id).ok()?;
                    let prefix = format!("para:{stored}:");
                    let source_index = |id: &str| id.strip_prefix(&prefix)?.parse::<usize>().ok();
                    let index = match sources.first() {
                        Some(source) => source_index(&source.id),
                        None => source_index(&map_string(&properties, &txn, PARA_ID)?),
                    }?;
                    self.story_source_xml(source, story_id)
                        .ok()?
                        .get(index)
                        .cloned()
                })
                .and_then(|xml| pptx_parse::paragraph_properties_template(&xml).ok());
            let diffs = story.diff(&txn, YChange::identity);
            let (index, _) = whole_characters(&diffs, index, index);
            let attrs = link_in_range(&diffs, index, index, None)
                .map(|mark| Attrs::from([("link".into(), mark)]))
                .unwrap_or_default();
            let paragraph = ParagraphBreak {
                index,
                has_fields,
                properties,
                own_xml,
                inherited,
                attrs,
            };
            (story, paragraph)
        };
        let paragraph_id = paragraph_id.unwrap_or_else(|| self.next_id("para"));
        self.typing_link.take();
        let mut txn = self.transact_for(context);
        let pilcrow = story.insert_embed_with_attributes(
            &mut txn,
            paragraph.index,
            MapPrelim::default(),
            paragraph.attrs.clone(),
        );
        paragraph.fill(&mut txn, &pilcrow, paragraph_id);
        if let Some((marker, _)) = &paragraph.inherited {
            paragraph.inherit(&mut txn, marker);
            paragraph.inherit(&mut txn, &pilcrow);
        }
        drop(txn);
        Ok(paragraph)
    }

    /// Inserts `lines` but the first, which is in front of `index`, each behind a paragraph break of
    /// its own. Leaves the same formatting marks in the same order as one line after the other, since
    /// later edits depend on them. Returns the length of what went in.
    #[cfg(feature = "engine")]
    fn insert_repeated_lines(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        index: u32,
        (lines, ids): (&[&str], &[String]),
        repeated: &RepeatedLines,
    ) -> EditResult<u32> {
        let paragraph = repeated.paragraph.as_ref().unwrap();
        let units = |line: &str| line.encode_utf16().count() as u32;
        let mut content: Vec<Delta<In>> = vec![Delta::Retain(index, None)];
        for line in &lines[1..] {
            content.push(Delta::Inserted(In::Map(MapPrelim::default()), None));
            if !line.is_empty() {
                content.push(Delta::Inserted(In::from(*line), None));
            }
        }
        let mut txn = self.transact_for(context);
        let story = self.story_mut(&txn, story_id)?;
        story.apply_delta(&mut txn, content);
        for (key, value) in repeated.text.iter().flatten() {
            let mut marks: Vec<Delta<In>> = vec![Delta::Retain(index, None)];
            for line in &lines[1..] {
                marks.push(Delta::Retain(1, None));
                if !line.is_empty() {
                    let attrs = Attrs::from([(key.clone(), value.clone())]);
                    marks.push(Delta::Retain(units(line), Some(Box::new(attrs))));
                }
            }
            story.apply_delta(&mut txn, marks);
        }
        let pilcrows = paragraph_markers(&story, &txn);
        let pilcrows = pilcrows.into_iter().filter(|(offset, _)| *offset >= index);
        for ((_, pilcrow), id) in pilcrows.zip(ids) {
            paragraph.fill(&mut txn, &pilcrow, id.clone());
        }
        Ok(lines[1..].iter().map(|line| units(line) + 1).sum())
    }

    pub fn delete_paragraph_break(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        index: u32,
    ) -> EditResult<TextReceipt> {
        let txn = self.transact_for(context);
        let story = self.story_mut(&txn, story_id)?;
        let final_pilcrow = final_pilcrow_index(&story, &txn)?;
        if index >= final_pilcrow {
            return Err(EditError::OutOfBounds {
                index,
                length: final_pilcrow,
            });
        }
        let mut offset = 0;
        let is_pilcrow = story.diff(&txn, YChange::identity).into_iter().any(|diff| {
            let length = out_len(&diff.insert);
            let found = offset == index
                && matches!(
                    diff.insert,
                    Out::YMap(ref map)
                        if map_string(map, &txn, KIND).as_deref() == Some(PILCROW_KIND)
                );
            offset += length;
            found
        });
        if !is_pilcrow {
            return Err(EditError::ParagraphBoundary {
                start: index,
                end: index.saturating_add(1),
            });
        }
        drop(txn);
        self.delete_text_joining_paragraphs(context, story_id, index, index + 1)
    }

    fn remove_replacement_paragraph(
        &self,
        context: &crate::EditCtx,
        story_id: &str,
        index: u32,
        empty_after: bool,
    ) -> EditResult<()> {
        let fields = crate::target::field_paragraphs(&self.package, &self.snapshot()?, story_id);
        let mut txn = self.transact_for(context);
        let story = self.story_mut(&txn, story_id)?;
        let markers = paragraph_markers(&story, &txn);
        let selected = markers
            .iter()
            .position(|(offset, _)| *offset == index)
            .ok_or(EditError::ParagraphBoundary {
                start: index,
                end: index + 1,
            })?;
        let start = selected
            .checked_sub(1)
            .map_or(0, |previous| markers[previous].0 + 1);
        let properties = paragraph_projections(&story, &txn, story_id);
        let empty = if empty_after {
            markers
                .get(selected + 1)
                .is_some_and(|(offset, _)| *offset == index + 1)
        } else {
            start == index
        };
        if !empty
            || selected + 1 >= markers.len()
            || properties[selected..=selected + 1]
                .iter()
                .any(|(_, map, _)| {
                    map_string(map, &txn, PARA_ID).is_some_and(|id| fields.contains(&id))
                        || matches!(map.get(&txn, "hasFields"), Some(Out::Any(Any::Bool(true))))
                })
        {
            return Err(EditError::ParagraphBoundary {
                start: index,
                end: index + 1,
            });
        }
        story.remove_range(&mut txn, index, 1);
        self.typing_link.take();
        Ok(())
    }
}

pub(crate) fn validate_story<T: ReadTxn>(
    story: &TextRef,
    txn: &T,
    story_id: &str,
) -> EditResult<()> {
    let mut offset = 0;
    let mut pilcrows = Vec::new();
    for diff in story.diff(txn, YChange::identity) {
        if let Some(attrs) = diff.attributes.as_deref() {
            if let Some(mark) = attrs.get("link")
                && !matches!(mark, Any::Null)
                && !Link::decode(mark).is_some_and(|link| match &diff.insert {
                    Out::Any(Any::String(_)) => true,
                    Out::YMap(_) => link.has_target(),
                    _ => false,
                })
            {
                return Err(EditError::InvalidState(format!(
                    "story {story_id} has an invalid link"
                )));
            }
            if let Some(kern) = attrs.get("kern")
                && !valid_kern(kern)
            {
                return Err(EditError::InvalidState(format!(
                    "story {story_id} has a kern threshold outside 0-4000pt"
                )));
            }
            if let Some(Any::String(family)) = attrs.get(EAST_ASIAN_FONT_FAMILY) {
                validate_xml_text(family)?;
            }
        }
        let length = out_len(&diff.insert);
        if let Out::YMap(map) = diff.insert {
            if map_string(&map, txn, KIND).as_deref() != Some(PILCROW_KIND) {
                return Err(EditError::InvalidState(format!(
                    "story {story_id} contains a non-pilcrow embed"
                )));
            }
            links::field_links(&map, txn)?;
            pilcrows.push(offset);
        }
        offset += length;
    }
    if pilcrows.last().copied() != story.len(txn).checked_sub(1) {
        return Err(EditError::InvalidState(format!(
            "story {story_id} has no final pilcrow"
        )));
    }
    Ok(())
}

/// A remote `kern` lands in a schema-typed attribute, so it must be a size.
fn valid_kern(value: &Any) -> bool {
    match value {
        Any::Null => true,
        Any::Number(kern) => (0.0..=4_000.0).contains(kern),
        Any::BigInt(kern) => (0..=4_000).contains(kern),
        _ => false,
    }
}

/// The snapshot `snapshot_story` reads back from a story `seed_story` wrote,
/// computed without materializing a scratch document.
pub fn baseline_story(
    story_id: &str,
    body: &TextBody,
    theme: Option<&Theme>,
) -> EditResult<StorySnapshot> {
    let mut paragraphs = Vec::with_capacity(body.paragraphs.len().max(1));
    let mut length = 1_u32;
    if body.paragraphs.is_empty() {
        paragraphs.push(ParagraphSnapshot {
            source_paragraphs: Vec::new(),
            id: format!("para:{story_id}:0"),
            preserved_xml: None,
            alignment: None,
            level: 0,
            bullet_json: None,
            margin_left: None,
            indent: None,
            runs: Vec::new(),
        });
    } else {
        length = 0;
        for (paragraph_index, paragraph) in body.paragraphs.iter().enumerate() {
            let mut runs: Vec<TextRunSnapshot> = Vec::new();
            let mut last_attrs: Option<TextStyle> = None;
            for run in &paragraph.runs {
                if run.text.is_empty() {
                    continue;
                }
                let style = style_from_run_properties(&run.properties, theme);
                // yrs' format-gap cleanup deletes every marker between two
                // identically styled runs, so their text items squash into a
                // single run in the snapshot.
                if last_attrs.as_ref() == Some(&style) {
                    if let Some(last) = runs.last_mut() {
                        last.text.push_str(&run.text);
                    }
                } else {
                    runs.push(TextRunSnapshot {
                        text: run.text.clone(),
                        style: baseline_style(style.clone()),
                    });
                }
                last_attrs = Some(style);
                length += run.text.encode_utf16().count() as u32;
            }
            length += 1;
            let bullet_json = paragraph
                .properties
                .bullet
                .as_ref()
                .map(serde_json::to_string)
                .transpose()
                .map_err(|error| EditError::Json(error.to_string()))?;
            paragraphs.push(ParagraphSnapshot {
                source_paragraphs: Vec::new(),
                id: format!("para:{story_id}:{paragraph_index}"),
                preserved_xml: None,
                alignment: paragraph.properties.alignment.clone(),
                level: paragraph.properties.level,
                bullet_json,
                margin_left: None,
                indent: None,
                runs,
            });
        }
    }
    Ok(StorySnapshot {
        id: story_id.to_owned(),
        length,
        paragraphs,
    })
}

/// Attribute reads drop non-finite numbers, so the snapshot applies the same
/// normalization the seeded `Any::Number` attributes go through.
fn baseline_style(style: TextStyle) -> TextStyle {
    TextStyle {
        font_size_pt: style.font_size_pt.filter(|value| value.is_finite()),
        spacing_pt: style.spacing_pt.filter(|value| value.is_finite()),
        baseline_pct: style.baseline_pct.filter(|value| value.is_finite()),
        kern_pt: style.kern_pt.filter(|value| value.is_finite()),
        ..style
    }
}

fn visible_runs<T: ReadTxn>(
    story: &TextRef,
    txn: &T,
) -> impl Iterator<Item = (Diff<YChange>, bool)> {
    let mut previous = None;
    story
        .diff(txn, YChange::identity)
        .into_iter()
        .map(move |mut diff| {
            let merge = if matches!(diff.insert, Out::Any(Any::String(_))) {
                if let Some(attrs) = diff.attributes.as_mut() {
                    attrs.remove("link");
                    if attrs.is_empty() {
                        diff.attributes = None;
                    }
                }
                let merge = previous.as_ref() == Some(&diff.attributes);
                previous = Some(diff.attributes.clone());
                merge
            } else {
                previous = None;
                false
            };
            (diff, merge)
        })
}

pub(crate) fn snapshot_story<T: ReadTxn>(
    story: &TextRef,
    txn: &T,
    story_id: &str,
) -> EditResult<StorySnapshot> {
    validate_story(story, txn, story_id)?;
    let mut paragraphs = Vec::new();
    let mut runs: Vec<TextRunSnapshot> = Vec::new();
    let storage_key = crate::table::storage_key(txn, story_id)?;
    let projections = paragraph_projections(story, txn, story_id);
    for (diff, merge) in visible_runs(story, txn) {
        match diff.insert {
            Out::Any(Any::String(text)) if merge => runs.last_mut().unwrap().text.push_str(&text),
            Out::Any(Any::String(text)) => runs.push(TextRunSnapshot {
                text: text.to_string(),
                style: style_from_attrs(diff.attributes.as_deref()),
            }),
            Out::YMap(_) => {
                let (_, map, sources) = &projections[paragraphs.len()];
                if runs.is_empty()
                    && let Some(json) = map_string(map, txn, "emptyStyleJson")
                {
                    runs.push(TextRunSnapshot {
                        text: String::new(),
                        style: serde_json::from_str(&json)
                            .map_err(|error| EditError::InvalidState(error.to_string()))?,
                    });
                }
                paragraphs.push(ParagraphSnapshot {
                    source_paragraphs: sources
                        .iter()
                        .map(|source| ParagraphSource {
                            id: crate::table::project_paragraph_id(
                                &source.id,
                                &storage_key,
                                story_id,
                            ),
                            xml: source.xml.clone(),
                        })
                        .collect(),
                    id: crate::table::project_paragraph_id(
                        &map_string(map, txn, PARA_ID).unwrap_or_default(),
                        &storage_key,
                        story_id,
                    ),
                    preserved_xml: map_string(map, txn, "preservedXml"),
                    alignment: map_string(map, txn, "alignment"),
                    level: map_number(map, txn, "level").unwrap_or_default() as u32,
                    bullet_json: map_string(map, txn, "bulletJson"),
                    margin_left: map_number(map, txn, "marginLeft").map(|value| value as i64),
                    indent: map_number(map, txn, "indent").map(|value| value as i64),
                    runs: std::mem::take(&mut runs),
                });
            }
            _ => {}
        }
    }
    Ok(StorySnapshot {
        id: story_id.to_owned(),
        length: story.len(txn),
        paragraphs,
    })
}

pub(crate) fn story_ref<T: ReadTxn>(txn: &T, story_id: &str) -> EditResult<TextRef> {
    if story_id.starts_with("cell:") {
        return Err(EditError::StoryNotFound(story_id.into()));
    }
    let key = crate::table::storage_key(txn, story_id)?;
    txn.get_map(STORIES)
        .and_then(|stories| stories.get(txn, &key))
        .and_then(|value| value.cast::<TextRef>().ok())
        .ok_or_else(|| EditError::StoryNotFound(story_id.to_owned()))
}

impl DeckSession {
    fn story_mut<T: ReadTxn>(&self, txn: &T, story_id: &str) -> EditResult<TextRef> {
        let story = story_ref(txn, story_id)?;
        self.story_owners
            .owner(txn, story_id)?
            .ok_or_else(|| EditError::StoryNotFound(story_id.to_owned()))?;
        Ok(story)
    }
}

fn final_pilcrow_index<T: ReadTxn>(story: &TextRef, txn: &T) -> EditResult<u32> {
    validate_story(story, txn, "requested")?;
    Ok(story.len(txn) - 1)
}

/// `start..end` widened to whole characters; a place inside one moves to its front. yrs inserts
/// and cuts between the two UTF-16 units of a character, and numbers what follows wrongly.
fn whole_characters(diffs: &[Diff<YChange>], start: u32, end: u32) -> (u32, u32) {
    let inside = |index: u32| {
        let mut offset = 0;
        diffs.iter().any(|diff| {
            let from = offset;
            offset += out_len(&diff.insert);
            let Out::Any(Any::String(text)) = &diff.insert else {
                return false;
            };
            (from..offset).contains(&index)
                && text
                    .encode_utf16()
                    .nth((index - from) as usize)
                    .is_some_and(|unit| (0xDC00..0xE000).contains(&unit))
        })
    };
    let first = start - u32::from(inside(start));
    if start == end {
        (first, first)
    } else {
        (first, end + u32::from(inside(end)))
    }
}

/// Whether a link stands in `start..end`, or right in front of it or behind it.
#[cfg(feature = "engine")]
fn link_beside(diffs: &[Diff<YChange>], start: u32, end: u32) -> bool {
    let mut offset = 0;
    diffs.iter().any(|diff| {
        let from = offset;
        offset += out_len(&diff.insert);
        let link = diff.attributes.as_ref().and_then(|it| it.get("link"));
        from <= end && offset >= start && link.is_some()
    })
}

#[cfg(feature = "engine")]
fn attributes_at<T: ReadTxn>(story: &TextRef, txn: &T, index: u32) -> Attrs {
    let mut offset = 0;
    for diff in story.diff(txn, YChange::identity) {
        offset += out_len(&diff.insert);
        if index < offset {
            return diff.attributes.map(|attrs| *attrs).unwrap_or_default();
        }
    }
    Attrs::default()
}

fn check_text_bounds<T: ReadTxn>(story: &TextRef, txn: &T, start: u32, end: u32) -> EditResult<()> {
    let length = story.len(txn);
    if start > end || end > length {
        return Err(EditError::OutOfBounds {
            index: end.max(start),
            length,
        });
    }
    Ok(())
}

/// Whether a paragraph-level edit over `start..end` touches the paragraph spanning
/// `paragraph_start..=pilcrow`. A collapsed caret picks the paragraph it sits in; a range
/// stopping at a paragraph start does not.
pub(crate) fn selects_paragraph(start: u32, end: u32, paragraph_start: u32, pilcrow: u32) -> bool {
    start <= pilcrow && (end > paragraph_start || (start == end && start >= paragraph_start))
}

/// The pilcrow of every paragraph the range touches, as [`selects_paragraph`] decides.
fn selected_pilcrows<T: ReadTxn>(
    story: &TextRef,
    txn: &T,
    story_id: &str,
    start: u32,
    end: u32,
) -> Vec<MapRef> {
    let start = start.min(story.len(txn).saturating_sub(1));
    let mut pilcrows = Vec::new();
    let mut paragraph_start = 0;
    for (offset, map, _) in paragraph_projections(story, txn, story_id) {
        if selects_paragraph(start, end, paragraph_start, offset) {
            pilcrows.push(map);
        }
        paragraph_start = offset + 1;
    }
    pilcrows
}

fn paragraph_markers<T: ReadTxn>(story: &TextRef, txn: &T) -> Vec<(u32, MapRef)> {
    markers_in(&story.diff(txn, YChange::identity))
}

fn markers_in(diffs: &[Diff<YChange>]) -> Vec<(u32, MapRef)> {
    let mut markers = Vec::new();
    let mut offset = 0;
    for diff in diffs {
        if let Out::YMap(map) = &diff.insert {
            markers.push((offset, map.clone()));
        }
        offset += out_len(&diff.insert);
    }
    markers
}

/// The literal strike of the run text typed at `index` joins: the text before the
/// caret in its paragraph, else the text after it.
fn strike_beside(diffs: &[Diff<YChange>], index: u32) -> Option<String> {
    let mut offset = 0;
    for diff in diffs {
        let length = out_len(&diff.insert);
        if index <= offset + length {
            if matches!(diff.insert, Out::Any(Any::String(_))) {
                return diff
                    .attributes
                    .as_deref()
                    .and_then(|attrs| any_string(attrs.get("strike")));
            }
            if index == offset {
                return None;
            }
        }
        offset += length;
    }
    None
}

fn source_paragraphs<T: ReadTxn>(map: &MapRef, txn: &T) -> Vec<ParagraphSource> {
    map_string(map, txn, "sourceParagraphs")
        .and_then(|json| serde_json::from_str(&json).ok())
        .unwrap_or_default()
}

fn paragraph_projections<T: ReadTxn>(
    story: &TextRef,
    txn: &T,
    story_id: &str,
) -> Vec<(u32, MapRef, Vec<ParagraphSource>)> {
    let storage_key = crate::table::storage_key(txn, story_id).unwrap_or_else(|_| story_id.into());
    let story_id = storage_key.as_str();
    let markers = paragraph_markers(story, txn);
    let mut result: Vec<_> = markers
        .iter()
        .map(|(offset, map)| {
            let sources = if map.contains_key(txn, "sourceParagraphs") {
                source_paragraphs(map, txn)
            } else {
                Vec::new()
            };
            (*offset, map.clone(), sources)
        })
        .collect();
    let mut joins = paragraph_join_records(story, txn, &markers);
    let superseded: std::collections::HashSet<_> = joins
        .iter()
        .flat_map(|(_, _, map)| match map.get(txn, "joinSupersedes") {
            Some(Out::Any(Any::Array(keys))) => keys
                .iter()
                .filter_map(|key| match key {
                    Any::String(key) => Some(key.to_string()),
                    _ => None,
                })
                .collect::<Vec<_>>(),
            _ => Vec::new(),
        })
        .collect();
    joins.retain(|(_, key, _)| !superseded.contains(key));
    joins.sort_by_key(|(offset, key, map)| {
        (
            *offset,
            source_paragraphs(map, txn).first().and_then(|source| {
                source
                    .id
                    .strip_prefix(&format!("para:{story_id}:"))?
                    .parse::<usize>()
                    .ok()
            }),
            key.clone(),
        )
    });
    let mut projected = vec![false; result.len()];
    for (offset, _, map) in joins {
        let Some(index) = markers.iter().position(|(index, _)| *index >= offset) else {
            continue;
        };
        if !projected[index] {
            result[index].1 = map.clone();
            projected[index] = true;
        }
        for source in source_paragraphs(&map, txn) {
            if !result[index]
                .2
                .iter()
                .any(|previous| previous.id == source.id)
            {
                result[index].2.push(source);
            }
        }
    }
    result
}

pub(crate) fn materialize_paragraph_joins(
    target: &TextRef,
    txn: &mut TransactionMut<'_>,
    source_id: &str,
) -> EditResult<()> {
    let source = story_ref(txn, source_id)?;
    let markers = paragraph_markers(&source, txn);
    if paragraph_join_records(&source, txn, &markers).is_empty() {
        return Ok(());
    }
    let projections = paragraph_projections(&source, txn, source_id);
    for ((_, target), (_, properties, sources)) in
        paragraph_markers(target, txn).into_iter().zip(projections)
    {
        let values: Vec<_> = properties
            .iter(txn)
            .filter_map(|(key, value)| match value {
                Out::Any(value) if !matches!(key, "joinPosition" | "joinSupersedes") => {
                    Some((key.to_owned(), value))
                }
                _ => None,
            })
            .collect();
        target.clear(txn);
        for (key, value) in values {
            target.insert(txn, key, value);
        }
        if !sources.is_empty() {
            let json = serde_json::to_string(&sources)
                .map_err(|error| EditError::Json(error.to_string()))?;
            target.insert(txn, "sourceParagraphs", json);
        }
    }
    Ok(())
}

fn paragraph_join_records<T: ReadTxn>(
    story: &TextRef,
    txn: &T,
    markers: &[(u32, MapRef)],
) -> Vec<(u32, String, MapRef)> {
    let Some((_, last)) = markers.last() else {
        return Vec::new();
    };
    let branch = BranchPtr::from(<TextRef as AsRef<Branch>>::as_ref(story));
    last.iter(txn)
        .filter_map(|(key, value)| {
            if !key.starts_with("join:") {
                return None;
            }
            let Out::YMap(map) = value else { return None };
            let Some(Out::Any(Any::Buffer(bytes))) = map.get(txn, "joinPosition") else {
                return None;
            };
            let position = StickyIndex::decode_v1(&bytes).ok()?.get_offset(txn)?;
            (position.branch == branch).then(|| (position.index, key.to_owned(), map))
        })
        .collect()
}

fn paragraph_text_segments<T: ReadTxn>(
    story: &TextRef,
    txn: &T,
    start: u32,
    end: u32,
) -> Vec<(usize, u32, u32)> {
    let mut segments = Vec::new();
    let mut paragraph_index = 0;
    let mut paragraph_start = 0;
    let mut offset = 0;
    for diff in story.diff(txn, YChange::identity) {
        let item_length = out_len(&diff.insert);
        if matches!(diff.insert, Out::YMap(_)) {
            let segment_start = start.max(paragraph_start);
            let segment_end = end.min(offset);
            if segment_start < segment_end {
                segments.push((paragraph_index, segment_start, segment_end));
            }
            paragraph_start = offset + item_length;
            paragraph_index += 1;
        }
        offset += item_length;
    }
    segments
}

fn text_in_range(diffs: &[Diff<YChange>], start: u32, end: u32) -> String {
    let mut output = String::new();
    let mut offset = 0;
    for (at, diff) in diffs.iter().enumerate() {
        let length = out_len(&diff.insert);
        if let Out::Any(Any::String(ref text)) = diff.insert {
            let overlap_start = start.saturating_sub(offset).min(length);
            let overlap_end = end.saturating_sub(offset).min(length);
            if overlap_end > overlap_start {
                let utf16 = text.encode_utf16().collect::<Vec<_>>();
                output.push_str(&String::from_utf16_lossy(
                    &utf16[overlap_start as usize..overlap_end as usize],
                ));
            }
        } else if matches!(diff.insert, Out::YMap(_))
            && start <= offset
            && offset < end
            && at + 1 < diffs.len()
        {
            output.push('\n');
        }
        offset += length;
        if offset >= end {
            break;
        }
    }
    output
}

const EAST_ASIAN_FONT_FAMILY: &str = "eastAsianFontFamily";

pub(crate) fn uses_east_asian_slot(text: &str) -> bool {
    !text.is_ascii()
        && ooxml_text::font_slot_characters(text, false, false).any(|(_, slot)| slot == 2)
}

pub(crate) fn story_east_asian_fonts_by_id<T: ReadTxn>(
    txn: &T,
    story_id: &str,
) -> EditResult<Vec<Vec<Option<String>>>> {
    let story = story_ref(txn, story_id)?;
    Ok(story_east_asian_fonts(&story, txn))
}

pub(crate) fn story_east_asian_fonts<T: ReadTxn>(
    story: &TextRef,
    txn: &T,
) -> Vec<Vec<Option<String>>> {
    let mut paragraphs = Vec::new();
    let mut runs = Vec::new();
    for (diff, merge) in visible_runs(story, txn) {
        match diff.insert {
            Out::Any(Any::String(_)) if merge => continue,
            Out::Any(Any::String(_)) => runs.push(
                diff.attributes
                    .as_deref()
                    .and_then(|attrs| any_string(attrs.get(EAST_ASIAN_FONT_FAMILY))),
            ),
            Out::YMap(map) => {
                if runs.is_empty() && map_string(&map, txn, "emptyStyleJson").is_some() {
                    runs.push(None);
                }
                paragraphs.push(std::mem::take(&mut runs));
            }
            _ => {}
        }
    }
    paragraphs
}

fn replacement_links(
    marks: &links::ParagraphLinks,
    old: &[(char, &TextStyle)],
    draft: &[(char, &TextStyle)],
    changed: std::ops::Range<usize>,
    inserted: std::ops::Range<usize>,
    mut at: u32,
) -> Vec<(u32, u32, Any)> {
    if marks.spans.is_empty() {
        return Vec::new();
    }
    let text: String = old.iter().map(|(ch, _)| *ch).collect();
    let links = marks.characters(&text);
    let replacement = replacement_link(&links, changed.start, changed.end);
    let donor = if changed.is_empty() {
        changed.start.saturating_sub(1)
    } else {
        changed.start
    };
    let suffix = old.len() - changed.end;
    let mut ranges: Vec<(u32, u32, Any)> = Vec::new();
    for i in inserted {
        let (link, from) = if i < changed.start {
            (&links[i], i)
        } else if i >= draft.len() - suffix {
            let from = old.len() - (draft.len() - i);
            (&links[from], from)
        } else {
            (&replacement, donor)
        };
        let end = at + draft[i].0.len_utf16() as u32;
        if let Some(link) = link {
            let link = Link::with_color(
                link,
                draft[i].1.color.as_deref(),
                old[from].1.color.as_deref(),
            );
            if let Some((_, last, value)) = ranges.last_mut()
                && *last == at
                && *value == link
            {
                *last = end;
            } else {
                ranges.push((at, end, link));
            }
        }
        at = end;
    }
    ranges
}

fn replacement_link(links: &[Option<Any>], start: usize, end: usize) -> Option<Any> {
    if start == end {
        let left = links.get(start.checked_sub(1)?)?.as_ref()?;
        return Link::same_target(left, links.get(end)?.as_ref()?).then(|| left.clone());
    }
    let first = links[start].as_ref()?;
    links[start..end]
        .iter()
        .all(|link| {
            link.as_ref()
                .is_some_and(|mark| Link::same_target(first, mark))
        })
        .then(|| first.clone())
}

fn color_at(diffs: &[Diff<YChange>], index: u32) -> Option<&str> {
    let mut offset = 0;
    for diff in diffs {
        offset += out_len(&diff.insert);
        if index < offset {
            return match diff.attributes.as_ref()?.get("color")? {
                Any::String(color) => Some(color),
                _ => None,
            };
        }
    }
    None
}

pub(crate) fn link_color_changes<T: ReadTxn>(
    story: &TextRef,
    txn: &T,
    start: u32,
    end: u32,
    color: &str,
) -> Vec<(u32, u32, Any)> {
    let mut offset = 0;
    let mut ranges = Vec::new();
    for diff in story.diff(txn, YChange::identity) {
        let next = offset + out_len(&diff.insert);
        let (from, to) = (start.max(offset), end.min(next));
        if from < to
            && matches!(diff.insert, Out::Any(Any::String(_)))
            && let Some(mark) = diff.attributes.as_ref().and_then(|attrs| attrs.get("link"))
        {
            let changed = Link::with_color(mark, Some(color), None);
            if changed != *mark {
                ranges.push((from, to, changed));
            }
        }
        if next >= end {
            break;
        }
        offset = next;
    }
    ranges
}

fn link_in_range(
    diffs: &[Diff<YChange>],
    start: u32,
    end: u32,
    color: Option<&str>,
) -> Option<Any> {
    let caret = start == end;
    let (start, end) = if caret {
        (start.checked_sub(1)?, end.checked_add(1)?)
    } else {
        (start, end)
    };
    let mut offset = 0;
    let mut mark = None;
    for diff in diffs {
        let next = offset + out_len(&diff.insert);
        if next > start && offset < end {
            if !matches!(diff.insert, Out::Any(Any::String(_))) {
                return None;
            }
            let current = diff.attributes.as_ref()?.get("link")?;
            let first = *mark.get_or_insert(current);
            if first != current {
                let left = Link::decode(first)?;
                let right = Link::decode(current)?;
                if left.target() != right.target() {
                    return None;
                }
                if caret && left.keeps_color() != right.keeps_color() {
                    let (flagged, plain, at) = if left.keeps_color() {
                        (first, current, start)
                    } else {
                        (current, first, offset)
                    };
                    let stored = color_at(diffs, at);
                    let matches = color.zip(stored).is_some_and(|(new, old)| {
                        new.trim_start_matches('#')
                            .eq_ignore_ascii_case(old.trim_start_matches('#'))
                    });
                    mark = Some(if matches { flagged } else { plain });
                }
            }
        }
        if next >= end {
            return mark
                .filter(|value| Link::decode(value).is_some_and(|link| link.has_target()))
                .cloned();
        }
        offset = next;
    }
    None
}

pub(crate) fn set_link(
    story: &TextRef,
    txn: &mut TransactionMut<'_>,
    index: u32,
    text: &str,
    link: Option<Any>,
) {
    story.format(
        txn,
        index,
        text.encode_utf16().count() as u32,
        Attrs::from([(Arc::from("link"), link.unwrap_or(Any::Null))]),
    );
}

fn font_at(diffs: &[Diff<YChange>], index: u32) -> Option<(Option<&str>, Option<&str>)> {
    let mut offset = 0;
    for diff in diffs {
        let length = out_len(&diff.insert);
        if index < offset + length {
            if matches!(diff.insert, Out::Any(Any::String(_))) {
                let attrs = diff.attributes.as_deref();
                let font = |key| match attrs.and_then(|attrs| attrs.get(key)) {
                    Some(Any::String(value)) => Some(value.as_ref()),
                    _ => None,
                };
                return Some((font("fontFamily"), font(EAST_ASIAN_FONT_FAMILY)));
            }
            return None;
        }
        offset += length;
    }
    None
}

fn inserted_east_asian_font<'a>(
    anchor: Option<(Option<&str>, Option<&'a str>)>,
    family: Option<&'a str>,
    uses_east_asian: impl FnOnce() -> bool,
) -> Option<&'a str> {
    let family = family?;
    let (anchor_latin, anchor_east_asian) = anchor?;
    if anchor_latin == Some(family) {
        anchor_east_asian
    } else {
        uses_east_asian().then_some(family)
    }
}

pub(crate) fn insert_styled_text(
    story: &TextRef,
    txn: &mut TransactionMut<'_>,
    index: u32,
    text: &str,
    style: &TextStyle,
    inherit_strike: bool,
    east_asian_font_family: Option<&str>,
) {
    story.insert(txn, index, text);
    let length = text.encode_utf16().count() as u32;
    for (key, value) in style_values(style) {
        if key == "strike" && inherit_strike && style.strike.is_none() {
            continue;
        }
        story.format(txn, index, length, Attrs::from([(Arc::from(key), value)]));
    }
    let east_asian = east_asian_font_family.map(Any::from).unwrap_or(Any::Null);
    story.format(
        txn,
        index,
        length,
        Attrs::from([(Arc::from(EAST_ASIAN_FONT_FAMILY), east_asian)]),
    );
}

fn style_values(style: &TextStyle) -> [(&'static str, Any); 11] {
    [
        ("bold", style.bold.map(Any::Bool).unwrap_or(Any::Null)),
        ("italic", style.italic.map(Any::Bool).unwrap_or(Any::Null)),
        (
            "fontSize",
            style.font_size_pt.map(Any::Number).unwrap_or(Any::Null),
        ),
        (
            "color",
            style.color.as_deref().map(Any::from).unwrap_or(Any::Null),
        ),
        (
            "fontFamily",
            style
                .font_family
                .as_deref()
                .map(Any::from)
                .unwrap_or(Any::Null),
        ),
        (
            "underline",
            style
                .underline
                .as_deref()
                .map(Any::from)
                .unwrap_or(Any::Null),
        ),
        (
            "strike",
            style.strike.as_deref().map(Any::from).unwrap_or(Any::Null),
        ),
        (
            "spacing",
            style.spacing_pt.map(Any::Number).unwrap_or(Any::Null),
        ),
        (
            "baseline",
            style.baseline_pct.map(Any::Number).unwrap_or(Any::Null),
        ),
        ("kern", style.kern_pt.map(Any::Number).unwrap_or(Any::Null)),
        (
            "caps",
            style
                .caps
                .map(|caps| Any::from(caps.as_attribute()))
                .unwrap_or(Any::Null),
        ),
    ]
}

fn patch_values(patch: &TextStylePatch) -> [(&'static str, Option<Any>); 9] {
    [
        ("bold", patch.bold.map(Any::Bool)),
        ("italic", patch.italic.map(Any::Bool)),
        ("fontSize", patch.font_size_pt.map(Any::Number)),
        ("color", patch.color.as_deref().map(Any::from)),
        ("fontFamily", patch.font_family.as_deref().map(Any::from)),
        ("underline", patch.underline.as_deref().map(Any::from)),
        ("strike", patch.strike.as_deref().map(Any::from)),
        ("spacing", patch.spacing_pt.map(Any::Number)),
        ("baseline", patch.baseline_pct.map(Any::Number)),
    ]
}

pub fn style_from_run_properties(properties: &RunProperties, theme: Option<&Theme>) -> TextStyle {
    TextStyle {
        bold: properties.bold,
        italic: properties.italic,
        font_size_pt: properties.font_size_pt,
        color: resolve_color_value_to_hex_with_theme(properties.color.as_ref(), theme),
        font_family: properties.font_family.clone(),
        underline: properties.underline.clone(),
        strike: properties.strike.clone(),
        spacing_pt: properties.spacing_pt,
        baseline_pct: properties.baseline_pct,
        kern_pt: properties.kern_pt,
        caps: properties.caps,
    }
}

pub(crate) fn style_from_attrs(attrs: Option<&Attrs>) -> TextStyle {
    TextStyle {
        bold: attrs.and_then(|attrs| any_bool(attrs.get("bold"))),
        italic: attrs.and_then(|attrs| any_bool(attrs.get("italic"))),
        font_size_pt: attrs.and_then(|attrs| any_number(attrs.get("fontSize"))),
        color: attrs.and_then(|attrs| any_string(attrs.get("color"))),
        font_family: attrs.and_then(|attrs| any_string(attrs.get("fontFamily"))),
        underline: attrs.and_then(|attrs| any_string(attrs.get("underline"))),
        strike: attrs.and_then(|attrs| any_string(attrs.get("strike"))),
        spacing_pt: attrs.and_then(|attrs| any_number(attrs.get("spacing"))),
        baseline_pct: attrs.and_then(|attrs| any_number(attrs.get("baseline"))),
        kern_pt: attrs.and_then(|attrs| any_number(attrs.get("kern"))),
        caps: attrs
            .and_then(|attrs| any_string(attrs.get("caps")))
            .as_deref()
            .and_then(TextCaps::from_attribute),
    }
}

fn any_bool(value: Option<&Any>) -> Option<bool> {
    match value {
        Some(Any::Bool(value)) => Some(*value),
        _ => None,
    }
}

fn any_number(value: Option<&Any>) -> Option<f64> {
    match value {
        Some(Any::Number(value)) if value.is_finite() => Some(*value),
        Some(Any::BigInt(value)) => Some(*value as f64),
        _ => None,
    }
}

fn any_string(value: Option<&Any>) -> Option<String> {
    match value {
        Some(Any::String(value)) => Some(value.to_string()),
        _ => None,
    }
}

fn map_string<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> Option<String> {
    match map.get(txn, key) {
        Some(Out::Any(Any::String(value))) => Some(value.to_string()),
        _ => None,
    }
}

fn map_number<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> Option<f64> {
    match map.get(txn, key) {
        Some(Out::Any(Any::Number(value))) if value.is_finite() => Some(value),
        Some(Out::Any(Any::BigInt(value))) => Some(value as f64),
        _ => None,
    }
}

fn out_len(value: &Out) -> u32 {
    match value {
        Out::Any(Any::String(value)) => value.encode_utf16().count() as u32,
        _ => 1,
    }
}
