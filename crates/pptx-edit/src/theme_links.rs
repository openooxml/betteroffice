//! The theme colours and fonts that text keeps while its style shows resolved values.

use std::ops::Range;

use ooxml_drawingml::{
    ColorValue, Theme, resolve_color_value_to_hex_with_theme, resolve_theme_font_ref,
};
use pptx_parse::{GraphicFrameData, PptxPackage, ShapeNode, TextBody, TextRun};
use yrs::types::Attrs;
use yrs::types::text::{Diff, YChange};
use yrs::{Any, Map, Out, ReadTxn, Text, TextRef, Transact, TransactionMut, WriteTxn};

use crate::deck::{map_string, valid_scheme_color};
use crate::links;
use crate::story::{baseline_story, paragraph_offsets, story_ref};
use crate::{DeckSession, EditResult, META, MIGRATE_ORIGIN, TextStyle};

pub(crate) const THEME_COLOR: &str = "themeColor";
/// The mark an emptied paragraph keeps for the next text typed into it.
pub(crate) const EMPTY_THEME_COLOR: &str = "emptyThemeColor";
const FILLED: &str = "themeColorsFilled";
const LIMIT: usize = 2048;

/// The mark for `color`, valid while the run still shows `hex`.
pub(crate) fn color_mark(color: Option<&ColorValue>, hex: Option<&str>) -> Option<Any> {
    let color = color.filter(|color| valid_scheme_color(color))?;
    let json = serde_json::to_string(&(hex?, color)).ok()?;
    (json.len() <= LIMIT).then(|| json.into())
}

/// What stands behind the colour a run shows.
#[derive(Clone, PartialEq)]
pub(crate) enum TextColor {
    Theme(ColorValue),
    /// Chosen as it is, even where it equals the theme colour.
    Fixed,
}

/// The mark for text whose colour was chosen, in a document that keeps theme colours.
pub(crate) fn fixed_mark<T: ReadTxn>(txn: &T, hex: &str) -> Option<Any> {
    filled(txn).then(|| serde_json::json!([hex, null]).to_string().into())
}

/// What is known about a run's `color`, unless that was set to another value since.
pub(crate) fn text_color(attrs: &Attrs) -> Option<TextColor> {
    match (attrs.get(THEME_COLOR)?, attrs.get("color")?) {
        (Any::String(mark), Any::String(color)) => decode(mark, color),
        _ => None,
    }
}

fn decode(mark: &str, color: &str) -> Option<TextColor> {
    if mark.len() > LIMIT {
        return None;
    }
    let (hex, value) = serde_json::from_str::<(String, Option<ColorValue>)>(mark).ok()?;
    if !same_color(&hex, color) {
        return None;
    }
    match value {
        Some(value) => valid_scheme_color(&value).then_some(TextColor::Theme(value)),
        None => Some(TextColor::Fixed),
    }
}

pub(crate) fn same_color(left: &str, right: &str) -> bool {
    left.trim_start_matches('#')
        .eq_ignore_ascii_case(right.trim_start_matches('#'))
}

pub(crate) fn set_theme_color(
    story: &TextRef,
    txn: &mut TransactionMut<'_>,
    index: u32,
    text: &str,
    mark: Option<Any>,
) {
    story.format(
        txn,
        index,
        text.encode_utf16().count() as u32,
        Attrs::from([(THEME_COLOR.into(), mark.unwrap_or(Any::Null))]),
    );
}

/// Writes the mark of a source run that was just seeded at `index`.
pub(crate) fn seed_color(
    story: &TextRef,
    txn: &mut TransactionMut<'_>,
    index: u32,
    run: &TextRun,
    style: &TextStyle,
) {
    let mark = color_mark(run.properties.color.as_ref(), style.color.as_deref());
    if mark.is_some() && !filled(txn) {
        txn.get_or_insert_map(META).insert(txn, FILLED, true);
    }
    set_theme_color(story, txn, index, &run.text, mark);
}

/// Whether theme colours were written when the document was made or its source was attached.
pub(crate) fn filled<T: ReadTxn>(txn: &T) -> bool {
    matches!(
        txn.get_map(META).and_then(|meta| meta.get(txn, FILLED)),
        Some(Out::Any(Any::Bool(true)))
    )
}

pub(crate) fn is_themed(body: &TextBody) -> bool {
    body.paragraphs
        .iter()
        .flat_map(|paragraph| &paragraph.runs)
        .any(|run| {
            run.properties
                .color
                .as_ref()
                .is_some_and(valid_scheme_color)
        })
}

fn has_themed_text(shapes: &[ShapeNode]) -> bool {
    shapes.iter().any(|shape| match shape {
        ShapeNode::Shape(shape) => shape.text.as_ref().is_some_and(is_themed),
        ShapeNode::Group(group) => has_themed_text(&group.children),
        ShapeNode::GraphicFrame(frame) => match &frame.data {
            GraphicFrameData::Table(table) => table
                .rows
                .iter()
                .flat_map(|row| &row.cells)
                .any(|cell| is_themed(&cell.text)),
            _ => false,
        },
        ShapeNode::Picture(_) => false,
    })
}

/// Marks the paragraphs of a document stored without theme colours that still equal the source.
pub(crate) fn import_source(session: &DeckSession, package: &PptxPackage) -> EditResult<()> {
    if filled(&session.doc.transact())
        || !package
            .slides
            .iter()
            .any(|slide| has_themed_text(&slide.shapes))
    {
        return Ok(());
    }
    let mut patches = Vec::new();
    for slide in &session.snapshot()?.slides {
        let path = slide.source_part_path.as_deref();
        let Some(part) = crate::deck::source_slide(package, path) else {
            continue;
        };
        let theme = pptx_parse::slide_theme(package, path, slide.layout_part_path.as_deref());
        links::visit(&slide.shapes, &mut |shape, live| {
            let Some(body) = crate::target::slide_body(part, slide, shape, &live.id) else {
                return Ok(());
            };
            if !is_themed(body) {
                return Ok(());
            }
            let source = baseline_story(&live.id, body, Some(&theme))?;
            let prefix = format!("para:{}:", live.id);
            for (paragraph, start) in live.paragraphs.iter().zip(paragraph_offsets(live)) {
                let Some(index) = paragraph
                    .id
                    .strip_prefix(&prefix)
                    .and_then(|index| index.parse::<usize>().ok())
                    .filter(|&index| {
                        source
                            .paragraphs
                            .get(index)
                            .is_some_and(|source| source.runs == paragraph.runs)
                    })
                else {
                    continue;
                };
                let mut at = start;
                for run in &body.paragraphs[index].runs {
                    let color = run.properties.color.as_ref();
                    let hex = resolve_color_value_to_hex_with_theme(color, Some(&theme));
                    if let Some(mark) = color_mark(color, hex.as_deref()) {
                        patches.push((live.id.clone(), at, run.text.clone(), mark));
                    }
                    at += run.text.encode_utf16().count() as u32;
                }
            }
            Ok(())
        })?;
    }
    if patches.is_empty() {
        return Ok(());
    }
    let mut txn = session.doc.transact_mut_with(MIGRATE_ORIGIN);
    for (id, at, text, mark) in patches {
        let story = story_ref(&txn, &id)?;
        set_theme_color(&story, &mut txn, at, &text, Some(mark));
    }
    txn.get_or_insert_map(META).insert(&mut txn, FILLED, true);
    Ok(())
}

/// The colours of a paragraph, as spans of UTF-8 bytes.
pub(crate) type ParagraphColors = Vec<(usize, Option<TextColor>)>;
pub(crate) type ColorSpans = Vec<ParagraphColors>;

pub(crate) fn has_fixed(spans: &ParagraphColors) -> bool {
    spans
        .iter()
        .any(|(_, color)| *color == Some(TextColor::Fixed))
}

pub(crate) fn color_spans<T: ReadTxn>(story: &TextRef, txn: &T) -> ColorSpans {
    let mut paragraphs = Vec::new();
    let mut spans = ParagraphColors::new();
    for diff in story.diff(txn, YChange::identity) {
        match diff.insert {
            Out::Any(Any::String(text)) => {
                let color = diff.attributes.as_deref().and_then(text_color);
                match spans.last_mut() {
                    Some((length, previous)) if *previous == color => *length += text.len(),
                    _ => spans.push((text.len(), color)),
                }
            }
            Out::YMap(_) => paragraphs.push(std::mem::take(&mut spans)),
            _ => {}
        }
    }
    paragraphs
}

/// A run's mark, while it is valid.
pub(crate) fn mark(attrs: &Attrs) -> Option<Any> {
    text_color(attrs)?;
    attrs.get(THEME_COLOR).cloned()
}

/// The mark of the text a story starts with, or the one its empty first paragraph keeps.
pub(crate) fn first_mark<T: ReadTxn>(story: &TextRef, txn: &T) -> Option<Any> {
    let first = story.diff(txn, YChange::identity).into_iter().next()?;
    match first.insert {
        Out::Any(Any::String(_)) => first.attributes.as_deref().and_then(mark),
        Out::YMap(marker) => map_string(&marker, txn, EMPTY_THEME_COLOR).map(Any::from),
        _ => None,
    }
}

/// The mark of the first of `runs` that shows `color`.
pub(crate) fn mark_for_color<'a>(
    runs: impl Iterator<Item = Option<&'a Attrs>>,
    color: &str,
) -> Option<Any> {
    runs.flatten()
        .filter(|attrs| {
            matches!(attrs.get("color"), Some(Any::String(value)) if same_color(value, color))
        })
        .find_map(mark)
}

/// What inserted text takes over from the theme.
#[derive(Default)]
pub(crate) struct ThemeLinks {
    pub color: Option<Any>,
    /// A theme font reference such as `+mn-lt`.
    pub font: Option<String>,
}

/// The run whose look inserted text continues.
struct Neighbour<'a> {
    attrs: Option<&'a Attrs>,
    adjacent: bool,
}

impl Neighbour<'_> {
    fn string(&self, key: &str) -> Option<&str> {
        match self.attrs?.get(key)? {
            Any::String(value) => Some(value),
            _ => None,
        }
    }
}

/// The neighbour of `range` and the paragraph `range` starts in.
fn neighbour(diffs: &[Diff<YChange>], range: Range<u32>) -> (Option<Neighbour<'_>>, usize) {
    let mut offset = 0;
    let mut paragraph = 0;
    let mut before = None;
    for diff in diffs {
        let (text, length) = match &diff.insert {
            Out::Any(Any::String(text)) => (true, text.encode_utf16().count() as u32),
            _ => (false, 1),
        };
        let end = offset + length;
        if text {
            let found = |adjacent| {
                Some(Neighbour {
                    attrs: diff.attributes.as_deref(),
                    adjacent,
                })
            };
            let inside = offset <= range.start && range.start < end;
            let left = range.is_empty() && offset < range.start && range.start <= end;
            if inside || left {
                return (found(true), paragraph);
            }
            before = found(false);
        } else if offset >= range.start {
            break;
        } else {
            paragraph += 1;
        }
        offset = end;
    }
    (before, paragraph)
}

impl DeckSession {
    /// The theme colour and font that `style`, resolved by the caller, stands for in text
    /// replacing `range`.
    pub(crate) fn theme_links(
        &self,
        story_id: &str,
        range: Range<u32>,
        style: &TextStyle,
    ) -> EditResult<ThemeLinks> {
        let family = style
            .font_family
            .as_deref()
            .filter(|family| !family.starts_with('+'));
        let mut links = ThemeLinks::default();
        if style.color.is_none() && family.is_none() {
            return Ok(links);
        }
        let txn = self.doc.transact();
        let Some((slide_id, shape_id)) = self.story_owners.owner(&txn, story_id)? else {
            return Ok(links);
        };
        let diffs = story_ref(&txn, story_id)?.diff(&txn, YChange::identity);
        let (near, paragraph) = neighbour(&diffs, range);
        let empty = diffs
            .iter()
            .filter_map(|diff| match &diff.insert {
                Out::YMap(marker) => Some(marker),
                _ => None,
            })
            .nth(paragraph)
            .and_then(|marker| map_string(marker, &txn, EMPTY_THEME_COLOR));
        drop(txn);
        let adjacent = near.as_ref().is_some_and(|near| near.adjacent);
        let near_color = near.as_ref().and_then(|near| near.string("color"));
        let near_font = near.as_ref().and_then(|near| near.string("fontFamily"));
        let inherited = std::cell::OnceCell::new();
        let inherited = || {
            inherited.get_or_init(|| {
                self.story_defaults(&slide_id, &shape_id, story_id)
                    .ok()
                    .and_then(|defaults| {
                        let run = defaults.runs.into_iter().nth(paragraph)?;
                        Some((run.unwrap_or_default(), defaults.theme))
                    })
            })
        };
        if let Some(color) = style.color.as_deref() {
            let matches = near_color.is_some_and(|near| same_color(near, color));
            if matches {
                links.color = near.as_ref().and_then(|near| near.attrs).and_then(mark);
            } else if !adjacent
                && let Some(mark) = empty.filter(|mark| decode(mark, color).is_some())
            {
                links.color = Some(mark.into());
            } else if (!adjacent || near_color.is_none())
                && let Some((run, theme)) = inherited()
                && resolve_color_value_to_hex_with_theme(run.color.as_ref(), Some(theme))
                    .is_some_and(|inherited| same_color(&inherited, color))
            {
                links.color = color_mark(run.color.as_ref(), Some(color));
            }
        }
        if let Some(family) = family
            && near_font != Some(family)
            && let Some((run, theme)) = inherited()
        {
            let default = run.font_family.as_deref().unwrap_or("+mn-lt");
            links.font = near_font
                .into_iter()
                .chain((!adjacent || near_font.is_none()).then_some(default))
                .find(|font| is_theme_font(font, family, theme))
                .map(str::to_owned);
        }
        Ok(links)
    }
}

fn is_theme_font(reference: &str, family: &str, theme: &Theme) -> bool {
    reference.starts_with('+') && resolve_theme_font_ref(Some(theme), reference) == family
}
