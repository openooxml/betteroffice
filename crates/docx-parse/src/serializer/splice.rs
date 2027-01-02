//! Story parts written as their source XML with only the paragraphs a save changed re-serialized.

use std::borrow::Cow;
use std::cell::Cell;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::ops::Range;

use crate::block::BlockContent;
use crate::inline::{InlineNode, Run, RunContent};
use crate::notes::Note;
use crate::paragraph::ParagraphContent;
use crate::paragraph_identity::{
    ParagraphOccurrence, Tag, UnusualSpots, attribute, ensure_ignorable, paragraph_occurrences,
    patch_paragraph_ids, tags, unescaped,
};
use crate::shape::Shape;
use crate::xml::parse_javascript_integer_prefix;

use super::context::RecordedParagraphs;
use super::paragraph_ids::{S13SpliceAnchor, S13SplicedPart, S13StayedUnits};
use super::paragraph_patch::NamespaceScopes;
use super::s13::element_span;
use super::table_splice::ChangedTables;
use super::xml_writer::js_number;

const W_NAMESPACE: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/// What the XML written for an unchanged paragraph must agree on with its source XML for the
/// source to stand in for it: the same comment markers in order, at the same text offsets, the
/// same permission markers, the same number of page and column breaks in the paragraph's own
/// runs, and no revision or note ID the source lacks. Source IDs the written XML lacks are kept,
/// as are relationship IDs: the save keeps every source relationship.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
struct Marks {
    comments: Vec<(String, String, usize)>,
    text: usize,
    permissions: Vec<(String, String)>,
    page_breaks: usize,
    column_breaks: usize,
    footnote_refs: usize,
    endnote_refs: usize,
    ids: BTreeMap<(&'static str, String), usize>,
}

impl Marks {
    /// `breaks` is false for a part where some page or column break sits outside a paragraph's
    /// own runs: the editing model may keep such a break with another paragraph, so counts per
    /// paragraph cannot decide there.
    fn admit(&self, written: &Marks, breaks: bool) -> bool {
        self.comments == written.comments
            && self.permissions == written.permissions
            && (!breaks
                || (self.page_breaks == written.page_breaks
                    && self.column_breaks == written.column_breaks))
            && self.footnote_refs >= written.footnote_refs
            && self.endnote_refs >= written.endnote_refs
            && written
                .ids
                .iter()
                .all(|(id, count)| self.ids.get(id).is_some_and(|source| source >= count))
    }

    /// These marks without the comment markers `unloaded` holds. A comment marker takes no
    /// position in the text, so the offsets of the others stay as they are.
    fn without(mut self, unloaded: &CommentKeys) -> Self {
        if !unloaded.is_empty() {
            self.comments.retain(|(name, id, _)| {
                !unloaded.contains(&(name.clone(), canonical_id(id.clone())))
            });
        }
        self
    }
}

/// Run content that takes a position in the text, besides `w:t` and `w:delText` characters.
pub(crate) const POSITIONED: [&str; 19] = [
    "w:tab",
    "w:ptab",
    "w:br",
    "w:cr",
    "w:sym",
    "w:noBreakHyphen",
    "w:softHyphen",
    "w:drawing",
    "w:pict",
    "w:object",
    "w:fldChar",
    "w:footnoteReference",
    "w:endnoteReference",
    "w:footnoteRef",
    "w:endnoteRef",
    "w:separator",
    "w:continuationSeparator",
    "w:annotationRef",
    "m:oMath",
];

/// Whether every page or column break in `xml` is a `w:br` directly in a paragraph's own run,
/// whatever wraps the paragraph. A break under any other element, prefix or namespace binding
/// is one the per-paragraph break counts do not see.
fn breaks_on_own_runs(xml: &str) -> Option<bool> {
    let local = |name: &str| name.rsplit(':').next().unwrap_or(name).to_owned();
    let mut open: Vec<&str> = Vec::new();
    for tag in tags(xml)? {
        if tag.end {
            open.pop();
            continue;
        }
        if local(tag.name) == "br" {
            let typed = tag.attributes.iter().any(|(key, range)| {
                local(key) == "type"
                    && unescaped(xml, range.clone())
                        .is_some_and(|value| value == "page" || value == "column")
            });
            let own = tag.name == "w:br"
                && open.ends_with(&["w:p", "w:r"])
                && !open.iter().any(|name| name.starts_with("mc:"));
            if typed && !own {
                return Some(false);
            }
        }
        if !tag.empty {
            open.push(tag.name);
        }
    }
    Some(true)
}

/// The page or column break `tag`, a `w:br`, makes; like the parser, an unprefixed `type` counts.
fn break_kind(xml: &str, tag: &Tag<'_>) -> Option<&'static str> {
    let value = attribute(tag, "w:type").or_else(|| attribute(tag, "type"))?;
    match unescaped(xml, value)?.as_str() {
        "page" => Some("page"),
        "column" => Some("column"),
        _ => None,
    }
}

/// The page and column breaks at the start of `paragraph`'s content, in order, before any
/// text or other run content but Word's page marker; `None` when it is not a plain `w:p`.
fn leading_breaks(paragraph: &str) -> Option<Vec<&'static str>> {
    let mut kinds = Vec::new();
    let mut open: Vec<&str> = Vec::new();
    let mut skip = 0usize;
    for tag in tags(paragraph)? {
        if skip > 0 {
            if tag.end {
                skip -= 1;
            } else if !tag.empty {
                skip += 1;
            }
            continue;
        }
        if tag.end {
            open.pop();
            continue;
        }
        match (open.as_slice(), tag.name) {
            ([], "w:p") | (["w:p"], "w:r") => {}
            (["w:p"], "w:pPr") | (["w:p", "w:r"], "w:rPr") => {
                skip = usize::from(!tag.empty);
                continue;
            }
            (["w:p", "w:r"], "w:lastRenderedPageBreak") => {}
            (["w:p", "w:r"], "w:br") => match break_kind(paragraph, &tag) {
                Some(kind) => kinds.push(kind),
                None => break,
            },
            ([], _) => return None,
            _ => break,
        }
        if !tag.empty {
            open.push(tag.name);
        }
    }
    Some(kinds)
}

/// Where a run goes at the start of `paragraph`'s content: after its properties, before its first
/// other child or its end tag. The `/>` of an empty `w:p` is the range to replace.
fn content_start(paragraph: &str) -> Option<Range<usize>> {
    let tags = tags(paragraph)?;
    let mut iter = tags.iter();
    let first = iter.next()?;
    if first.name != "w:p" || first.end {
        return None;
    }
    if first.empty {
        return Some(first.range.end - 2..first.range.end);
    }
    let mut next = iter.next()?;
    if next.name == "w:pPr" && !next.end {
        if !next.empty {
            let mut depth = 1usize;
            for tag in iter.by_ref() {
                if tag.end {
                    depth -= 1;
                    if depth == 0 {
                        break;
                    }
                } else if !tag.empty {
                    depth += 1;
                }
            }
        }
        next = iter.next()?;
    }
    Some(next.range.start..next.range.start)
}

/// A source paragraph, the numbers of the breaks that are gone from it, and for each new one in front
/// of it whether it is a page break.
type ToldBreaks = (u32, Vec<u32>, Vec<bool>);

/// A page or column break of a line of the source.
#[doc(hidden)]
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct LineBreak {
    pub page: bool,
    /// Whether nothing of the line stands behind it.
    pub closes: bool,
    /// How many units of its text stand before it, the breaks aside.
    pub at: u32,
    /// The units of the tracked change it stands in, from one place to another.
    pub change: Option<[u32; 2]>,
}

/// What the document holds as one unit of a text, whatever stands in it.
const ONE_UNIT: [&str; 8] = [
    "w:fldSimple",
    "w:sdt",
    "w:drawing",
    "w:pict",
    "w:object",
    "m:oMath",
    "m:oMathPara",
    "mc:AlternateContent",
];

/// The page and column breaks in the runs of `paragraph` itself, with their places in it, and how
/// many units its text has besides them. One in a text box is of a line in there, and one of an
/// alternate may stand for another.
fn line_breaks(paragraph: &str) -> Option<(Vec<(Range<usize>, LineBreak)>, u32)> {
    let mut breaks = Vec::<(Range<usize>, LineBreak)>::new();
    let (mut open, mut wide, mut units, mut previous) = (Vec::<&str>::new(), false, 0u32, 0);
    // How many fields and other single units the place stands in, and how many settings.
    let (mut fields, mut inside, mut properties, mut changes) = (0u32, 0u32, 0u32, Vec::new());
    for tag in tags(paragraph)? {
        if fields + inside == 0 && matches!(open.last(), Some(&"w:t" | &"w:delText")) {
            let text = unescaped(paragraph, previous..tag.range.start)?;
            units += u32::try_from(text.encode_utf16().count()).ok()?;
        }
        previous = tag.range.end;
        let (single, setting) = (ONE_UNIT.contains(&tag.name), tag.name.ends_with("Pr"));
        let change =
            properties == 0 && matches!(tag.name, "w:ins" | "w:del" | "w:moveFrom" | "w:moveTo");
        if tag.end {
            open.pop();
            if tag.name == "w:br" && std::mem::take(&mut wide) {
                breaks.last_mut()?.0.end = tag.range.end;
            }
            if change && let Some((held, from)) = changes.pop() {
                let held = breaks.iter_mut().skip(held);
                held.for_each(|(_, of)| of.change = of.change.or(Some([from, units])));
            }
            properties -= u32::from(setting);
            inside -= u32::from(single);
            units += u32::from(single && fields + inside == 0);
            continue;
        }
        let own = open.last() == Some(&"w:r")
            && !open
                .iter()
                .skip(1)
                .any(|name| matches!(*name, "w:p" | "w:txbxContent") || name.starts_with("mc:"));
        let value = |name| attribute(&tag, name).and_then(|range| unescaped(paragraph, range));
        let kind = own.then(|| value("w:type")).flatten();
        match (tag.name, kind.as_deref()) {
            ("w:br", Some(kind @ ("page" | "column"))) => {
                let of = LineBreak {
                    page: kind == "page",
                    closes: false,
                    at: units,
                    change: None,
                };
                breaks.push((tag.range.clone(), of));
                wide = !tag.empty;
            }
            ("w:fldChar", _) => match value("w:fldCharType").as_deref() {
                Some("begin") => fields += 1,
                // One that began in a line before shows its words in this one too.
                Some("end") if fields > 0 => {
                    fields -= 1;
                    units += u32::from(fields + inside == 0);
                }
                _ => {}
            },
            (name, _) if fields + inside == 0 && properties == 0 => {
                let shown = POSITIONED.contains(&name) || name == "w:commentReference";
                units += u32::from(if single { tag.empty } else { shown });
            }
            _ => {}
        }
        if !tag.empty {
            if change {
                changes.push((breaks.len(), units));
            }
            open.push(tag.name);
            properties += u32::from(setting);
            inside += u32::from(single);
        }
    }
    for (_, of) in &mut breaks {
        of.closes = of.at == units;
    }
    Some((breaks, units))
}

/// The page and column breaks of the line `paragraph`, in order, and how many units its text has
/// besides them.
#[doc(hidden)]
pub fn breaks_of_line(paragraph: &str) -> Option<(Vec<LineBreak>, u32)> {
    let (breaks, units) = line_breaks(paragraph)?;
    Some((breaks.into_iter().map(|(_, of)| of).collect(), units))
}

/// The paragraph `line` with its breaks as `told`, see [`source_with_told_breaks`].
pub(super) fn line_with_told_breaks(line: &str, (_, gone, ahead): &ToldBreaks) -> Option<String> {
    source_with_told_breaks(line, &[(0, gone.clone(), ahead.clone())])
}

/// Gives each of the `patched` paragraphs that is written from the one in front of it, as `fronts`
/// says, the breaks that close it in `source`, but for those `told` names as gone. One that has
/// another break there too is written from the model.
pub(super) fn close_with_own_breaks(
    source: &str,
    told: &[ToldBreaks],
    fronts: &BTreeMap<u32, u32>,
    patched: &mut BTreeMap<u32, String>,
) {
    let occurrences = paragraph_occurrences(source).unwrap_or_default();
    for joined in fronts.keys() {
        let Some(line) = patched.remove(joined) else {
            continue;
        };
        let gone = told.iter().filter(|(at, ..)| at == joined);
        let gone: Vec<u32> = gone.flat_map(|(_, gone, _)| gone.clone()).collect();
        let closed = || {
            let span = paragraph_span(source, occurrences.get(*joined as usize)?)?;
            let (breaks, _) = breaks_of_line(&source[span])?;
            let left = (0u32..).zip(breaks).filter(|(at, _)| !gone.contains(at));
            let runs = left.map(|(_, of)| of.closes.then(|| break_run(of.page)));
            let runs = runs.collect::<Option<String>>()?;
            Some(format!("{}{runs}</w:p>", line.strip_suffix("</w:p>")?))
        };
        if let Some(line) = closed() {
            patched.insert(*joined, line);
        }
    }
}

/// A run that holds nothing but a page break, or a column break.
fn break_run(page: bool) -> String {
    let kind = if page { "page" } else { "column" };
    format!("<w:r><w:br w:type=\"{kind}\"/></w:r>")
}

/// `source` without the breaks that `told` names as gone from a paragraph, by their number in it,
/// and with new ones in front of its content, each a page break or not. Nothing else of the
/// paragraph changes. `None` when one does not stand where it is said to.
fn source_with_told_breaks(source: &str, told: &[ToldBreaks]) -> Option<String> {
    let occurrences = paragraph_occurrences(source)?;
    let mut edits = Vec::new();
    for (ordinal, gone, ahead) in told {
        let occurrence = occurrences
            .get(*ordinal as usize)
            .filter(|occurrence| occurrence.ordinal == *ordinal)?;
        let span = paragraph_span(source, occurrence)?;
        let paragraph = &source[span.clone()];
        let (breaks, _) = line_breaks(paragraph)?;
        for number in gone {
            let (range, _) = breaks.get(*number as usize)?;
            edits.push((
                span.start + range.start..span.start + range.end,
                String::new(),
            ));
        }
        if ahead.is_empty() {
            continue;
        }
        let at = content_start(paragraph)?;
        let runs: String = ahead.iter().map(|page| break_run(*page)).collect();
        let content = if at.is_empty() {
            runs
        } else {
            format!(">{runs}</w:p>")
        };
        edits.push((span.start + at.start..span.start + at.end, content));
    }
    crate::sort::sort_by_key(&mut edits, &|(at, _)| at.start);
    let mut written = source.to_owned();
    for (at, content) in edits.into_iter().rev() {
        written.replace_range(at, &content);
    }
    Some(written)
}

/// The part's source with each page or column break the model moved to the start of an
/// unchanged paragraph inserted there as its own run, and whether break counts then decide
/// which unchanged paragraphs keep their source bytes. Nothing else of such a paragraph
/// changes, so properties the model does not hold stay. Counts decide only when the part's
/// breaks all sit in paragraphs' own runs and no paragraph holds fewer such breaks than its
/// source or patch: the model can drop a break it does not place, so a loss is never taken
/// as a removal. When they do not decide, the part keeps source paragraphs exactly as
/// without the comparison.
fn source_with_gained_breaks<'s>(
    source: &'s str,
    recorded: &RecordedParagraphs,
    part: &S13SplicedPart,
    patched: &BTreeMap<u32, String>,
) -> Option<(Cow<'s, str>, bool)> {
    let Some(told) = &part.breaks else {
        return source_with_counted_breaks(source, recorded, part, patched, |_| true);
    };
    let source = source_with_told_breaks(source, &told.lines)?;
    if told.counted.is_empty() {
        return Some((Cow::Owned(source), false));
    }
    let counted = |ordinal| told.counted.contains(&ordinal);
    let (gained, _) = source_with_counted_breaks(&source, recorded, part, patched, counted)?;
    Some((Cow::Owned(gained.into_owned()), false))
}

/// [`source_with_gained_breaks`] by the breaks of the paragraphs that `counts` names.
fn source_with_counted_breaks<'s>(
    source: &'s str,
    recorded: &RecordedParagraphs,
    part: &S13SplicedPart,
    patched: &BTreeMap<u32, String>,
    counts: impl Fn(u32) -> bool,
) -> Option<(Cow<'s, str>, bool)> {
    let off = Some((Cow::Borrowed(source), false));
    let inserted = placed(recorded, &part.inserted)?;
    if !breaks_on_own_runs(source)?
        || recorded
            .written
            .values()
            .map(String::as_str)
            .chain(inserted.iter().map(|(_, xml)| *xml))
            .chain(patched.values().map(String::as_str))
            .map(breaks_on_own_runs)
            .collect::<Option<Vec<_>>>()?
            .contains(&false)
    {
        return off;
    }
    let breaks = |xml: &str| marks(xml).map(|marks| (marks.page_breaks, marks.column_breaks));
    let changed: BTreeSet<u32> = part.changed.iter().copied().collect();
    let format_only: BTreeSet<u32> = part.format_only.iter().copied().collect();
    let occurrences = paragraph_occurrences(source)?;
    let mut insertions = Vec::new();
    for (&ordinal, xml) in recorded.written.iter().filter(|(at, _)| counts(**at)) {
        let occurrence = occurrences
            .get(ordinal as usize)
            .filter(|occurrence| occurrence.ordinal == ordinal)?;
        let span = paragraph_span(source, occurrence)?;
        let paragraph = &source[span.clone()];
        let projected = breaks(xml)?;
        let edited = changed.contains(&ordinal);
        let kept = if edited {
            let candidate = patched.get(&ordinal).map_or(xml.as_str(), String::as_str);
            if format_only.contains(&ordinal) && format_edit(paragraph, candidate).is_err() {
                breaks(paragraph)?
            } else if let Some(patch) = patched.get(&ordinal) {
                breaks(patch)?
            } else {
                continue;
            }
        } else {
            breaks(paragraph)?
        };
        if kept == projected {
            continue;
        }
        if edited || kept != (0, 0) {
            return off;
        }
        let Some(kinds) = leading_breaks(xml) else {
            return off;
        };
        let Some(at) = content_start(paragraph) else {
            return off;
        };
        if kinds.len() != projected.0 + projected.1 {
            return off;
        }
        let plain = ["<w:r", "</w:p>"]
            .iter()
            .any(|start| paragraph[at.end..].starts_with(start))
            && xml
                .split("<w:br")
                .next()
                .is_none_or(|head| !head.contains("<w:lastRenderedPageBreak"));
        // A break in front of a table, a control or a section's end belongs there: behind one of
        // those only the forms always written take a break.
        let last = (0..ordinal)
            .rev()
            .find(|at| recorded.written.contains_key(at))
            .unwrap_or(0);
        let behind = occurrences
            .get(last as usize)
            .and_then(|at| source.get(paragraph_span(source, at)?.start..span.start))
            .is_none_or(|before| {
                ["</w:tbl>", "</w:sdt>", "<w:sectPr", "<w:altChunk"]
                    .iter()
                    .any(|tag| before.contains(tag))
            });
        if !plain && behind {
            return off;
        }
        let runs: String = kinds
            .iter()
            .map(|kind| format!("<w:r><w:br w:type=\"{kind}\"/></w:r>"))
            .collect();
        let content = if at.is_empty() {
            runs
        } else {
            format!(">{runs}</w:p>")
        };
        insertions.push((span.start + at.start..span.start + at.end, content));
    }
    if insertions.is_empty() {
        return Some((Cow::Borrowed(source), true));
    }
    crate::sort::sort_by_key(&mut insertions, &|(at, _)| at.start);
    let mut written = source.to_owned();
    for (at, content) in insertions.into_iter().rev() {
        written.replace_range(at, &content);
    }
    Some((Cow::Owned(written), true))
}

/// Whether the paragraph `xml` holds marks that [`Marks::admit`] compares one by one. The model may
/// write such a mark twice or leave it out, and the paragraph is written anew then.
#[doc(hidden)]
pub fn holds_counted_marks(xml: &str) -> bool {
    marks(xml).is_none_or(|marks| {
        !(marks.comments.is_empty() && marks.permissions.is_empty() && marks.ids.is_empty())
            || marks.footnote_refs + marks.endnote_refs > 0
    })
}

/// Whether a page or column break stands in `xml`.
#[doc(hidden)]
pub fn holds_break(xml: &str) -> bool {
    let typed = |value| {
        xml.match_indices(value).any(|(at, _)| {
            xml[..at]
                .strip_suffix(['"', '\''])
                .and_then(|before| before.trim_end().strip_suffix('='))
                .is_some_and(|name| name.trim_end().ends_with("type"))
        })
    };
    ["page", "column"].into_iter().any(typed)
}

/// Whether more than one changed paragraph holds a page or column break, in the source or as the
/// model writes it: a break the model moved out of one of them then has no place beside a patched
/// one that keeps its own.
fn several_breaks_change(
    source: &str,
    recorded: &RecordedParagraphs,
    part: &S13SplicedPart,
) -> Option<bool> {
    let occurrences = paragraph_occurrences(source)?;
    let mut held = 0;
    for &ordinal in &part.changed {
        let occurrence = occurrences
            .get(ordinal as usize)
            .filter(|occurrence| occurrence.ordinal == ordinal)?;
        let written = recorded.written.get(&ordinal);
        if holds_break(&source[paragraph_span(source, occurrence)?])
            || written.is_some_and(|xml| holds_break(xml))
        {
            held += 1;
        }
    }
    Some(held > 1)
}

fn marks(xml: &str) -> Option<Marks> {
    let mut marks = Marks::default();
    let mut offset = 0;
    let mut in_text = 0usize;
    let mut in_properties = 0usize;
    let mut previous = 0;
    let mut open: Vec<&str> = Vec::new();
    for tag in tags(xml)? {
        if in_text > 0 {
            offset += unescaped(xml, previous..tag.range.start)?.chars().count();
        }
        previous = tag.range.end;
        let own_run = open.as_slice() == ["w:p", "w:r"];
        if tag.end {
            open.pop();
        } else if !tag.empty {
            open.push(tag.name);
        }
        let text = matches!(tag.name, "w:t" | "w:delText");
        let properties = tag.name.ends_with("Pr");
        if tag.end {
            if text {
                in_text = in_text.saturating_sub(1);
            } else if properties {
                in_properties = in_properties.saturating_sub(1);
            }
            continue;
        }
        if properties {
            in_properties += usize::from(!tag.empty);
            continue;
        }
        if in_properties == 0 && POSITIONED.contains(&tag.name) {
            offset += 1;
        }
        if own_run && tag.name == "w:br" {
            match break_kind(xml, &tag) {
                Some("page") => marks.page_breaks += 1,
                Some("column") => marks.column_breaks += 1,
                _ => {}
            }
            continue;
        }
        let id = || {
            attribute(&tag, "w:id")
                .and_then(|range| unescaped(xml, range))
                .unwrap_or_default()
        };
        let kind = match tag.name {
            _ if text => {
                in_text += usize::from(!tag.empty);
                continue;
            }
            "w:commentRangeStart" | "w:commentRangeEnd" | "w:commentReference" => {
                marks.comments.push((tag.name.to_owned(), id(), offset));
                continue;
            }
            "w:permStart" | "w:permEnd" => {
                marks.permissions.push((tag.name.to_owned(), id()));
                continue;
            }
            "w:footnoteRef" => {
                marks.footnote_refs += 1;
                continue;
            }
            "w:endnoteRef" => {
                marks.endnote_refs += 1;
                continue;
            }
            "w:ins" | "w:del" | "w:moveFrom" | "w:moveTo" => "revision",
            name if name.ends_with("Change") => "revision",
            "w:footnoteReference" => "footnote",
            "w:endnoteReference" => "endnote",
            _ => continue,
        };
        *marks.ids.entry((kind, id())).or_insert(0) += 1;
    }
    crate::sort::sort(&mut marks.permissions);
    marks.text = offset;
    Some(marks)
}

/// Each source ordinal written directly before the next source ordinal.
fn written_neighbours(order: &[Option<u32>]) -> BTreeSet<u32> {
    order
        .windows(2)
        .filter_map(|pair| match pair {
            [Some(first), Some(second)] if first.checked_add(1) == Some(*second) => Some(*first),
            _ => None,
        })
        .collect()
}

/// Source and wanted marks by ordinal, with written trailing comment ends moved to the next head
/// and the source's without the comment markers `unloaded` holds.
fn paragraph_marks<'x>(
    paragraphs: impl IntoIterator<Item = (u32, &'x str, &'x str)>,
    order: &[Option<u32>],
    breaks: bool,
    unloaded: &CommentKeys,
    complete_changes: bool,
) -> Option<BTreeMap<u32, (Marks, Marks)>> {
    let mut all = BTreeMap::new();
    for (ordinal, source, written) in paragraphs {
        all.insert(ordinal, (marks(source)?.without(unloaded), marks(written)?));
    }
    if complete_changes {
        for (source, written) in all.values_mut() {
            source.comments.clear();
            written.comments.clear();
        }
        return Some(all);
    }
    let neighbours = written_neighbours(order);
    let same = |a: &(String, String, usize), b: &(String, String, usize)| a.0 == b.0 && a.1 == b.1;
    let mut moves = BTreeMap::new();
    for (&ordinal, (source, written)) in &all {
        if !neighbours.contains(&ordinal) {
            continue;
        }
        let Some((next, _)) = ordinal.checked_add(1).and_then(|next| all.get(&next)) else {
            continue;
        };
        let held = written
            .comments
            .iter()
            .rev()
            .take_while(|(name, _, offset)| {
                *offset == written.text
                    && matches!(name.as_str(), "w:commentRangeEnd" | "w:commentReference")
            })
            .count();
        let tail = &written.comments[written.comments.len() - held..];
        if held > 0
            && next.comments.len() >= held
            && next.comments[..held]
                .iter()
                .zip(tail)
                .all(|(head, moved)| head.2 == 0 && same(head, moved))
            && !source
                .comments
                .iter()
                .any(|marker| tail.iter().any(|moved| same(marker, moved)))
        {
            moves.insert(ordinal, held);
        }
    }
    loop {
        let mut wanted = moved_marks(&all, &moves);
        let count = moves.len();
        moves.retain(|ordinal, _| {
            [*ordinal, *ordinal + 1]
                .iter()
                .all(|ordinal| all[ordinal].0.admit(&wanted[ordinal], breaks))
        });
        if moves.len() == count {
            return Some(
                all.into_iter()
                    .filter_map(|(ordinal, (source, _))| {
                        Some((ordinal, (source, wanted.remove(&ordinal)?)))
                    })
                    .collect(),
            );
        }
    }
}

/// Written marks by ordinal with each move's trailing markers placed at the next paragraph's head.
fn moved_marks(
    all: &BTreeMap<u32, (Marks, Marks)>,
    moves: &BTreeMap<u32, usize>,
) -> BTreeMap<u32, Marks> {
    all.iter()
        .map(|(&ordinal, (_, written))| {
            let mut wanted = written.clone();
            if let Some(&held) = moves.get(&ordinal) {
                wanted.comments.truncate(wanted.comments.len() - held);
            }
            if let Some(&held) = ordinal
                .checked_sub(1)
                .and_then(|previous| moves.get(&previous))
            {
                let previous = &all[&(ordinal - 1)].1.comments;
                let mut head: Vec<_> = previous[previous.len() - held..]
                    .iter()
                    .map(|(name, id, _)| (name.clone(), id.clone(), 0))
                    .collect();
                head.append(&mut wanted.comments);
                wanted.comments = head;
            }
            (ordinal, wanted)
        })
        .collect()
}

fn word_attribute(
    reader: &quick_xml::NsReader<&[u8]>,
    element: &quick_xml::events::BytesStart<'_>,
    local: &str,
) -> Option<String> {
    let qualified = format!("w:{local}");
    for attribute in element.attributes() {
        let attribute = attribute.ok()?;
        let (namespace, name) = reader.resolver().resolve_attribute(attribute.key);
        if attribute.key.as_ref() == qualified.as_bytes()
            || (name.as_ref() == local.as_bytes()
                && namespace
                    == quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(
                        W_NAMESPACE.as_bytes(),
                    )))
        {
            #[allow(deprecated)]
            let value = attribute.decode_and_unescape_value(reader.decoder());
            return value.ok().map(Cow::into_owned);
        }
    }
    None
}

pub(crate) fn bookmark_id(xml: &str) -> Option<String> {
    let mut reader = quick_xml::NsReader::from_reader(xml.as_bytes());
    loop {
        match reader.read_resolved_event().ok()?.1 {
            quick_xml::events::Event::Start(element) | quick_xml::events::Event::Empty(element) => {
                return word_attribute(&reader, &element, "id");
            }
            quick_xml::events::Event::Eof => return None,
            _ => {}
        }
    }
}

/// Counts bookmark and comment markers by kind and ID.
fn marker_counts(xml: &str) -> Option<BTreeMap<(String, String), isize>> {
    let mut counts = BTreeMap::new();
    if !xml.contains("bookmark") && !xml.contains("comment") {
        return Some(counts);
    }
    let mut reader = quick_xml::NsReader::from_reader(xml.as_bytes());
    loop {
        match reader.read_resolved_event().ok()?.1 {
            quick_xml::events::Event::Start(element) | quick_xml::events::Event::Empty(element) => {
                if matches!(
                    element.name().as_ref(),
                    b"w:bookmarkStart"
                        | b"w:bookmarkEnd"
                        | b"w:commentRangeStart"
                        | b"w:commentRangeEnd"
                        | b"w:commentReference"
                ) {
                    let name = std::str::from_utf8(element.name().as_ref())
                        .ok()?
                        .to_owned();
                    let id = word_attribute(&reader, &element, "id").unwrap_or_default();
                    *counts.entry((name, id)).or_insert(0) += 1;
                }
            }
            quick_xml::events::Event::Eof => return Some(counts),
            _ => {}
        }
    }
}

/// Whether the table `written` holds every bookmark and comment marker of the one in the model,
/// and none more often than that one and the source do. Of the comments `loose`, whose end stands
/// between two paragraphs, the end and the reference may be missing: the model moved them in.
pub(super) fn holds_markers(
    source: &str,
    written: &str,
    model: &str,
    loose: Option<&BTreeSet<String>>,
) -> Option<bool> {
    let [source, written, model] = [source, written, model].map(marker_counts);
    let (source, written, model) = (source?, written?, model?);
    let count = |markers: &BTreeMap<_, isize>, marker| markers.get(marker).copied().unwrap_or(0);
    let moved = |(name, id): &(String, String)| {
        matches!(name.as_str(), "w:commentRangeEnd" | "w:commentReference")
            && loose.is_some_and(|loose| loose.contains(id))
    };
    let held = (model.iter()).all(|(marker, wanted)| {
        let kept = count(&written, marker);
        kept >= *wanted || moved(marker) && kept >= count(&source, marker)
    });
    let single = (written.iter())
        .all(|(marker, held)| *held <= count(&source, marker).max(count(&model, marker)));
    Some(held && single)
}

fn subtract(
    total: &mut BTreeMap<(String, String), isize>,
    part: BTreeMap<(String, String), isize>,
) {
    for (key, count) in part {
        *total.entry(key).or_insert(0) -= count;
    }
    total.retain(|_, count| *count != 0);
}

/// The namespace prefixes `fragment` uses outside the scope of its own declarations of them.
pub(crate) fn required_prefixes(fragment: &str) -> Option<BTreeSet<&str>> {
    let mut required = BTreeSet::new();
    let mut scopes: Vec<Vec<&str>> = Vec::new();
    for tag in tags(fragment)? {
        if tag.end {
            scopes.pop();
            continue;
        }
        scopes.push(
            tag.attributes
                .iter()
                .filter_map(|(key, _)| key.strip_prefix("xmlns:"))
                .collect(),
        );
        let names = std::iter::once(tag.name).chain(
            tag.attributes
                .iter()
                .map(|(key, _)| *key)
                .filter(|key| *key != "xmlns" && !key.starts_with("xmlns:")),
        );
        for prefix in names.filter_map(|name| name.split_once(':').map(|(prefix, _)| prefix)) {
            if prefix != "xml" && !scopes.iter().any(|scope| scope.contains(&prefix)) {
                required.insert(prefix);
            }
        }
        if tag.empty {
            scopes.pop();
        }
    }
    Some(required)
}

/// The root element's start tag.
pub(crate) fn root_tag(xml: &str) -> Option<Tag<'_>> {
    let bytes = xml.as_bytes();
    let mut cursor = 0;
    loop {
        let start = cursor + xml[cursor..].find('<')?;
        let rest = &xml[start..];
        let terminator = if rest.starts_with("<?") {
            "?>"
        } else if rest.starts_with("<!--") {
            "-->"
        } else if rest.starts_with("<!") {
            ">"
        } else {
            let mut quote = None;
            for (offset, byte) in bytes[start + 1..].iter().enumerate() {
                match (quote, *byte) {
                    (None, b'"' | b'\'') => quote = Some(*byte),
                    (Some(current), byte) if current == byte => quote = None,
                    (None, b'>') => return tags(&xml[..start + offset + 2])?.pop(),
                    _ => {}
                }
            }
            return None;
        };
        cursor = start + rest.find(terminator)? + terminator.len();
    }
}

fn bindings<'a>(xml: &'a str, tag: &Tag<'a>) -> HashMap<&'a str, &'a str> {
    tag.attributes
        .iter()
        .filter_map(|(key, range)| Some((key.strip_prefix("xmlns:")?, &xml[range.clone()])))
        .collect()
}

/// The prefixes the root element of `xml` binds, with their namespaces.
pub(crate) fn root_bindings(xml: &str) -> Option<HashMap<&str, &str>> {
    Some(bindings(xml, &root_tag(xml)?))
}

pub(crate) fn root_with_prefixes<'s>(
    source: &'s str,
    serialized: &str,
    prefixes: &BTreeSet<&str>,
) -> Option<Cow<'s, str>> {
    let root = root_tag(source)?;
    let bound = bindings(source, &root);
    let target = root_tag(serialized)?;
    let wanted = bindings(serialized, &target);
    let mut declarations = String::new();
    let mut compatibility = String::new();
    let mut edits = Vec::new();
    let compatibility_prefix = if prefixes.contains("w14") && !bound.contains_key("w14") {
        Some(ensure_ignorable(
            source,
            &root,
            "w14",
            &mut compatibility,
            &mut edits,
        )?)
    } else {
        None
    };
    for prefix in prefixes {
        if !bound.contains_key(prefix)
            && compatibility_prefix.as_deref() != Some(*prefix)
            && let Some(uri) = wanted.get(prefix)
        {
            declarations.push_str(&format!(" xmlns:{prefix}=\"{uri}\""));
        }
    }
    declarations.push_str(&compatibility);
    if !declarations.is_empty() {
        let at = root.range.end - if root.empty { 2 } else { 1 };
        edits.push((at..at, declarations));
    }
    if edits.is_empty() {
        return Some(Cow::Borrowed(source));
    }
    crate::sort::sort_by_key(&mut edits, &|(range, _)| range.start);
    let mut patched = String::with_capacity(source.len());
    let mut cursor = 0;
    for (range, text) in edits {
        patched.push_str(&source[cursor..range.start]);
        patched.push_str(&text);
        cursor = range.end;
    }
    patched.push_str(&source[cursor..]);
    Some(Cow::Owned(patched))
}

/// Whether `source`'s root binds every prefix in `prefixes` to the namespace `serialized`'s
/// root binds it to, so that paragraphs written with them need no new declaration.
pub(crate) fn root_binds(
    source: &str,
    serialized: &str,
    prefixes: &BTreeSet<&str>,
    allow_missing: bool,
) -> Option<bool> {
    let root = root_tag(source)?;
    let bound = bindings(source, &root);
    let target = root_tag(serialized)?;
    let wanted = bindings(serialized, &target);
    Some(
        prefixes
            .iter()
            .all(|prefix| match (bound.get(prefix), wanted.get(prefix)) {
                (Some(existing), Some(uri)) => existing.trim() == uri.trim(),
                (None, _) => allow_missing,
                _ => false,
            }),
    )
}

/// Where the addressed paragraphs sit in a source part: each one's parent element and, for
/// the anchors of inserted paragraphs, the tags right before and right after it.
struct Layout<'s> {
    parents: HashMap<u32, &'s str>,
    edges: HashMap<u32, Edges<'s>>,
}

/// The tags around a paragraph, each as `(name, whether it is an end tag)`.
#[derive(Default)]
struct Edges<'s> {
    before: Option<(&'s str, bool)>,
    after: Option<(&'s str, bool)>,
    field_after: bool,
}

/// Whether a paragraph can go right in front of another, as the first part of one that holds a
/// section's end does. With several people in the document the part is written whole instead.
fn splits_section_ends() -> bool {
    crate::xml::reads_fields_in_changes()
}

impl Edges<'_> {
    /// Whether a paragraph goes in at `anchor` exactly where the model has it: with only a
    /// paragraph, a table, the section or the edge of its story or cell on the far side, or a
    /// bookmark's tag in front of the first part of a line that holds a section's end.
    fn admit(&self, anchor: S13SpliceAnchor) -> bool {
        match anchor {
            S13SpliceAnchor::After(_) if self.field_after => false,
            S13SpliceAnchor::After(_) => match self.after {
                Some((name, true)) => PARENTS.contains(&name),
                Some((name, false)) => matches!(name, "w:p" | "w:tbl" | "w:sectPr"),
                None => false,
            },
            S13SpliceAnchor::Before(_) => match self.before {
                Some((name, false)) => {
                    PARENTS.contains(&name)
                        || (splits_section_ends()
                            && matches!(name, "w:bookmarkStart" | "w:bookmarkEnd"))
                }
                Some((name, true)) => {
                    name == "w:tcPr" || (splits_section_ends() && matches!(name, "w:p" | "w:tbl"))
                }
                None => false,
            },
        }
    }
}

/// The [`Layout`] of the paragraphs at `spans` in `source`, with edges for those in `anchors`.
/// Each addressed paragraph's parent element is `w:fldChar` for one that starts
/// inside a complex field, whose code or result it belongs to.
/// `None` unless every namespace prefix in `source` keeps one binding,
/// `w` is bound to WordprocessingML, so that
/// element names identify elements, and every field character is a begin, separate or end
/// that closes an open field.
fn layout<'s>(
    source: &'s str,
    spans: &BTreeMap<u32, Range<usize>>,
    anchors: &BTreeSet<u32>,
) -> Option<Layout<'s>> {
    let starts: HashMap<usize, u32> = spans
        .iter()
        .map(|(ordinal, span)| (span.start, *ordinal))
        .collect();
    let mut ends: Vec<(usize, u32)> = anchors
        .iter()
        .map(|ordinal| Some((spans.get(ordinal)?.end, *ordinal)))
        .collect::<Option<_>>()?;
    crate::sort::sort(&mut ends);
    let mut ends = ends.into_iter().peekable();
    let mut prefixes: HashMap<&str, &str> = HashMap::new();
    let mut stack: Vec<&str> = Vec::new();
    let mut fields = 0usize;
    let mut layout = Layout {
        parents: HashMap::new(),
        edges: HashMap::new(),
    };
    let mut previous = None;
    for tag in tags(source)? {
        while let Some((_, ordinal)) = ends.next_if(|(end, _)| *end <= tag.range.start) {
            let edges = layout.edges.entry(ordinal).or_default();
            edges.after = Some((tag.name, tag.end));
            edges.field_after = fields > 0;
        }
        let last = previous.replace((tag.name, tag.end));
        if tag.end {
            stack.pop();
            continue;
        }
        if tag
            .name
            .rsplit_once(':')
            .map_or(tag.name, |(_, local)| local)
            == "fldChar"
        {
            match &*unescaped(source, attribute(&tag, "w:fldCharType")?)? {
                "begin" => fields += 1,
                "separate" => {}
                "end" => fields = fields.checked_sub(1)?,
                _ => return None,
            }
        }
        for (key, range) in &tag.attributes {
            let Some(prefix) = key
                .strip_prefix("xmlns:")
                .or_else(|| (*key == "xmlns").then_some(""))
            else {
                continue;
            };
            let uri = source[range.clone()].trim();
            if uri.contains('&') || *prefixes.entry(prefix).or_insert(uri) != uri {
                return None;
            }
        }
        if let Some(ordinal) = starts.get(&tag.range.start) {
            layout.parents.insert(
                *ordinal,
                if fields > 0 {
                    "w:fldChar"
                } else {
                    *stack.last()?
                },
            );
            if anchors.contains(ordinal) {
                layout.edges.entry(*ordinal).or_default().before = last;
            }
        }
        if !tag.empty {
            stack.push(tag.name);
        }
    }
    (prefixes.get("w") == Some(&W_NAMESPACE)).then_some(layout)
}

/// The elements a rewritten paragraph may sit in: story roots and table cells, not content
/// controls or other wrappers.
/// The reason a splice records for a changed paragraph it writes as its source bytes.
pub(crate) const KEPT_UNCHANGED: &str = "kept:structure";

/// The elements whose count a paragraph whose run formatting alone changed must keep.
const STRUCTURE: [&str; 31] = [
    "w:hyperlink",
    "w:smartTag",
    "w:customXml",
    "w:dir",
    "w:bdo",
    "w:sdt",
    "w:fldSimple",
    "w:fldChar",
    "w:instrText",
    "w:br",
    "w:tab",
    "w:ruby",
    "w:pict",
    "w:object",
    "w:drawing",
    "mc:AlternateContent",
    "mc:Fallback",
    "w:txbxContent",
    "w:p",
    "w:tbl",
    "w:bookmarkStart",
    "w:bookmarkEnd",
    "w:commentRangeStart",
    "w:commentRangeEnd",
    "w:commentReference",
    "w:footnoteReference",
    "w:endnoteReference",
    "w:ins",
    "w:del",
    "w:moveFrom",
    "w:moveTo",
];

/// Other elements a save from the model may lose, which it reports but never refuses for: text
/// effects, tracked property changes, permission ranges and alignment tabs.
const REPORTED_ONLY: [&str; 17] = [
    "w14:glow",
    "w14:shadow",
    "w14:reflection",
    "w14:textOutline",
    "w14:textFill",
    "w14:scene3d",
    "w14:props3d",
    "w14:ligatures",
    "w14:numForm",
    "w14:numSpacing",
    "w14:stylisticSets",
    "w14:cntxtAlts",
    "w:pPrChange",
    "w:sectPrChange",
    "w:permStart",
    "w:permEnd",
    "w:ptab",
];

/// Whether a report names the element `name` wherever it is lost, inside a paragraph too.
pub(crate) fn reported_anywhere(name: &str) -> bool {
    STRUCTURE.contains(&name) || REPORTED_ONLY.contains(&name)
}

/// The [`STRUCTURE`] elements `written` holds fewer of than `source`.
pub(crate) fn dropped_structure(source: &str, written: &str) -> Vec<&'static str> {
    if source == written {
        return Vec::new();
    }
    let counts = |xml: &str| {
        let mut counts = [0u32; STRUCTURE.len()];
        for tag in tags(xml).unwrap_or_default() {
            if !tag.end
                && let Some(index) = STRUCTURE.iter().position(|name| *name == tag.name)
            {
                counts[index] += 1;
            }
        }
        counts
    };
    let (before, after) = (counts(source), counts(written));
    STRUCTURE
        .iter()
        .enumerate()
        .filter(|(index, _)| after[*index] < before[*index])
        .map(|(_, name)| *name)
        .collect()
}

/// What the root element of `written` holds fewer of than that of `source`: `#comment`,
/// `#processing-instruction` and the names of foreign elements.
pub(crate) fn dropped_unusual(source: &str, written: &str) -> Vec<String> {
    let counts = |xml: &str| {
        let root = root_tag(xml).map_or(0, |root| root.range.start);
        let mut counts: BTreeMap<String, u32> = BTreeMap::new();
        let mut rest = &xml[root..];
        while let Some(at) = rest.find('<') {
            let markup = &rest[at + 1..];
            let (name, terminator) = if markup.starts_with("!--") {
                ("#comment", "-->")
            } else if markup.starts_with('?') {
                ("#processing-instruction", "?>")
            } else if markup.starts_with("![CDATA[") {
                ("", "]]>")
            } else {
                ("", "")
            };
            rest = &markup[markup.find(terminator).unwrap_or(0)..];
            let name = if !name.is_empty() {
                name
            } else if markup.starts_with("w:") || markup.starts_with(['/', '!']) {
                continue;
            } else {
                let end = markup.find(|c: char| c.is_ascii_whitespace() || matches!(c, '/' | '>'));
                let name = &markup[..end.unwrap_or(markup.len())];
                if !crate::inline::is_foreign_name(name) {
                    continue;
                }
                name
            };
            *counts.entry(name.to_owned()).or_default() += 1;
        }
        counts
    };
    let (before, after) = (counts(source), counts(written));
    before
        .into_iter()
        .filter(|(name, count)| after.get(name).is_none_or(|written| written < count))
        .map(|(name, _)| name)
        .filter(|name| {
            // A standard element under another prefix is written under its own.
            let prefix = name.split_once(':').map_or("", |(prefix, _)| prefix);
            name.starts_with('#') || !crate::xml::binds_standard_namespace(source, prefix)
        })
        .collect()
}

/// The [`dropped_structure`] of a save that changes only run formatting, or the field character
/// that fields written in front of it have passed.
pub(crate) fn dropped_by_formatting(source: &str, written: &str) -> Vec<&'static str> {
    let fields_ahead = |xml: &str| {
        let (mut fields, mut link) = (0u32, false);
        for tag in tags(xml).unwrap_or_default() {
            match tag.name {
                "w:hyperlink" if !tag.empty => link = !tag.end,
                "w:fldChar" if !link => return fields,
                "w:fldChar" | "w:fldSimple" if !tag.end => fields += 1,
                _ => {}
            }
        }
        0
    };
    let mut dropped = dropped_structure(source, written);
    if dropped.is_empty() && fields_ahead(source) < fields_ahead(written) {
        dropped.push("w:fldChar");
    }
    dropped
}

/// The elements a story part written from the model alone holds fewer of than its `source`: those
/// [`reported_anywhere`], and any other lost outside paragraphs. One that only moved is not among
/// them, and parts whose roots differ in name are not compared.
pub(crate) fn dropped_from_story(source: &str, written: &str) -> Vec<String> {
    let ((root, before), (written_root, after)) = (story_counts(source), story_counts(written));
    if root != written_root {
        return Vec::new();
    }
    before
        .into_iter()
        .filter(|(name, (all, outside))| {
            let (all_after, outside_after) = after.get(name).copied().unwrap_or_default();
            all_after < *all && (outside_after < *outside || reported_anywhere(name))
        })
        .map(|(name, _)| name.to_owned())
        .collect()
}

/// The [`dropped_structure`] of a part or paragraph that a session save writes from the model, and
/// its [`dropped_passage_marks`].
pub(crate) fn dropped_from_model(source: &str, written: &str) -> Vec<&'static str> {
    let mut dropped = dropped_structure(source, written);
    dropped.extend(dropped_passage_marks(source, written));
    dropped
}

/// The marks of passages that only some may edit of which `written` holds fewer than `source`.
pub(crate) fn dropped_passage_marks(source: &str, written: &str) -> Vec<&'static str> {
    const MARKS: [&str; 2] = ["w:permStart", "w:permEnd"];
    if source == written || !MARKS.iter().any(|mark| source.contains(mark)) {
        return Vec::new();
    }
    dropped_from_paragraph(&MARKS, source, written)
}

/// The `names` of elements a paragraph of such a part holds fewer of than its `source`.
pub(crate) fn dropped_from_paragraph<'n>(
    names: &[&'n str],
    source: &str,
    written: &str,
) -> Vec<&'n str> {
    let (before, after) = (story_counts(source).1, story_counts(written).1);
    let all = |counts: &BTreeMap<&str, (u32, u32)>, name: &str| {
        counts.get(name).map_or(0, |count| count.0)
    };
    names
        .iter()
        .copied()
        .filter(|name| all(&after, name) < all(&before, name))
        .collect()
}

/// Whether `written` holds fewer of any element than `source`, runs and their text aside.
pub(crate) fn drops_markup(source: &str, written: &str) -> bool {
    let (before, after) = (story_counts(source).1, story_counts(written).1);
    before.into_iter().any(|(name, (all, _))| {
        !matches!(name, "w:r" | "w:rPr" | "w:t")
            && after.get(name).is_none_or(|(written, _)| *written < all)
    })
}

/// The name of the first element of `xml`, and how many of each element it holds, in all and
/// outside paragraphs. A record of a tracked property change counts, the old properties in it
/// do not.
fn story_counts(xml: &str) -> (Option<&str>, BTreeMap<&str, (u32, u32)>) {
    let tags = tags(xml).unwrap_or_default();
    let mut counts: BTreeMap<&str, (u32, u32)> = BTreeMap::new();
    let mut depth = 0usize;
    let mut record = None;
    for tag in &tags {
        if let Some(name) = record {
            record = (!tag.end || tag.name != name).then_some(name);
            continue;
        }
        let paragraph = tag.name == "w:p";
        if tag.end {
            depth = depth.saturating_sub(usize::from(paragraph));
            continue;
        }
        let count = counts.entry(tag.name).or_default();
        count.0 += 1;
        count.1 += u32::from(depth == 0 && !paragraph);
        depth += usize::from(paragraph && !tag.empty);
        record = (!tag.empty && tag.name.ends_with("Change")).then_some(tag.name);
    }
    (tags.first().map(|tag| tag.name), counts)
}

const REVISIONS: [&str; 2] = ["w:ins", "w:del"];

/// A `w:ins` or `w:del` whose runs hold note references and nothing else.
struct ReferenceRevision<'a> {
    name: &'static str,
    /// From its start tag's first byte to its end tag's last.
    range: Range<usize>,
    /// The depth its start tag opens at, the fragment's first element opening at 0.
    depth: usize,
    /// Its `w:id` attribute's value as written.
    id: Option<&'a str>,
}

/// The `w:ins` and `w:del` elements of `tags`, read from `xml`, whose runs hold note references
/// and nothing else.
fn reference_revisions<'a>(xml: &'a str, tags: &[Tag<'a>]) -> Vec<ReferenceRevision<'a>> {
    let mut found = Vec::new();
    let mut depth = 0usize;
    let mut open: Option<(&'static str, usize, bool, bool, &Tag<'a>)> = None;
    for tag in tags {
        if tag.end {
            depth = depth.saturating_sub(1);
            if let Some((name, at, references, other, opening)) = open
                && at == depth
            {
                if references && !other {
                    found.push(ReferenceRevision {
                        name,
                        range: opening.range.start..tag.range.end,
                        depth: at,
                        id: attribute(opening, "w:id").map(|range| &xml[range]),
                    });
                }
                open = None;
            }
            continue;
        }
        if let Some((_, at, references, other, _)) = open.as_mut() {
            if depth == *at + 1 {
                *other |= tag.empty || tag.name != "w:r";
            } else if depth == *at + 2 {
                let reference = matches!(tag.name, "w:footnoteReference" | "w:endnoteReference");
                *references |= reference;
                *other |= !reference && tag.name != "w:rPr";
            }
        } else if !tag.empty
            && let Some(name) = REVISIONS.into_iter().find(|name| *name == tag.name)
        {
            open = Some((name, depth, false, false, tag));
        }
        if !tag.empty {
            depth += 1;
        }
    }
    found
}

/// The [`dropped_structure`] of a save that changes only run formatting, with the name of each
/// `w:ins` or `w:del` of `source` whose runs hold note references and nothing else, or without
/// such a revision, the [`base_dropped_revisions`].
fn dropped_by_format_edit(source: &str, written: &str) -> Vec<&'static str> {
    let mut dropped = dropped_by_formatting(source, written);
    let source_tags = tags(source).unwrap_or_default();
    let revisions = reference_revisions(source, &source_tags);
    let names = if revisions.is_empty() {
        base_dropped_revisions(source, written)
    } else {
        revisions.iter().map(|revision| revision.name).collect()
    };
    for name in names {
        if !dropped.contains(&name) {
            dropped.push(name);
        }
    }
    dropped
}

/// Whether a note reference tag of `tags` stands inside a `w:ins` or `w:del`.
fn tracks_note_reference(tags: &[Tag<'_>]) -> bool {
    let mut open = 0usize;
    for tag in tags {
        if REVISIONS.contains(&tag.name) {
            if tag.end {
                open = open.saturating_sub(1);
            } else if !tag.empty {
                open += 1;
            }
        } else if open > 0 && matches!(tag.name, "w:footnoteReference" | "w:endnoteReference") {
            return true;
        }
    }
    false
}

/// One element of a fragment: the index of its start tag, its bytes from its start tag's first
/// byte to its end tag's last, the index of its parent element, and the indices of its child
/// elements.
struct Element {
    tag: usize,
    range: Range<usize>,
    parent: Option<usize>,
    children: Vec<usize>,
}

/// A fragment's tags and elements, in document order.
struct Fragment<'a> {
    xml: &'a str,
    tags: Vec<Tag<'a>>,
    elements: Vec<Element>,
}

impl<'a> Fragment<'a> {
    /// `None` when the tags do not nest.
    fn new(xml: &'a str, tags: Vec<Tag<'a>>) -> Option<Self> {
        let mut elements: Vec<Element> = Vec::new();
        let mut stack: Vec<usize> = Vec::new();
        for (at, tag) in tags.iter().enumerate() {
            if tag.end {
                let index = stack.pop()?;
                let element = elements.get_mut(index)?;
                if tags[element.tag].name != tag.name {
                    return None;
                }
                element.range.end = tag.range.end;
                continue;
            }
            let index = elements.len();
            let parent = stack.last().copied();
            if let Some(parent) = parent {
                elements[parent].children.push(index);
            }
            elements.push(Element {
                tag: at,
                range: tag.range.clone(),
                parent,
                children: Vec::new(),
            });
            if !tag.empty {
                stack.push(index);
            }
        }
        stack.is_empty().then_some(Self {
            xml,
            tags,
            elements,
        })
    }

    fn tag(&self, element: usize) -> &Tag<'a> {
        &self.tags[self.elements[element].tag]
    }

    /// The children of the fragment's first element when it is a `w:p`.
    fn paragraph_children(&self) -> Option<&[usize]> {
        let root = self.elements.first()?;
        (self.tags[root.tag].name == "w:p").then_some(root.children.as_slice())
    }

    /// The bytes of each child of the `w:rPr` of the run `run`, without its `w:rStyle` unless
    /// `styles`, and the bytes of the run's note reference; `None` unless the run holds an
    /// optional `w:rPr` followed by one empty note reference tag and nothing else.
    fn reference_run(&self, run: usize, styles: bool) -> Option<(Vec<&'a str>, &'a str)> {
        if self.tag(run).name != "w:r" {
            return None;
        }
        let (properties, reference) = match self.elements[run].children.as_slice() {
            [reference] => (None, *reference),
            [properties, reference] if self.tag(*properties).name == "w:rPr" => {
                (Some(*properties), *reference)
            }
            _ => return None,
        };
        let tag = self.tag(reference);
        let note = matches!(tag.name, "w:footnoteReference" | "w:endnoteReference");
        if !tag.empty || !note {
            return None;
        }
        let xml = self.xml;
        let mut kept = Vec::new();
        if let Some(properties) = properties {
            for &child in &self.elements[properties].children {
                if styles || self.tag(child).name != "w:rStyle" {
                    kept.push(&xml[self.elements[child].range.clone()]);
                }
            }
        }
        Some((kept, &xml[tag.range.clone()]))
    }

    /// Whether each element of the fragment is or holds a note reference tag at any depth.
    fn reference_holders(&self) -> Vec<bool> {
        let mut holders = vec![false; self.elements.len()];
        for (index, element) in self.elements.iter().enumerate() {
            let name = self.tags[element.tag].name;
            if !matches!(name, "w:footnoteReference" | "w:endnoteReference") {
                continue;
            }
            let mut at = Some(index);
            while let Some(holder) = at {
                if holders[holder] {
                    break;
                }
                holders[holder] = true;
                at = self.elements[holder].parent;
            }
        }
        holders
    }

    /// The names of the element `element` and of each element that encloses it, innermost first.
    fn enclosing_names(&self, element: usize) -> Vec<&'a str> {
        let mut names = Vec::new();
        let mut at = Some(element);
        while let Some(index) = at {
            names.push(self.tag(index).name);
            at = self.elements[index].parent;
        }
        names
    }

    /// Each run of the fragment, in document order and at any depth, that holds a note reference
    /// tag.
    fn note_reference_runs(&self) -> Vec<usize> {
        let holders = self.reference_holders();
        (0..self.elements.len())
            .filter(|index| holders[*index] && self.tag(*index).name == "w:r")
            .collect()
    }

    /// Whether the run `written_run` of `written` is the run `run` of this fragment with all of its
    /// properties, and maybe more.
    fn keeps_formatting(&self, run: usize, written: &Self, written_run: usize) -> bool {
        let own = self.reference_run(run, true);
        let rewritten = written.reference_run(written_run, true);
        own.zip(rewritten)
            .is_some_and(|((own, note), (now, same))| {
                note == same && own.iter().all(|property| now.contains(property))
            })
    }

    /// Whether the run `run` holds one note reference tag and otherwise only `w:rPr` and
    /// `w:lastRenderedPageBreak` elements.
    fn holds_one_reference(&self, run: usize) -> bool {
        let mut references = 0;
        for &child in &self.elements[run].children {
            match self.tag(child).name {
                "w:footnoteReference" | "w:endnoteReference" => references += 1,
                "w:rPr" | "w:lastRenderedPageBreak" => {}
                _ => return false,
            }
        }
        references == 1
    }

    /// Whether the element `element` has a child other than a `w:rPr`.
    fn holds_more_than_properties(&self, element: usize) -> bool {
        let properties = |child: &usize| self.tag(*child).name == "w:rPr";
        !self.elements[element].children.iter().all(properties)
    }
}

/// Whether the runs of `written` that hold a note reference tag have, in document order, the
/// enclosing element names of those of `source` and their bytes, or more formatting than they had.
fn keeps_reference_runs(source: &str, written: &str) -> Option<bool> {
    let source = Fragment::new(source, tags(source)?)?;
    let written = Fragment::new(written, tags(written)?)?;
    let (runs, written_runs) = (source.note_reference_runs(), written.note_reference_runs());
    let kept = |(&run, &written_run): (&usize, &usize)| {
        let bytes = &source.xml[source.elements[run].range.clone()];
        let same = bytes == &written.xml[written.elements[written_run].range.clone()];
        source.enclosing_names(run) == written.enclosing_names(written_run)
            && (same || source.keeps_formatting(run, &written, written_run))
    };
    Some(runs.len() == written_runs.len() && runs.iter().zip(&written_runs).all(kept))
}

/// The number of `w:ins` and of `w:del` elements the paragraph `written` would hold if each note
/// reference stood outside its revision: a revision counts once for each stretch of its runs that
/// a note reference does not interrupt; `None` when a revision that holds a note reference is not
/// a child of the paragraph or holds anything but runs, or one of its runs that holds a note
/// reference holds more than run properties, rendered page break markers and that reference.
fn base_revision_counts(written: &str) -> Option<[usize; 2]> {
    let written = Fragment::new(written, tags(written)?)?;
    let holders = written.reference_holders();
    let mut counts = [0; REVISIONS.len()];
    for (element, &holds) in holders.iter().enumerate() {
        let tag = written.tag(element);
        let Some(index) = REVISIONS.iter().position(|name| *name == tag.name) else {
            continue;
        };
        if !holds {
            counts[index] += 1;
            continue;
        }
        let children = written.paragraph_children()?;
        let runs = &written.elements[element].children;
        if children.binary_search(&element).is_err()
            || runs.iter().any(|run| written.tag(*run).name != "w:r")
        {
            return None;
        }
        let mut open = false;
        for &run in runs {
            if holders[run] {
                if !written.holds_one_reference(run) {
                    return None;
                }
                open = false;
            } else if written.holds_more_than_properties(run) {
                counts[index] += usize::from(!open);
                open = true;
            }
        }
    }
    Some(counts)
}

/// The number of `w:ins` and of `w:del` elements of `source`; `None` when it does not parse.
fn revision_counts(source: &str) -> Option<[usize; 2]> {
    let mut held = [0; REVISIONS.len()];
    for tag in tags(source)? {
        if !tag.end
            && let Some(index) = REVISIONS.iter().position(|name| *name == tag.name)
        {
            held[index] += 1;
        }
    }
    Some(held)
}

/// Whether the paragraph `written`, with each note reference outside its revision, holds at least
/// as many `w:ins` and as many `w:del` elements as `source`.
fn base_writes_paragraph(source: &str, written: &str) -> bool {
    let counts = base_revision_counts(written);
    let held = revision_counts(source);
    let (Some(counts), Some(held)) = (counts, held) else {
        return false;
    };
    counts[0] >= held[0] && counts[1] >= held[1]
}

/// The names of the `w:ins` and `w:del` elements the paragraph `written`, with each note reference
/// outside its revision, holds fewer of than `source`, or that `source` holds when those of
/// `written` cannot be counted.
fn base_dropped_revisions(source: &str, written: &str) -> Vec<&'static str> {
    let Some(held) = revision_counts(source) else {
        return Vec::new();
    };
    let counts = base_revision_counts(written);
    REVISIONS
        .iter()
        .enumerate()
        .filter(|(index, _)| match counts {
            Some(counts) => counts[*index] < held[*index],
            None => held[*index] > 0,
        })
        .map(|(_, name)| *name)
        .collect()
}

/// Whether somebody formatted a reference in the element `counterpart` of `written`, which holds
/// the runs of the element `element` of `source`, with or without their `w:rStyle`; `None` where
/// it does not hold them, or one of them has less formatting.
fn formats_references<'a>(
    source: &Fragment<'a>,
    element: usize,
    written: &Fragment<'a>,
    counterpart: usize,
) -> Option<bool> {
    let runs = &source.elements[element].children;
    let written_runs = &written.elements[counterpart].children;
    (runs.len() == written_runs.len()).then_some(())?;
    let mut formats = false;
    for (&run, &written_run) in runs.iter().zip(written_runs) {
        let rewritten = written.reference_run(written_run, true);
        rewritten.is_some().then_some(())?;
        if rewritten != source.reference_run(run, false)
            && rewritten != source.reference_run(run, true)
        {
            let kept = source.keeps_formatting(run, written, written_run);
            kept.then_some(())?;
            formats = true;
        }
    }
    Some(formats)
}

/// The byte range in `written` of the counterpart of each of `revisions`, with the byte range in
/// `source` that replaces it, ordered by position in `written`, without those somebody formatted a
/// reference in; `None` unless each revision is a
/// child of the paragraph with a `w:id` no other of `revisions` of its name shares, and `written`
/// holds exactly one element of its name and `w:id`, a child of the paragraph holding the same
/// runs.
fn restorations(
    source: &str,
    source_tags: Vec<Tag<'_>>,
    written: &str,
    revisions: &[ReferenceRevision<'_>],
) -> Option<Vec<(Range<usize>, Range<usize>)>> {
    let source = Fragment::new(source, source_tags)?;
    let written = Fragment::new(written, tags(written)?)?;
    let source_children = source.paragraph_children()?;
    let written_children = written.paragraph_children()?;
    let mut replacements = Vec::with_capacity(revisions.len());
    for revision in revisions {
        let id = revision.id?;
        let shared = revisions
            .iter()
            .filter(|other| other.name == revision.name && other.id == Some(id))
            .count();
        if revision.depth != 1 || shared != 1 {
            return None;
        }
        let element = source_children
            .iter()
            .copied()
            .find(|child| source.elements[*child].range == revision.range)?;
        let mut counterparts = (0..written.elements.len()).filter(|index| {
            let tag = written.tag(*index);
            tag.name == revision.name
                && attribute(tag, "w:id").is_some_and(|range| written.xml.get(range) == Some(id))
        });
        let (Some(counterpart), None) = (counterparts.next(), counterparts.next()) else {
            return None;
        };
        if written.tag(counterpart).empty || written_children.binary_search(&counterpart).is_err() {
            return None;
        }
        if formats_references(&source, element, &written, counterpart)? {
            continue;
        }
        replacements.push((
            written.elements[counterpart].range.clone(),
            revision.range.clone(),
        ));
    }
    crate::sort::sort_by_key(&mut replacements, &|(range, _)| range.start);
    Some(replacements)
}

/// What a save that changes only run formatting writes for the paragraph `source` given its
/// rewrite `written`: `written` with each `w:ins` or `w:del` of `source` whose runs hold note
/// references and nothing else put back as its source bytes, when every other run of a note
/// reference keeps its source bytes and place or [`base_writes_paragraph`] holds for `written`;
/// otherwise the elements writing it would drop.
pub(crate) fn format_edit<'a>(
    source: &str,
    written: &'a str,
) -> Result<Cow<'a, str>, Vec<&'static str>> {
    let source_tags = tags(source).unwrap_or_default();
    let revisions = reference_revisions(source, &source_tags);
    if revisions.is_empty() {
        let dropped = dropped_by_formatting(source, written);
        return if !dropped.is_empty() {
            Err(dropped)
        } else if !tracks_note_reference(&source_tags)
            || keeps_reference_runs(source, written) == Some(true)
            || base_writes_paragraph(source, written)
        {
            Ok(Cow::Borrowed(written))
        } else {
            Err(dropped_by_format_edit(source, written))
        };
    }
    let Some(replacements) = restorations(source, source_tags, written, &revisions) else {
        return Err(dropped_by_format_edit(source, written));
    };
    let mut restored = written.to_owned();
    for (range, bytes) in replacements.into_iter().rev() {
        restored.replace_range(range, &source[bytes]);
    }
    let dropped = dropped_by_formatting(source, &restored);
    if !dropped.is_empty() {
        return Err(dropped);
    }
    if keeps_reference_runs(source, &restored) == Some(true)
        || base_writes_paragraph(source, written)
    {
        Ok(Cow::Owned(restored))
    } else {
        Err(dropped_by_format_edit(source, written))
    }
}

/// The elements outside paragraphs that `written` holds fewer of than `source`: table, cell and
/// section properties and the like, which a paragraph's own save never touches.
pub(crate) fn dropped_outside_paragraphs(source: &str, written: &str) -> Vec<String> {
    let counts = |xml: &'_ str| {
        let mut counts: BTreeMap<String, u32> = BTreeMap::new();
        let mut depth = 0usize;
        for tag in tags(xml).unwrap_or_default() {
            if tag.name == "w:p" {
                if tag.end {
                    depth = depth.saturating_sub(1);
                } else if !tag.empty {
                    depth += 1;
                }
            } else if depth == 0 && !tag.end {
                *counts.entry(tag.name.to_owned()).or_default() += 1;
            }
        }
        counts
    };
    let after = counts(written);
    counts(source)
        .into_iter()
        .filter(|(name, count)| after.get(name).copied().unwrap_or_default() < *count)
        .map(|(name, _)| name)
        .collect()
}

/// The reason recorded for a paragraph kept as its source, its ordinal and what writing it would
/// have dropped.
fn kept_reason(ordinal: u32, dropped: &[&str]) -> String {
    format!("{KEPT_UNCHANGED}:{ordinal}:{}", dropped.join(","))
}

/// The ordinal and dropped elements in a reason from [`kept_reason`].
pub(crate) fn parse_kept_reason(reason: &str) -> Option<(u32, Vec<String>)> {
    let (ordinal, dropped) = reason
        .strip_prefix(KEPT_UNCHANGED)?
        .strip_prefix(':')?
        .split_once(':')?;
    Some((
        ordinal.parse().ok()?,
        dropped.split(',').map(str::to_owned).collect(),
    ))
}

/// The start of the text of a paragraph.
pub(crate) fn paragraph_text(xml: &str, limit: usize) -> Option<String> {
    let mut text = String::new();
    let mut open = None;
    for tag in tags(xml)? {
        if tag.name != "w:t" {
            continue;
        }
        if tag.end {
            if let Some(start) = open.take() {
                text.push_str(&unescaped(xml, start..tag.range.start)?);
            }
        } else if !tag.empty {
            open = Some(tag.range.end);
        }
        if text.chars().count() >= limit {
            break;
        }
    }
    Some(text.chars().take(limit).collect())
}

/// Whether every change to `part` is of run formatting alone, so that no save of it has to give
/// up a source paragraph's structure to record what the user did.
pub(crate) fn format_only_part(part: &S13SplicedPart) -> bool {
    let format_only: BTreeSet<u32> = part.format_only.iter().copied().collect();
    !part.changed.is_empty()
        && part.inserted.is_empty()
        && part.removed.is_empty()
        && part.table_patches.is_empty()
        && part
            .changed
            .iter()
            .all(|ordinal| format_only.contains(ordinal))
}

/// The content of a block-level content control: a paragraph in it is replaced in place, its
/// control's properties and its sibling paragraphs kept, as one directly in a story is.
const BLOCK_CONTROL_CONTENT: &str = "w:sdtContent";

const PARENTS: [&str; 6] = [
    "w:body",
    "w:tc",
    "w:hdr",
    "w:ftr",
    "w:footnote",
    "w:endnote",
];

/// Range ends by kind, ID and whether the end opens its range, with how often each occurs.
type Ends<'x> = BTreeMap<(&'x str, String, bool), usize>;

struct Ranges<'x> {
    all: Ends<'x>,
    unpaired: Ends<'x>,
    field_or_move: bool,
}

/// Whether `xml`, one paragraph, holds no equations or content controls and pairs only within
/// itself, so that rewriting it leaves every other paragraph's markup whole.
fn simple(xml: &str) -> Option<bool> {
    Some(unwrapped(xml)? && pairs_within(xml)?)
}

/// Whether `xml` holds no equations or content controls.
fn unwrapped(xml: &str) -> Option<bool> {
    Some(!tags(xml)?.iter().any(|tag| {
        !tag.end
            && matches!(
                tag.name
                    .rsplit_once(':')
                    .map_or(tag.name, |(_, local)| local),
                "oMath" | "oMathPara" | "sdt"
            )
    }))
}

/// Whether rewriting `source`, one paragraph, as `written` leaves every other paragraph's markup
/// whole: neither holds equations or content controls, and both hold the same ends of ranges
/// whose other end lies outside the paragraph. Proofing marks are left out of the comparison,
/// as the model drops them and Word recomputes them.
fn keeps_ranges(source: &str, written: &str) -> Option<bool> {
    fn crossing(xml: &str) -> Option<(Ends<'_>, Ends<'_>)> {
        let mut ranges = ranges(xml)?;
        if ranges.field_or_move {
            return None;
        }
        ranges
            .unpaired
            .retain(|(kind, _, _), _| !matches!(*kind, "spell" | "gram"));
        ranges.all.retain(|(kind, id, _), _| {
            ranges.unpaired.contains_key(&(*kind, id.clone(), true))
                || ranges.unpaired.contains_key(&(*kind, id.clone(), false))
        });
        Some((ranges.unpaired, ranges.all))
    }
    Some(unwrapped(source)? && unwrapped(written)? && crossing(source)? == crossing(written)?)
}

/// How many fields that start before `xml` end or separate in it, and how many it leaves open.
pub(super) fn crossing_fields(xml: &str) -> Option<[usize; 3]> {
    crossing_fields_of(xml, &tags(xml)?)
}

fn crossing_fields_of(xml: &str, tags: &[Tag<'_>]) -> Option<[usize; 3]> {
    let [mut ends, mut separators, mut open] = [0; 3];
    for tag in tags
        .iter()
        .filter(|tag| !tag.end && local_name(tag.name) == "fldChar")
    {
        match unescaped(xml, attribute(tag, "w:fldCharType")?)?.as_str() {
            "begin" => open += 1,
            "end" if open > 0 => open -= 1,
            "end" => ends += 1,
            _ => separators += usize::from(open == 0),
        }
    }
    Some([ends, separators, open])
}

/// Whether writing the table `source` as `written`, empty when it is deleted, leaves the markup
/// around it whole: both hold the same moves and the same ends of fields and ranges whose other
/// end lies outside the table.
pub(super) fn keeps_table_ranges(source: &str, written: &str) -> Option<bool> {
    fn read(xml: &str) -> Option<([usize; 3], Ends<'_>, usize)> {
        let tags = tags(xml)?;
        let moves = tags.iter().filter(|tag| {
            let local = local_name(tag.name);
            !tag.end && (local.starts_with("move") || local.starts_with("customXmlMove"))
        });
        let moves = moves.count();
        let mut ends = ranges_of(xml, &tags)?.unpaired;
        ends.retain(|(kind, _, _), _| !matches!(*kind, "spell" | "gram"));
        Some((crossing_fields_of(xml, &tags)?, ends, moves))
    }
    Some(read(source)? == read(written)?)
}

/// The permission markers that take the place of the deleted `table`: those whose other end lies
/// outside it. `None` when it holds other markup that reaches out of it.
pub(super) fn deleted_table(table: &str) -> Option<String> {
    let unpaired = ranges(table)?.unpaired;
    let mut left = String::new();
    for tag in tags(table)?.iter().filter(|tag| !tag.end) {
        let opens = match local_name(tag.name) {
            "permStart" => true,
            "permEnd" => false,
            _ => continue,
        };
        let id = unescaped(table, attribute(tag, "w:id")?)?;
        if unpaired.contains_key(&("perm", id, opens)) {
            tag.empty.then_some(())?;
            left.push_str(&table[tag.range.clone()]);
        }
    }
    keeps_table_ranges(table, &left)?.then_some(left)
}

/// Whether every permission range with an end in `paragraphs` has its other end there too.
pub(super) fn holds_whole_permissions(paragraphs: &str) -> bool {
    ranges(paragraphs).is_some_and(|ranges| ranges.unpaired.keys().all(|end| end.0 != "perm"))
}

/// `xml` without its field characters. `None` with one that holds data, unless `data` allows it:
/// the data stays then. `local_only` asks for fields that begin and end in `xml`.
fn without_field_characters(xml: &str, local_only: bool, data: bool) -> Option<String> {
    let mut depth = 0usize;
    let mut cursor = 0;
    let mut output = String::new();
    for tag in tags(xml)? {
        if tag.name != "w:fldChar" {
            continue;
        }
        if (!tag.empty || tag.end) && !data {
            return None;
        }
        if local_only && !tag.end {
            match unescaped(xml, attribute(&tag, "w:fldCharType")?)?.as_str() {
                "begin" => depth += 1,
                "end" => depth = depth.checked_sub(1)?,
                "separate" if depth > 0 => {}
                _ => return None,
            }
        }
        output.push_str(&xml[cursor..tag.range.start]);
        cursor = tag.range.end;
    }
    output.push_str(&xml[cursor..]);
    (depth == 0).then_some(output)
}

fn keeps_local_field_ranges(source: &str, written: &str, data: bool) -> Option<bool> {
    keeps_ranges(
        &without_field_characters(source, true, data)?,
        &without_field_characters(written, true, data)?,
    )
}

/// Whether `written` leaves open or closes the same fields outside it as `source` does, so that
/// writing it in place of `source` keeps every field around it. False where
/// [`unpaired_field_characters`] is `None`.
fn keeps_field_characters(source: &str, written: &str) -> bool {
    unpaired_field_characters(source)
        .is_some_and(|unpaired| unpaired_field_characters(written) == Some(unpaired))
}

/// The field characters in `xml` whose partners lie outside it, by type and in order: the
/// separates and ends of fields it does not begin, then the begins of fields it does not end,
/// each with the separates that follow it. A field begun and ended in `xml` is left out with
/// everything in it, so the list is empty where every field in `xml` is whole. `None` on a
/// field character without a begin, separate or end type.
fn unpaired_field_characters(xml: &str) -> Option<Vec<&'static str>> {
    let mut unpaired = Vec::new();
    let mut open = Vec::new();
    for kind in field_character_types(xml)? {
        match kind {
            "begin" => {
                open.push(unpaired.len());
                unpaired.push("begin");
            }
            "end" => match open.pop() {
                Some(begin) => unpaired.truncate(begin),
                None => unpaired.push("end"),
            },
            _ => unpaired.push(kind),
        }
    }
    Some(unpaired)
}

/// The types of the field characters in `xml`, in order. `None` on a field character without a
/// begin, separate or end type.
fn field_character_types(xml: &str) -> Option<Vec<&'static str>> {
    let mut types = Vec::new();
    for tag in tags(xml)? {
        if tag.end || local_name(tag.name) != "fldChar" {
            continue;
        }
        types.push(field_character_type(xml, &tag)?);
    }
    Some(types)
}

fn field_character_type(xml: &str, tag: &Tag<'_>) -> Option<&'static str> {
    match &*unescaped(xml, attribute(tag, "w:fldCharType")?)? {
        "begin" => Some("begin"),
        "separate" => Some("separate"),
        "end" => Some("end"),
        _ => None,
    }
}

fn spanning_field_boundaries(xml: &str) -> Option<HashSet<usize>> {
    let mut boundaries = HashSet::new();
    let mut paragraphs = Vec::new();
    let mut stories = vec![Vec::new()];
    for tag in tags(xml)? {
        match tag.name {
            "w:p" if tag.end => {
                paragraphs.pop();
            }
            "w:p" if !tag.empty => paragraphs.push(tag.range.start),
            "w:txbxContent" | "w:footnote" | "w:endnote" | "w:comment" if tag.end => {
                stories.pop();
            }
            "w:txbxContent" | "w:footnote" | "w:endnote" | "w:comment" if !tag.empty => {
                stories.push(Vec::new());
            }
            _ if !tag.end && local_name(tag.name) == "fldChar" => {
                let Some(&paragraph) = paragraphs.last() else {
                    continue;
                };
                let fields = stories.last_mut()?;
                match field_character_type(xml, &tag) {
                    Some("begin") => fields.push((paragraph, Vec::new())),
                    Some("separate") => {
                        if let Some((_, separates)) = fields.last_mut() {
                            separates.push(paragraph);
                        }
                    }
                    Some("end") => {
                        if let Some((begin, separates)) = fields.pop()
                            && begin != paragraph
                        {
                            boundaries.extend([begin, paragraph]);
                            boundaries.extend(separates);
                        }
                    }
                    _ => {}
                }
            }
            _ => {}
        }
    }
    Some(boundaries)
}

/// How many fields `xml` begins and ends outside every other field before the first field it
/// begins and does not end. `None` where `xml` ends every field it begins or
/// [`field_character_types`] is `None`.
fn whole_fields_before_open(xml: &str) -> Option<usize> {
    let mut whole = 0usize;
    let mut open = Vec::new();
    for kind in field_character_types(xml)? {
        match kind {
            "begin" => open.push(whole),
            "end" => {
                if open.pop().is_some() && open.is_empty() {
                    whole += 1;
                }
            }
            _ => {}
        }
    }
    open.first().copied()
}

fn local_name(name: &str) -> &str {
    name.rsplit_once(':').map_or(name, |(_, local)| local)
}

/// Whether `tag` declares a namespace prefix or the default namespace.
fn declares_namespace(tag: &Tag<'_>) -> bool {
    tag.attributes
        .iter()
        .any(|(name, _)| *name == "xmlns" || name.starts_with("xmlns:"))
}

/// `written`, one paragraph written in place of the paragraph `source`, changed to leave open or
/// close the same fields outside it as `source` does, where neither paragraph's start tag
/// declares a namespace. Where `source` closes fields begun before it with runs holding only
/// their ends, last in the paragraph, and `written` closes none, those runs are appended to
/// `written`. Where `source` leaves one field open and `written` writes it closed with a last run
/// holding only its end, that run is removed. Where a tracked change of `source` opens the field,
/// which `written` never holds, the opening is put back into that change. Both provided as many
/// whole fields come before the open one as in `source`. `None` for every other paragraph.
fn carry_field_characters(source: &str, written: &str) -> Option<String> {
    let wanted = unpaired_field_characters(source)?;
    if wanted.is_empty() || !unpaired_field_characters(written)?.is_empty() {
        return None;
    }
    let source_tags = tags(source)?;
    let written_tags = tags(written)?;
    if declares_namespace(source_tags.first()?) || declares_namespace(written_tags.first()?) {
        return None;
    }
    let carried = if wanted.iter().all(|kind| *kind == "end") {
        let (inner, elements) = paragraph_elements(&source_tags)?;
        let mut runs = Vec::new();
        for element in elements.iter().rev() {
            let element = &inner[element.clone()];
            if !lone_field_end(source, element) {
                break;
            }
            runs.push(element.first()?.range.start..element.last()?.range.end);
        }
        let before = &source[..runs.last()?.start];
        if !unpaired_field_characters(before)?.is_empty() {
            return None;
        }
        paragraph_elements(&written_tags)?;
        let close = written_tags.last()?.range.start;
        let mut carried = written[..close].to_owned();
        for run in runs.iter().rev() {
            carried.push_str(&source[run.clone()]);
        }
        carried.push_str(&written[close..]);
        carried
    } else if wanted.first() == Some(&"begin") && wanted[1..].iter().all(|kind| *kind == "separate")
    {
        let (inner, elements) = paragraph_elements(&written_tags)?;
        let last = &inner[elements.last()?.clone()];
        let carried = if let Some(change) = change_opening_a_field(source, &source_tags) {
            let opening = field_opening(source, change)?;
            let alike = changes_like(source, &change[0], source, &source_tags)?;
            let living = changes_like(source, &change[0], written, &written_tags)?;
            if alike.first()?.range != change[0].range
                || (alike.len() > 1 && alike.len() != living.len())
            {
                return None;
            }
            let at = living.first()?.range.end;
            format!("{}{opening}{}", &written[..at], &written[at..])
        } else if lone_field_end(written, last) {
            let run = last.first()?.range.start..last.last()?.range.end;
            format!("{}{}", &written[..run.start], &written[run.end..])
        } else {
            return None;
        };
        if whole_fields_before_open(&carried)? != whole_fields_before_open(source)? {
            return None;
        }
        carried
    } else {
        return None;
    };
    let kept = unpaired_field_characters(&carried)? == wanted;
    kept.then_some(carried)
}

/// The tags of `tags`, one `w:p` element, between its start and end tags, with the index ranges
/// in them of the elements directly inside it. `None` where `tags` is not one paragraph.
pub(super) fn paragraph_elements<'t, 'a>(
    tags: &'t [Tag<'a>],
) -> Option<(&'t [Tag<'a>], Vec<Range<usize>>)> {
    let [open, inner @ .., close] = tags else {
        return None;
    };
    if open.end || open.empty || local_name(open.name) != "p" || !close.end {
        return None;
    }
    Some((inner, top_level_elements(inner)?))
}

/// The index ranges in `tags` of the elements at its top level. `None` where an end tag in
/// `tags` closes nothing it opened or an element is left open.
pub(super) fn top_level_elements(tags: &[Tag<'_>]) -> Option<Vec<Range<usize>>> {
    let mut elements = Vec::new();
    let mut depth = 0usize;
    let mut start = 0;
    for (index, tag) in tags.iter().enumerate() {
        if tag.end {
            depth = depth.checked_sub(1)?;
        } else if !tag.empty {
            depth += 1;
        }
        if depth == 0 {
            elements.push(start..index + 1);
            start = index + 1;
        }
    }
    (depth == 0).then_some(elements)
}

/// The tracked change directly in the paragraph `xml` that opens a field and leaves it open.
fn change_opening_a_field<'t, 'a>(xml: &str, tags: &'t [Tag<'a>]) -> Option<&'t [Tag<'a>]> {
    let (inner, elements) = paragraph_elements(tags)?;
    let mut elements = elements.into_iter().map(|element| &inner[element]);
    elements.find(|element| {
        let range = element[0].range.start..element[element.len() - 1].range.end;
        matches!(
            local_name(element[0].name),
            "ins" | "del" | "moveFrom" | "moveTo"
        ) && unpaired_field_characters(&xml[range]).is_some_and(|kinds| kinds.contains(&"begin"))
    })
}

/// The start tags of the changes directly in the paragraph `other` with the kind, number, author
/// and date of `change`, a start tag in `xml`. One insertion is cut into several at a bookmark;
/// parts with nothing between them count once.
fn changes_like<'t, 'a>(
    xml: &str,
    change: &Tag<'_>,
    other: &str,
    tags: &'t [Tag<'a>],
) -> Option<Vec<&'t Tag<'a>>> {
    let stamp = |xml: &str, tag: &Tag<'_>| {
        ["w:id", "w:author", "w:date"]
            .map(|name| attribute(tag, name).and_then(|range| unescaped(xml, range)))
    };
    let wanted = stamp(xml, change);
    let (inner, elements) = paragraph_elements(tags)?;
    let mut before = false;
    let starts = elements.into_iter().map(|element| &inner[element.start]);
    let parts = starts.filter(|tag| {
        let alike = !tag.empty
            && local_name(tag.name) == local_name(change.name)
            && wanted[0].is_some()
            && stamp(other, tag) == wanted;
        let touches = std::mem::replace(&mut before, alike);
        alike && !touches
    });
    Some(parts.collect())
}

/// The runs from the begin to the separate of the field that `change`, a tracked change in `xml`,
/// opens first. `None` where it begins with anything else or the run of the separate goes on.
fn field_opening<'a>(xml: &'a str, change: &[Tag<'_>]) -> Option<&'a str> {
    let [open, runs @ .., close] = change else {
        return None;
    };
    if whole_fields_before_open(&xml[open.range.end..close.range.start])? > 0 {
        return None;
    }
    for (index, run) in top_level_elements(runs)?.into_iter().enumerate() {
        let [_, content @ .., end] = &runs[run] else {
            return None;
        };
        let held = top_level_elements(content)?.into_iter();
        let mut held = held
            .map(|at| local_name(content[at.start].name))
            .filter(|name| *name != "rPr");
        if index == 0 && held.next() != Some("fldChar") {
            return None;
        }
        let opening = &xml[open.range.end..end.range.end];
        let unpaired = unpaired_field_characters(opening)?;
        if unpaired != ["begin"] {
            let whole = unpaired == ["begin", "separate"]
                && held.next_back().is_none_or(|name| name == "fldChar");
            return whole.then_some(opening);
        }
    }
    None
}

/// Whether `tags`, one element of `xml`, is a run holding only an empty field end character,
/// after its properties if it has any.
fn lone_field_end(xml: &str, tags: &[Tag<'_>]) -> bool {
    let [open, inner @ .., close] = tags else {
        return false;
    };
    let Some(elements) = top_level_elements(inner) else {
        return false;
    };
    let character = match elements.as_slice() {
        [character] => character,
        [first, character] if local_name(inner[first.start].name) == "rPr" => character,
        _ => return false,
    };
    let [tag] = &inner[character.clone()] else {
        return false;
    };
    let kind = attribute(tag, "w:fldCharType").and_then(|value| unescaped(xml, value));
    local_name(open.name) == "r"
        && close.end
        && tag.empty
        && local_name(tag.name) == "fldChar"
        && kind.as_deref() == Some("end")
}

/// Whether `xml`, one paragraph, holds both ends of everything in it that can pair across
/// paragraphs, each opened before it is closed, and no field character or move. `None` where
/// [`unpaired`] is.
fn pairs_within(xml: &str) -> Option<bool> {
    Some(unpaired(xml)?.is_empty())
}

/// The ends in `xml`, one paragraph, of bookmarks, permissions, comment and custom XML ranges and
/// proofing marks whose other end lies outside it: an end that closes what `xml` has not opened,
/// or opens what it does not close. `None` on a field character or move, whose partners lie
/// elsewhere, on a range marker without an ID and on a proofing mark without a type.
fn unpaired(xml: &str) -> Option<Ends<'_>> {
    let ranges = ranges(xml)?;
    (!ranges.field_or_move).then_some(ranges.unpaired)
}

fn ranges(xml: &str) -> Option<Ranges<'_>> {
    ranges_of(xml, &tags(xml)?)
}

/// [`ranges`] of `xml`, whose tags are `tags`.
fn ranges_of<'a>(xml: &'a str, tags: &[Tag<'a>]) -> Option<Ranges<'a>> {
    let mut open: HashMap<(&str, String), usize> = HashMap::new();
    let mut ends = Ends::new();
    let mut all = Ends::new();
    let mut field_or_move = false;
    for tag in tags {
        if tag.end {
            continue;
        }
        let local = tag
            .name
            .rsplit_once(':')
            .map_or(tag.name, |(_, local)| local);
        if local == "fldChar" || local.starts_with("move") || local.starts_with("customXmlMove") {
            field_or_move = true;
        }
        let (kind, id, opens) = if local == "proofErr" {
            let (kind, opens) = match &*unescaped(xml, attribute(tag, "w:type")?)? {
                "spellStart" => ("spell", true),
                "spellEnd" => ("spell", false),
                "gramStart" => ("gram", true),
                "gramEnd" => ("gram", false),
                _ => return None,
            };
            (kind, String::new(), opens)
        } else {
            let (kind, opens) = match local {
                "bookmarkStart" => ("bookmark", true),
                "bookmarkEnd" => ("bookmark", false),
                "permStart" => ("perm", true),
                "permEnd" => ("perm", false),
                name => match (
                    name.strip_suffix("RangeStart"),
                    name.strip_suffix("RangeEnd"),
                ) {
                    (Some(kind), _) => (kind, true),
                    (_, Some(kind)) => (kind, false),
                    _ => continue,
                },
            };
            (kind, unescaped(xml, attribute(tag, "w:id")?)?, opens)
        };
        *all.entry((kind, id.clone(), opens)).or_insert(0) += 1;
        let count = open.entry((kind, id.clone())).or_insert(0);
        if opens {
            *count += 1;
        } else if *count == 0 {
            *ends.entry((kind, id, false)).or_insert(0) += 1;
        } else {
            *count -= 1;
        }
    }
    for ((kind, id), count) in open {
        if count > 0 {
            ends.insert((kind, id, true), count);
        }
    }
    Some(Ranges {
        all,
        unpaired: ends,
        field_or_move,
    })
}

/// The largest integer an ID's number holds exactly.
const MAX_EXACT_ID: f64 = 9_007_199_254_740_991.0;

/// A range or comment ID as the number the parser reads, where its text is a decimal integer
/// the parser reads exactly, or else its text.
pub(super) fn canonical_id(id: String) -> String {
    let digits = id.trim();
    let digits = digits.strip_prefix(['+', '-']).unwrap_or(digits);
    let plain = !digits.is_empty() && digits.bytes().all(|byte| byte.is_ascii_digit());
    match parse_javascript_integer_prefix(&id) {
        Some(value) if plain && value.abs() <= MAX_EXACT_ID => js_number(value),
        _ => id,
    }
}

/// Whether `fragments` hold each range end, by the value of its ID, at most as often as
/// `source`, the spliced part, or at most once.
fn unique_ranges<'x>(source: &str, fragments: impl IntoIterator<Item = &'x str>) -> Option<bool> {
    fn by_value(ends: Ends<'_>) -> Ends<'_> {
        let mut values = Ends::new();
        for ((kind, id, opens), count) in ends {
            *values.entry((kind, canonical_id(id), opens)).or_insert(0) += count;
        }
        values
    }
    let held = by_value(ranges(source).map_or_else(Ends::new, |ranges| ranges.all));
    let mut ends = Ends::new();
    for fragment in fragments {
        for (end, count) in by_value(ranges(fragment)?.all) {
            if matches!(end.0, "spell" | "gram") {
                continue;
            }
            let allowed = held.get(&end).copied().unwrap_or(0).max(1);
            let total = ends.entry(end).or_insert(0);
            *total += count;
            if *total > allowed {
                return Some(false);
            }
        }
    }
    Some(true)
}

/// The comment markers `written`, the XML written for an unchanged paragraph, adds to `source`,
/// the paragraph's source XML, each as the offset in `source` it goes at and its markup in
/// `written`: a range start or end as its tag, a reference as the run that holds only it. Each
/// goes right after the marker it follows in `written`, or after that marker's reference run.
/// `None` unless `written` holds `source`'s comment markers, other than those `unloaded` holds,
/// in order with only such markers added, each after a marker that is an empty range tag or
/// alone in its run.
fn added_comment_ranges<'w>(
    source: &str,
    written: &'w str,
    unloaded: &CommentKeys,
) -> Option<Vec<(usize, &'w str)>> {
    fn markers<'x>(xml: &'x str, tags: &[Tag<'x>]) -> Option<Vec<(usize, String)>> {
        tags.iter()
            .enumerate()
            .filter(|(_, tag)| {
                !tag.end
                    && matches!(
                        tag.name,
                        "w:commentRangeStart" | "w:commentRangeEnd" | "w:commentReference"
                    )
            })
            .map(|(index, tag)| Some((index, unescaped(xml, attribute(tag, "w:id")?)?)))
            .collect()
    }
    let source_tags = tags(source)?;
    let written_tags = tags(written)?;
    let mut source_markers = markers(source, &source_tags)?;
    if !unloaded.is_empty() {
        source_markers.retain(|(index, id)| {
            !unloaded.contains(&(
                source_tags[*index].name.to_owned(),
                canonical_id(id.clone()),
            ))
        });
    }
    let mut held = source_markers.iter().peekable();
    let mut after = None;
    let mut added = Vec::new();
    for (index, id) in markers(written, &written_tags)? {
        let name = written_tags[index].name;
        if let Some((kept, _)) =
            held.next_if(|(kept, kept_id)| source_tags[*kept].name == name && *kept_id == id)
        {
            after = comment_marker_markup(&source_tags, *kept).map(|span| span.end);
            continue;
        }
        added.push((
            after?,
            &written[comment_marker_markup(&written_tags, index)?],
        ));
    }
    (held.next().is_none() && !added.is_empty()).then_some(added)
}

fn comment_marker_markup(tags: &[Tag<'_>], index: usize) -> Option<Range<usize>> {
    let tag = &tags[index];
    if tag.name != "w:commentReference" {
        return tag.empty.then(|| tag.range.clone());
    }
    let close = tags
        .get(index + 1)
        .filter(|tag| tag.end && tag.name == "w:r")?;
    let mut at = index.checked_sub(1)?;
    if tags[at].empty && tags[at].name == "w:rPr" {
        at = at.checked_sub(1)?;
    }
    if tags[at].end && tags[at].name == "w:rPr" {
        let mut depth = 0usize;
        loop {
            if tags[at].end {
                depth += 1;
            } else if !tags[at].empty {
                depth = depth.checked_sub(1)?;
            }
            if depth == 0 {
                break;
            }
            at = at.checked_sub(1)?;
        }
        at = at.checked_sub(1)?;
    }
    let open = &tags[at];
    (open.name == "w:r" && !open.end && !open.empty).then(|| open.range.start..close.range.end)
}

fn comment_removal_spans(
    xml: &str,
    remove: impl Fn(&str, &str) -> bool,
) -> Option<Vec<Range<usize>>> {
    let parsed = tags(xml)?;
    let mut parents = vec![None; parsed.len()];
    let mut children: HashMap<usize, Vec<usize>> = HashMap::new();
    let mut ends = HashMap::new();
    let mut stack: Vec<usize> = Vec::new();
    for (index, tag) in parsed.iter().enumerate() {
        if tag.end {
            let open = stack.pop()?;
            if parsed[open].name != tag.name {
                return None;
            }
            ends.insert(open, index);
        } else {
            parents[index] = stack.last().copied();
            if let Some(parent) = parents[index] {
                children.entry(parent).or_default().push(index);
            }
            if !tag.empty {
                stack.push(index);
            }
        }
    }
    let span = |index: usize| -> Option<Range<usize>> {
        let tag = &parsed[index];
        Some(
            tag.range.start..if tag.empty {
                tag.range.end
            } else {
                parsed[*ends.get(&index)?].range.end
            },
        )
    };
    let mut removed = HashSet::new();
    for (index, tag) in parsed.iter().enumerate() {
        if tag.end
            || !matches!(
                tag.name,
                "w:commentRangeStart" | "w:commentRangeEnd" | "w:commentReference"
            )
        {
            continue;
        }
        if let Some(id) = attribute(tag, "w:id").and_then(|range| unescaped(xml, range))
            && remove(tag.name, &canonical_id(id))
        {
            removed.insert(index);
        }
    }
    let runs: HashSet<_> = removed
        .iter()
        .filter_map(|index| {
            (parsed[*index].name == "w:commentReference")
                .then_some(parents[*index])
                .flatten()
        })
        .filter(|parent| parsed[*parent].name == "w:r")
        .collect();
    let mut spans = removed
        .iter()
        .map(|index| span(*index))
        .collect::<Option<Vec<_>>>()?;
    for run in runs {
        let mut cursor = parsed[run].range.end;
        let mut pure = true;
        for child in children.get(&run)? {
            let child_span = span(*child)?;
            pure &= xml[cursor..child_span.start].trim().is_empty()
                && (parsed[*child].name == "w:rPr" || removed.contains(child));
            cursor = child_span.end;
        }
        let close = parsed[*ends.get(&run)?].range.start;
        if pure && xml[cursor..close].trim().is_empty() {
            spans.push(span(run)?);
        }
    }
    crate::sort::sort_by_key(&mut spans, &|range| {
        (range.start, std::cmp::Reverse(range.end))
    });
    let mut outer = Vec::new();
    let mut end = 0;
    for range in spans {
        if range.start < end {
            continue;
        }
        end = range.end;
        outer.push(range);
    }
    Some(outer)
}

pub(super) fn remove_comment_markers(xml: &str, ids: &HashSet<String>) -> Option<String> {
    let mut result = xml.to_owned();
    for span in comment_removal_spans(xml, |_, id| ids.contains(id))?
        .into_iter()
        .rev()
    {
        result.replace_range(span, "");
    }
    Some(result)
}

/// `source`, an unchanged paragraph's source XML, with the comment markers `written` lacks
/// taken out, other than those `unloaded` holds, which stay where they are, and with those
/// `written` adds put in (see [`added_comment_ranges`]). `None` when that changes nothing or
/// does not leave `source` with the comment markers of `written`.
fn changed_comment_ranges(source: &str, written: &str, unloaded: &CommentKeys) -> Option<String> {
    let keys = |xml: &str| -> Option<HashSet<(String, String)>> {
        tags(xml)?
            .iter()
            .filter(|tag| {
                !tag.end
                    && matches!(
                        tag.name,
                        "w:commentRangeStart" | "w:commentRangeEnd" | "w:commentReference"
                    )
            })
            .map(|tag| {
                Some((
                    tag.name.to_owned(),
                    canonical_id(unescaped(xml, attribute(tag, "w:id")?)?),
                ))
            })
            .collect()
    };
    let held = keys(written)?;
    let spans = comment_removal_spans(source, |name, id| {
        let key = (name.to_owned(), id.to_owned());
        !held.contains(&key) && !unloaded.contains(&key)
    })?;
    let mut result = source.to_owned();
    for span in spans.iter().rev() {
        result.replace_range(span.clone(), "");
    }
    if let Some(added) = added_comment_ranges(&result, written, unloaded) {
        return Some(with_insertions(&result, &added));
    }
    if spans.is_empty() {
        return None;
    }
    let mut kept = keys(&result)?;
    kept.retain(|key| !unloaded.contains(key));
    (kept == held).then_some(result)
}

/// Comment markers by element name and canonical ID.
pub(crate) type CommentKeys = HashSet<(String, String)>;

/// The comments a save deletes and the comment markers its model holds, which decide the source
/// comment markers a splice keeps in a paragraph it leaves alone (see
/// [`unloaded_comment_markers`]).
#[derive(Clone, Copy)]
pub(crate) struct SavedComments<'a> {
    /// The IDs of the comments the save deletes.
    pub deleted: &'a HashSet<String>,
    /// The comment markers the saved model holds anywhere in the document.
    pub held: &'a CommentKeys,
    /// Set when a splice relying on a complete change list rewrites another paragraph.
    pub rewritten_outside_changes: Option<&'a Cell<bool>>,
}

impl SavedComments<'_> {
    pub(super) fn complete_changes(self) -> bool {
        self.rewritten_outside_changes.is_some()
    }
}

/// The comment markers of `xml` that carry an ID, by element name and canonical ID.
fn comment_keys(xml: &str) -> CommentKeys {
    tags(xml)
        .unwrap_or_default()
        .into_iter()
        .filter(|tag| {
            !tag.end
                && matches!(
                    tag.name,
                    "w:commentRangeStart" | "w:commentRangeEnd" | "w:commentReference"
                )
        })
        .filter_map(|tag| {
            let id = unescaped(xml, attribute(&tag, "w:id")?)?;
            Some((tag.name.to_owned(), canonical_id(id)))
        })
        .collect()
}

pub(super) fn changes_comment_references(
    source: &str,
    written: &str,
    comment_ids: &HashSet<String>,
) -> bool {
    if comment_ids.is_empty() {
        return false;
    }
    let counts = |xml: &str| {
        let mut counts = HashMap::<String, usize>::new();
        for tag in tags(xml).unwrap_or_default() {
            if tag.end || tag.name != "w:commentReference" {
                continue;
            }
            if let Some(id) = attribute(&tag, "w:id")
                .and_then(|range| unescaped(xml, range))
                .and_then(|id| parse_javascript_integer_prefix(&id))
                .map(js_number)
                && comment_ids.contains(&id)
            {
                *counts.entry(id).or_default() += 1;
            }
        }
        counts
    };
    counts(source) != counts(written)
}

/// The marks of comments in the paragraph `xml`, in order: element name, canonical ID and place. A
/// reference is its whole run.
fn placed_comment_marks(xml: &str) -> Option<Vec<(&str, String, Range<usize>)>> {
    let tags = tags(xml)?;
    let mut marks = Vec::new();
    let mut run = 0;
    for (index, tag) in tags.iter().enumerate() {
        let closed = |name| {
            let mut behind = tags[index..].iter();
            behind.find(|tag| tag.end && tag.name == name)
        };
        let place = match tag.name {
            "w:r" if !tag.end => {
                run = tag.range.start;
                continue;
            }
            "w:commentRangeStart" | "w:commentRangeEnd" if tag.empty => tag.range.clone(),
            "w:commentRangeStart" | "w:commentRangeEnd" if !tag.end => {
                tag.range.start..closed(tag.name)?.range.end
            }
            "w:commentReference" if !tag.end => run..closed("w:r")?.range.end,
            _ => continue,
        };
        let id = unescaped(xml, attribute(tag, "w:id")?)?;
        marks.push((tag.name, canonical_id(id), place));
    }
    Some(marks)
}

/// The canonical IDs of the comments `xml` holds a mark of.
pub(super) fn comment_ids(xml: &str) -> HashSet<String> {
    comment_keys(xml).into_iter().map(|(_, id)| id).collect()
}

/// The patched paragraph `patch` with the marks of the comments that only the model's paragraph
/// `written` holds, as those of a reply given since, each directly behind the last one in the row
/// of marks before it there that `patch` holds too. `None` where that row has none. A comment the
/// source of the part holds a mark of, by its canonical ID in `source_ids`, is not among them.
pub(super) fn with_new_comments<'p>(
    source_ids: impl FnOnce() -> &'p HashSet<String>,
    written: &str,
    patch: &'p str,
) -> Option<Cow<'p, str>> {
    // A part with a prefix of its own is not read here.
    if !written.contains("<w:comment") || !patch.starts_with("<w:p") {
        return Some(Cow::Borrowed(patch));
    }
    let marks = placed_comment_marks(written).unwrap_or_default();
    let own = comment_ids(patch);
    if marks.iter().all(|(_, id, _)| own.contains(id)) {
        return Some(Cow::Borrowed(patch));
    }
    let source_ids = source_ids();
    let mut result = Cow::Borrowed(patch);
    for (index, (_, id, place)) in marks.iter().enumerate() {
        if own.contains(id) || source_ids.contains(id) {
            continue;
        }
        let held = placed_comment_marks(&result)?;
        let mut next = place.start;
        let mut row = marks[..index].iter().rev().take_while(|(_, _, before)| {
            let beside = before.end == next;
            next = before.start;
            beside
        });
        let at = row.find_map(|(name, id, _)| {
            let mut held = held.iter();
            held.find(|(other, held, _)| other == name && held == id)
        });
        let at = at?.2.end;
        result.to_mut().insert_str(at, &written[place.clone()]);
    }
    Some(result)
}

/// The comment markers of `source`, a story part's source XML, whose comment is not one
/// `comments` deletes and which neither the saved model holds anywhere in the document nor any
/// XML of `written` holds, by canonical ID: markers the editing model did not load, which a save
/// keeps where the source has them.
fn unloaded_comment_markers<'w>(
    source: &str,
    written: impl IntoIterator<Item = &'w str>,
    comments: SavedComments<'_>,
) -> CommentKeys {
    if comments.complete_changes() || !source.contains("<w:comment") {
        return CommentKeys::new();
    }
    let written: CommentKeys = written.into_iter().flat_map(comment_keys).collect();
    let mut unloaded = comment_keys(source);
    unloaded.retain(|key| {
        !comments.deleted.contains(&key.1) && !comments.held.contains(key) && !written.contains(key)
    });
    unloaded
}

/// The comment markers the stories `stories` of a model hold, by element name and the canonical
/// ID their written XML spells: in paragraphs, table cells, content controls, hyperlinks, fields,
/// tracked changes, runs and shape text boxes, and in the XML the model replays verbatim. A range
/// end counts as its comment's reference too: the paragraph writer adds a reference after an end
/// whose paragraph holds none.
pub(crate) fn model_comment_markers<'a>(
    stories: impl IntoIterator<Item = &'a [BlockContent]>,
) -> CommentKeys {
    let mut keys = CommentKeys::new();
    for blocks in stories {
        block_comment_markers(blocks, &mut keys);
    }
    keys
}

/// Adds the comment markers the note `note` holds as a save writes it to `keys`: those of its
/// verbatim XML when it has one, which the save writes instead of its content, else those of its
/// content.
pub(crate) fn note_comment_markers(note: &Note, keys: &mut CommentKeys) {
    match note.verbatim_xml.as_deref() {
        Some(xml) => xml_comment_markers(xml, keys),
        None => block_comment_markers(&note.content, keys),
    }
}

/// Adds the comment markers the XML `xml` holds to `keys`.
pub(crate) fn xml_comment_markers(xml: &str, keys: &mut CommentKeys) {
    if xml.contains("<w:comment") {
        keys.extend(comment_keys(xml));
    }
}

/// Adds the marker `name` of comment `id` to `keys`, and for a range end the reference the
/// paragraph writer puts after it unless its paragraph holds one.
fn insert_comment_marker(keys: &mut CommentKeys, name: &str, id: f64) {
    let id = canonical_id(js_number(id));
    if name == "commentRangeEnd" {
        keys.insert(("w:commentReference".to_owned(), id.clone()));
    }
    keys.insert((format!("w:{name}"), id));
}

fn block_comment_markers(blocks: &[BlockContent], keys: &mut CommentKeys) {
    for block in blocks {
        match block {
            BlockContent::Paragraph(paragraph) => {
                for content in &paragraph.content {
                    match content {
                        ParagraphContent::Inline(node) => inline_comment_markers(node, keys),
                        ParagraphContent::Tracked(change) => {
                            for node in &change.content {
                                inline_comment_markers(node, keys);
                            }
                        }
                        ParagraphContent::CommentRange(marker) => {
                            insert_comment_marker(keys, &marker.node_type, marker.id);
                        }
                        ParagraphContent::RangeStart(_) | ParagraphContent::RangeEnd(_) => {}
                    }
                }
            }
            BlockContent::Table(table) => {
                for cell in table.rows.iter().flat_map(|row| &row.cells) {
                    block_comment_markers(&cell.content, keys);
                }
            }
            BlockContent::BlockSdt(sdt) => block_comment_markers(&sdt.content, keys),
            BlockContent::RawXml(raw) => xml_comment_markers(&raw.xml, keys),
        }
    }
}

fn inline_comment_markers(node: &InlineNode, keys: &mut CommentKeys) {
    match node {
        InlineNode::Run(run) => run_comment_markers(run, keys),
        InlineNode::Hyperlink(link) => {
            let structured = link.structured_children.iter().flatten();
            for child in link.children.iter().chain(structured) {
                inline_comment_markers(child, keys);
            }
        }
        InlineNode::SimpleField(field) => {
            for run in &field.content {
                run_comment_markers(run, keys);
            }
        }
        InlineNode::ComplexField(field) => {
            for run in field.field_code.iter().chain(&field.field_result) {
                run_comment_markers(run, keys);
            }
            let structured = [&field.structured_code, &field.structured_result]
                .into_iter()
                .flatten()
                .filter(|content| !content.spans_paragraphs())
                .filter_map(|content| content.inline.as_deref())
                .flatten();
            for node in structured {
                inline_comment_markers(node, keys);
            }
        }
        InlineNode::InlineSdt(sdt) => {
            for node in &sdt.content {
                inline_comment_markers(node, keys);
            }
        }
        InlineNode::Tracked(change) => {
            for node in &change.content {
                inline_comment_markers(node, keys);
            }
        }
        InlineNode::Math(math) => xml_comment_markers(&math.omml_xml, keys),
        InlineNode::RawXml(raw) => xml_comment_markers(&raw.xml, keys),
        InlineNode::BookmarkStart(_) | InlineNode::BookmarkEnd(_) => {}
    }
}

pub(super) fn spanning_result_has_unprojected_comments(nodes: &[InlineNode]) -> bool {
    let mut keys = CommentKeys::new();
    for node in nodes {
        match node {
            InlineNode::Run(_) | InlineNode::SimpleField(_) => {}
            InlineNode::Hyperlink(link) => {
                for child in link.structured_children.iter().flatten() {
                    if !matches!(child, InlineNode::Run(_)) {
                        inline_comment_markers(child, &mut keys);
                    }
                }
            }
            _ => inline_comment_markers(node, &mut keys),
        }
    }
    !keys.is_empty()
}

fn run_comment_markers(run: &Run, keys: &mut CommentKeys) {
    for content in &run.content {
        match content {
            RunContent::CommentReference { id: Some(id) } => {
                insert_comment_marker(keys, "commentReference", *id);
            }
            RunContent::Shape { shape, .. } => shape_comment_markers(shape, keys),
            RunContent::OpaqueDrawing { xml, .. } => xml_comment_markers(xml, keys),
            _ => {}
        }
    }
}

fn shape_comment_markers(shape: &Shape, keys: &mut CommentKeys) {
    let kept = super::shape_edit::kept_source(shape);
    for xml in [&shape.drawing_xml, &shape.drawing_run_xml]
        .into_iter()
        .filter_map(|xml| xml.as_deref())
        .chain(kept)
    {
        xml_comment_markers(xml, keys);
    }
    if let Some(body) = &shape.text_body {
        for value in &body.content {
            json_comment_markers(value, keys);
        }
    }
    if let Some(model) = &shape.drawing_model {
        json_comment_markers(model, keys);
    }
    for child in shape.children.iter().flatten() {
        shape_comment_markers(child, keys);
    }
}

/// Adds the comment markers a model kept as JSON, such as a text box's paragraphs, holds.
fn json_comment_markers(value: &serde_json::Value, keys: &mut CommentKeys) {
    match value {
        serde_json::Value::Object(object) => {
            if let Some(name) = object.get("type").and_then(serde_json::Value::as_str)
                && matches!(
                    name,
                    "commentRangeStart" | "commentRangeEnd" | "commentReference"
                )
                && let Some(id) = object.get("id").and_then(serde_json::Value::as_f64)
            {
                insert_comment_marker(keys, name, id);
            }
            for child in object.values() {
                json_comment_markers(child, keys);
            }
        }
        serde_json::Value::Array(items) => {
            for item in items {
                json_comment_markers(item, keys);
            }
        }
        _ => {}
    }
}

/// `source` with each tag in `added` inserted at its offset.
fn with_insertions(source: &str, added: &[(usize, &str)]) -> String {
    let mut output =
        String::with_capacity(source.len() + added.iter().map(|(_, tag)| tag.len()).sum::<usize>());
    let mut cursor = 0;
    for &(at, tag) in added {
        output.push_str(&source[cursor..at]);
        output.push_str(tag);
        cursor = at;
    }
    output.push_str(&source[cursor..]);
    output
}

pub(crate) fn paragraph_span(xml: &str, occurrence: &ParagraphOccurrence) -> Option<Range<usize>> {
    let start = occurrence.tag.start;
    let relative = element_span(&xml[start..], &[])?;
    Some(start + relative.start..start + relative.end)
}

/// The paragraphs written without a `sourceOrdinal`, each with its anchor from `anchors`, which
/// lists them in writing order; `None` unless each was written right after its `After` anchor
/// or right before its `Before` anchor, besides others with the same anchor.
fn placed<'r>(
    recorded: &'r RecordedParagraphs,
    anchors: &[S13SpliceAnchor],
) -> Option<Vec<(S13SpliceAnchor, &'r str)>> {
    if recorded.inserted.len() != anchors.len() {
        return None;
    }
    let mut next = anchors.iter();
    let entries: Vec<Result<u32, S13SpliceAnchor>> = recorded
        .order
        .iter()
        .map(|entry| match entry {
            Some(ordinal) => Some(Ok(*ordinal)),
            None => next.next().map(|anchor| Err(*anchor)),
        })
        .collect::<Option<_>>()?;
    for (index, entry) in entries.iter().enumerate() {
        let Err(anchor) = *entry else {
            continue;
        };
        let neighbour = match anchor {
            S13SpliceAnchor::After(_) => index.checked_sub(1).and_then(|at| entries.get(at)),
            S13SpliceAnchor::Before(_) => entries.get(index + 1),
        };
        match neighbour {
            Some(Ok(ordinal)) if *ordinal == anchor.ordinal() => {}
            Some(Err(other)) if *other == anchor => {}
            _ => return None,
        }
    }
    Some(
        anchors
            .iter()
            .copied()
            .zip(recorded.inserted.iter().map(String::as_str))
            .collect(),
    )
}

struct RowSpan {
    span: Range<usize>,
    table: usize,
    cells: usize,
    paragraphs: Vec<usize>,
}

fn row_spans(xml: &str) -> Option<Vec<RowSpan>> {
    let paragraphs = paragraph_occurrences(xml)?;
    let before = |end: usize| paragraphs.partition_point(|p| p.tag.start < end);
    let mut tables = Vec::new();
    let mut opened = Vec::new();
    let mut rows = Vec::new();
    let mut table_index = 0;
    for tag in tags(xml)? {
        match (tag.name, tag.end, tag.empty) {
            ("w:tbl", false, false) => {
                tables.push(table_index);
                table_index += 1;
            }
            ("w:tbl", true, _) => {
                tables.pop()?;
            }
            ("w:tr", false, false) => opened.push((tag.range.start, *tables.last()?, 0)),
            ("w:tc", false, _) => opened.last_mut()?.2 += 1,
            ("w:tr", true, _) => {
                let (start, table, cells) = opened.pop()?;
                let span = start..tag.range.end;
                rows.push(RowSpan {
                    paragraphs: (before(span.start)..before(span.end)).collect(),
                    span,
                    table,
                    cells,
                });
            }
            _ => {}
        }
    }
    crate::sort::sort_by_key(&mut rows, &|row| row.span.start);
    Some(rows)
}

/// The entry of `recorded.order` each `w:p` of `serialized` was written as: `None` for one
/// inside another paragraph or among `recorded.placeholders`. `None` unless the paragraphs
/// outside any other are exactly those `recorded` lists, in its order.
pub(super) fn recorded_entries(
    serialized: &str,
    recorded: &RecordedParagraphs,
) -> Option<Vec<Option<usize>>> {
    let mut placeholders = recorded.placeholders.iter().copied().peekable();
    let mut entries = Vec::new();
    let mut next = 0;
    let mut end = 0;
    for occurrence in paragraph_occurrences(serialized)? {
        if occurrence.tag.start < end {
            entries.push(None);
            continue;
        }
        end = paragraph_span(serialized, &occurrence)?.end;
        if placeholders.next_if_eq(&next).is_some() {
            entries.push(None);
        } else if next < recorded.order.len() {
            entries.push(Some(next));
            next += 1;
        } else {
            return None;
        }
    }
    if next != recorded.order.len() || placeholders.next().is_some() {
        return None;
    }
    Some(entries)
}

impl RowSpan {
    /// Whether this source row holds only paragraphs the model does not, as merges cover it whole.
    fn covered(&self, recorded: &RecordedParagraphs, removed: &BTreeSet<u32>) -> bool {
        !self.paragraphs.is_empty()
            && self.paragraphs.iter().all(|at| {
                let ordinal = *at as u32;
                !recorded.written.contains_key(&ordinal) && !removed.contains(&ordinal)
            })
    }

    /// Whether this written row holds only placeholder paragraphs.
    fn placeholder(&self, entries: &[Option<usize>]) -> bool {
        !self.paragraphs.is_empty() && self.paragraphs.iter().all(|at| entries[*at].is_none())
    }
}

/// `None` unless each row covered whole by merges still follows the row it follows in the source,
/// so that its source XML can stay: it goes with that row, and no row comes between them.
fn covered_rows_stay(
    source_rows: &[RowSpan],
    target_rows: &[RowSpan],
    entries: &[Option<usize>],
    recorded: &RecordedParagraphs,
    removed: &BTreeSet<u32>,
) -> Option<()> {
    let covered = |row: &RowSpan| row.covered(recorded, removed);
    let placeholder = |row: &RowSpan| row.placeholder(entries);
    let tables: BTreeSet<usize> = (source_rows.iter().filter(|row| covered(row)))
        .chain(target_rows.iter().filter(|row| placeholder(row)))
        .map(|row| row.table)
        .collect();
    for table in tables {
        let of_table = |row: &&RowSpan| row.table == table;
        let source: Vec<_> = source_rows.iter().filter(of_table).collect();
        let target: Vec<_> = target_rows.iter().filter(of_table).collect();
        let mut written = target
            .chunk_by(|_, row| placeholder(row))
            .map(|rows| {
                let ordinals: Vec<_> = (rows[0].paragraphs.iter())
                    .filter_map(|at| recorded.order[entries[*at]?])
                    .collect();
                (rows, ordinals)
            })
            .filter(|(rows, ordinals)| {
                rows.len() > 1 || placeholder(rows[0]) || !ordinals.is_empty()
            });
        for rows in source.chunk_by(|_, row| covered(row)) {
            let ordinals: Vec<_> = (rows[0].paragraphs.iter().map(|at| *at as u32))
                .filter(|ordinal| recorded.written.contains_key(ordinal))
                .collect();
            if ordinals.is_empty() {
                (rows[0].paragraphs.iter()).find(|at| removed.contains(&(**at as u32)))?;
                continue;
            }
            let (kept, actual) = written.next()?;
            if actual != ordinals
                || !(kept.iter().map(|row| row.cells)).eq(rows.iter().map(|row| row.cells))
            {
                return None;
            }
        }
        if written.next().is_some() {
            return None;
        }
    }
    Some(())
}

#[derive(Default)]
struct RowEdits<'a> {
    edits: Vec<(Range<usize>, u8, &'a str)>,
    inserted: BTreeSet<usize>,
    removed: BTreeSet<u32>,
}

fn row_edits<'a>(
    source: &str,
    serialized: &'a str,
    recorded: &RecordedParagraphs,
    inserted: &[(S13SpliceAnchor, &str)],
    removed: &BTreeSet<u32>,
    excluded: &[(Range<usize>, Option<Range<usize>>)],
) -> Option<RowEdits<'a>> {
    if inserted.is_empty() && removed.is_empty() {
        return Some(RowEdits::default());
    }
    let mut source_rows = row_spans(source)?;
    let mut target_rows = row_spans(serialized)?;
    source_rows.retain(|row| {
        !excluded
            .iter()
            .any(|(span, _)| span.contains(&row.span.start))
    });
    target_rows.retain(|row| {
        !excluded.iter().any(|(_, span)| {
            span.as_ref()
                .is_some_and(|span| span.contains(&row.span.start))
        })
    });
    // A deleted table leaves the ones behind it with other numbers.
    for rows in [&mut source_rows, &mut target_rows] {
        let mut numbers = BTreeMap::new();
        for row in rows {
            let next = numbers.len();
            row.table = *numbers.entry(row.table).or_insert(next);
        }
    }
    let mut edits = RowEdits::default();
    if source_rows.is_empty() {
        return Some(edits);
    }
    let entries = recorded_entries(serialized, recorded)?;
    covered_rows_stay(&source_rows, &target_rows, &entries, recorded, removed)?;
    let covered_below = |at: usize| {
        let table = source_rows[at].table;
        source_rows[at + 1..]
            .iter()
            .filter(move |row| row.table == table)
            .take_while(move |row| row.covered(recorded, removed))
    };
    for row in &mut target_rows {
        row.paragraphs = row
            .paragraphs
            .iter()
            .filter_map(|at| entries[*at])
            .collect();
    }
    let mut insertion_at = 0;
    let insertion_indices: Vec<Option<usize>> = recorded
        .order
        .iter()
        .map(|ordinal| {
            ordinal.is_none().then(|| {
                let at = insertion_at;
                insertion_at += 1;
                at
            })
        })
        .collect();
    for row in &target_rows {
        if row.paragraphs.is_empty()
            || row
                .paragraphs
                .iter()
                .any(|at| recorded.order[*at].is_some())
        {
            continue;
        }
        let indices = row
            .paragraphs
            .iter()
            .map(|at| insertion_indices[*at])
            .collect::<Option<Vec<_>>>()?;
        let anchor = inserted.get(*indices.first()?)?.0;
        if indices
            .iter()
            .any(|at| inserted.get(*at).map(|(anchor, _)| *anchor) != Some(anchor))
        {
            return None;
        }
        let source_at = source_rows
            .iter()
            .position(|row| row.paragraphs.contains(&(anchor.ordinal() as usize)))?;
        let source_row = &source_rows[source_at];
        if source_row.table != row.table || !pairs_within(&serialized[row.span.clone()])? {
            return None;
        }
        let position = match anchor {
            S13SpliceAnchor::Before(_) => source_row.span.start,
            S13SpliceAnchor::After(_) => {
                covered_below(source_at)
                    .last()
                    .unwrap_or(source_row)
                    .span
                    .end
            }
        };
        edits.inserted.extend(indices);
        edits
            .edits
            .push((position..position, 1, &serialized[row.span.clone()]));
    }
    for (at, row) in source_rows.iter().enumerate() {
        let dropped = |at: &usize| removed.contains(&(*at as u32));
        if !row.paragraphs.iter().any(dropped)
            || row
                .paragraphs
                .iter()
                .any(|at| recorded.written.contains_key(&(*at as u32)))
        {
            continue;
        }
        if !row.paragraphs.iter().all(dropped) {
            return None;
        }
        if edits
            .edits
            .iter()
            .any(|(span, _, _)| span.start <= row.span.start && span.end >= row.span.end)
        {
            continue;
        }
        if target_rows
            .iter()
            .filter(|target| target.table == row.table)
            .any(|target| {
                target
                    .paragraphs
                    .iter()
                    .filter_map(|at| recorded.order[*at])
                    .any(|ordinal| row.paragraphs.contains(&(ordinal as usize)))
            })
            || !pairs_within(&source[row.span.clone()])?
        {
            return None;
        }
        edits
            .removed
            .extend(row.paragraphs.iter().map(|at| *at as u32));
        for row in std::iter::once(row).chain(covered_below(at)) {
            let mut start = row.span.start;
            for kept in row_bookmark_spans(source, &row.span)? {
                if start < kept.start {
                    edits.edits.push((start..kept.start, 2, ""));
                }
                start = kept.end;
            }
            edits.edits.push((start..row.span.end, 2, ""));
        }
    }
    Some(edits)
}

/// The bookmark boundaries that are direct children of the row spanning `row` in `source`; a
/// removed row leaves them in place between its neighbours. A boundary whose partner sits inside
/// one of the row's cells goes with the row. `None` when the row declares namespaces or wraps its
/// children, so the part is written whole.
fn row_bookmark_spans(source: &str, row: &Range<usize>) -> Option<Vec<Range<usize>>> {
    let xml = &source[row.clone()];
    let tags = tags(xml)?;
    if tags
        .first()?
        .attributes
        .iter()
        .any(|(name, _)| *name == "xmlns" || name.starts_with("xmlns:"))
    {
        return None;
    }
    let boundary = |name: &str| {
        let local = name.rsplit_once(':').map_or(name, |(_, local)| local);
        match local {
            "bookmarkStart" => Some(true),
            "bookmarkEnd" => Some(false),
            _ => None,
        }
    };
    let mut direct = Vec::new();
    let mut nested = HashSet::new();
    let mut depth = 0usize;
    let mut open: Option<(usize, bool, Option<String>)> = None;
    for tag in &tags {
        if tag.end {
            depth = depth.checked_sub(1)?;
            if depth == 1
                && let Some((start, kind, id)) = open.take()
            {
                direct.push((start..tag.range.end, kind, id));
            }
            continue;
        }
        let local = tag
            .name
            .rsplit_once(':')
            .map_or(tag.name, |(_, local)| local);
        if depth == 1 && matches!(local, "customXml" | "smartTag" | "sdt") {
            return None;
        }
        if let Some(kind) = boundary(tag.name) {
            let id = bookmark_id(&xml[tag.range.clone()]);
            if depth == 1 {
                if tag.empty {
                    direct.push((tag.range.clone(), kind, id));
                } else {
                    open = Some((tag.range.start, kind, id));
                }
            } else if depth > 1 {
                nested.insert((id, kind));
            }
        }
        if !tag.empty {
            depth += 1;
        }
    }
    Some(
        direct
            .into_iter()
            .filter(|(_, kind, id)| !nested.contains(&(id.clone(), !*kind)))
            .map(|(span, _, _)| row.start + span.start..row.start + span.end)
            .collect(),
    )
}

struct SpliceOptions<'a> {
    sections: bool,
    /// Whether a patched paragraph keeps the field characters its source holds.
    patched_fields: bool,
    /// Whether a paragraph written from the model may hold fields with data in its source, and a
    /// removed one whole fields without `w:fldData`: with it, a kept paragraph that reads like it
    /// may be the one that went.
    field_data: bool,
    replace_reasons: &'a mut Vec<String>,
    comments: SavedComments<'a>,
}

/// `source` with the paragraphs `part` addresses rewritten from `recorded` where they changed
/// or their written XML no longer agrees with their source on comments, revisions, notes or
/// relationships, the removed ones dropped and the new ones inserted at their anchors, every
/// other byte kept except paragraph IDs and the comment markers an unchanged paragraph gains,
/// which go into its source XML (see [`added_comment_ranges`]): the written IDs, and `assignments` for source
/// paragraphs no model paragraph is written from. `None` when the part cannot be spliced, so
/// the caller writes `serialized` whole: among others when a paragraph to remove or insert is
/// not [`simple`], one to rewrite does not [`keeps_ranges`] from its source to its written XML,
/// one of them sits in anything but a story root or table cell, and when the result would need a
/// namespace declaration the source does not have. An unchanged paragraph keeps the comment
/// markers its written XML lacks when `comments` neither deletes their comment nor holds that
/// marker anywhere in the model (see [`unloaded_comment_markers`]), and loses the others.
#[allow(clippy::too_many_arguments)]
pub(crate) fn splice_story_part(
    source: &str,
    serialized: &str,
    recorded: &RecordedParagraphs,
    part: &S13SplicedPart,
    assignments: &BTreeMap<u32, String>,
    patched: &BTreeMap<u32, String>,
    replace_reasons: &mut Vec<String>,
    comments: SavedComments<'_>,
) -> Option<String> {
    splice_story_part_inner(
        source,
        serialized,
        recorded,
        part,
        assignments,
        patched,
        SpliceOptions {
            sections: false,
            patched_fields: false,
            field_data: false,
            replace_reasons,
            comments,
        },
    )
}

/// The tags of `xml` without what `mc:Fallback` holds, which is there a second time.
fn read_tags(xml: &str) -> Option<Vec<Tag<'_>>> {
    let mut fallback = false;
    let mut read = tags(xml)?;
    read.retain(|tag| {
        let own = tag.name == "mc:Fallback";
        if own {
            fallback = !tag.end && !tag.empty;
        }
        !own && !fallback
    });
    Some(read)
}

/// How often `xml` holds each comment marker, note reference, and page and column break behind
/// how much text. The end of a paragraph and the start of the next one are the same place.
/// Everything a reader sees besides letters, such as a break, a note reference, a picture or a
/// table, counts as one letter. Spaces do not count, but those that stand alone in a line, or
/// between two such things, count as one together. Not for a comment marker, which can stand
/// before or behind them. With `lines`, for a save that may have moved a page or column break, an
/// empty line counts as one too for such a break. Leaves out the comment markers `unloaded` holds.
fn placed_marks<'x>(
    xml: &'x str,
    unloaded: &CommentKeys,
    lines: bool,
) -> Option<BTreeMap<((usize, usize), &'x str, String), usize>> {
    let mut held = BTreeMap::new();
    let mut letters = 0;
    let mut lone = 0;
    let mut empty = 0;
    let mut begun = Vec::new();
    let mut text = None;
    // Whether spaces stand behind the last line start or thing a reader sees. `None` behind
    // letters.
    let mut spaces = Some(false);
    for tag in read_tags(xml)? {
        if let Some(start) = text.take() {
            let text = if xml[start..tag.range.start].contains('<') {
                super::field_data::text_in(&xml[start..tag.range.start])
            } else {
                unescaped(xml, start..tag.range.start)?
            };
            let count = text.chars().filter(|c| !" \t\r\n".contains(*c)).count();
            letters += count;
            spaces = match spaces {
                Some(held) if count == 0 => Some(held || !text.is_empty()),
                _ => None,
            };
        }
        let seen = is_seen(&tag);
        if tag.name == "w:p" || seen {
            lone += usize::from(spaces == Some(true));
            spaces = Some(false);
        }
        if tag.name == "w:p" {
            if !tag.end {
                begun.push((letters, lone));
            }
            if tag.end || tag.empty {
                empty += usize::from(begun.pop() == Some((letters, lone)));
            }
        }
        let value = match tag.name {
            _ if tag.end => continue,
            "w:t" | "w:delText" => {
                text = (!tag.empty).then_some(tag.range.end);
                continue;
            }
            "w:br" => attribute(&tag, "w:type"),
            "w:commentRangeStart"
            | "w:commentRangeEnd"
            | "w:commentReference"
            | "w:footnoteReference"
            | "w:endnoteReference" => attribute(&tag, "w:id"),
            _ => {
                letters += usize::from(seen);
                continue;
            }
        };
        let value = value.and_then(|range| unescaped(xml, range));
        let value = canonical_id(value.unwrap_or_default());
        if unloaded.contains(&(tag.name.to_owned(), value.clone())) {
            continue;
        }
        if tag.name != "w:br" || matches!(value.as_str(), "page" | "column") {
            let place = match tag.name {
                "w:br" if lines => (letters, lone + empty),
                _ => (letters, if seen { lone } else { 0 }),
            };
            *held.entry((place, tag.name, value)).or_insert(0) += 1;
        }
        letters += usize::from(seen);
    }
    Some(held)
}

/// Whether a reader sees `tag`, besides the letters it may hold. Not `w:ptab`, which the model
/// does not hold.
fn is_seen(tag: &Tag) -> bool {
    match tag.name {
        _ if tag.end => false,
        "w:br" | "w:cr" | "w:drawing" | "w:pict" | "w:object" | "w:tbl" | "m:oMath" | "w:sym" => {
            true
        }
        "w:noBreakHyphen" | "w:softHyphen" | "w:footnoteReference" | "w:endnoteReference" => true,
        // One with attributes is a tab stop of a paragraph's properties.
        "w:tab" => tag.attributes.is_empty(),
        _ => false,
    }
}

/// How many section ends, pictures, objects, tables and bookmarks of each name `xml` holds. The
/// model writes a `w:pict` as a `w:drawing`.
fn placed_objects(xml: &str) -> Option<BTreeMap<(&str, String), usize>> {
    let mut held = BTreeMap::new();
    for tag in read_tags(xml)?.iter().filter(|tag| !tag.end) {
        let (name, value) = match tag.name {
            "w:bookmarkStart" => (tag.name, attribute(tag, "w:name")),
            "w:drawing" | "w:pict" => ("w:drawing", None),
            "w:sectPr" | "w:object" | "w:tbl" | "w:bookmarkEnd" => (tag.name, None),
            _ => continue,
        };
        let value = value.and_then(|range| unescaped(xml, range));
        *held.entry((name, value.unwrap_or_default())).or_insert(0) += 1;
    }
    Some(held)
}

/// [`splice_story_part`] where every changed paragraph is written from the model: those of
/// `part`'s legacy paragraphs may hold fields, with data too, that begin and end in them, and the
/// removed ones such fields without `w:fldData`. `None` also where the result holds other marks
/// than `serialized` or holds them elsewhere, as the source of an unchanged paragraph can hold a
/// break that the model keeps with the next one, and where it holds fewer objects. With
/// `breaks_moved` a break may not stand on the other side of an empty line either, and every break
/// has to stand in a paragraph's own run.
#[allow(clippy::too_many_arguments)]
pub(crate) fn splice_modeled_story_part(
    source: &str,
    serialized: &str,
    recorded: &RecordedParagraphs,
    part: &S13SplicedPart,
    assignments: &BTreeMap<u32, String>,
    replace_reasons: &mut Vec<String>,
    comments: SavedComments<'_>,
    breaks_moved: bool,
) -> Option<String> {
    // The breaks of a paragraph are counted in its own runs only: one inside a change could stand
    // for an ordinary one at the same place.
    if breaks_moved && !(breaks_on_own_runs(source)? && breaks_on_own_runs(serialized)?) {
        return None;
    }
    let short = splice_story_part_inner(
        source,
        serialized,
        recorded,
        part,
        assignments,
        &BTreeMap::new(),
        SpliceOptions {
            sections: false,
            patched_fields: false,
            field_data: true,
            replace_reasons,
            comments,
        },
    )?;
    let objects = placed_objects(&short)?;
    let whole = placed_objects(serialized)?;
    let kept = |(object, count): (&(&str, String), &usize)| {
        objects.get(object).is_some_and(|held| held >= count)
    };
    // The model never held these, so no edit took them away.
    let unloaded = unloaded_comment_markers(source, std::iter::once(serialized), comments);
    let same = placed_marks(&short, &unloaded, breaks_moved)?
        == placed_marks(serialized, &unloaded, breaks_moved)?;
    (same && whole.iter().all(kept)).then_some(short)
}

#[allow(clippy::too_many_arguments)]
pub(crate) fn splice_section_story_part(
    source: &str,
    serialized: &str,
    recorded: &RecordedParagraphs,
    part: &S13SplicedPart,
    assignments: &BTreeMap<u32, String>,
    patched: &BTreeMap<u32, String>,
    replace_reasons: &mut Vec<String>,
    comments: SavedComments<'_>,
) -> Option<String> {
    let patched_fields = !several_breaks_change(source, recorded, part)?;
    // Breaks that are told go in once, further in.
    let (source, _) = match &part.breaks {
        Some(_) => (Cow::Borrowed(source), false),
        None => source_with_gained_breaks(source, recorded, part, patched)?,
    };
    let source: &str = &source;
    let spliced = splice_story_part_inner(
        source,
        serialized,
        recorded,
        part,
        assignments,
        patched,
        SpliceOptions {
            sections: true,
            patched_fields,
            field_data: false,
            replace_reasons,
            comments,
        },
    )?;
    super::section_patch::restore_sections(source, serialized, &spliced, recorded)
}

fn cell_slots(xml: &str) -> Option<Vec<(&str, Range<usize>)>> {
    let pos = xml_positions(xml)?;
    let starts = |at| {
        pos.paragraphs
            .partition_point(|&p| pos.elements[p].1.start < at)
    };
    let mut slots = Vec::new();
    for &(name, ref span, parent) in &pos.elements {
        let parent = parent.map(|p| pos.elements[p].0);
        match name {
            "w:tbl" if parent == Some("w:body") => {}
            "w:tr" if parent == Some("w:tbl") => {}
            "w:tc" if parent == Some("w:tr") => {}
            "w:ins" | "w:del" if parent == Some("w:trPr") => return None,
            "w:tbl" | "w:tr" | "w:tc" | "w:cellIns" | "w:cellDel" | "w:cellMerge"
            | "w:trPrChange" | "w:tcPrChange" | "w:gridBefore" | "w:gridAfter" | "w:gridSpan"
            | "w:vMerge" | "w:hMerge" | "w:sdt" => return None,
            _ => continue,
        }
        slots.push((name, starts(span.start)..starts(span.end)));
    }
    Some(slots)
}

pub(super) fn bind_cells(
    source: &str,
    serialized: &str,
    part: &S13SplicedPart,
    recorded: &mut RecordedParagraphs,
) -> Option<()> {
    let before = cell_slots(source)?;
    let after = cell_slots(serialized)?;
    if !part.table_patches.is_empty() || before.iter().map(|s| s.0).ne(after.iter().map(|s| s.0)) {
        return None;
    }
    let entries = recorded_entries(serialized, recorded)?;
    let mut keys = HashSet::new();
    let mut wanted = part.replaced.iter().peekable();
    let order = recorded.order.iter_mut().enumerate();
    let additions = order.filter(|(_, ordinal)| ordinal.is_none());
    let mut slots = additions.zip(&mut recorded.inserted);
    for ((name, old), (_, new)) in before.into_iter().zip(after) {
        if name == "w:tc"
            && old.len() == 1
            && let Some((ordinal, key)) = wanted.next_if(|p| p.0 as usize == old.start)
        {
            if key.is_empty() || !keys.insert(key) || new.is_empty() {
                return None;
            }
            for (offset, p) in new.enumerate() {
                let i = entries[p]?;
                let ((_, slot), xml) = slots.find(|((at, _), _)| *at == i)?;
                if offset == 0 {
                    *slot = Some(*ordinal);
                    recorded.written.insert(*ordinal, std::mem::take(xml));
                }
            }
        }
    }
    recorded.inserted.retain(|xml| !xml.is_empty());
    wanted.next().is_none().then_some(())
}

/// Whether a splice of `part` leaves every unusual spot in place or writes its paragraph from the
/// model.
fn keeps_unusual_spots(
    spots: &UnusualSpots,
    part: &S13SplicedPart,
    patched: &BTreeMap<u32, String>,
) -> bool {
    let anchors = part.inserted.iter().map(|anchor| anchor.ordinal());
    // A paragraph joined with the one behind it is written there, from its own source, and what
    // stands beside it stays where it is.
    let fronts = fronts(part);
    let joined: BTreeSet<&u32> = fronts.values().collect();
    let removed = part.removed.iter().filter(|at| !joined.contains(at));
    let source = |at: &u32| fronts.get(at).copied().unwrap_or(*at);
    let copied = part.paragraph_patches.iter();
    let copied = copied.filter(|patch| patch.takes_front_as_it_is());
    let copied: BTreeSet<u32> = copied.map(|patch| patch.ordinal).collect();
    let mut edited = patched.keys().filter(|at| !copied.contains(at));
    !edited.any(|at| spots.needs_model(source(at)))
        && spots.admits(
            anchors.chain(removed.copied()),
            part.table_patches.iter().any(|table| !table.row_plan),
        )
}

/// The source paragraphs that hold nothing of another one, and of which nothing went to another one.
fn own_lines(part: &S13SplicedPart) -> BTreeMap<u32, &S13StayedUnits> {
    let alone = part.stayed.iter().filter(|line| line.alone());
    alone.map(|line| (line.ordinal, line)).collect()
}

/// Whether beside a table written anew a line may keep what was deleted from it, or markup of a
/// line that went. Where that can be, the part is written whole.
fn lines_keep_lost(
    source: &str,
    spans: &BTreeMap<u32, Range<usize>>,
    written: &HashMap<u32, String>,
    [changed, removed]: [&BTreeSet<u32>; 2],
    inserted: &[(S13SpliceAnchor, &str)],
) -> bool {
    let was = |ordinal| &source[Range::clone(&spans[ordinal])];
    let unread = |xml: &str| xml.contains("<w:smartTag") || xml.contains("<w:customXml");
    changed.iter().chain(removed).any(|at| holds_break(was(at)))
        || (changed.iter().filter_map(|at| written.get(at))).any(|xml| holds_break(xml))
        || inserted.iter().any(|(_, xml)| holds_break(xml))
        || !removed.is_empty() && changed.iter().any(|at| unread(was(at)))
}

/// Whether the model writes the bookmark and comment marks that stand between the paragraphs of
/// `source`, and no others there.
fn marks_agree_between(
    source: &str,
    serialized: &str,
    spans: &BTreeMap<u32, Range<usize>>,
    written: &HashMap<u32, String>,
    inserted: &[(S13SpliceAnchor, &str)],
) -> Option<bool> {
    let mut outside_source = marker_counts(source)?;
    let mut outside_written = marker_counts(serialized)?;
    let mut end = 0;
    for (ordinal, span) in spans {
        ooxml_opc::progress::tick();
        if span.start < end {
            return None;
        }
        end = span.end;
        subtract(&mut outside_source, marker_counts(&source[span.clone()])?);
        if let Some(xml) = written.get(ordinal) {
            subtract(&mut outside_written, marker_counts(xml)?);
        }
    }
    for (_, xml) in inserted {
        subtract(&mut outside_written, marker_counts(xml)?);
    }
    Some(outside_source == outside_written)
}

fn splice_story_part_inner(
    source: &str,
    serialized: &str,
    recorded: &RecordedParagraphs,
    part: &S13SplicedPart,
    assignments: &BTreeMap<u32, String>,
    patched: &BTreeMap<u32, String>,
    options: SpliceOptions<'_>,
) -> Option<String> {
    let spots = if options.sections {
        super::section_patch::unusual_spots_outside_sections(source)
    } else {
        UnusualSpots::find(source)
    };
    if !keeps_unusual_spots(&spots?, part, patched) {
        return None;
    }
    let (source, breaks) = source_with_gained_breaks(source, recorded, part, patched)?;
    let source: &str = &source;
    let inserted = placed(recorded, &part.inserted)?;
    let mut changed: BTreeSet<u32> = part.changed.iter().copied().collect();
    let mut recording = Cow::Borrowed(recorded);
    for (&ordinal, xml) in patched {
        if !changed.contains(&ordinal) {
            return None;
        }
        let projected = recorded.written.get(&ordinal)?;
        let id = assignments
            .get(&ordinal)
            .cloned()
            .or_else(|| paragraph_occurrences(projected)?.first()?.para_id.clone());
        let xml = if let Some(id) = id {
            patch_paragraph_ids(xml, &BTreeMap::from([(0, id)]), false)?
        } else {
            xml.clone()
        };
        recording.to_mut().written.insert(ordinal, xml);
    }
    let recorded = recording.as_ref();
    let written = &recorded.written;
    let mut removed: BTreeSet<u32> = part.removed.iter().copied().collect();
    for (old, _) in &part.replaced {
        if !removed.remove(old) || !changed.insert(*old) || part.format_only.contains(old) {
            return None;
        }
    }
    if written.len() != part.paragraphs.len() + part.replaced.len()
        || part
            .paragraphs
            .iter()
            .any(|ordinal| !written.contains_key(ordinal))
        || removed.len() + part.replaced.len() != part.removed.len()
        || removed.iter().any(|ordinal| written.contains_key(ordinal))
    {
        return None;
    }
    let occurrences = paragraph_occurrences(source)?;
    let tables = ChangedTables::read(source, serialized, recorded, &part.table_patches)?;
    let excluded = tables.spans();
    let rows = row_edits(source, serialized, recorded, &inserted, &removed, &excluded)?;
    let mut spans = BTreeMap::new();
    for &ordinal in written.keys().chain(&removed) {
        let occurrence = occurrences
            .get(ordinal as usize)
            .filter(|occurrence| occurrence.ordinal == ordinal)?;
        spans.insert(ordinal, paragraph_span(source, occurrence)?);
    }
    let anew = part.table_patches.iter().any(|table| table.whole);
    let whole = anew || !super::table_splice::only_rows_change(&tables);
    if whole && lines_keep_lost(source, &spans, written, [&changed, &removed], &inserted) {
        return None;
    }
    if !marks_agree_between(source, serialized, &spans, written, &inserted)? {
        return None;
    }
    let mut replaced = BTreeSet::new();
    let mut expanded = false;
    let mut ranged = BTreeSet::new();
    let unloaded = unloaded_comment_markers(
        source,
        std::iter::once(serialized).chain(patched.values().map(String::as_str)),
        options.comments,
    );
    let kept_marks = paragraph_marks(
        written
            .iter()
            .filter(|(ordinal, _)| !changed.contains(*ordinal))
            .map(|(&ordinal, xml)| (ordinal, &source[spans[&ordinal].clone()], xml.as_str())),
        &recorded.order,
        breaks,
        &unloaded,
        options.comments.complete_changes(),
    )?;
    for (&ordinal, xml) in written {
        ooxml_opc::progress::tick();
        if changed.contains(&ordinal) {
            replaced.insert(ordinal);
            continue;
        }
        let paragraph = &source[spans[&ordinal].clone()];
        let (retained, wanted) = &kept_marks[&ordinal];
        if retained.admit(wanted, breaks) {
            continue;
        }
        let rangeable = !options.comments.complete_changes()
            && changed_comment_ranges(paragraph, xml, &unloaded).is_some_and(|patched| {
                marks(&patched).is_some_and(|marks| marks.without(&unloaded).admit(wanted, breaks))
            });
        if rangeable {
            ranged.insert(ordinal);
        } else {
            expanded = true;
            replaced.insert(ordinal);
        }
    }
    let restructured = super::table_splice::restructured(&tables);
    let format_only: BTreeSet<u32> = part.format_only.iter().copied().collect();
    let formatting_alone = format_only_part(part);
    let mut restorations = HashMap::new();
    let mut unformatted = false;
    replaced.retain(|ordinal| {
        let edited = format_only.contains(ordinal);
        if !edited && (!formatting_alone || changed.contains(ordinal)) {
            return true;
        }
        match format_edit(&source[spans[ordinal].clone()], &written[ordinal]) {
            Ok(Cow::Borrowed(_)) => true,
            Ok(Cow::Owned(restored)) => {
                if edited {
                    restorations.insert(*ordinal, restored);
                }
                edited
            }
            Err(dropped) => {
                unformatted |= edited;
                if edited {
                    options
                        .replace_reasons
                        .push(kept_reason(*ordinal, &dropped));
                }
                false
            }
        }
    });
    if whole && unformatted {
        return None;
    }
    if !restorations.is_empty() {
        recording.to_mut().written.extend(restorations);
    }
    let recorded = recording.as_ref();
    let written = &recorded.written;
    let anchors: BTreeSet<u32> = inserted
        .iter()
        .map(|(anchor, _)| anchor.ordinal())
        .collect();
    let layout = layout(source, &spans, &anchors)?;
    let in_story = |ordinal: &u32| {
        layout
            .parents
            .get(ordinal)
            .is_some_and(|parent| PARENTS.contains(parent))
    };
    let replaceable = |ordinal: &u32| {
        in_story(ordinal)
            || (!removed.contains(ordinal)
                && layout.parents.get(ordinal) == Some(&BLOCK_CONTROL_CONTENT))
    };
    let refused: BTreeSet<u32> = (part.legacy_paragraphs.iter().map(|entry| entry.ordinal))
        .chain(part.paragraph_patches.iter().map(|entry| entry.ordinal))
        .collect();
    // A line that holds other field characters than its source does, those of the removed one it
    // begins with.
    let took_over = |joined: &u32, front: &u32| {
        let held = [front, joined].map(|ordinal| Some(&source[spans.get(ordinal)?.clone()]));
        let ([Some(front), Some(own)], Some(xml)) = (held, written.get(joined)) else {
            return false;
        };
        !keeps_field_characters(own, xml) && keeps_field_characters(&[front, own].concat(), xml)
    };
    let fronts: BTreeMap<u32, u32> = (recorded.fronts.iter())
        .filter(|(joined, front)| took_over(joined, front))
        .map(|(&joined, &front)| (front, joined))
        .collect();
    let goes_alone = |ordinal: &u32| {
        let paragraph = &source[spans[ordinal].clone()];
        if recorded.moved_field_ends.contains(ordinal) || fronts.contains_key(ordinal) {
            simple(&without_field_characters(paragraph, false, false)?)
        } else if options.field_data {
            let data = !paragraph.contains("fldData");
            simple(&without_field_characters(paragraph, true, data)?)
        } else {
            simple(paragraph)
        }
    };
    // Whether each line that goes with a table or comes with it could be written alone too.
    let mut lines_alone = true;
    for ordinal in replaced.iter().chain(&removed) {
        if removed.contains(ordinal) && restructured.holds(*ordinal) {
            lines_alone &= goes_alone(ordinal).unwrap_or(false) && replaceable(ordinal);
            continue;
        }
        let paragraph = &source[spans[ordinal].clone()];
        let admitted = match written.get(ordinal) {
            Some(xml) => {
                let legacy = refused.contains(ordinal)
                    && changed.contains(ordinal)
                    && !patched.contains_key(ordinal);
                if recorded.carried_field_ends.contains(ordinal)
                    || fronts.values().any(|joined| joined == ordinal)
                    || (recorded.paired_fields.contains(ordinal)
                        && keeps_field_characters(paragraph, xml))
                {
                    keeps_ranges(
                        &without_field_characters(paragraph, false, false)?,
                        &without_field_characters(xml, false, false)?,
                    )?
                } else if legacy || options.patched_fields && patched.contains_key(ordinal) {
                    // Beside a section change no other way is left to write a patched line alone.
                    keeps_local_field_ranges(paragraph, xml, options.field_data)?
                } else {
                    keeps_ranges(paragraph, xml)?
                }
            }
            None => goes_alone(ordinal)?,
        };
        if !replaceable(ordinal) || !admitted {
            return None;
        }
    }
    for (at, (anchor, xml)) in inserted.iter().enumerate() {
        if rows.inserted.contains(&at) {
            continue;
        }
        let alone = in_story(&anchor.ordinal())
            && (layout.edges.get(&anchor.ordinal())).is_some_and(|edges| edges.admit(*anchor))
            && simple(xml).unwrap_or(false);
        if restructured.inserted.contains(&at) {
            lines_alone &= alone;
        } else if !alone {
            return None;
        }
    }
    // Rows that cannot be placed without a plan for their table have the whole text written, with
    // the markers of the written and removed lines alone, or none beside new sections.
    let rows_alone =
        !part.table_patches.is_empty() && part.table_patches.iter().all(|table| table.row_plan);
    let short = rows_alone
        && lines_alone
        && row_edits(source, serialized, recorded, &inserted, &removed, &[]).is_some();
    let row_plan = rows_alone && (!options.sections || short);
    let lost = if row_plan && !short {
        super::permissions::outside(source, &spans)?
    } else if short && removed.iter().any(|ordinal| !restructured.holds(*ordinal)) {
        // A passage for some columns that ends beside a line may take in what was joined to that line.
        let mut beside = super::permissions::beside_lines(source)?;
        let columns = super::permissions::for_columns(source)?;
        beside.retain(|id| columns.contains(id));
        beside
    } else {
        BTreeSet::new()
    };
    let changed_ranges = ranged
        .iter()
        .map(|ordinal| {
            changed_comment_ranges(
                &source[spans[ordinal].clone()],
                &written[ordinal],
                &unloaded,
            )
        })
        .collect::<Option<Vec<_>>>()?;
    let mut prefixes = BTreeSet::new();
    let scopes = (!patched.is_empty()).then(|| NamespaceScopes::new(source));
    for ordinal in &replaced {
        let mut required = required_prefixes(&written[ordinal])?;
        if let Some(scopes) = scopes.as_ref().filter(|_| patched.contains_key(ordinal)) {
            let scope = scopes.context(&part.part, spans[ordinal].start);
            required.retain(|prefix| !scope.namespaces.contains_key(*prefix));
        }
        prefixes.extend(required);
    }
    for (_, xml) in &inserted {
        prefixes.extend(required_prefixes(xml)?);
    }
    for (_, _, xml) in &rows.edits {
        prefixes.extend(required_prefixes(xml)?);
    }
    for xml in &changed_ranges {
        prefixes.extend(required_prefixes(xml)?);
    }
    let root = root_tag(source)?;
    let bound = bindings(source, &root);
    if prefixes
        .iter()
        .any(|prefix| !bound.contains_key(prefix) && *prefix != "w14")
    {
        return None;
    }
    let rooted = root_with_prefixes(source, serialized, &prefixes)?;
    let source = rooted.as_ref();
    if !root_binds(source, serialized, &prefixes, false)? {
        return None;
    }
    let occurrences = match &rooted {
        Cow::Borrowed(_) => occurrences,
        Cow::Owned(patched) => paragraph_occurrences(patched)?,
    };
    let mut ids = assignments.clone();
    for (&ordinal, xml) in written {
        let occurrence = &occurrences[ordinal as usize];
        if replaced.contains(&ordinal) {
            continue;
        }
        if let Some(id) = paragraph_occurrences(xml)?
            .into_iter()
            .next()?
            .para_id
            .filter(|id| occurrence.para_id.as_ref() != Some(id))
        {
            ids.insert(ordinal, id);
        }
    }
    let source: Cow<str> = if ids.is_empty() {
        Cow::Borrowed(source)
    } else {
        let patched = patch_paragraph_ids(source, &ids, true)?;
        if patched.matches("xmlns").count() != source.matches("xmlns").count() {
            return None;
        }
        Cow::Owned(patched)
    };
    // The root may have taken a namespace in, and lines their ids: all behind them moved.
    let as_read = matches!((&rooted, &source), (Cow::Borrowed(_), Cow::Borrowed(_)));
    let (occurrences, tables, rows) = if as_read {
        (occurrences, tables, rows)
    } else {
        let tables = ChangedTables::read(&source, serialized, recorded, &part.table_patches)?;
        let excluded = tables.spans();
        let rows = row_edits(
            &source, serialized, recorded, &inserted, &removed, &excluded,
        )?;
        (paragraph_occurrences(&source)?, tables, rows)
    };
    let span = |ordinal: u32| paragraph_span(&source, occurrences.get(ordinal as usize)?);
    let rendered = if part.table_patches.is_empty() {
        BTreeMap::new()
    } else {
        written
            .iter()
            .map(|(&ordinal, xml)| {
                let original = &source[span(ordinal)?];
                let xml = if replaced.contains(&ordinal) {
                    xml.clone()
                } else if ranged.contains(&ordinal) {
                    changed_comment_ranges(original, xml, &unloaded)?
                } else {
                    original.to_owned()
                };
                Some((ordinal, xml))
            })
            .collect::<Option<BTreeMap<_, _>>>()?
    };
    let beside_lines = tables.permissions_beside_lines();
    let merged = tables.merged_rows();
    let tables = super::table_splice::patch_tables(
        &tables,
        &rendered,
        &removed,
        beside_lines.as_ref(),
        None,
    )?;
    if !rows.inserted.is_disjoint(&tables.inserted) {
        return None;
    }
    let mut edits: Vec<(Range<usize>, u8, String)> = rows
        .edits
        .into_iter()
        .map(|(range, rank, xml)| (range, rank, xml.to_owned()))
        .collect();
    edits.extend(tables.edits);
    for &ordinal in replaced.iter().chain(&removed) {
        if rows.removed.contains(&ordinal) || tables.paragraphs.contains(&ordinal) {
            continue;
        }
        let xml = written.get(&ordinal).map_or("", String::as_str);
        edits.push((span(ordinal)?, 2, xml.to_owned()));
    }
    for &ordinal in &ranged {
        if tables.paragraphs.contains(&ordinal) {
            continue;
        }
        let range = span(ordinal)?;
        let patched =
            changed_comment_ranges(&source[range.clone()], &written[&ordinal], &unloaded)?;
        let rank = if splits_section_ends() { 2 } else { 0 };
        edits.push((range, rank, patched));
    }
    let structural = rows.inserted.union(&tables.inserted).copied().collect();
    let offsets = insertion_offsets(
        &source,
        serialized,
        recorded,
        &inserted,
        &structural,
        Some(&layout),
    )?;
    for (at, (anchor, xml)) in inserted.iter().enumerate() {
        if rows.inserted.contains(&at) || tables.inserted.contains(&at) {
            continue;
        }
        let offset = offsets[at]?;
        let rank = u8::from(matches!(anchor, S13SpliceAnchor::Before(_)));
        edits.push((offset..offset, rank, (*xml).to_owned()));
    }
    admit_fragment_namespaces(&source, serialized, &edits)?;
    keep_paragraph_sections(&source, serialized, recorded, &mut edits);
    let edits = edits
        .iter()
        .map(|(range, rank, xml)| (range.clone(), *rank, xml.as_str()))
        .collect();
    let fragments = splice_fragments(&source, edits)?;
    if !unique_ranges(&source, fragments.iter().copied())? {
        return None;
    }
    let output = fragments.concat();
    if !recorded.moved_field_ends.is_empty() && !keeps_field_characters(&source, &output) {
        return None;
    }
    let page_breaks = |xml: &str| marks(xml).map(|marks| (marks.page_breaks, marks.column_breaks));
    let breaks = holds_break(&output) || holds_break(serialized);
    if whole && breaks && page_breaks(&output)? != page_breaks(serialized)? {
        return None;
    }
    let mut output = output;
    // The marks of joined lines are placed first, as what is judged here has to stay out.
    if !part.table_patches.is_empty() {
        let joined = super::permissions::marks_at_joints(&source, part, recorded, &output);
        output = joined.unwrap_or(output);
    }
    if !part.table_patches.is_empty() && super::permissions::has_markers(&output) {
        // These are written short, or with their marks, without a plan for the table too.
        let placed = !whole && lines_alone || row_plan;
        let own = own_lines(part);
        let opened =
            super::permissions::opened(&source, &output, recorded, placed, &own, &merged, &lost);
        let mut opened = match opened {
            Some(opened) => opened,
            // Without the plan for the tables the same text is written, with all its markers. One that
            // stands beside a line may take in what was joined to that line.
            None if short => {
                let beside = super::permissions::beside_lines(&source)?;
                let mut opened = super::permissions::for_columns(&output)?;
                opened.retain(|id| beside.contains(id));
                opened
            }
            None if placed => {
                let mut opened = super::permissions::for_columns(&output)?;
                opened.extend(lost);
                opened
            }
            None => return None,
        };
        if !anew {
            opened.extend(beside_lines.unwrap_or_default());
        }
        output = super::permissions::without(&output, &opened)?;
    }
    options.replace_reasons.extend(tables.reasons);
    if expanded
        && let Some(extra) = options.comments.rewritten_outside_changes
        && !replaced.is_subset(&changed)
    {
        extra.set(true);
    }
    Some(output)
}

fn section_parent(open: &[&Tag<'_>], inherited: &BTreeMap<String, String>) -> bool {
    let [root, body, controls @ ..] = open else {
        return false;
    };
    root.name == "w:document"
        && body.name == "w:body"
        && controls.chunks(2).all(|pair| {
            matches!(pair, [sdt, content] if sdt.name == "w:sdt" && content.name == "w:sdtContent")
        })
        && !open[1..].iter().any(|tag| {
            declares_namespace(tag)
                || tag.attributes.iter().any(|(name, _)| {
                    name.starts_with("mc:")
                        || name.split_once(':').is_some_and(|(prefix, _)| {
                            inherited.get(prefix).map(String::as_str)
                                == Some(crate::paragraph_identity::MC_NAMESPACE)
                        })
                })
        })
}

fn keep_paragraph_sections(
    source: &str,
    serialized: &str,
    recorded: &RecordedParagraphs,
    edits: &mut [(Range<usize>, u8, String)],
) {
    if recorded.sections.is_empty() {
        return;
    }
    let Some(tags) = tags(source) else {
        return;
    };
    let Some(root) = tags.first() else {
        return;
    };
    let mut inherited = BTreeMap::new();
    for (name, range) in &root.attributes {
        if let Some(prefix) = name
            .strip_prefix("xmlns:")
            .or_else(|| (*name == "xmlns").then_some(""))
        {
            let Some(uri) = unescaped(source, range.clone()) else {
                return;
            };
            let expected = match prefix {
                "a" => Some(crate::xml::namespaces::A),
                "pic" => Some(crate::xml::namespaces::PIC),
                _ => crate::xml::canonical_namespace(prefix),
            };
            if let Some(expected) = expected
                && uri != expected
                && crate::xml::strict_namespace(expected) != Some(uri.as_str())
            {
                return;
            }
            inherited.insert(prefix.to_owned(), uri);
        }
    }
    if inherited.get("w").map(String::as_str) != Some(W_NAMESPACE) {
        return;
    }
    let mut replacements: HashMap<_, _> = edits
        .iter_mut()
        .filter(|(range, rank, _)| *rank == 2 && !range.is_empty())
        .map(|edit| (edit.0.start, edit))
        .collect();
    let mut open: Vec<&Tag<'_>> = Vec::new();
    let mut next = 0u32;
    for tag in &tags {
        if tag.end {
            open.pop();
            continue;
        }
        if tag.name == "w:p" {
            let ordinal = next;
            next += 1;
            if let Some(properties) = recorded.sections.get(&ordinal)
                && section_parent(&open, &inherited)
                && let Some(edit) = replacements.remove(&tag.range.start)
                && let Some(kept) = super::section_patch::keep_paragraph_section(
                    &source[edit.0.clone()],
                    &edit.2,
                    properties,
                    &inherited,
                )
            {
                let candidate = (edit.0.clone(), edit.1, kept);
                if admit_fragment_namespaces(source, serialized, std::slice::from_ref(&candidate))
                    .is_some()
                {
                    *edit = candidate;
                }
            }
        }
        if !tag.empty {
            open.push(tag);
        }
    }
}

fn admit_fragment_namespaces(
    source: &str,
    serialized: &str,
    edits: &[(Range<usize>, u8, String)],
) -> Option<()> {
    let target = root_tag(serialized)?;
    let wanted = bindings(serialized, &target);
    let root = root_tag(source)?;
    let bound = bindings(source, &root);
    for (range, _, xml) in edits {
        let retained = required_prefixes(source.get(range.clone())?)?;
        for prefix in required_prefixes(xml)? {
            match (bound.get(prefix), wanted.get(prefix)) {
                (Some(existing), Some(uri)) if existing.trim() == uri.trim() => {}
                (Some(_), None) if retained.contains(prefix) => {}
                _ => return None,
            }
        }
    }
    Some(())
}

fn splice_fragments<'a>(
    source: &'a str,
    mut edits: Vec<(Range<usize>, u8, &'a str)>,
) -> Option<Vec<&'a str>> {
    crate::sort::sort_by_key(&mut edits, &|(range, rank, _)| (range.start, *rank));
    let mut fragments = Vec::with_capacity(edits.len() * 2 + 1);
    let mut cursor = 0;
    for (range, _, text) in edits {
        if range.start < cursor {
            return None;
        }
        fragments.push(source.get(cursor..range.start)?);
        fragments.push(text);
        cursor = range.end;
    }
    fragments.push(source.get(cursor..)?);
    Some(fragments)
}

pub(super) struct XmlPositions<'a> {
    /// Name, span and parent of each element, in document order.
    pub(super) elements: Vec<(&'a str, Range<usize>, Option<usize>)>,
    pub(super) paragraphs: Vec<usize>,
}

pub(super) fn xml_positions(xml: &str) -> Option<XmlPositions<'_>> {
    let mut positions = XmlPositions {
        elements: Vec::new(),
        paragraphs: Vec::new(),
    };
    let mut stack: Vec<usize> = Vec::new();
    for tag in tags(xml)? {
        if tag.end {
            let index = stack.pop()?;
            let (name, span, _) = positions.elements.get_mut(index)?;
            if *name != tag.name {
                return None;
            }
            span.end = tag.range.end;
            continue;
        }
        let index = positions.elements.len();
        positions
            .elements
            .push((tag.name, tag.range, stack.last().copied()));
        if tag.name == "w:p" {
            positions.paragraphs.push(index);
        }
        if !tag.empty {
            stack.push(index);
        }
    }
    stack.is_empty().then_some(positions)
}

fn insertion_offsets(
    source: &str,
    serialized: &str,
    recorded: &RecordedParagraphs,
    inserted: &[(S13SpliceAnchor, &str)],
    structural: &BTreeSet<usize>,
    source_layout: Option<&Layout<'_>>,
) -> Option<Vec<Option<usize>>> {
    if inserted.is_empty() {
        return Some(Vec::new());
    }
    let source = xml_positions(source)?;
    let target = xml_positions(serialized)?;
    let entries = recorded_entries(serialized, recorded)?;
    let mut written = HashMap::new();
    let mut added = Vec::new();
    for (paragraph, entry) in target.paragraphs.iter().zip(entries) {
        if let Some(entry) = entry {
            match recorded.order[entry] {
                Some(ordinal) => {
                    written.insert(ordinal, *paragraph);
                }
                None => added.push(*paragraph),
            }
        }
    }
    if added.len() != inserted.len() {
        return None;
    }
    let offsets = inserted
        .iter()
        .zip(added)
        .enumerate()
        .map(|(at, ((anchor, _), paragraph))| {
            if structural.contains(&at) {
                return None;
            }
            let parent = target.elements[paragraph].2?;
            if !PARENTS.contains(&target.elements[parent].0) {
                return None;
            }
            let mut projected = *written.get(&anchor.ordinal())?;
            let original_paragraph = *source.paragraphs.get(anchor.ordinal() as usize)?;
            let mut original = original_paragraph;
            while target.elements[projected].2 != Some(parent) {
                projected = target.elements[projected].2?;
                original = source.elements[original].2?;
                if target.elements[projected].0 != source.elements[original].0 {
                    return None;
                }
            }
            let source_parent = source.elements[original].2?;
            let span = &source.elements[original].1;
            let after = matches!(anchor, S13SpliceAnchor::After(_));
            let target_span = &target.elements[projected].1;
            let paragraph_span = &target.elements[paragraph].1;
            if (after && target_span.end > paragraph_span.start)
                || (!after && target_span.start < paragraph_span.end)
            {
                return None;
            }
            if source.elements[source_parent].0 != target.elements[parent].0
                && !(original == original_paragraph
                    && source.elements[source_parent].0 == "w:tc"
                    && target.elements[parent].0 == "w:body"
                    && source_layout
                        .and_then(|layout| layout.edges.get(&anchor.ordinal()))
                        .is_some_and(|edges| edges.admit(*anchor)))
            {
                return None;
            }
            if original != original_paragraph
                && (!matches!(source.elements[original].0, "w:tbl" | "w:sdt")
                    || recorded.written.keys().any(|ordinal| {
                        let at = source.elements[source.paragraphs[*ordinal as usize]]
                            .1
                            .start;
                        span.contains(&at)
                            && if after {
                                *ordinal > anchor.ordinal()
                            } else {
                                *ordinal < anchor.ordinal()
                            }
                    }))
            {
                return None;
            }
            Some(if after { span.end } else { span.start })
        })
        .collect();
    Some(offsets)
}

fn replacement_xml(
    scopes: &NamespaceScopes,
    at: usize,
    serialized: &str,
    xml: &str,
) -> Option<String> {
    if xml.is_empty() {
        return Some(String::new());
    }
    let scope = scopes.context("", at);
    let target = root_tag(serialized)?;
    let wanted = bindings(serialized, &target);
    let mut required = required_prefixes(xml)?;
    required.retain(
        |prefix| match (scope.namespaces.get(*prefix), wanted.get(prefix)) {
            (Some(existing), Some(uri)) => existing.trim() != uri.trim(),
            _ => true,
        },
    );
    if required.iter().any(|prefix| !wanted.contains_key(prefix)) {
        return None;
    }
    let rooted = root_with_prefixes(xml, serialized, &required)?;
    Some(rooted.into_owned())
}

/// By each paragraph of `part` joined with removed ones in front of it, the one it begins with.
pub(super) fn fronts(part: &S13SplicedPart) -> BTreeMap<u32, u32> {
    let patched = (part.paragraph_patches.iter()).map(|patch| (patch.ordinal, patch.front));
    let written = (part.legacy_paragraphs.iter()).map(|line| (line.ordinal, line.front));
    (patched.chain(written))
        .filter_map(|(joined, front)| Some((joined, front?)))
        .collect()
}

/// `source` with its changed paragraphs and those whose written XML no longer agrees with their
/// source replaced by what was written for them. An unchanged paragraph whose written XML lacks
/// only comment markers that `comments` neither deletes nor holds anywhere in the model keeps its
/// source bytes, those markers with them (see [`unloaded_comment_markers`]).
#[allow(clippy::too_many_arguments)]
pub(crate) fn replace_story_part(
    source: &str,
    serialized: &str,
    recorded: &RecordedParagraphs,
    part: &S13SplicedPart,
    assignments: &BTreeMap<u32, String>,
    patched: &BTreeMap<u32, String>,
    reasons: &mut Vec<String>,
    comments: SavedComments<'_>,
) -> Option<String> {
    let format_only: BTreeSet<u32> = part.format_only.iter().copied().collect();
    let changed: BTreeSet<u32> = part.changed.iter().copied().collect();
    let formatting_alone = format_only_part(part);
    if recorded.conflict
        || recorded.written.len() != part.paragraphs.len()
        || part
            .paragraphs
            .iter()
            .any(|ordinal| !recorded.written.contains_key(ordinal))
    {
        return None;
    }
    let (source, breaks) = source_with_gained_breaks(source, recorded, part, patched)?;
    let source: &str = &source;
    let source_assignments = assignments
        .iter()
        .filter(|(ordinal, _)| !changed.contains(*ordinal) || !patched.contains_key(*ordinal))
        .map(|(&ordinal, id)| (ordinal, id.clone()))
        .collect();
    let source = patch_paragraph_ids(source, &source_assignments, true)?;
    let occurrences = paragraph_occurrences(&source)?;
    let span = |ordinal: u32| paragraph_span(&source, occurrences.get(ordinal as usize)?);
    let inserted = placed(recorded, &part.inserted)?;
    let removed: BTreeSet<u32> = part.removed.iter().copied().collect();
    if removed.len() != part.removed.len()
        || removed
            .iter()
            .any(|ordinal| recorded.written.contains_key(ordinal))
    {
        return None;
    }
    let patches = if inserted.is_empty() && removed.is_empty() {
        &[][..]
    } else {
        &part.table_patches
    };
    let excluded = ChangedTables::read(&source, serialized, recorded, patches)?.spans();
    let rows = row_edits(
        &source, serialized, recorded, &inserted, &removed, &excluded,
    )?;
    let scopes = NamespaceScopes::new(&source);
    let mut edits = Vec::new();
    for (span, rank, xml) in rows.edits {
        let xml = replacement_xml(&scopes, span.start, serialized, xml)?;
        edits.push((span, rank, xml));
    }
    let mut unchanged = Vec::new();
    for (&ordinal, xml) in &recorded.written {
        if !changed.contains(&ordinal) && !rows.removed.contains(&ordinal) {
            unchanged.push((ordinal, &source[span(ordinal)?], xml.as_str()));
        }
    }
    let unloaded = unloaded_comment_markers(
        &source,
        std::iter::once(serialized).chain(patched.values().map(String::as_str)),
        comments,
    );
    let kept_marks = paragraph_marks(
        unchanged,
        &recorded.order,
        breaks,
        &unloaded,
        comments.complete_changes(),
    )?;
    let mut rewritten_outside_changes = false;
    for (&ordinal, xml) in &recorded.written {
        if rows.removed.contains(&ordinal) {
            continue;
        }
        let range = span(ordinal)?;
        let paragraph = &source[range.clone()];
        let kept = kept_marks
            .get(&ordinal)
            .is_some_and(|(retained, wanted)| retained.admit(wanted, breaks));
        let edited_content = changed.contains(&ordinal);
        if edited_content || !kept {
            let mut xml = if let Some(patched) = patched.get(&ordinal) {
                let id = assignments
                    .get(&ordinal)
                    .cloned()
                    .or_else(|| paragraph_occurrences(xml)?.first()?.para_id.clone());
                if let Some(id) = id {
                    let scope = scopes.context(&part.part, range.start);
                    crate::paragraph_identity::patch_paragraph_id_in_scope(
                        patched,
                        &id,
                        &scope.namespaces,
                    )?
                } else {
                    patched.clone()
                }
            } else {
                replacement_xml(&scopes, range.start, serialized, xml)?
            };
            let edited = format_only.contains(&ordinal);
            if edited || (formatting_alone && !edited_content) {
                let restored = match format_edit(paragraph, &xml) {
                    Ok(Cow::Borrowed(_)) => None,
                    Ok(Cow::Owned(restored)) if edited => Some(restored),
                    Ok(Cow::Owned(_)) => continue,
                    Err(dropped) => {
                        if edited {
                            reasons.push(kept_reason(ordinal, &dropped));
                        }
                        continue;
                    }
                };
                if let Some(restored) = restored {
                    xml = restored;
                }
            }
            if !keeps_field_characters(paragraph, &xml)
                && let Some(carried) = carry_field_characters(paragraph, &xml)
            {
                xml = carried;
            }
            rewritten_outside_changes |= !edited_content;
            edits.push((range, 2, xml));
        }
    }
    for ordinal in removed {
        if !rows.removed.contains(&ordinal) {
            edits.push((span(ordinal)?, 2, String::new()));
        }
    }
    let offsets = insertion_offsets(
        &source,
        serialized,
        recorded,
        &inserted,
        &rows.inserted,
        None,
    )
    .unwrap_or_default();
    let mut unplaced: Vec<S13SpliceAnchor> = inserted
        .iter()
        .zip(&offsets)
        .enumerate()
        .filter(|(at, (_, offset))| offset.is_none() && !rows.inserted.contains(at))
        .map(|(_, ((anchor, _), _))| *anchor)
        .collect();
    unplaced.dedup();
    for (at, (anchor, xml)) in inserted.iter().enumerate() {
        if rows.inserted.contains(&at) {
            continue;
        }
        let range = span(anchor.ordinal())?;
        let beside = match anchor {
            S13SpliceAnchor::After(_) => range.end,
            S13SpliceAnchor::Before(_) => range.start,
        };
        let at = offsets
            .get(at)
            .copied()
            .flatten()
            .filter(|_| !unplaced.contains(anchor))
            .unwrap_or(beside);
        let xml = replacement_xml(&scopes, at, serialized, xml)?;
        let rank = u8::from(matches!(anchor, S13SpliceAnchor::Before(_)));
        edits.push((at..at, rank, xml));
    }
    let mut together = Vec::new();
    for (&joined, &front) in &recorded.fronts {
        let (front, joined) = (span(front)?, span(joined)?);
        let both = [&source[front.clone()], &source[joined.clone()]].concat();
        if (edits.iter())
            .any(|(range, _, xml)| *range == joined && keeps_field_characters(&both, xml))
        {
            together.extend([front, joined]);
        }
    }
    let changed_boundaries: Vec<_> = edits
        .iter()
        .filter(|(range, _, xml)| {
            !together.contains(range) && !keeps_field_characters(&source[range.clone()], xml)
        })
        .map(|(range, _, _)| range)
        .collect();
    if !changed_boundaries.is_empty()
        && (unpaired_field_characters(&source)
            .is_some_and(|unpaired| unpaired.iter().all(|kind| *kind == "separate"))
            || spanning_field_boundaries(&source).is_some_and(|boundaries| {
                changed_boundaries
                    .iter()
                    .any(|range| !range.is_empty() && boundaries.contains(&range.start))
            }))
    {
        reasons.push("field: replacement changes the field characters around it".to_owned());
        return None;
    }
    keep_paragraph_sections(&source, serialized, recorded, &mut edits);
    let edits = edits
        .iter()
        .map(|(range, rank, xml)| (range.clone(), *rank, xml.as_str()))
        .collect();
    let fragments = splice_fragments(&source, edits)?;
    if let Some(extra) = comments.rewritten_outside_changes
        && rewritten_outside_changes
    {
        extra.set(true);
    }
    Some(fragments.concat())
}

/// `source` with only the paragraphs `part` changed rewritten from their precise patches,
/// the removed ones dropped and the new ones inserted at their anchors, every other byte
/// kept. Unlike [`splice_story_part`] this never re-serializes an unchanged paragraph, so
/// it also applies where the written XML for an unchanged paragraph legitimately differs
/// from its source in range markers the model re-anchors (a comment range or bookmark
/// spanning paragraphs or cells, a paragraph inside a block content control): keeping the
/// source bytes preserves those ranges exactly. `None` when a changed paragraph has no
/// precise patch, or the edit is structural inside a complex field, a table row or a
/// part the parser does not read as written, so the caller keeps its previous
/// behaviour for those parts.
pub(crate) fn splice_source_direct(
    source: &str,
    serialized: &str,
    recorded: &RecordedParagraphs,
    part: &S13SplicedPart,
    assignments: &BTreeMap<u32, String>,
    patched: &BTreeMap<u32, String>,
    replace_reasons: &mut Vec<String>,
) -> Option<String> {
    if recorded.conflict
        || !part.replaced.is_empty()
        || recorded.written.len() != part.paragraphs.len()
        || part
            .paragraphs
            .iter()
            .any(|ordinal| !recorded.written.contains_key(ordinal))
    {
        return None;
    }
    let changed: BTreeSet<u32> = part.changed.iter().copied().collect();
    if changed.iter().any(|ordinal| !patched.contains_key(ordinal)) {
        return None;
    }
    let removed: BTreeSet<u32> = part.removed.iter().copied().collect();
    if removed.len() != part.removed.len()
        || removed
            .iter()
            .any(|ordinal| recorded.written.contains_key(ordinal))
    {
        return None;
    }
    if !keeps_unusual_spots(&UnusualSpots::find(source)?, part, patched) {
        return None;
    }
    let (source, breaks) = source_with_gained_breaks(source, recorded, part, patched)?;
    let source: &str = &source;
    let inserted = placed(recorded, &part.inserted)?;
    let occurrences = paragraph_occurrences(source)?;
    let mut spans = BTreeMap::new();
    for &ordinal in recorded.written.keys().chain(&removed) {
        let occurrence = occurrences
            .get(ordinal as usize)
            .filter(|occurrence| occurrence.ordinal == ordinal)?;
        spans.insert(ordinal, paragraph_span(source, occurrence)?);
    }
    let mut end = 0;
    for span in spans.values() {
        if span.start < end {
            return None;
        }
        end = span.end;
    }
    let source_markers = marker_counts(source)?;
    for (&ordinal, xml) in &recorded.written {
        let paragraph = patched
            .get(&ordinal)
            .map_or(&source[spans[&ordinal].clone()], String::as_str);
        let mut retained = marks(paragraph)?;
        let mut written = marks(xml)?;
        let mut comments = BTreeMap::new();
        for (kind, id, _) in &written.comments {
            *comments.entry((kind.clone(), id.clone())).or_insert(0) += 1;
        }
        for (kind, id, _) in &retained.comments {
            if let Some(count) = comments.get_mut(&(kind.clone(), id.clone())) {
                *count -= 1;
            }
        }
        if comments.iter().any(|(marker, count)| {
            *count > 0 && source_markers.get(marker).copied().unwrap_or(0) < *count
        }) {
            return None;
        }
        retained.comments.clear();
        written.comments.clear();
        if !retained.admit(&written, breaks) {
            return None;
        }
    }
    let anchors: BTreeSet<u32> = inserted
        .iter()
        .map(|(anchor, _)| anchor.ordinal())
        .collect();
    let layout = layout(source, &spans, &anchors)?;
    let in_story = |ordinal: &u32| {
        layout
            .parents
            .get(ordinal)
            .is_some_and(|parent| PARENTS.contains(parent))
    };
    let tables = ChangedTables::read(source, serialized, recorded, &part.table_patches)?;
    let rows = row_edits(
        source,
        serialized,
        recorded,
        &inserted,
        &removed,
        &tables.spans(),
    )?;
    let restructured = !part.table_patches.is_empty() || !rows.edits.is_empty();
    let (mut anew, mut loose) = (false, BTreeSet::new());
    if restructured {
        // Any other reason to refuse a changed table alone holds here as well. Which words a passage
        // only some may edit holds beside a row changed without a plan for its table is not known.
        anew = part.table_patches.iter().any(|table| table.whole)
            || !super::table_splice::only_rows_change(&tables);
        let written = &recorded.written;
        if marks_agree_between(source, serialized, &spans, written, &inserted)?
            || anew && lines_keep_lost(source, &spans, written, [&changed, &removed], &inserted)
            || part.table_patches.iter().all(|table| table.row_plan)
                && super::permissions::has_markers(source)
        {
            return None;
        }
        loose = loose_comment_ends(source, &spans)?;
    }
    let cells = super::table_splice::restructured(&tables);
    for ordinal in &removed {
        if rows.removed.contains(ordinal) || cells.holds(*ordinal) {
            continue;
        }
        if !in_story(ordinal)
            || layout.parents.get(ordinal).copied() == Some("w:tc")
            || !simple(&source[spans[ordinal].clone()])?
        {
            return None;
        }
    }
    for (at, (anchor, xml)) in inserted.iter().enumerate() {
        if rows.inserted.contains(&at) || cells.inserted.contains(&at) {
            continue;
        }
        let ordinal = anchor.ordinal();
        if !in_story(&ordinal) || !simple(xml)? {
            return None;
        }
        let edges = layout.edges.get(&ordinal)?;
        if matches!(anchor, S13SpliceAnchor::After(_)) && edges.field_after {
            return None;
        }
    }
    let mut prefixes = BTreeSet::new();
    for ordinal in &changed {
        prefixes.extend(required_prefixes(&patched[ordinal])?);
    }
    for (_, xml) in &inserted {
        prefixes.extend(required_prefixes(xml)?);
    }
    let rooted = root_with_prefixes(source, serialized, &prefixes)?;
    let bound = bindings(rooted.as_ref(), &root_tag(rooted.as_ref())?);
    if prefixes
        .iter()
        .any(|prefix| !bound.contains_key(prefix) && *prefix != "w14")
    {
        return None;
    }
    let source: Cow<str> = Cow::Owned(rooted.into_owned());
    let occurrences = paragraph_occurrences(&source)?;
    let mut ids = assignments.clone();
    for (&ordinal, xml) in &recorded.written {
        if changed.contains(&ordinal) {
            continue;
        }
        let occurrence = &occurrences[ordinal as usize];
        if let Some(id) = paragraph_occurrences(xml)?
            .into_iter()
            .next()?
            .para_id
            .filter(|id| occurrence.para_id.as_ref() != Some(id))
        {
            ids.insert(ordinal, id);
        }
    }
    let source: Cow<str> = if ids.is_empty() {
        source
    } else {
        let patched_ids = patch_paragraph_ids(&source, &ids, true)?;
        if patched_ids.matches("xmlns").count() != source.matches("xmlns").count() {
            return None;
        }
        Cow::Owned(patched_ids)
    };
    let occurrences = paragraph_occurrences(&source)?;
    let span = |ordinal: u32| paragraph_span(&source, occurrences.get(ordinal as usize)?);
    let format_only: BTreeSet<u32> = part.format_only.iter().copied().collect();
    let mut edited: Vec<(u32, String)> = Vec::new();
    for &ordinal in &changed {
        let candidate = patched[&ordinal].as_str();
        let xml = if format_only.contains(&ordinal) {
            match format_edit(&source[span(ordinal)?], candidate) {
                Ok(xml) => xml,
                Err(_) if anew => return None,
                Err(dropped) => {
                    replace_reasons.push(kept_reason(ordinal, &dropped));
                    continue;
                }
            }
        } else {
            Cow::Borrowed(candidate)
        };
        let projected = &recorded.written[&ordinal];
        let id = assignments.get(&ordinal).cloned().or_else(|| {
            paragraph_occurrences(projected).and_then(|all| all.first()?.para_id.clone())
        });
        let xml = if let Some(id) = id {
            patch_paragraph_ids(&xml, &BTreeMap::from([(0, id)]), false)?
        } else {
            xml.into_owned()
        };
        edited.push((ordinal, xml));
    }
    // A new prefix or paragraph ID moves the tables in the source.
    let tables = ChangedTables::read(&source, serialized, recorded, &part.table_patches)?;
    let rows = row_edits(
        &source,
        serialized,
        recorded,
        &inserted,
        &removed,
        &tables.spans(),
    )?;
    let mut rendered = BTreeMap::new();
    if !part.table_patches.is_empty() {
        for &ordinal in recorded.written.keys() {
            rendered.insert(ordinal, source[span(ordinal)?].to_owned());
        }
        rendered.extend(edited.iter().cloned());
    }
    let beside_lines = tables.permissions_beside_lines();
    let merged = tables.merged_rows();
    let tables = super::table_splice::patch_tables(
        &tables,
        &rendered,
        &removed,
        beside_lines.as_ref(),
        Some(&loose),
    )?;
    if !rows.inserted.is_disjoint(&tables.inserted) {
        return None;
    }
    let rewritten = rows.edits.into_iter();
    let rewritten = rewritten.map(|(range, rank, xml)| (range, rank, xml.to_owned()));
    let mut edits: Vec<(Range<usize>, u8, String)> = rewritten.chain(tables.edits).collect();
    for (_, _, xml) in &edits {
        if !root_binds(&source, serialized, &required_prefixes(xml)?, false)? {
            return None;
        }
    }
    for (ordinal, xml) in edited {
        if !tables.paragraphs.contains(&ordinal) {
            edits.push((span(ordinal)?, 2, xml));
        }
    }
    for &ordinal in &removed {
        if !rows.removed.contains(&ordinal) && !tables.paragraphs.contains(&ordinal) {
            edits.push((span(ordinal)?, 2, String::new()));
        }
    }
    let structural = rows.inserted.union(&tables.inserted).copied().collect();
    let offsets = insertion_offsets(&source, serialized, recorded, &inserted, &structural, None)?;
    for (index, ((anchor, xml), at)) in inserted.iter().zip(offsets).enumerate() {
        if structural.contains(&index) {
            continue;
        }
        let at = at?;
        let rank = u8::from(matches!(anchor, S13SpliceAnchor::Before(_)));
        edits.push((at..at, rank, (*xml).to_owned()));
    }
    admit_fragment_namespaces(&source, serialized, &edits)?;
    if restructured {
        keep_paragraph_sections(&source, serialized, recorded, &mut edits);
    }
    let edits = edits
        .iter()
        .map(|(range, rank, xml)| (range.clone(), *rank, xml.as_str()))
        .collect();
    let fragments = splice_fragments(&source, edits)?;
    if !unique_ranges(&source, fragments.iter().copied())? {
        return None;
    }
    let mut written = fragments.concat();
    if restructured {
        let moved = !recorded.moved_field_ends.is_empty();
        if moved && !keeps_field_characters(&source, &written)
            || !holds_marks(&source, serialized, &written)?
        {
            return None;
        }
    }
    if !part.table_patches.is_empty() && super::permissions::has_markers(&source) {
        // The marks of joined lines are placed first, as what is judged here has to stay out.
        let joined = super::permissions::marks_at_joints(&source, part, recorded, &written);
        written = joined.unwrap_or(written);
        let (own, none) = (own_lines(part), BTreeSet::new());
        let mut opened =
            super::permissions::opened(&source, &written, recorded, false, &own, &merged, &none)?;
        if !part.table_patches.iter().any(|table| table.whole) {
            opened.extend(beside_lines.unwrap_or_default());
        }
        written = super::permissions::without(&written, &opened)?;
    }
    replace_reasons.extend(tables.reasons);
    Some(written)
}

/// The comments whose end stands between two of the paragraphs `spans` of `source`, by ID.
fn loose_comment_ends(
    source: &str,
    spans: &BTreeMap<u32, Range<usize>>,
) -> Option<BTreeSet<String>> {
    let mut outside = marker_counts(source)?;
    for span in spans.values() {
        subtract(&mut outside, marker_counts(&source[span.clone()])?);
    }
    let ends = (outside.into_keys()).filter(|(name, _)| name == "w:commentRangeEnd");
    Some(ends.map(|(_, id)| id).collect())
}

/// Whether `written` holds every bookmark and comment marker of the model's part `serialized`,
/// none more often than that one or the `source` does, and of each comment all the marks it had:
/// only the whole write finds a reference a new place. A comment the model no longer has leaves
/// none.
fn holds_marks(source: &str, serialized: &str, written: &str) -> Option<bool> {
    let [own, model, held] = [source, serialized, written].map(marker_counts);
    let (own, model, held) = (own?, model?, held?);
    let count = |markers: &BTreeMap<_, isize>, marker: &(String, String)| {
        markers.get(marker).copied().unwrap_or(0)
    };
    let whole = model.keys().all(|marker| count(&held, marker) > 0);
    let single =
        (held.iter()).all(|(marker, held)| *held <= count(&own, marker).max(count(&model, marker)));
    let has = |markers: &BTreeMap<_, isize>, name: &str, id: &String| {
        count(markers, &(name.to_owned(), id.clone())) > 0
    };
    const MARKS: [&str; 3] = [
        "w:commentReference",
        "w:commentRangeStart",
        "w:commentRangeEnd",
    ];
    let mut comments = (held.keys()).filter(|(name, _)| MARKS.contains(&name.as_str()));
    let kept = comments.all(|(_, id)| {
        let stays = has(&model, MARKS[0], id) || !has(&own, MARKS[0], id);
        stays
            && MARKS
                .iter()
                .all(|name| !has(&own, name, id) || has(&held, name, id))
    });
    Some(whole && single && kept)
}

#[cfg(test)]
mod tests {
    fn told(line: &str, gone: &[u32], ahead: &[bool]) -> Option<String> {
        let part =
            |line: &str| format!("<w:body><w:p/>{line}<w:p><w:r><w:t>z</w:t></w:r></w:p></w:body>");
        let written =
            super::source_with_told_breaks(&part(line), &[(1, gone.to_vec(), ahead.to_vec())])?;
        let (head, tail) = part("|")
            .split_once('|')
            .map(|(a, b)| (a.to_owned(), b.to_owned()))?;
        Some(written.strip_prefix(&head)?.strip_suffix(&tail)?.to_owned())
    }

    #[test]
    fn a_told_break_goes_from_its_line_and_nothing_else_does() {
        const PAGE: &str = r#"<w:br w:type="page"/>"#;
        const COLUMN: &str = r#"<w:br w:type='column' w:clear="all"></w:br>"#;
        for (name, line) in [
            (
                "alone in its run",
                "<w:p><w:r><w:t>a</w:t></w:r><w:r>@</w:r><w:r><w:t>b</w:t></w:r></w:p>",
            ),
            (
                "words on both sides",
                "<w:p><w:r><w:t>a</w:t>@<w:t>b</w:t></w:r></w:p>",
            ),
            (
                "with properties",
                r#"<w:p w:rsidR="00A1"><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:b/></w:rPr>@</w:r></w:p>"#,
            ),
            (
                "beside Word's page marker",
                "<w:p><w:r>@</w:r><w:r><w:lastRenderedPageBreak/><w:t>b</w:t></w:r></w:p>",
            ),
            (
                "beside a line break",
                "<w:p><w:r><w:t>a</w:t><w:br/>@<w:br w:type=\"textWrapping\"/></w:r></w:p>",
            ),
            (
                "in a link",
                r#"<w:p><w:hyperlink w:anchor="a"><w:r><w:t>a</w:t>@</w:r></w:hyperlink></w:p>"#,
            ),
            (
                "in a field",
                r#"<w:p><w:fldSimple w:instr=" X "><w:r>@<w:t>1</w:t></w:r></w:fldSimple></w:p>"#,
            ),
            (
                "in a control",
                "<w:p><w:sdt><w:sdtPr/><w:sdtContent><w:r>@</w:r></w:sdtContent></w:sdt></w:p>",
            ),
            (
                "in a smart tag",
                r#"<w:p><w:smartTag w:element="place"><w:r><w:t>B</w:t>@</w:r></w:smartTag></w:p>"#,
            ),
            (
                "in a suggestion",
                r#"<w:p><w:ins w:id="1" w:author="A"><w:r>@<w:t>n</w:t></w:r></w:ins></w:p>"#,
            ),
            (
                "beside a picture",
                "<w:p><w:r><w:drawing><wp:inline><a:graphic/></wp:inline></w:drawing></w:r><w:r>@</w:r></w:p>",
            ),
        ] {
            for mark in [PAGE, COLUMN] {
                let wanted = line.replace('@', "");
                assert_eq!(
                    told(&line.replace('@', mark), &[0], &[]),
                    Some(wanted),
                    "{name}"
                );
            }
        }
        let two = format!("<w:p><w:r><w:t>a</w:t>{PAGE}{COLUMN}<w:t>b</w:t></w:r></w:p>");
        assert_eq!(told(&two, &[1], &[]), Some(two.replace(COLUMN, "")));
        assert_eq!(told(&two, &[0], &[]), Some(two.replace(PAGE, "")));
        assert_eq!(told(&two, &[2], &[]), None);
    }

    #[test]
    fn a_break_of_a_text_box_or_an_alternate_is_not_one_of_the_line() {
        let boxed = r#"<w:p><w:r><w:pict><v:textbox><w:txbxContent><w:p><w:r><w:br w:type="page"/></w:r></w:p></w:txbxContent></v:textbox></w:pict></w:r><w:r><w:t>a</w:t></w:r></w:p>"#;
        assert_eq!(told(boxed, &[0], &[]), None);
        let alternate = r#"<w:p><w:r><mc:AlternateContent><mc:Choice Requires="x"><w:br w:type="page"/></mc:Choice></mc:AlternateContent></w:r></w:p>"#;
        assert_eq!(told(alternate, &[0], &[]), None);
    }

    #[test]
    fn the_place_of_a_break_counts_what_the_document_holds_as_one_unit_once() {
        const END: &str = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
        const PAGE: &str = r#"<w:br w:type="page"/>"#;
        let text = |text: &str| format!("<w:r><w:t>{text}</w:t></w:r>");
        let field = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> X </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>123</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
        for (name, before, units) in [
            ("words", text("ab&amp;\u{1f600}"), 5),
            (
                "a line break and a tab",
                "<w:r><w:br/><w:tab/></w:r>".to_owned(),
                2,
            ),
            (
                "the tab stops of the line",
                r#"<w:pPr><w:tabs><w:tab w:val="left"/></w:tabs></w:pPr>"#.to_owned(),
                0,
            ),
            (
                "a field",
                format!(r#"<w:fldSimple w:instr=" X ">{}</w:fldSimple>"#, text("12")),
                1,
            ),
            ("a field of several runs", field.to_owned(), 1),
            (
                "a control",
                format!(
                    "<w:sdt><w:sdtPr/><w:sdtContent>{}</w:sdtContent></w:sdt>",
                    text("cat")
                ),
                1,
            ),
            (
                "a link and a smart tag",
                format!(
                    "<w:hyperlink>{}</w:hyperlink><w:smartTag>{}</w:smartTag>",
                    text("Go"),
                    text("B")
                ),
                3,
            ),
            (
                "a picture with words in it",
                format!(
                    "<w:r><w:drawing><w:txbxContent><w:p>{}</w:p></w:txbxContent></w:drawing></w:r>",
                    text("cat")
                ),
                1,
            ),
            (
                "a deletion",
                "<w:del><w:r><w:delText>ab</w:delText></w:r></w:del>".to_owned(),
                2,
            ),
            ("the end of a field of a line before", END.to_owned(), 0),
            (
                "such an end in a control",
                format!("<w:sdt><w:sdtPr/><w:sdtContent>{END}</w:sdtContent></w:sdt>"),
                1,
            ),
        ] {
            let line = format!(
                "<w:p>{before}<w:r>{PAGE}</w:r>{}<w:r>{PAGE}</w:r></w:p>",
                text("z")
            );
            let (breaks, all) = breaks_of_line(&line).unwrap();
            let places: Vec<_> = breaks.iter().map(|of| (of.at, of.closes)).collect();
            assert_eq!(
                (places, all),
                (vec![(units, false), (units + 1, true)], units + 1),
                "{name}"
            );
        }
    }

    #[test]
    fn a_told_break_comes_in_front_of_a_line_whatever_it_holds() {
        let new = r#"<w:r><w:br w:type="page"/></w:r>"#;
        for (line, wanted) in [
            (
                r#"<w:p><w:r><w:t>a</w:t><w:br w:type="page"/><w:t>b</w:t></w:r></w:p>"#,
                r#"<w:p>@<w:r><w:t>a</w:t><w:br w:type="page"/><w:t>b</w:t></w:r></w:p>"#,
            ),
            (
                "<w:p><w:pPr><w:b/></w:pPr><w:smartTag><w:r/></w:smartTag></w:p>",
                "<w:p><w:pPr><w:b/></w:pPr>@<w:smartTag><w:r/></w:smartTag></w:p>",
            ),
            ("<w:p/>", "<w:p>@</w:p>"),
            (
                r#"<w:p w:rsidR="1"><w:pPr/></w:p>"#,
                r#"<w:p w:rsidR="1"><w:pPr/>@</w:p>"#,
            ),
        ] {
            assert_eq!(told(line, &[], &[true]), Some(wanted.replace('@', new)));
        }
        let both = r#"<w:p><w:r><w:br w:type="page"/><w:t>b</w:t></w:r></w:p>"#;
        assert_eq!(
            told(both, &[0], &[false]),
            Some(
                r#"<w:p><w:r><w:br w:type="column"/></w:r><w:r><w:t>b</w:t></w:r></w:p>"#
                    .to_owned()
            )
        );
    }

    use super::*;
    use crate::paragraph_identity::{MC_NAMESPACE, W14_NAMESPACE};
    use crate::serializer::{S13SaveRequest, write_docx_s13, write_docx_s13_with_warnings};
    use serde_json::json;
    use sha2::{Digest, Sha256};

    #[test]
    fn a_patch_gains_the_marks_of_a_new_comment_behind_those_it_follows() {
        let mark = |side: &str, id: u32| format!(r#"<w:commentRange{side} w:id="{id}"/>"#);
        let run = |inner: &str| format!("<w:r>{inner}</w:r>");
        let reference = |id: u32| run(&format!(r#"<w:commentReference w:id="{id}"/>"#));
        let (words, data) = (
            run("<w:t>Xnoted</w:t>"),
            run(r#"<w:fldChar w:fldCharType="begin"><w:fldData>QUFB</w:fldData></w:fldChar>"#),
        );
        let line =
            |start: &str, middle: &str, end: &str| format!("<w:p>{start}{middle}{end}</w:p>");
        let patch = line(
            &mark("Start", 1),
            &(words.clone() + &data),
            &(mark("End", 1) + &reference(1)),
        );
        let model = line(
            &(mark("Start", 1) + &mark("Start", 2) + &mark("Start", 3)),
            &words,
            &(mark("End", 1)
                + &(mark("End", 2) + &reference(2))
                + &(mark("End", 3) + &reference(3))
                + &reference(1)),
        );
        let source_ids = HashSet::from(["1".to_owned()]);
        let gained = with_new_comments(|| &source_ids, &model, &patch);
        let expected = model.replace(&words, &(words.clone() + &data));
        assert_eq!(gained.as_deref(), Some(expected.as_str()));
        let closed = |xml: &str, id: u32| {
            ["Start", "End"].iter().fold(xml.to_owned(), |xml, side| {
                let whole = format!(r#"<w:commentRange{side} w:id="{id}"></w:commentRange{side}>"#);
                xml.replace(&mark(side, id), &whole)
            })
        };
        let whole = closed(&patch, 1);
        let gained = with_new_comments(|| &source_ids, &model, &whole);
        assert_eq!(gained, Some(Cow::Owned(closed(&expected, 1))));
        // The reference stands in the next paragraph, and the model's writer gives this one another.
        let ends = |xml: &str| xml.replace(&reference(1), "");
        let model_alone = ends(&model).replace(&mark("End", 1), &(mark("End", 1) + &reference(1)));
        let first = ends(&patch);
        let gained = with_new_comments(|| &source_ids, &model_alone, &first);
        assert_eq!(gained, Some(Cow::Owned(ends(&expected))));

        let known = HashSet::from(["1", "2", "3"].map(str::to_owned));
        let same = with_new_comments(|| &known, &model, &patch);
        assert!(matches!(same, Some(Cow::Borrowed(same)) if same == patch));
        let alone = line(&mark("Start", 2), &words, &(mark("End", 2) + &reference(2)));
        assert_eq!(with_new_comments(|| &source_ids, &alone, &patch), None);
        let other = patch.replace("w:", "x:");
        assert!(
            with_new_comments(|| &source_ids, &model, &other).is_some_and(|same| same == other)
        );
    }

    #[test]
    fn a_story_loss_is_what_the_whole_part_holds_fewer_of() {
        let story = |body: &str| format!("<w:document><w:body>{body}</w:body></w:document>");
        let source = story(
            "<w:bookmarkStart/><w:altChunk/><w:p><w:pPr><w:jc/></w:pPr><w:r><w14:textFill/></w:r></w:p>",
        );
        let moved = story("<w:altChunk/><w:p><w:bookmarkStart/><w:r/></w:p>");
        assert_eq!(
            dropped_outside_paragraphs(&source, &moved),
            ["w:bookmarkStart"]
        );
        assert_eq!(dropped_from_story(&source, &moved), ["w14:textFill"]);
        assert_eq!(
            dropped_from_story(&source, &story("<w:p/>")),
            ["w14:textFill", "w:altChunk", "w:bookmarkStart"]
        );
        assert!(dropped_from_story(&source, &source).is_empty());
    }

    #[test]
    fn a_lost_change_record_is_named_without_the_old_properties_in_it() {
        let old = "<w:sectPrChange><w:sectPr><w:pgMar/></w:sectPr></w:sectPrChange>";
        let section = |inner: &str| format!("<w:body><w:sectPr>{inner}</w:sectPr></w:body>");
        let (source, kept) = (section(&format!("<w:pgMar/>{old}")), section("<w:pgMar/>"));
        assert_eq!(dropped_from_story(&source, &kept), ["w:sectPrChange"]);
        assert_eq!(dropped_from_story(&kept, &section(old)), ["w:pgMar"]);
        let paragraph = "<w:p><w:pPr><w:pPrChange><w:pPr><w:tabs><w:tab/></w:tabs></w:pPr></w:pPrChange></w:pPr></w:p>";
        assert_eq!(
            dropped_from_paragraph(&["w:pPrChange", "w:tab"], paragraph, "<w:p/>"),
            ["w:pPrChange"]
        );
    }

    #[test]
    fn unusual_xml_a_part_holds_fewer_of_is_named_once_each() {
        let word = crate::xml::namespaces::W;
        let story = |prefix: &str, body: &str| {
            format!(
                "<!-- outside --><{prefix}:document xmlns:{prefix}=\"{word}\" xmlns:x=\"urn:x\"><{prefix}:p>{body}</{prefix}:p></{prefix}:document>"
            )
        };
        let source = story(
            "w",
            "<!-- <x:a/> --><!--b--><?pi x?><x:mark><w:r/></x:mark><![CDATA[<x:c/>]]>",
        );
        let written = story("w", "<!--b--><w:r/>");
        assert_eq!(
            dropped_unusual(&source, &written),
            ["#comment", "#processing-instruction", "x:mark"]
        );
        assert!(dropped_unusual(&source, &source).is_empty());
        let aliased = story("y", "<y:r/><x:mark/>");
        assert_eq!(dropped_unusual(&aliased, &written), ["x:mark"]);
    }

    #[test]
    fn a_story_under_another_prefix_is_not_compared() {
        let source = "<x:document><x:body><x:p/></x:body></x:document>";
        let written = "<w:document><w:body><w:p/></w:body></w:document>";
        assert!(!dropped_outside_paragraphs(source, written).is_empty());
        assert!(dropped_from_story(source, written).is_empty());
    }

    #[test]
    fn an_element_only_reports_name_refuses_no_format_edit() {
        for name in REPORTED_ONLY {
            assert!(dropped_structure(&format!("<{name}/>"), "").is_empty());
            assert_eq!(
                dropped_from_story(&format!("<w:p><{name}/></w:p>"), "<w:p/>"),
                [name]
            );
        }
    }

    #[test]
    fn marker_ids_resolve_namespace_aliases_in_their_scope() {
        let xml = r#"<w:tc xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:b="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:bookmarkStart b:id="&#55;" b:name="B"/><w:p xmlns:b="urn:foreign"><w:bookmarkStart b:id="other" w:id="8"/></w:p><w:bookmarkEnd b:id="7"/></w:tc>"#;
        let counts = super::marker_counts(xml).unwrap();
        assert_eq!(
            counts.get(&("w:bookmarkStart".to_owned(), "7".to_owned())),
            Some(&1)
        );
        assert_eq!(
            counts.get(&("w:bookmarkEnd".to_owned(), "7".to_owned())),
            Some(&1)
        );
        assert_eq!(
            counts.get(&("w:bookmarkStart".to_owned(), "8".to_owned())),
            Some(&1)
        );
        assert_eq!(counts.len(), 3);
        assert_eq!(
            super::bookmark_id(
                r#"<w:bookmarkStart xmlns:b="http://schemas.openxmlformats.org/wordprocessingml/2006/main" b:id="&#55;"/>"#
            ),
            Some("7".to_owned())
        );
    }

    const ROOT: &str = "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"w14\">";
    const W_ONLY_ROOT: &str =
        "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">";
    const SERIALIZED_ROOT: &str = "<w:document xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"w14\">";

    /// `W_ONLY_ROOT` with only the declarations a paragraph id needs appended.
    fn patched_w_only_root() -> String {
        format!(
            "{} xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" xmlns:mc=\"{MC_NAMESPACE}\" mc:Ignorable=\"w14\">",
            W_ONLY_ROOT.strip_suffix('>').expect("root tag")
        )
    }

    /// Splices `source` with `paragraphs` as the written XML of their ordinals, serialized
    /// between `before` and `after`.
    fn splice_around(
        source: &str,
        paragraphs: &[(u32, &str)],
        changed: &[u32],
        assignments: &[(u32, &str)],
        (before, after): (&str, &str),
    ) -> Option<String> {
        let written: Vec<(Option<u32>, &str)> = paragraphs
            .iter()
            .map(|(ordinal, xml)| (Some(*ordinal), *xml))
            .collect();
        let edit = Edit {
            changed,
            ..Edit::default()
        };
        splice_written(source, &written, edit, assignments, (before, after))
    }

    #[derive(Clone, Copy, Default)]
    struct Edit<'a> {
        changed: &'a [u32],
        inserted: &'a [S13SpliceAnchor],
        removed: &'a [u32],
    }

    /// Splices `source` with `written` as the paragraphs the serializer wrote, in order: by
    /// ordinal, or `None` for one the source lacks.
    fn splice_written(
        source: &str,
        written: &[(Option<u32>, &str)],
        edit: Edit,
        assignments: &[(u32, &str)],
        (before, after): (&str, &str),
    ) -> Option<String> {
        splice_beside(
            source,
            written,
            edit,
            assignments,
            (before, after),
            no_comments(),
        )
    }

    /// As [`splice_written`], in a save with `comments`.
    fn splice_beside(
        source: &str,
        written: &[(Option<u32>, &str)],
        edit: Edit,
        assignments: &[(u32, &str)],
        (before, after): (&str, &str),
        comments: SavedComments,
    ) -> Option<String> {
        let mut recorded = RecordedParagraphs::default();
        for (ordinal, xml) in written {
            match ordinal {
                Some(ordinal) => {
                    recorded.written.insert(*ordinal, (*xml).to_owned());
                }
                None => recorded.inserted.push((*xml).to_owned()),
            }
            recorded.order.push(*ordinal);
        }
        let body: String = written.iter().map(|(_, xml)| *xml).collect();
        let serialized =
            format!("{SERIALIZED_ROOT}<w:body>{before}{body}{after}</w:body></w:document>");
        let part = S13SplicedPart {
            breaks: None,
            format_only: Vec::new(),
            part: "word/document.xml".to_owned(),
            sha256: String::new(),
            paragraphs: written.iter().filter_map(|(ordinal, _)| *ordinal).collect(),
            changed: edit.changed.to_vec(),
            inserted: edit.inserted.to_vec(),
            removed: edit.removed.to_vec(),
            paragraph_patches: Vec::new(),
            legacy_paragraphs: Vec::new(),
            replaced: Vec::new(),
            table_patches: Vec::new(),
            stayed: Vec::new(),
        };
        let assignments = assignments
            .iter()
            .map(|(ordinal, id)| (*ordinal, (*id).to_owned()))
            .collect();
        splice_story_part(
            source,
            &serialized,
            &recorded,
            &part,
            &assignments,
            &BTreeMap::new(),
            &mut Vec::new(),
            comments,
        )
    }

    fn splice(source: &str, paragraphs: &[(u32, &str)], changed: &[u32]) -> Option<String> {
        splice_around(source, paragraphs, changed, &[], ("", ""))
    }

    /// The comments of a save that deletes none and whose model holds no comment marker.
    fn no_comments() -> SavedComments<'static> {
        use std::sync::LazyLock;
        static DELETED: LazyLock<HashSet<String>> = LazyLock::new(HashSet::new);
        static HELD: LazyLock<CommentKeys> = LazyLock::new(CommentKeys::new);
        SavedComments {
            deleted: &DELETED,
            held: &HELD,
            rewritten_outside_changes: None,
        }
    }

    /// The keys of comment `id`'s range start, range end and reference.
    fn comment_marker_keys(id: &str) -> CommentKeys {
        [
            "w:commentRangeStart",
            "w:commentRangeEnd",
            "w:commentReference",
        ]
        .into_iter()
        .map(|name| (name.to_owned(), id.to_owned()))
        .collect()
    }

    #[test]
    fn removing_comment_markers_keeps_other_run_content() {
        let xml = r#"<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Kept</w:t><w:commentReference w:id="1"/></w:r><w:commentRangeEnd w:id="1"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="1"/></w:r><w:r><w:commentReference w:id="2"/></w:r></w:p>"#;
        assert_eq!(
            remove_comment_markers(xml, &HashSet::from(["1".to_owned()])).unwrap(),
            r#"<w:p><w:r><w:t>Kept</w:t></w:r><w:r><w:commentReference w:id="2"/></w:r></w:p>"#,
        );
    }

    #[test]
    fn removing_comment_references_drops_runs_that_hold_only_deleted_references() {
        let xml = r#"<w:p><w:r><w:rPr/><w:commentReference w:id="1"/><w:commentReference w:id="2"/></w:r><w:r><w:rPr/><w:commentReference w:id="1"/></w:r></w:p>"#;
        assert_eq!(
            remove_comment_markers(xml, &HashSet::from(["1".to_owned(), "2".to_owned()])).unwrap(),
            "<w:p></w:p>",
        );
        assert_eq!(
            remove_comment_markers(xml, &HashSet::from(["1".to_owned()])).unwrap(),
            r#"<w:p><w:r><w:rPr/><w:commentReference w:id="2"/></w:r></w:p>"#,
        );
    }

    #[test]
    fn removing_comment_markers_matches_a_padded_id_by_its_value() {
        let xml = r#"<w:p><w:commentRangeStart w:id="05"/><w:r><w:t>Kept</w:t></w:r><w:commentRangeEnd w:id="05"/><w:r><w:rPr/><w:commentReference w:id="05"/></w:r></w:p>"#;
        assert_eq!(
            remove_comment_markers(xml, &HashSet::from(["5".to_owned()])).unwrap(),
            "<w:p><w:r><w:t>Kept</w:t></w:r></w:p>",
        );
    }

    #[test]
    fn removing_comment_markers_matches_a_plain_id() {
        let xml = r#"<w:p><w:commentRangeStart w:id="5"/><w:r><w:t>Kept</w:t></w:r><w:commentRangeEnd w:id="5"/><w:r><w:rPr/><w:commentReference w:id="5"/></w:r></w:p>"#;
        assert_eq!(
            remove_comment_markers(xml, &HashSet::from(["5".to_owned()])).unwrap(),
            "<w:p><w:r><w:t>Kept</w:t></w:r></w:p>",
        );
    }

    #[test]
    fn removing_comment_markers_matches_an_id_written_as_an_exponent_by_its_text() {
        let xml = r#"<w:p><w:commentRangeStart w:id="1e+21"/><w:r><w:t>Kept</w:t></w:r><w:commentRangeEnd w:id="1e+21"/><w:r><w:rPr/><w:commentReference w:id="1e+21"/></w:r></w:p>"#;
        assert_eq!(
            remove_comment_markers(xml, &HashSet::from(["1e+21".to_owned()])).unwrap(),
            "<w:p><w:r><w:t>Kept</w:t></w:r></w:p>",
        );
        let other = HashSet::from(["1".to_owned()]);
        assert_eq!(remove_comment_markers(xml, &other).unwrap(), xml);
    }

    #[test]
    fn changed_comment_markers_keep_source_bytes() {
        let source = r#"<w:p keep='yes'><w:commentRangeStart w:id="1"/><w:r><w:t>Kept</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>"#;
        let written =
            r#"<w:p><w:r><w:t>Kept</w:t></w:r><w:r><w:commentReference w:id="1"/></w:r></w:p>"#;
        assert_eq!(
            changed_comment_ranges(source, written, &CommentKeys::new()).unwrap(),
            r#"<w:p keep='yes'><w:r><w:t>Kept</w:t></w:r><w:r><w:commentReference w:id="1"/></w:r></w:p>"#,
        );
    }

    #[test]
    fn changed_comment_markers_keep_the_unloaded_ones_where_the_source_has_them() {
        let source = r#"<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Kept</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r><w:commentRangeStart w:id="2"/><w:r><w:t>Gone</w:t></w:r><w:commentRangeEnd w:id="2"/></w:p>"#;
        let written = r#"<w:p><w:r><w:t>Kept</w:t></w:r><w:r><w:commentReference w:id="1"/></w:r><w:r><w:t>Gone</w:t></w:r></w:p>"#;
        let deleted = HashSet::from(["2".to_owned()]);
        let held = CommentKeys::new();
        let comments = SavedComments {
            deleted: &deleted,
            held: &held,
            rewritten_outside_changes: None,
        };
        let unloaded = unloaded_comment_markers(source, [written], comments);
        assert_eq!(
            unloaded,
            CommentKeys::from([
                ("w:commentRangeStart".to_owned(), "1".to_owned()),
                ("w:commentRangeEnd".to_owned(), "1".to_owned()),
            ])
        );
        assert_eq!(
            changed_comment_ranges(source, written, &unloaded).unwrap(),
            r#"<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Kept</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r><w:r><w:t>Gone</w:t></w:r></w:p>"#,
        );
    }

    const HEAD_RUN: &str = "<w:r><w:t xml:space=\"preserve\">Head </w:t></w:r>";
    const RANGE_IN_INSERTION: &str = "<w:ins w:id=\"41\" w:author=\"G\"><w:commentRangeStart w:id=\"1\"/><w:r><w:t>inserted</w:t></w:r><w:commentRangeEnd w:id=\"1\"/></w:ins>";
    const INSERTION: &str =
        "<w:ins w:id=\"41\" w:author=\"G\"><w:r><w:t>inserted</w:t></w:r></w:ins>";
    const REFERENCE: &str = "<w:r><w:commentReference w:id=\"1\"/></w:r>";
    const NOTED: &str = "<w:r><w:t>noted</w:t></w:r>";
    const NOTED_SECOND: &str = "<w:commentRangeStart w:id=\"2\"/><w:r><w:t>noted</w:t></w:r><w:commentRangeEnd w:id=\"2\"/><w:r><w:commentReference w:id=\"2\"/></w:r>";
    const NEIGHBOUR: &str = "<w:p><w:r><w:t>Other</w:t></w:r></w:p>";
    const NEIGHBOUR_EDITED: &str = "<w:p><w:r><w:t>Other X</w:t></w:r></w:p>";

    /// A source paragraph holding `content`, with an attribute the model does not write.
    fn sourced(content: &str) -> String {
        format!("<w:p w:rsidR=\"00A10001\">{content}</w:p>")
    }

    /// A paragraph holding `content` as the model writes it.
    fn rewritten(content: &str) -> String {
        format!("<w:p>{content}</w:p>")
    }

    /// The story splice's and the replacing splice's save of `first` then `NEIGHBOUR`, written
    /// as `written` then `NEIGHBOUR_EDITED`, by a save that deletes the comments `deleted` and
    /// whose model holds the comment markers `held`.
    fn saved_beside_an_edited_neighbour(
        first: &str,
        written: &str,
        deleted: &[&str],
        held: &CommentKeys,
    ) -> [Option<String>; 2] {
        let deleted = deleted.iter().map(|id| (*id).to_owned()).collect();
        let comments = SavedComments {
            deleted: &deleted,
            held,
            rewritten_outside_changes: None,
        };
        splice_neighbours(first, written, comments).map(|(saved, _)| saved)
    }

    fn splice_neighbours(
        first: &str,
        written: &str,
        comments: SavedComments<'_>,
    ) -> [(Option<String>, bool); 2] {
        let source = body(&format!("{first}{NEIGHBOUR}"));
        let mut recorded = RecordedParagraphs::default();
        for (ordinal, xml) in [written, NEIGHBOUR_EDITED].into_iter().enumerate() {
            recorded.written.insert(ordinal as u32, xml.to_owned());
            recorded.order.push(Some(ordinal as u32));
        }
        let serialized =
            format!("{SERIALIZED_ROOT}<w:body>{written}{NEIGHBOUR_EDITED}</w:body></w:document>");
        let part = S13SplicedPart {
            breaks: None,
            format_only: Vec::new(),
            part: "word/document.xml".to_owned(),
            sha256: String::new(),
            paragraphs: vec![0, 1],
            changed: vec![1],
            inserted: Vec::new(),
            removed: Vec::new(),
            paragraph_patches: Vec::new(),
            legacy_paragraphs: Vec::new(),
            replaced: Vec::new(),
            table_patches: Vec::new(),
            stayed: Vec::new(),
        };
        let none = BTreeMap::new();
        [splice_story_part, replace_story_part].map(|splice| {
            let saved = splice(
                &source,
                &serialized,
                &recorded,
                &part,
                &none,
                &none,
                &mut Vec::new(),
                comments,
            );
            let extra = comments.rewritten_outside_changes.is_some_and(Cell::take);
            (saved, extra)
        })
    }

    #[test]
    fn both_splices_keep_repeated_references_outside_a_complete_change_list() {
        let first = sourced(&format!("{NOTED}{REFERENCE}{REFERENCE}"));
        let written = rewritten(&format!("{NOTED}{REFERENCE}"));
        let extra = Cell::new(false);
        let comments = SavedComments {
            rewritten_outside_changes: Some(&extra),
            ..no_comments()
        };
        for (saved, extra) in splice_neighbours(&first, &written, comments) {
            assert_eq!(saved, Some(body(&format!("{first}{NEIGHBOUR_EDITED}"))));
            assert!(!extra);
        }
    }

    #[test]
    fn a_new_note_reference_forces_a_rewrite_outside_the_change_list() {
        let first = sourced(NOTED_SECOND);
        let written = rewritten(&format!(
            r#"{NOTED_SECOND}<w:r><w:footnoteReference w:id="3"/></w:r>"#
        ));
        let extra = Cell::new(false);
        let comments = SavedComments {
            rewritten_outside_changes: Some(&extra),
            ..no_comments()
        };
        for (saved, extra) in splice_neighbours(&first, &written, comments) {
            assert!(saved.unwrap().contains("w:footnoteReference"));
            assert!(extra);
        }
    }

    #[test]
    fn an_unchanged_paragraph_keeps_an_unloaded_range_of_a_kept_comment_on_the_story_splice() {
        let first = sourced(&format!("{HEAD_RUN}{RANGE_IN_INSERTION}{REFERENCE}"));
        let written = rewritten(&format!("{HEAD_RUN}{INSERTION}{REFERENCE}"));
        let [saved, _] =
            saved_beside_an_edited_neighbour(&first, &written, &[], &CommentKeys::new());
        assert_eq!(saved, Some(body(&format!("{first}{NEIGHBOUR_EDITED}"))));
    }

    #[test]
    fn an_unchanged_paragraph_loses_only_the_markers_of_a_deleted_comment_on_the_story_splice() {
        let first = sourced(&format!("{HEAD_RUN}{RANGE_IN_INSERTION}{REFERENCE}"));
        let written = rewritten(&format!("{HEAD_RUN}{INSERTION}"));
        let [saved, _] =
            saved_beside_an_edited_neighbour(&first, &written, &["1"], &CommentKeys::new());
        let kept = sourced(&format!("{HEAD_RUN}{INSERTION}"));
        assert_eq!(saved, Some(body(&format!("{kept}{NEIGHBOUR_EDITED}"))));
    }

    #[test]
    fn an_unchanged_paragraph_keeps_an_unloaded_range_beside_a_deleted_comment_on_a_splice() {
        let first = sourced(&format!(
            "{HEAD_RUN}{RANGE_IN_INSERTION}{REFERENCE}{NOTED_SECOND}"
        ));
        let written = rewritten(&format!("{HEAD_RUN}{INSERTION}{REFERENCE}{NOTED}"));
        let [saved, _] =
            saved_beside_an_edited_neighbour(&first, &written, &["2"], &CommentKeys::new());
        let kept = sourced(&format!("{HEAD_RUN}{RANGE_IN_INSERTION}{REFERENCE}{NOTED}"));
        assert_eq!(saved, Some(body(&format!("{kept}{NEIGHBOUR_EDITED}"))));
    }

    #[test]
    fn an_unchanged_paragraph_keeps_an_unloaded_range_of_a_kept_comment_on_the_replacing_splice() {
        let first = sourced(&format!("{HEAD_RUN}{RANGE_IN_INSERTION}{REFERENCE}"));
        let written = rewritten(&format!("{HEAD_RUN}{INSERTION}{REFERENCE}"));
        let [_, saved] =
            saved_beside_an_edited_neighbour(&first, &written, &[], &CommentKeys::new());
        assert_eq!(saved, Some(body(&format!("{first}{NEIGHBOUR_EDITED}"))));
    }

    #[test]
    fn an_unchanged_paragraph_loses_a_range_its_model_holds_in_another_part_on_the_story_splice() {
        let first = sourced(&format!("{HEAD_RUN}{RANGE_IN_INSERTION}{REFERENCE}"));
        let written = rewritten(&format!("{HEAD_RUN}{INSERTION}"));
        let held = comment_marker_keys("1");
        let [saved, _] = saved_beside_an_edited_neighbour(&first, &written, &[], &held);
        let kept = sourced(&format!("{HEAD_RUN}{INSERTION}"));
        assert_eq!(saved, Some(body(&format!("{kept}{NEIGHBOUR_EDITED}"))));
    }

    #[test]
    fn an_unchanged_paragraph_keeps_a_range_whose_reference_alone_its_model_holds_on_a_splice() {
        let first = sourced(&format!("{HEAD_RUN}{RANGE_IN_INSERTION}{REFERENCE}"));
        let written = rewritten(&format!("{HEAD_RUN}{INSERTION}{REFERENCE}"));
        let held = CommentKeys::from([("w:commentReference".to_owned(), "1".to_owned())]);
        for saved in saved_beside_an_edited_neighbour(&first, &written, &[], &held) {
            assert_eq!(saved, Some(body(&format!("{first}{NEIGHBOUR_EDITED}"))));
        }
    }

    #[test]
    fn the_model_walk_finds_each_comment_marker_its_stories_hold_and_nothing_else() {
        let range = |kind: &str, id: u32| json!({ "type": kind, "id": id });
        let reference = |id: u32| json!({ "type": "run", "content": [{ "type": "commentReference", "id": id }] });
        let text = || json!({ "type": "run", "content": [{ "type": "text", "text": "a" }] });
        let paragraph =
            |content: serde_json::Value| json!({ "type": "paragraph", "content": content });
        let story = |blocks: serde_json::Value| -> Vec<BlockContent> {
            serde_json::from_value(blocks).unwrap()
        };
        let boxed = |id: u32| {
            json!({
                "type": "rect", "shapeType": "rect", "size": { "width": 1, "height": 1 },
                "textBody": { "content": [
                    paragraph(json!([range("commentRangeStart", id), text(), reference(id)]))
                ] }
            })
        };
        let shape = json!({ "type": "run", "content": [{ "type": "shape", "shape": boxed(7) }] });
        let replayed = json!({ "type": "run", "content": [{
            "type": "opaqueDrawing", "kind": "pict", "xml": "<w:pict/>", "textBox": boxed(8)
        }] });
        let body = story(json!([
            paragraph(json!([range("commentRangeStart", 1), text(), range("commentRangeEnd", 1)])),
            { "type": "table", "rows": [{ "type": "tableRow", "cells": [{
                "type": "tableCell",
                "content": [paragraph(json!([range("commentRangeStart", 2), text()]))]
            }] }] },
            { "type": "blockSdt", "properties": { "sdtType": "richText" },
              "content": [paragraph(json!([text(), range("commentRangeEnd", 3)]))] },
            paragraph(json!([{ "type": "hyperlink", "children": [text(), reference(4)] }])),
            paragraph(json!([text(), shape, replayed])),
        ]));
        let opening = paragraph(json!([range("commentRangeStart", 5), text()]));
        let header = story(json!([opening]));
        let footnote = story(json!([paragraph(json!([text(), reference(6)]))]));
        let held = model_comment_markers([body.as_slice(), header.as_slice(), footnote.as_slice()]);
        let key = |name: &str, id: &str| (format!("w:{name}"), id.to_owned());
        assert_eq!(
            held,
            CommentKeys::from([
                key("commentRangeStart", "1"),
                key("commentRangeEnd", "1"),
                key("commentReference", "1"),
                key("commentRangeStart", "2"),
                key("commentRangeEnd", "3"),
                key("commentReference", "3"),
                key("commentReference", "4"),
                key("commentRangeStart", "5"),
                key("commentReference", "6"),
                key("commentRangeStart", "7"),
                key("commentReference", "7"),
            ])
        );
    }

    #[test]
    fn a_note_written_from_its_verbatim_xml_holds_only_the_comment_markers_of_that_xml() {
        let note = |verbatim: Option<&str>| -> Note {
            serde_json::from_value(json!({
                "type": "footnote", "id": 1, "noteType": "normal",
                "content": [{ "type": "paragraph", "content": [
                    { "type": "commentRangeStart", "id": 7 },
                    { "type": "commentRangeEnd", "id": 7 }
                ] }],
                "verbatimXml": verbatim
            }))
            .unwrap()
        };
        let held = |note: &Note| {
            let mut keys = CommentKeys::new();
            note_comment_markers(note, &mut keys);
            keys
        };
        let verbatim = r#"<w:footnote><w:p><w:commentRangeStart w:id="9"/></w:p></w:footnote>"#;
        let key = |name: &str, id: &str| (format!("w:{name}"), id.to_owned());
        assert_eq!(
            held(&note(Some(verbatim))),
            CommentKeys::from([key("commentRangeStart", "9")])
        );
        assert_eq!(
            held(&note(None)),
            CommentKeys::from([
                key("commentRangeStart", "7"),
                key("commentRangeEnd", "7"),
                key("commentReference", "7"),
            ])
        );
    }

    #[test]
    fn direct_splice_keeps_a_comment_range_spanning_paragraphs_byte_for_byte() {
        let heading = "<w:p><w:r><w:t>Head</w:t></w:r></w:p>";
        let start = "<w:p><w:commentRangeStart w:id=\"0\"/><w:r><w:t>A</w:t></w:r></w:p>";
        let end = "<w:p><w:r><w:t>B</w:t></w:r><w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r></w:p>";
        let inserted = "<w:p><w:r><w:t>New</w:t></w:r></w:p>";
        let source = body(&format!("{heading}{start}{end}"));
        let written_start = "<w:p><w:r><w:t>A</w:t></w:r><w:commentRangeEnd w:id=\"0\"/></w:p>";
        let written_end = "<w:p><w:r><w:t>B</w:t></w:r></w:p>";
        let mut recorded = RecordedParagraphs::default();
        for (ordinal, xml) in [(0, heading), (1, written_start), (2, written_end)] {
            recorded.written.insert(ordinal, xml.to_owned());
        }
        recorded.inserted.push(inserted.to_owned());
        recorded.order = vec![Some(0), None, Some(1), Some(2)];
        let serialized = format!(
            "{SERIALIZED_ROOT}<w:body>{heading}{inserted}{written_start}{written_end}</w:body></w:document>"
        );
        let part = S13SplicedPart {
            breaks: None,
            format_only: Vec::new(),
            part: "word/document.xml".to_owned(),
            sha256: String::new(),
            paragraphs: vec![0, 1, 2],
            changed: Vec::new(),
            inserted: vec![S13SpliceAnchor::After(0)],
            removed: Vec::new(),
            paragraph_patches: Vec::new(),
            legacy_paragraphs: Vec::new(),
            replaced: Vec::new(),
            table_patches: Vec::new(),
            stayed: Vec::new(),
        };
        assert_eq!(
            splice_source_direct(
                &source,
                &serialized,
                &recorded,
                &part,
                &BTreeMap::new(),
                &BTreeMap::new(),
                &mut Vec::new()
            ),
            Some(body(&format!("{heading}{inserted}{start}{end}")))
        );
    }

    const INSERTED: &str = "<w:p><w:r><w:t>Inserted</w:t></w:r></w:p>";
    const RETAINED: &str = concat!(
        "<w:p w:rsidR=\"00112233\"><w:r><w:rPr><w:lang w:val=\"en-CA\"/>",
        "<w:color w:val=\"auto\"/></w:rPr><w:t>Retained</w:t></w:r>",
        "<w:r><mc:AlternateContent xmlns:v=\"urn:schemas-microsoft-com:vml\" ",
        "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">",
        "<mc:Choice Requires=\"wps\"><w:drawing/></mc:Choice><mc:Fallback>",
        "<w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>Box</w:t>",
        "</w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>",
        "</mc:Fallback></mc:AlternateContent></w:r></w:p>",
    );

    fn direct_insert(
        source: &str,
        serialized: &str,
        written: &[(u32, &str)],
        anchor: S13SpliceAnchor,
    ) -> Option<String> {
        let mut recorded = RecordedParagraphs::default();
        for &(ordinal, xml) in written {
            recorded.written.insert(ordinal, xml.to_owned());
            recorded.order.push(Some(ordinal));
        }
        let at = written
            .iter()
            .position(|(ordinal, _)| *ordinal == anchor.ordinal())?;
        let at = at + usize::from(matches!(anchor, S13SpliceAnchor::After(_)));
        recorded.order.insert(at, None);
        recorded.inserted.push(INSERTED.to_owned());
        let mut next = 0;
        let mut end = 0;
        for paragraph in paragraph_occurrences(serialized)? {
            if paragraph.tag.start < end {
                continue;
            }
            let span = paragraph_span(serialized, &paragraph)?;
            end = span.end;
            if &serialized[span] == "<w:p/>" {
                recorded.placeholders.push(next);
            } else {
                next += 1;
            }
        }
        let part = S13SplicedPart {
            breaks: None,
            format_only: Vec::new(),
            part: "word/document.xml".to_owned(),
            sha256: String::new(),
            paragraphs: written.iter().map(|(ordinal, _)| *ordinal).collect(),
            changed: Vec::new(),
            inserted: vec![anchor],
            removed: Vec::new(),
            paragraph_patches: Vec::new(),
            legacy_paragraphs: Vec::new(),
            replaced: Vec::new(),
            table_patches: Vec::new(),
            stayed: Vec::new(),
        };
        splice_source_direct(
            source,
            serialized,
            &recorded,
            &part,
            &BTreeMap::new(),
            &BTreeMap::new(),
            &mut Vec::new(),
        )
    }

    #[test]
    fn direct_splice_declines_a_split_hyperlink_under_a_conflicting_relationship_prefix() {
        use quick_xml::NsReader;
        use quick_xml::events::Event;
        use quick_xml::name::{Namespace, ResolveResult};

        let host = "<w:p><w:r><w:t>Host</w:t></w:r></w:p>";
        let source = body(host).replace("<w:document ", "<w:document xmlns:r=\"urn:other\" ");
        let link = "<w:p><w:hyperlink r:id=\"rId1\"><w:r><w:t>Link</w:t></w:r></w:hyperlink></w:p>";
        let serialized = format!("{SERIALIZED_ROOT}<w:body>{host}{link}</w:body></w:document>");
        let mut recorded = RecordedParagraphs {
            written: HashMap::from([(0, host.to_owned())]),
            inserted: vec![link.to_owned()],
            order: vec![Some(0), None],
            ..RecordedParagraphs::default()
        };
        let part = S13SplicedPart {
            breaks: None,
            format_only: Vec::new(),
            part: "word/document.xml".to_owned(),
            sha256: String::new(),
            paragraphs: vec![0],
            changed: Vec::new(),
            inserted: vec![S13SpliceAnchor::After(0)],
            removed: Vec::new(),
            paragraph_patches: Vec::new(),
            legacy_paragraphs: Vec::new(),
            replaced: Vec::new(),
            table_patches: Vec::new(),
            stayed: Vec::new(),
        };
        assert!(crate::xml::reads_as_written(source.as_bytes()));
        assert!(
            splice_source_direct(
                &source,
                &serialized,
                &recorded,
                &part,
                &BTreeMap::new(),
                &BTreeMap::new(),
                &mut Vec::new(),
            )
            .is_none()
        );
        recorded.inserted[0] = link.replace(
            "<w:p>",
            &format!("<w:p xmlns:r=\"{}\">", crate::xml::namespaces::R),
        );
        assert_eq!(
            splice_source_direct(
                &source,
                &serialized,
                &recorded,
                &part,
                &BTreeMap::new(),
                &BTreeMap::new(),
                &mut Vec::new(),
            ),
            Some(source.replace(host, &format!("{host}{}", recorded.inserted[0])))
        );

        let saved = saved_document(
            &source,
            |content| {
                content.push(json!({
                    "type": "paragraph",
                    "content": [{
                        "type": "hyperlink", "href": "https://example.com",
                        "children": [{"type": "run", "content": [{"type": "text", "text": "Link"}]}]
                    }]
                }));
            },
            Some(json!({"paragraphs": [0], "inserted": [S13SpliceAnchor::After(0)]})),
        );
        let mut reader = NsReader::from_str(&saved);
        let mut links = 0;
        loop {
            match reader.read_event().unwrap() {
                Event::Start(element) if element.name().as_ref() == b"w:hyperlink" => {
                    for attribute in element.attributes() {
                        let attribute = attribute.unwrap();
                        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
                        if local.as_ref() == b"id" {
                            assert_eq!(
                                namespace,
                                ResolveResult::Bound(Namespace(
                                    crate::xml::namespaces::R.as_bytes()
                                ))
                            );
                            links += 1;
                        }
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
        assert_eq!(links, 1);
        assert!(saved.contains(">Host</w:t>"));
        assert!(saved.contains(">Link</w:t>"));

        let mut part = part;
        part.changed = vec![0];
        part.inserted.clear();
        let serialized = format!("{SERIALIZED_ROOT}<w:body>{link}</w:body></w:document>");
        let recorded = RecordedParagraphs {
            written: HashMap::from([(0, link.to_owned())]),
            order: vec![Some(0)],
            ..RecordedParagraphs::default()
        };
        assert!(
            splice_source_direct(
                &source,
                &serialized,
                &recorded,
                &part,
                &BTreeMap::new(),
                &BTreeMap::from([(0, link.to_owned())]),
                &mut Vec::new(),
            )
            .is_none()
        );
    }

    #[test]
    fn direct_precise_splices_keep_source_only_namespace_bindings() {
        let host = "<w:p x:token=\"retained\"><w:r><w:t>Host</w:t></w:r></w:p>";
        let source = body(host).replace("<w:document ", "<w:document xmlns:x=\"urn:source\" ");
        let patched = host.replace("Host", "Edited Host");
        let projected = patched.replace(" x:token=\"retained\"", "");
        let recorded = RecordedParagraphs {
            written: HashMap::from([(0, projected.clone())]),
            order: vec![Some(0)],
            ..RecordedParagraphs::default()
        };
        let part = S13SplicedPart {
            breaks: None,
            format_only: Vec::new(),
            part: "word/document.xml".to_owned(),
            sha256: String::new(),
            paragraphs: vec![0],
            changed: vec![0],
            inserted: Vec::new(),
            removed: Vec::new(),
            paragraph_patches: Vec::new(),
            legacy_paragraphs: Vec::new(),
            replaced: Vec::new(),
            table_patches: Vec::new(),
            stayed: Vec::new(),
        };
        assert_eq!(
            splice_source_direct(
                &source,
                &body(&projected),
                &recorded,
                &part,
                &BTreeMap::new(),
                &BTreeMap::from([(0, patched.clone())]),
                &mut Vec::new(),
            ),
            Some(source.replace(host, &patched))
        );
        let unused = source.replace(host, "<w:p><w:r><w:t>Host</w:t></w:r></w:p>");
        assert!(
            splice_source_direct(
                &unused,
                &body(&projected),
                &recorded,
                &part,
                &BTreeMap::new(),
                &BTreeMap::from([(0, patched)]),
                &mut Vec::new(),
            )
            .is_none()
        );

        let source =
            body("<w:p><w:r><w:t>Host</w:t></w:r></w:p>").replace(W14_NAMESPACE, "urn:other");
        let patched = "<w:p><w:r><w:t>Edited Host</w:t></w:r></w:p>";
        let recorded = RecordedParagraphs {
            written: HashMap::from([(
                0,
                patched.replace("<w:p>", "<w:p w14:paraId=\"00000001\">"),
            )]),
            order: vec![Some(0)],
            ..RecordedParagraphs::default()
        };
        assert!(
            splice_source_direct(
                &source,
                &body(patched),
                &recorded,
                &part,
                &BTreeMap::new(),
                &BTreeMap::from([(0, patched.to_owned())]),
                &mut Vec::new(),
            )
            .is_none()
        );
    }

    #[test]
    fn ordinary_precise_splice_declines_a_late_id_under_a_conflicting_w14_binding() {
        use crate::paragraph_patch::{Attrs, UnitV1, result_sha256, unit_sha256};

        let host = "<w:p><w:r><w:t>Host</w:t></w:r></w:p>";
        let source = body(host).replace(W14_NAMESPACE, "urn:other");
        let patched = host.replace("Host", "Edited Host");
        let projected = patched.replace("<w:p>", "<w:p w14:paraId=\"00000001\">");
        let serialized = body(&projected);
        let recorded = RecordedParagraphs {
            written: HashMap::from([(0, projected.clone())]),
            order: vec![Some(0)],
            ..RecordedParagraphs::default()
        };
        let seed = vec![UnitV1::Text {
            text: "Host".to_owned(),
            attrs: Attrs::new(),
        }];
        let result = vec![UnitV1::Text {
            text: "Edited Host".to_owned(),
            attrs: Attrs::new(),
        }];
        let patch = json!({
            "ordinal": 0, "sessionKey": "p0",
            "seed": {"units": seed, "properties": {}, "unitSha256": unit_sha256(&seed)},
            "textEdits": [{
                "from": 0, "to": 0,
                "insert": [{"text": "Edited ", "attrs": {}, "inherit": {}}],
                "donor": {"kind": "at", "at": 0}
            }],
            "runEdits": [], "paraDeltas": [], "paraInherit": {},
            "resultSha256": result_sha256(&result, &Attrs::new())
        });
        let part: S13SplicedPart = serde_json::from_value(json!({
            "part": "word/document.xml",
            "sha256": format!("{:x}", Sha256::digest(source.as_bytes())),
            "paragraphs": [0], "changed": [0], "paragraphPatches": [patch]
        }))
        .unwrap();
        let patches = BTreeMap::from([(0, patched)]);
        assert!(
            splice_story_part(
                &source,
                &serialized,
                &recorded,
                &part,
                &BTreeMap::new(),
                &patches,
                &mut Vec::new(),
                no_comments(),
            )
            .is_none()
        );
        let correct_source = body(host);
        assert_eq!(
            splice_story_part(
                &correct_source,
                &serialized,
                &recorded,
                &part,
                &BTreeMap::new(),
                &patches,
                &mut Vec::new(),
                no_comments(),
            ),
            Some(correct_source.replace(host, &projected))
        );
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
            "document": {"content": [{
                "type": "paragraph", "sourceOrdinal": 0, "paraId": "00000001",
                "content": [{"type": "run", "content": [{"type": "text", "text": "Edited Host"}]}]
            }]},
            "options": {"updateModifiedDate": false},
            "paragraphIds": {"splicedParts": [part]}
        }))
        .unwrap();
        let saved = write_docx_s13(request, &package(&source)).unwrap();
        let xml = String::from_utf8(document_part(&saved)).unwrap();
        assert!(xml.starts_with(source.split_once("<w:body>").unwrap().0));
        assert!(xml.contains(">Edited Host</w:t>"));
        assert!(!xml.contains(" w14:paraId="));
        assert_eq!(
            paragraph_occurrences(&xml).unwrap()[0].para_id.as_deref(),
            Some("00000001")
        );
    }

    #[test]
    fn precise_fallback_ids_ignore_an_inherited_default_word_namespace() {
        use crate::paragraph_patch::{Attrs, UnitV1, result_sha256, unit_sha256};
        use quick_xml::NsReader;
        use quick_xml::events::Event;
        use quick_xml::name::{Namespace, ResolveResult};

        let host = "<w:p><w:r><w:t>Host</w:t></w:r></w:p>";
        let source = body(host).replace(W14_NAMESPACE, "urn:other").replace(
            "<w:document ",
            &format!("<w:document xmlns=\"{W14_NAMESPACE}\" "),
        );
        let patched = host.replace("Host", "Edited Host");
        let projected = patched.replace("<w:p>", "<w:p w14:paraId=\"00000001\">");
        let recorded = RecordedParagraphs {
            written: HashMap::from([(0, projected.clone())]),
            order: vec![Some(0)],
            ..RecordedParagraphs::default()
        };
        let seed = vec![UnitV1::Text {
            text: "Host".to_owned(),
            attrs: Attrs::new(),
        }];
        let result = vec![UnitV1::Text {
            text: "Edited Host".to_owned(),
            attrs: Attrs::new(),
        }];
        let part: S13SplicedPart = serde_json::from_value(json!({
            "part": "word/document.xml",
            "sha256": format!("{:x}", Sha256::digest(source.as_bytes())),
            "paragraphs": [0], "changed": [0], "paragraphPatches": [{
                "ordinal": 0, "sessionKey": "p0",
                "seed": {"units": seed, "properties": {}, "unitSha256": unit_sha256(&seed)},
                "textEdits": [{
                    "from": 0, "to": 0,
                    "insert": [{"text": "Edited ", "attrs": {}, "inherit": {}}],
                    "donor": {"kind": "at", "at": 0}
                }],
                "runEdits": [], "paraDeltas": [], "paraInherit": {},
                "resultSha256": result_sha256(&result, &Attrs::new())
            }]
        }))
        .unwrap();
        let patches = BTreeMap::from([(0, patched)]);
        let serialized = body(&projected);
        assert!(
            splice_story_part(
                &source,
                &serialized,
                &recorded,
                &part,
                &BTreeMap::new(),
                &patches,
                &mut Vec::new(),
                no_comments(),
            )
            .is_none()
        );
        assert!(
            splice_source_direct(
                &source,
                &serialized,
                &recorded,
                &part,
                &BTreeMap::new(),
                &patches,
                &mut Vec::new(),
            )
            .is_none()
        );
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
            "document": {"content": [{
                "type": "paragraph", "sourceOrdinal": 0, "paraId": "00000001",
                "content": [{"type": "run", "content": [{"type": "text", "text": "Edited Host"}]}]
            }]},
            "options": {"updateModifiedDate": false},
            "paragraphIds": {"splicedParts": [part]}
        }))
        .unwrap();
        let saved = write_docx_s13(request, &package(&source)).unwrap();
        let saved = String::from_utf8(document_part(&saved)).unwrap();
        assert!(saved.starts_with(source.split_once("<w:body>").unwrap().0));
        assert!(saved.contains(">Edited Host</w:t>"));
        assert!(!saved.contains("xmlns:="));
        assert!(!saved.contains(" :paraId="));
        let mut reader = NsReader::from_str(&saved);
        let mut ids = 0;
        loop {
            match reader.read_event().unwrap() {
                Event::Start(element) if element.name().as_ref() == b"w:p" => {
                    for attribute in element.attributes() {
                        let attribute = attribute.unwrap();
                        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
                        if local.as_ref() == b"paraId" {
                            assert_eq!(
                                namespace,
                                ResolveResult::Bound(Namespace(W14_NAMESPACE.as_bytes()))
                            );
                            assert_eq!(attribute.value.as_ref(), b"00000001");
                            ids += 1;
                        }
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
        assert_eq!(ids, 1);
        assert_eq!(
            paragraph_occurrences(&saved).unwrap()[0].para_id.as_deref(),
            Some("00000001")
        );
    }

    #[test]
    fn precise_fallback_ids_do_not_rebind_copied_source_content() {
        use quick_xml::NsReader;
        use quick_xml::events::Event;
        use quick_xml::name::{Namespace, ResolveResult};

        let host =
            "<w:p><w:r><w:rPr><w14:token w14:val=\"retained\"/></w:rPr><w:t>Host</w:t></w:r></w:p>";
        let source = body(host)
            .replace(W14_NAMESPACE, "urn:other")
            .replace("<w:document ", "<w:document xmlns:w14p0=\"urn:occupied\" ");
        let patched = host.replace("Host", "Edited Host");
        let projected = "<w:p w14:paraId=\"00000001\"><w:r><w:t>Edited Host</w:t></w:r></w:p>";
        let recorded = RecordedParagraphs {
            written: HashMap::from([(0, projected.to_owned())]),
            order: vec![Some(0)],
            ..RecordedParagraphs::default()
        };
        let part: S13SplicedPart = serde_json::from_value(json!({
            "part": "word/document.xml", "sha256": "",
            "paragraphs": [0], "changed": [0]
        }))
        .unwrap();
        let saved = replace_story_part(
            &source,
            &body(projected),
            &recorded,
            &part,
            &BTreeMap::from([(0, "00000001".to_owned())]),
            &BTreeMap::from([(0, patched)]),
            &mut Vec::new(),
            no_comments(),
        )
        .unwrap();
        assert!(saved.contains("<w14:token w14:val=\"retained\"/>"));
        let mut reader = NsReader::from_str(&saved);
        let mut ids = 0;
        let mut tokens = 0;
        loop {
            match reader.read_event().unwrap() {
                Event::Start(element) if element.name().as_ref() == b"w:p" => {
                    for attribute in element.attributes() {
                        let attribute = attribute.unwrap();
                        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
                        if local.as_ref() == b"paraId" {
                            assert_eq!(
                                namespace,
                                ResolveResult::Bound(Namespace(W14_NAMESPACE.as_bytes()))
                            );
                            ids += 1;
                        }
                    }
                }
                Event::Empty(element) if element.name().as_ref() == b"w14:token" => {
                    let (namespace, _) = reader.resolver().resolve_element(element.name());
                    assert_eq!(namespace, ResolveResult::Bound(Namespace(b"urn:other")));
                    tokens += 1;
                }
                Event::Eof => break,
                _ => {}
            }
        }
        assert_eq!(ids, 1);
        assert_eq!(tokens, 1);
    }

    #[test]
    fn direct_insertion_keeps_a_body_bookmark_end_beside_an_empty_anchor() {
        let first =
            "<w:p><w:bookmarkStart w:id=\"0\" w:name=\"Range\"/><w:r><w:t>Title</w:t></w:r></w:p>";
        let empty = "<w:p w:rsidR=\"00112233\"><w:pPr><w:rPr><w:lang w:val=\"en-US\"/></w:rPr></w:pPr></w:p>";
        let end = "<w:bookmarkEnd w:id=\"0\"/>";
        let source = body(&format!("{first}{empty}{end}{RETAINED}"));
        let serialized = body(&format!("{first}{empty}{INSERTED}{RETAINED}"));
        assert_eq!(
            direct_insert(
                &source,
                &serialized,
                &[(0, first), (1, empty), (2, RETAINED)],
                S13SpliceAnchor::After(1)
            ),
            Some(body(&format!("{first}{empty}{INSERTED}{end}{RETAINED}")))
        );
    }

    #[test]
    fn direct_insertion_keeps_an_untouched_sdt_and_its_spanning_field() {
        let first = "<w:p><w:r><w:rPr><w:lang w:val=\"en-CA\"/></w:rPr><w:t>Anchor</w:t><w:br w:type=\"page\"/></w:r></w:p>";
        let entry = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>TOC</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:hyperlink w:anchor=\"_Toc1\"><w:r><w:rPr><w:webHidden/></w:rPr><w:t>Entry</w:t></w:r></w:hyperlink></w:p>";
        let closing = "<w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let sdt = format!(
            "<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Table of Contents\"/></w:docPartObj></w:sdtPr><w:sdtContent>{entry}{RETAINED}{closing}</w:sdtContent></w:sdt>"
        );
        let source = body(&format!("{first}{sdt}"));
        let serialized = body(&format!("{first}{INSERTED}{sdt}"));
        assert_eq!(
            direct_insert(
                &source,
                &serialized,
                &[(0, first), (1, entry), (2, RETAINED), (4, closing)],
                S13SpliceAnchor::After(0)
            ),
            Some(body(&format!("{first}{INSERTED}{sdt}")))
        );
    }

    #[test]
    fn direct_insertion_keeps_orphan_table_markers_and_unbacked_continuations() {
        let source = merged_table_body().replace(
            "</w:tr><w:tr>",
            "<w:bookmarkEnd w:id=\"7\"/></w:tr><w:bookmarkEnd w:id=\"8\"/><w:tr>",
        );
        let serialized = source
            .replace("<w:bookmarkEnd w:id=\"7\"/>", "")
            .replace("<w:bookmarkEnd w:id=\"8\"/>", "")
            .replace("<w:p w14:paraId=\"0000000D\"/>", "<w:p/>");
        let occurrences = paragraph_occurrences(&source).unwrap();
        let written: Vec<_> = occurrences
            .iter()
            .filter(|paragraph| paragraph.ordinal != 3)
            .map(|paragraph| {
                (
                    paragraph.ordinal,
                    &source[paragraph_span(&source, paragraph).unwrap()],
                )
            })
            .collect();
        let at = paragraph_span(&source, &occurrences[0]).unwrap().end;
        let mut expected = source.clone();
        expected.insert_str(at, INSERTED);
        let mut serialized = serialized;
        serialized.insert_str(at, INSERTED);
        assert_eq!(
            direct_insert(&source, &serialized, &written, S13SpliceAnchor::After(0)),
            Some(expected)
        );
    }

    #[test]
    fn direct_insertion_lifts_a_cell_anchor_to_its_unchanged_offset_table_edge() {
        let cell = "<w:p w:rsidR=\"00112233\"><w:r><w:rPr><w:color w:val=\"auto\"/><w:lang w:val=\"en-US\"/></w:rPr><w:t>Cell</w:t></w:r></w:p>";
        let table = format!(
            "<w:tbl><w:tblPr><w:tblStyle w:val=\"Tabellenraster\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"10\"/><w:gridCol w:w=\"10\"/><w:gridCol w:w=\"10\"/></w:tblGrid><w:tr><w:trPr><w:gridAfter w:val=\"1\"/><w:wAfter w:w=\"10\" w:type=\"dxa\"/></w:trPr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/></w:tcPr>{cell}</w:tc></w:tr></w:tbl>"
        );
        let source = body(&format!("{RETAINED}{table}"));
        let serialized = body(&format!("{RETAINED}{table}{INSERTED}"));
        assert_eq!(
            direct_insert(
                &source,
                &serialized,
                &[(0, RETAINED), (2, cell)],
                S13SpliceAnchor::After(2)
            ),
            Some(serialized)
        );
    }

    #[test]
    fn precise_insertion_after_a_table_uses_the_block_edge_for_each_added_paragraph() {
        let cell = "<w:p><w:r><w:t>Cell</w:t></w:r></w:p>";
        let table = format!("<w:tbl><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>");
        let source = body(&format!("{RETAINED}{table}"));
        let promoted = "<w:p w14:paraId=\"00000001\"></w:p>";
        let serialized = body(&format!("{RETAINED}{table}{promoted}{INSERTED}"));
        let recorded = RecordedParagraphs {
            written: HashMap::from([(0, RETAINED.to_owned()), (2, cell.to_owned())]),
            inserted: vec![promoted.to_owned(), INSERTED.to_owned()],
            order: vec![Some(0), Some(2), None, None],
            ..RecordedParagraphs::default()
        };
        let part = S13SplicedPart {
            breaks: None,
            format_only: Vec::new(),
            part: "word/document.xml".to_owned(),
            sha256: String::new(),
            paragraphs: vec![0, 2],
            changed: Vec::new(),
            inserted: vec![S13SpliceAnchor::After(2); 2],
            removed: Vec::new(),
            paragraph_patches: Vec::new(),
            legacy_paragraphs: Vec::new(),
            replaced: Vec::new(),
            table_patches: Vec::new(),
            stayed: Vec::new(),
        };
        assert_eq!(
            splice_story_part(
                &source,
                &serialized,
                &recorded,
                &part,
                &BTreeMap::new(),
                &BTreeMap::new(),
                &mut Vec::new(),
                no_comments(),
            ),
            Some(serialized)
        );
    }

    #[test]
    fn replacing_a_paragraph_places_a_new_one_behind_the_block_it_follows() {
        let paragraph = |text: &str| format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>");
        let (inner, added) = (paragraph("Inner"), paragraph("Added"));
        let control =
            |inner: &str| format!("<w:sdt><w:sdtPr/><w:sdtContent>{inner}</w:sdtContent></w:sdt>");
        let table = format!("<w:tbl><w:tr><w:tc>{inner}</w:tc></w:tr></w:tbl>");
        for (block, saved) in [
            (table.clone(), format!("{table}{added}")),
            (control(&inner), format!("{}{added}", control(&inner))),
            (control(&table), format!("{}{added}", control(&table))),
            (control(&inner), control(&format!("{inner}{added}"))),
        ] {
            let changed = paragraph("Changed");
            let serialized = body(&format!("{changed}{saved}"));
            let recorded = RecordedParagraphs {
                written: HashMap::from([(0, changed), (1, inner.clone())]),
                inserted: vec![added.clone()],
                order: vec![Some(0), Some(1), None],
                ..RecordedParagraphs::default()
            };
            let part: S13SplicedPart = serde_json::from_value(json!({
                "part": "word/document.xml", "sha256": "",
                "paragraphs": [0, 1], "changed": [0], "inserted": [{"after": 1}]
            }))
            .unwrap();
            assert_eq!(
                replace_story_part(
                    &body(&format!("{}{block}", paragraph("Source"))),
                    &serialized,
                    &recorded,
                    &part,
                    &BTreeMap::new(),
                    &BTreeMap::new(),
                    &mut Vec::new(),
                    no_comments(),
                ),
                Some(serialized)
            );
        }
    }

    #[test]
    fn replacing_a_paragraph_keeps_the_part_where_the_place_of_a_new_one_is_unknown() {
        let paragraph = |text: &str| format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>");
        let (inner, added) = (paragraph("Inner"), paragraph("Added"));
        let table = |cell: &str| format!("<w:tbl><w:tr>{cell}</w:tr></w:tbl>");
        let cell = |blocks: &str| format!("<w:tc>{blocks}</w:tc>");
        let control =
            |cell: &str| format!("<w:sdt><w:sdtPr/><w:sdtContent>{cell}</w:sdtContent></w:sdt>");
        let both = format!("{inner}{added}");
        for (source, written, saved) in [
            (
                inner.clone(),
                format!("{}{both}", paragraph("Unrecorded")),
                both.clone(),
            ),
            (
                table(&control(&cell(&inner))),
                format!("{}{added}", table(&cell(&inner))),
                table(&control(&cell(&both))),
            ),
        ] {
            let changed = paragraph("Changed");
            let recorded = RecordedParagraphs {
                written: HashMap::from([(0, changed.clone()), (1, inner.clone())]),
                inserted: vec![added.clone()],
                order: vec![Some(0), Some(1), None],
                ..RecordedParagraphs::default()
            };
            let part: S13SplicedPart = serde_json::from_value(json!({
                "part": "word/document.xml", "sha256": "",
                "paragraphs": [0, 1], "changed": [0], "inserted": [{"after": 1}]
            }))
            .unwrap();
            assert_eq!(
                replace_story_part(
                    &body(&format!("{}{source}", paragraph("Source"))),
                    &body(&format!("{changed}{written}")),
                    &recorded,
                    &part,
                    &BTreeMap::new(),
                    &BTreeMap::new(),
                    &mut Vec::new(),
                    no_comments(),
                ),
                Some(body(&format!("{changed}{saved}")))
            );
        }
    }

    #[test]
    fn replacing_a_paragraph_keeps_the_order_of_new_ones_at_the_same_anchor() {
        let paragraph = |text: &str| format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>");
        let (inner, one, two) = (paragraph("Inner"), paragraph("One"), paragraph("Two"));
        let table = |cell: &str| format!("<w:tbl><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>");
        let control =
            |inner: &str| format!("<w:sdt><w:sdtPr/><w:sdtContent>{inner}</w:sdtContent></w:sdt>");
        let held = control(&inner);
        for (side, order, written, saved) in [
            (
                "after",
                vec![Some(0), Some(1), None, None],
                control(&format!("{}{two}", table(&format!("{held}{one}")))),
                format!("{inner}{one}{two}"),
            ),
            (
                "before",
                vec![Some(0), None, None, Some(1)],
                control(&format!("{one}{}", table(&format!("{two}{held}")))),
                format!("{one}{two}{inner}"),
            ),
        ] {
            let changed = paragraph("Changed");
            let recorded = RecordedParagraphs {
                written: HashMap::from([(0, changed.clone()), (1, inner.clone())]),
                inserted: vec![one.clone(), two.clone()],
                order,
                ..RecordedParagraphs::default()
            };
            let part: S13SplicedPart = serde_json::from_value(json!({
                "part": "word/document.xml", "sha256": "",
                "paragraphs": [0, 1], "changed": [0], "inserted": [{side: 1}, {side: 1}]
            }))
            .unwrap();
            assert_eq!(
                replace_story_part(
                    &body(&format!(
                        "{}{}",
                        paragraph("Source"),
                        control(&table(&held))
                    )),
                    &body(&format!("{changed}{written}")),
                    &recorded,
                    &part,
                    &BTreeMap::new(),
                    &BTreeMap::new(),
                    &mut Vec::new(),
                    no_comments(),
                ),
                Some(body(&format!(
                    "{changed}{}",
                    control(&table(&control(&saved)))
                )))
            );
        }
    }

    #[test]
    fn cell_insertions_follow_the_serialized_cell_or_table_edge() {
        let cell = "<w:p><w:r><w:t>Cell</w:t></w:r></w:p>";
        let table = format!(
            "<w:tbl><w:tr><w:tc><w:tcPr><w:tcW w:w=\"10\" w:type=\"dxa\"/></w:tcPr>{cell}</w:tc></w:tr></w:tbl>"
        );
        let source = body(&format!("{table}{RETAINED}"));
        for anchor in [S13SpliceAnchor::Before(0), S13SpliceAnchor::After(0)] {
            let after = matches!(anchor, S13SpliceAnchor::After(_));
            let recorded = RecordedParagraphs {
                written: HashMap::from([(0, cell.to_owned()), (1, RETAINED.to_owned())]),
                inserted: vec![INSERTED.to_owned()],
                order: if after {
                    vec![Some(0), None, Some(1)]
                } else {
                    vec![None, Some(0), Some(1)]
                },
                ..RecordedParagraphs::default()
            };
            let part = S13SplicedPart {
                breaks: None,
                format_only: Vec::new(),
                part: "word/document.xml".to_owned(),
                sha256: String::new(),
                paragraphs: vec![0, 1],
                changed: Vec::new(),
                inserted: vec![anchor],
                removed: Vec::new(),
                paragraph_patches: Vec::new(),
                legacy_paragraphs: Vec::new(),
                replaced: Vec::new(),
                table_patches: Vec::new(),
                stayed: Vec::new(),
            };
            for edge in [cell, table.as_str()] {
                let added = if after {
                    format!("{edge}{INSERTED}")
                } else {
                    format!("{INSERTED}{edge}")
                };
                let serialized = source.replace(edge, &added);
                assert_eq!(
                    splice_story_part(
                        &source,
                        &serialized,
                        &recorded,
                        &part,
                        &BTreeMap::new(),
                        &BTreeMap::new(),
                        &mut Vec::new(),
                        no_comments(),
                    ),
                    Some(serialized.clone())
                );
                assert_eq!(
                    direct_insert(&source, &serialized, &[(0, cell), (1, RETAINED)], anchor),
                    Some(serialized)
                );
            }
            let flat = if after {
                body(&format!("{cell}{INSERTED}{RETAINED}"))
            } else {
                body(&format!("{INSERTED}{cell}{RETAINED}"))
            };
            assert!(direct_insert(&source, &flat, &[(0, cell), (1, RETAINED)], anchor).is_none());
        }
    }

    #[test]
    fn direct_splice_declines_writer_added_comment_and_note_markers() {
        let paragraph = "<w:p><w:r><w:t>Plain</w:t></w:r></w:p>";
        let source = body(&format!("{paragraph}{RETAINED}"));
        for marker in [
            "<w:commentRangeStart w:id=\"2\"/><w:commentRangeEnd w:id=\"2\"/><w:r><w:commentReference w:id=\"2\"/></w:r>",
            "<w:r><w:footnoteRef/></w:r>",
            "<w:r><w:endnoteRef/></w:r>",
            "<w:r><w:footnoteReference w:id=\"2\"/></w:r>",
            "<w:r><w:endnoteReference w:id=\"2\"/></w:r>",
        ] {
            let written = paragraph.replace("</w:p>", &format!("{marker}</w:p>"));
            let serialized = body(&format!("{written}{INSERTED}{RETAINED}"));
            assert!(
                direct_insert(
                    &source,
                    &serialized,
                    &[(0, &written), (1, RETAINED)],
                    S13SpliceAnchor::After(0),
                )
                .is_none(),
                "{marker}"
            );
        }
    }

    #[test]
    fn direct_splice_declines_writer_note_numbering_missing_from_a_precise_patch() {
        let source = body("<w:p><w:r><w:t>Old</w:t></w:r></w:p>");
        let patched = "<w:p><w:r><w:t>New</w:t></w:r></w:p>";
        for kind in ["footnote", "endnote"] {
            let written = format!("<w:p><w:r><w:{kind}Ref/><w:t>New</w:t></w:r></w:p>");
            let serialized = body(&written);
            let recorded = RecordedParagraphs {
                written: HashMap::from([(0, written)]),
                order: vec![Some(0)],
                ..RecordedParagraphs::default()
            };
            let part = S13SplicedPart {
                breaks: None,
                format_only: Vec::new(),
                part: format!("word/{kind}s.xml"),
                sha256: String::new(),
                paragraphs: vec![0],
                changed: vec![0],
                inserted: Vec::new(),
                removed: Vec::new(),
                paragraph_patches: Vec::new(),
                legacy_paragraphs: Vec::new(),
                replaced: Vec::new(),
                table_patches: Vec::new(),
                stayed: Vec::new(),
            };
            assert!(
                splice_source_direct(
                    &source,
                    &serialized,
                    &recorded,
                    &part,
                    &BTreeMap::new(),
                    &BTreeMap::from([(0, patched.to_owned())]),
                    &mut Vec::new(),
                )
                .is_none()
            );
        }
    }

    #[test]
    fn a_direct_splice_keeps_a_formatting_change_whose_patch_would_drop_structure() {
        let kept =
            "<w:p><w:hyperlink w:anchor=\"target\"><w:r><w:t>Old</w:t></w:r></w:hyperlink></w:p>";
        let source = body(kept);
        let written = "<w:p><w:r><w:t>Old</w:t></w:r></w:p>".to_owned();
        let serialized = body(&written);
        let recorded = RecordedParagraphs {
            written: HashMap::from([(0, written.clone())]),
            order: vec![Some(0)],
            ..RecordedParagraphs::default()
        };
        let part = S13SplicedPart {
            breaks: None,
            format_only: vec![0],
            part: "word/document.xml".to_owned(),
            sha256: String::new(),
            paragraphs: vec![0],
            changed: vec![0],
            inserted: Vec::new(),
            removed: Vec::new(),
            paragraph_patches: Vec::new(),
            legacy_paragraphs: Vec::new(),
            replaced: Vec::new(),
            table_patches: Vec::new(),
            stayed: Vec::new(),
        };
        let mut reasons = Vec::new();
        let saved = splice_source_direct(
            &source,
            &serialized,
            &recorded,
            &part,
            &BTreeMap::new(),
            &BTreeMap::from([(0, written)]),
            &mut reasons,
        )
        .expect("the source is kept");
        assert_eq!(saved, source);
        assert_eq!(reasons, [kept_reason(0, &["w:hyperlink"])]);
    }

    #[test]
    fn a_direct_splice_writes_a_formatting_change_beside_a_tracked_note_reference() {
        let styled = "<w:del w:id=\"1\"><w:r><w:rPr><w:rStyle w:val=\"FootnoteReference\"/></w:rPr><w:footnoteReference w:id=\"1\"/></w:r></w:del>";
        let reference = "<w:del w:id=\"1\"><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:del>";
        let head = "<w:r><w:t>Head</w:t></w:r>";
        let bold = "<w:r><w:rPr><w:b/></w:rPr><w:t>Head</w:t></w:r>";
        let source = body(&format!("<w:p>{head}{styled}</w:p>"));
        let expected = body(&format!("<w:p>{bold}{styled}</w:p>"));
        let written = format!("<w:p>{bold}{reference}</w:p>");
        let serialized = body(&written);
        let recorded = RecordedParagraphs {
            written: HashMap::from([(0, written.clone())]),
            order: vec![Some(0)],
            ..RecordedParagraphs::default()
        };
        let part = S13SplicedPart {
            breaks: None,
            format_only: vec![0],
            part: "word/document.xml".to_owned(),
            sha256: String::new(),
            paragraphs: vec![0],
            changed: vec![0],
            inserted: Vec::new(),
            removed: Vec::new(),
            paragraph_patches: Vec::new(),
            legacy_paragraphs: Vec::new(),
            replaced: Vec::new(),
            table_patches: Vec::new(),
            stayed: Vec::new(),
        };
        let mut reasons = Vec::new();
        let saved = splice_source_direct(
            &source,
            &serialized,
            &recorded,
            &part,
            &BTreeMap::new(),
            &BTreeMap::from([(0, written)]),
            &mut reasons,
        )
        .expect("the edit is written");
        assert_eq!(saved, expected);
        assert!(reasons.is_empty(), "{reasons:?}");
    }

    #[test]
    fn a_formatting_edit_keeps_the_source_beside_a_revision_of_note_references_alone() {
        let reference = "<w:r><w:footnoteReference w:id=\"1\"/></w:r>";
        let text = "<w:r><w:delText>Old</w:delText></w:r>";
        let tab = "<w:r><w:tab/></w:r>";
        let deleted = |id: u32, content: &str| format!("<w:del w:id=\"{id}\">{content}</w:del>");
        let linked = deleted(1, reference);
        let linked = format!("<w:hyperlink w:anchor=\"a\">{linked}</w:hyperlink>");
        let compound = deleted(1, &format!("{text}{reference}{text}")) + &deleted(2, reference);
        let cases = [
            (deleted(1, reference), true),
            (deleted(1, &format!("{reference}{reference}")), true),
            (deleted(1, &format!("{text}{reference}")), false),
            (deleted(1, &format!("{reference}{text}")), false),
            (deleted(1, &format!("{tab}{reference}")), false),
            (linked, true),
            (compound, true),
        ];
        for (content, kept) in cases {
            let xml = format!("<w:p>{content}</w:p>");
            let dropped = dropped_by_format_edit(&xml, &xml);
            assert_eq!(dropped == ["w:del"], kept, "{xml}");
        }
    }

    const HEAD: &str = "<w:r><w:t>Head</w:t></w:r>";
    const BOLD_HEAD: &str = "<w:r><w:rPr><w:b/></w:rPr><w:t>Head</w:t></w:r>";

    fn bare_reference(note: &str) -> String {
        format!("<w:r><w:{note}Reference w:id=\"1\"/></w:r>")
    }

    fn styled_reference(note: &str) -> String {
        format!(
            "<w:r><w:rPr><w:rStyle w:val=\"NoteReference\"/></w:rPr><w:{note}Reference w:id=\"1\"/></w:r>"
        )
    }

    fn revision(tag: &str, id: u32, content: &str) -> String {
        format!("<w:{tag} w:id=\"{id}\" w:author=\"A\">{content}</w:{tag}>")
    }

    fn assert_restores(tag: &str, note: &str) {
        let wrapper = revision(tag, 1, &styled_reference(note));
        let source = format!("<w:p>{HEAD}{wrapper}</w:p>");
        let rewritten = revision(tag, 1, &bare_reference(note));
        let written = format!("<w:p>{BOLD_HEAD}{rewritten}</w:p>");
        let restored = format_edit(&source, &written).expect("the edit is written");
        assert!(matches!(restored, Cow::Owned(_)));
        assert_eq!(
            restored.into_owned(),
            format!("<w:p>{BOLD_HEAD}{wrapper}</w:p>")
        );
    }

    fn assert_kept(source: &str, written: &str) {
        let source = format!("<w:p>{HEAD}{source}</w:p>");
        let written = format!("<w:p>{BOLD_HEAD}{written}</w:p>");
        let dropped = format_edit(&source, &written).expect_err("the source is kept");
        assert_eq!(dropped, dropped_by_format_edit(&source, &written));
        assert!(dropped.contains(&"w:del"), "{dropped:?}");
    }

    #[test]
    fn format_edit_writes_a_deleted_footnote_reference_with_its_source_bytes() {
        assert_restores("del", "footnote");
    }

    #[test]
    fn format_edit_writes_an_inserted_footnote_reference_with_its_source_bytes() {
        assert_restores("ins", "footnote");
    }

    #[test]
    fn format_edit_writes_a_tracked_endnote_reference_with_its_source_bytes() {
        assert_restores("del", "endnote");
        assert_restores("ins", "endnote");
    }

    #[test]
    fn format_edit_writes_only_the_revision_of_a_reference_alone_with_its_source_bytes() {
        let text = "<w:r><w:delText>left</w:delText></w:r>";
        let around = |reference: String| revision("del", 1, &format!("{text}{reference}{text}"));
        let alone = revision("del", 2, &styled_reference("footnote"));
        let source_around = around(styled_reference("footnote"));
        let source = format!("<w:p>{HEAD}{source_around}{alone}</w:p>");
        let written_around = around(bare_reference("footnote"));
        let written_alone = revision("del", 2, &bare_reference("footnote"));
        let written = format!("<w:p>{BOLD_HEAD}{written_around}{written_alone}</w:p>");
        let restored = format_edit(&source, &written).expect("the edit is written");
        assert_eq!(
            restored.into_owned(),
            format!("<w:p>{BOLD_HEAD}{written_around}{alone}</w:p>")
        );
    }

    #[test]
    fn format_edit_keeps_the_source_for_a_revision_of_a_reference_alone_inside_a_hyperlink() {
        let link = |xml: String| format!("<w:hyperlink w:anchor=\"a\">{xml}</w:hyperlink>");
        assert_kept(
            &link(revision("del", 1, &styled_reference("footnote"))),
            &link(revision("del", 1, &bare_reference("footnote"))),
        );
    }

    #[test]
    fn format_edit_keeps_the_source_for_two_revisions_of_a_reference_alone_with_one_id() {
        let twice = |reference: String| {
            let wrapper = revision("del", 1, &reference);
            format!("{wrapper}{HEAD}{wrapper}")
        };
        assert_kept(
            &twice(styled_reference("footnote")),
            &twice(bare_reference("footnote")),
        );
    }

    #[test]
    fn format_edit_keeps_the_source_when_the_rewrite_has_no_counterpart() {
        assert_kept(
            &revision("del", 1, &styled_reference("footnote")),
            &bare_reference("footnote"),
        );
    }

    #[test]
    fn format_edit_keeps_the_source_when_the_rewrite_has_two_counterparts() {
        let rewritten = revision("del", 1, &bare_reference("footnote"));
        assert_kept(
            &revision("del", 1, &styled_reference("footnote")),
            &format!("{rewritten}{rewritten}"),
        );
    }

    #[test]
    fn format_edit_keeps_the_source_when_the_rewritten_reference_gains_bold() {
        let bold = "<w:r><w:rPr><w:b/></w:rPr><w:footnoteReference w:id=\"1\"/></w:r>";
        assert_kept(
            &revision("del", 1, &styled_reference("footnote")),
            &revision("del", 1, bold),
        );
    }

    #[test]
    fn format_edit_writes_the_bold_of_a_reference_that_keeps_its_style() {
        let bold = "<w:r><w:rPr><w:rStyle w:val=\"NoteReference\"/><w:b/></w:rPr><w:footnoteReference w:id=\"1\"/></w:r>";
        let styled = styled_reference("footnote");
        let source = format!("<w:p>{HEAD}{}{styled}</w:p>", revision("del", 1, &styled));
        let written = format!("<w:p>{BOLD_HEAD}{}{bold}</w:p>", revision("del", 1, bold));
        let result = format_edit(&source, &written).expect("the edit is written");
        assert_eq!(result.into_owned(), written);
    }

    #[test]
    fn format_edit_keeps_the_source_when_the_rewritten_reference_loses_bold() {
        let bold = "<w:r><w:rPr><w:rStyle w:val=\"NoteReference\"/><w:b/></w:rPr><w:footnoteReference w:id=\"1\"/></w:r>";
        assert_kept(
            &revision("del", 1, bold),
            &revision("del", 1, &bare_reference("footnote")),
        );
    }

    #[test]
    fn format_edit_keeps_the_source_when_the_rewritten_revision_gains_a_run() {
        let text = "<w:r><w:delText>x</w:delText></w:r>";
        assert_kept(
            &revision("del", 1, &styled_reference("footnote")),
            &revision("del", 1, &format!("{}{text}", bare_reference("footnote"))),
        );
    }

    #[test]
    fn format_edit_keeps_the_source_when_a_page_reference_passes_the_field_opened_before_it() {
        let open = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>";
        let link = |field: &str| {
            format!(
                "<w:ins w:id=\"1\" w:author=\"A\"><w:hyperlink w:anchor=\"a\">{field}</w:hyperlink></w:ins>"
            )
        };
        for line in [link("<w:fldSimple w:instr=\"PAGEREF a\"/>"), link(open)] {
            let source = format!("<w:p>{open}{line}</w:p>");
            let written = format!("<w:p>{line}{open}</w:p>");
            assert_eq!(format_edit(&source, &written).unwrap_err(), ["w:fldChar"]);
            assert!(dropped_structure(&source, &written).is_empty());
            for (head, tail) in [(open, ""), ("", open)] {
                let source = format!("<w:p>{head}{HEAD}{line}{tail}</w:p>");
                let written = format!("<w:p>{head}{BOLD_HEAD}{line}{tail}</w:p>");
                assert_eq!(format_edit(&source, &written).unwrap(), written);
            }
        }
    }

    #[test]
    fn format_edit_without_a_revision_of_a_reference_alone_checks_dropped_structure() {
        let source = format!("<w:p>{HEAD}{}</w:p>", styled_reference("footnote"));
        let written = format!("<w:p>{BOLD_HEAD}{}</w:p>", bare_reference("footnote"));
        let result = format_edit(&source, &written);
        assert!(matches!(result, Ok(Cow::Borrowed(_))), "{result:?}");
        assert_eq!(result.unwrap(), written);
        let linked = format!("<w:p><w:hyperlink w:anchor=\"a\">{HEAD}</w:hyperlink></w:p>");
        let unlinked = format!("<w:p>{BOLD_HEAD}</w:p>");
        let dropped = format_edit(&linked, &unlinked).unwrap_err();
        assert_eq!(dropped, ["w:hyperlink"]);
    }

    fn text_run(value: &str) -> String {
        format!("<w:r><w:t>{value}</w:t></w:r>")
    }

    fn beside_a_reference_alone(tag: &str, content: &str, reference: &str) -> String {
        revision(tag, 1, content) + &revision("del", 2, reference)
    }

    #[test]
    fn base_revision_counts_count_each_stretch_a_note_reference_does_not_interrupt() {
        let text = text_run("old");
        let reference = bare_reference("footnote");
        let empty = "<w:r><w:rPr><w:b/></w:rPr></w:r>";
        let rows = [
            (reference.clone(), 0),
            (format!("{text}{reference}{text}"), 2),
            (format!("{text}{reference}"), 1),
            (format!("{reference}{text}"), 1),
            (format!("{text}{reference}{text}{reference}{text}"), 3),
            (format!("{reference}{reference}"), 0),
            (format!("{text}{text}"), 1),
            (format!("{text}{empty}{text}{reference}"), 1),
            (format!("{empty}{reference}{empty}"), 0),
        ];
        for (content, count) in rows {
            for (tag, counts) in [("ins", [count, 0]), ("del", [0, count])] {
                let xml = format!("<w:p>{HEAD}{}</w:p>", revision(tag, 1, &content));
                assert_eq!(base_revision_counts(&xml), Some(counts), "{xml}");
            }
        }
    }

    #[test]
    fn base_revision_counts_count_insertions_and_deletions_apart() {
        let text = text_run("old");
        let reference = bare_reference("footnote");
        let inserted = revision("ins", 1, &format!("{text}{reference}{text}"));
        let deleted = revision("del", 2, &reference);
        let xml = format!("<w:p>{HEAD}{inserted}{deleted}</w:p>");
        assert_eq!(base_revision_counts(&xml), Some([2, 0]));
    }

    #[test]
    fn base_revision_counts_need_note_reference_revisions_to_be_paragraph_children_of_runs() {
        let reference = bare_reference("footnote");
        let deleted = revision("del", 1, &reference);
        let linked = format!("<w:p><w:hyperlink>{deleted}</w:hyperlink></w:p>");
        assert_eq!(base_revision_counts(&linked), None);
        let link = format!("<w:hyperlink>{}</w:hyperlink>", text_run("x"));
        let bookmark = "<w:bookmarkStart w:id=\"0\" w:name=\"b\"/>";
        for other in [link.as_str(), bookmark] {
            let deleted = revision("del", 1, &format!("{other}{reference}"));
            assert_eq!(base_revision_counts(&format!("<w:p>{deleted}</w:p>")), None);
        }
    }

    #[test]
    fn format_edit_keeps_the_source_when_an_untracked_note_reference_loses_its_style() {
        let (styled, bare) = (styled_reference("footnote"), bare_reference("footnote"));
        let wrapper = revision("del", 1, &styled);
        let source = format!("<w:p>{HEAD}{wrapper}{styled}</w:p>");
        let rewritten = revision("del", 1, &bare);
        let written = format!("<w:p>{BOLD_HEAD}{rewritten}{bare}</w:p>");
        let dropped = format_edit(&source, &written).expect_err("the source is kept");
        assert_eq!(dropped, dropped_by_format_edit(&source, &written));
        assert_eq!(dropped, ["w:del"]);
    }

    #[test]
    fn format_edit_writes_a_revision_of_a_reference_alone_beside_an_untouched_note_reference() {
        let (styled, bare) = (styled_reference("footnote"), bare_reference("footnote"));
        let wrapper = revision("del", 1, &styled);
        let source = format!("<w:p>{HEAD}{wrapper}{bare}</w:p>");
        let rewritten = revision("del", 1, &bare);
        let written = format!("<w:p>{BOLD_HEAD}{rewritten}{bare}</w:p>");
        let restored = format_edit(&source, &written).expect("the edit is written");
        assert_eq!(
            restored.into_owned(),
            format!("<w:p>{BOLD_HEAD}{wrapper}{bare}</w:p>")
        );
    }

    #[test]
    fn format_edit_writes_the_rewrite_of_a_text_revision_around_an_endnote_reference() {
        let text = text_run("old");
        let (styled, bare) = (styled_reference("endnote"), bare_reference("endnote"));
        let alone = revision("del", 2, &styled);
        let source_around = revision("del", 1, &format!("{text}{styled}{text}"));
        let source = format!("<w:p>{HEAD}{source_around}{alone}</w:p>");
        let around = revision("del", 1, &format!("{text}{bare}{text}"));
        let written_alone = revision("del", 2, &bare);
        let written = format!("<w:p>{BOLD_HEAD}{around}{written_alone}</w:p>");
        let restored = format_edit(&source, &written).expect("the edit is written");
        assert_eq!(
            restored.into_owned(),
            format!("<w:p>{BOLD_HEAD}{around}{alone}</w:p>")
        );
    }

    #[test]
    fn format_edit_keeps_the_source_when_a_text_revision_ends_with_a_styled_note_reference() {
        let text = text_run("old");
        let (styled, bare) = (styled_reference("footnote"), bare_reference("footnote"));
        assert_kept(
            &beside_a_reference_alone("del", &format!("{text}{styled}"), &styled),
            &beside_a_reference_alone("del", &format!("{text}{bare}"), &bare),
        );
    }

    #[test]
    fn format_edit_counts_insertions_and_deletions_apart_beside_a_deleted_reference_alone() {
        let text = text_run("new");
        let (styled, bare) = (styled_reference("footnote"), bare_reference("footnote"));
        assert_kept(
            &beside_a_reference_alone("ins", &format!("{text}{styled}"), &styled),
            &beside_a_reference_alone("ins", &format!("{text}{bare}"), &bare),
        );
        assert_kept(
            &beside_a_reference_alone("ins", &format!("{text}{styled}{text}"), &styled),
            &beside_a_reference_alone("ins", &format!("{text}{bare}{text}"), &bare),
        );
    }

    #[test]
    fn format_edit_counts_deletions_and_insertions_apart_beside_an_inserted_reference_alone() {
        let text = "<w:r><w:delText>old</w:delText></w:r>";
        let (styled, bare) = (styled_reference("footnote"), bare_reference("footnote"));
        let around = |reference: &str| revision("del", 1, &format!("{text}{reference}{text}"));
        let source_around = around(&styled);
        let written_around = around(&bare);
        let alone = revision("ins", 2, &styled);
        let rewritten = revision("ins", 2, &bare);
        let source = format!("<w:p>{HEAD}{source_around}{alone}</w:p>");
        let written = format!("<w:p>{BOLD_HEAD}{written_around}{rewritten}</w:p>");
        let dropped = format_edit(&source, &written).expect_err("the source is kept");
        assert_eq!(dropped, ["w:ins"]);
    }

    #[test]
    fn format_edit_keeps_the_source_when_deleted_text_and_a_styled_reference_share_a_deletion() {
        let text = "<w:r><w:delText>old</w:delText></w:r>";
        let (styled, bare) = (styled_reference("footnote"), bare_reference("footnote"));
        assert_kept(
            &beside_a_reference_alone("del", &format!("{styled}{text}"), &styled),
            &beside_a_reference_alone("del", &format!("{bare}{text}"), &bare),
        );
        assert_kept(
            &beside_a_reference_alone("del", &format!("{text}{styled}"), &styled),
            &beside_a_reference_alone("del", &format!("{text}{bare}"), &bare),
        );
    }

    #[test]
    fn base_revision_counts_count_each_deleted_text_stretch_between_note_references() {
        let text = "<w:r><w:delText>old</w:delText></w:r>";
        let empty = "<w:r><w:rPr><w:b/></w:rPr></w:r>";
        let (footnote, endnote) = (bare_reference("footnote"), bare_reference("endnote"));
        let rows = [
            (format!("{empty}{text}{footnote}"), 1),
            (format!("{empty}{footnote}{text}"), 1),
            (format!("{text}{footnote}{text}"), 2),
            (format!("{text}{endnote}{text}"), 2),
            (format!("{endnote}{text}{endnote}"), 1),
            (format!("{text}{footnote}{footnote}{text}"), 2),
            (format!("{text}{footnote}{endnote}"), 1),
            (format!("{footnote}{text}{footnote}"), 1),
        ];
        for (content, count) in rows {
            let xml = format!("<w:p>{HEAD}{}</w:p>", revision("del", 1, &content));
            assert_eq!(base_revision_counts(&xml), Some([0, count]), "{xml}");
        }
    }

    fn styled_footnote(id: u32) -> String {
        format!(
            "<w:r><w:rPr><w:rStyle w:val=\"FootnoteReference\"/></w:rPr><w:footnoteReference w:id=\"{id}\"/></w:r>"
        )
    }

    fn bare_footnote(id: u32) -> String {
        format!("<w:r><w:footnoteReference w:id=\"{id}\"/></w:r>")
    }

    const PAGE_BREAK_REFERENCE: &str = "<w:lastRenderedPageBreak/><w:footnoteReference";

    fn after_a_rendered_page_break(run: &str) -> String {
        run.replace("<w:footnoteReference", PAGE_BREAK_REFERENCE)
    }

    #[test]
    fn format_edit_keeps_the_source_when_a_deletion_opens_with_a_page_break_reference_run() {
        let text = "<w:r><w:delText>old</w:delText></w:r>";
        let styled = after_a_rendered_page_break(&styled_footnote(1)) + &styled_footnote(2);
        let bare = after_a_rendered_page_break(&bare_footnote(1)) + &bare_footnote(2);
        let source = format!(
            "<w:p>{}{}{HEAD}{}</w:p>",
            revision("del", 1, &format!("{styled}{text}")),
            revision("del", 2, &styled_footnote(3)),
            styled_footnote(4)
        );
        let written = format!(
            "<w:p>{}{}{BOLD_HEAD}{}</w:p>",
            revision("del", 1, &format!("{bare}{text}")),
            revision("del", 2, &bare_footnote(3)),
            bare_footnote(4)
        );
        let dropped = format_edit(&source, &written).expect_err("the source is kept");
        assert_eq!(dropped, ["w:del"]);
    }

    #[test]
    fn format_edit_keeps_the_source_when_a_leading_page_break_reference_run_loses_its_style() {
        let leading = after_a_rendered_page_break(&styled_footnote(1));
        let written_leading = after_a_rendered_page_break(&bare_footnote(1));
        let deleted = revision("del", 1, &styled_footnote(2));
        let rewritten = revision("del", 1, &bare_footnote(2));
        let source = format!("<w:p>{leading}{HEAD}{deleted}</w:p>");
        let written = format!("<w:p>{written_leading}{BOLD_HEAD}{rewritten}</w:p>");
        let dropped = format_edit(&source, &written).expect_err("the source is kept");
        assert_eq!(dropped, ["w:del"]);
    }

    fn assert_kept_beside_a_deleted_reference_after(markup: &str) {
        let deleted = revision("del", 1, &format!("{markup}{}", styled_footnote(1)));
        let rewritten = revision("del", 1, &bare_footnote(1));
        let source = format!("<w:p>{HEAD}{deleted}{}</w:p>", styled_footnote(2));
        let written = format!("<w:p>{BOLD_HEAD}{rewritten}{}</w:p>", bare_footnote(2));
        let dropped = format_edit(&source, &written).expect_err("the source is kept");
        assert!(dropped.contains(&"w:del"), "{dropped:?}");
    }

    #[test]
    fn format_edit_keeps_the_source_beside_a_deleted_reference_after_a_proofing_mark() {
        assert_kept_beside_a_deleted_reference_after("<w:proofErr w:type=\"spellEnd\"/>");
    }

    #[test]
    fn format_edit_keeps_the_source_beside_a_deleted_reference_after_empty_deleted_text() {
        assert_kept_beside_a_deleted_reference_after("<w:r><w:delText/></w:r>");
    }

    #[test]
    fn format_edit_keeps_the_source_when_an_untracked_reference_leaves_its_hyperlink() {
        let link = |runs: &str| format!("<w:hyperlink w:anchor=\"a\">{runs}</w:hyperlink>");
        let linked = link(&format!("{}{}", text_run("link"), bare_footnote(1)));
        let unlinked = link(&text_run("link")) + &bare_footnote(1);
        let deleted = revision("del", 1, &styled_footnote(2));
        let rewritten = revision("del", 1, &bare_footnote(2));
        let source = format!("<w:p>{HEAD}{linked}{deleted}</w:p>");
        let written = format!("<w:p>{BOLD_HEAD}{unlinked}{rewritten}</w:p>");
        let dropped = format_edit(&source, &written).expect_err("the source is kept");
        assert_eq!(dropped, ["w:del"]);
    }

    #[test]
    fn base_writes_paragraph_is_false_for_a_source_that_does_not_parse() {
        let source = "<w:p><w:del w:id=\"1\"><w:r";
        let written = format!("<w:p>{BOLD_HEAD}</w:p>");
        assert!(!base_writes_paragraph(source, &written));
    }

    #[test]
    fn format_edit_keeps_the_source_beside_thousands_of_insertions_that_hold_references() {
        let mut source = HEAD.to_owned();
        let mut written = BOLD_HEAD.to_owned();
        for id in 1..=2000 {
            source += &revision("ins", id, &(text_run("x") + &styled_footnote(id)));
            written += &revision("ins", id, &(text_run("x") + &bare_footnote(id)));
        }
        source += &revision("del", 2001, &styled_footnote(2001));
        written += &revision("del", 2001, &bare_footnote(2001));
        let source = format!("<w:p>{source}</w:p>");
        let written = format!("<w:p>{written}</w:p>");
        let dropped = format_edit(&source, &written).expect_err("the source is kept");
        assert_eq!(dropped, ["w:del"]);
    }

    fn body(paragraphs: &str) -> String {
        format!("{ROOT}<w:body>{paragraphs}</w:body></w:document>")
    }

    /// A package holding only `xml` as its main document part.
    fn package(xml: &str) -> Vec<u8> {
        ooxml_opc::rezip_parts(&[
            (
                "[Content_Types].xml".to_owned(),
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
            ),
            (
                "_rels/.rels".to_owned(),
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
            ),
            ("word/document.xml".to_owned(), xml.as_bytes().to_vec()),
        ])
        .unwrap()
    }

    /// The main document part of the package `bytes`.
    fn document_part(bytes: &[u8]) -> Vec<u8> {
        ooxml_opc::unzip_parts(bytes)
            .unwrap()
            .into_iter()
            .find(|(path, _)| path == "word/document.xml")
            .unwrap()
            .1
    }

    fn assert_whole_part_fallback(source: &str, written: &[(Option<u32>, &str)], edit: Edit) {
        assert_eq!(splice_written(source, written, edit, &[], ("", "")), None);
        let original = package(source);
        let target = body(&written.iter().map(|(_, xml)| *xml).collect::<String>());
        let parsed = crate::parse_docx_s9_wire(&package(&target), Default::default())
            .unwrap()
            .document
            .package;
        let mut content = serde_json::to_value(&parsed.document.content).unwrap();
        let paragraphs = content.as_array_mut().unwrap();
        assert_eq!(paragraphs.len(), written.len());
        for (paragraph, (ordinal, _)) in paragraphs.iter_mut().zip(written) {
            if let Some(ordinal) = ordinal {
                paragraph["sourceOrdinal"] = json!(ordinal);
            }
        }
        let mut request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
            "document": {"content": content},
            "options": {"updateModifiedDate": false},
            "paragraphIds": {"splicedParts": [{
                "part": "word/document.xml",
                "sha256": format!("{:x}", Sha256::digest(source.as_bytes())),
                "paragraphs": written.iter().filter_map(|(ordinal, _)| *ordinal).collect::<Vec<_>>(),
                "changed": edit.changed,
                "inserted": edit.inserted,
                "removed": edit.removed,
            }]},
        }))
        .unwrap();
        let saved = write_docx_s13(request.clone(), &original).unwrap();
        request
            .paragraph_ids
            .as_mut()
            .unwrap()
            .spliced_parts
            .clear();
        let whole = write_docx_s13(request, &original).unwrap();
        assert_eq!(document_part(&saved), document_part(&whole));
        assert_ne!(document_part(&saved), source.as_bytes());
    }

    #[test]
    fn body_bookmarks_moved_into_a_paragraph_refuse_source_splicing() {
        let first = "<w:p><w:r><w:t>Before</w:t></w:r></w:p>";
        let second = "<w:p><w:r><w:t>After</w:t></w:r></w:p>";
        let start = r#"<w:bookmarkStart w:id="7" w:name="Range"/>"#;
        let end = r#"<w:bookmarkEnd w:id="7"/>"#;
        let source = body(&format!("{first}{start}{end}{second}"));
        let edited = format!("<w:p>{start}<w:r><w:t>Before</w:t></w:r>{end}</w:p>");
        assert_eq!(splice(&source, &[(0, &edited), (1, second)], &[0]), None);
    }

    #[test]
    fn structural_edits_inside_a_complex_field_fall_back_to_the_whole_part() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>TOC</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r></w:p>";
        let middle = "<w:p><w:r><w:t>Entry</w:t></w:r></w:p>";
        let closing = "<w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let new = "<w:p><w:r><w:t>New entry</w:t></w:r></w:p>";
        let source = body(&format!("{opening}{middle}{closing}"));
        assert!(crate::xml::reads_as_written(source.as_bytes()));
        for (written, edit) in [
            (
                vec![
                    (Some(0), opening),
                    (Some(1), middle),
                    (None, new),
                    (Some(2), closing),
                ],
                Edit {
                    inserted: &[S13SpliceAnchor::After(1)],
                    ..Edit::default()
                },
            ),
            (
                vec![(Some(0), opening), (Some(2), closing)],
                Edit {
                    removed: &[1],
                    ..Edit::default()
                },
            ),
            (
                vec![
                    (Some(0), opening),
                    (None, new),
                    (Some(1), middle),
                    (Some(2), closing),
                ],
                Edit {
                    inserted: &[S13SpliceAnchor::After(0)],
                    ..Edit::default()
                },
            ),
        ] {
            assert_whole_part_fallback(&source, &written, edit);
        }
    }

    #[test]
    fn structural_edits_of_xml_not_read_as_written_fall_back_to_the_whole_part() {
        let first = "<w:p><w:r><w:t>A</w:t></w:r></w:p>";
        let second = "<w:p><w:r><w:t>B</w:t></w:r></w:p>";
        let new = "<w:p><w:r><w:t>New</w:t></w:r></w:p>";
        for source in [
            body(&format!("{first}<!-- note -->{second}")),
            body(&format!("{first}<?pi x?>{second}")),
            body(&format!("<x:mark xmlns:x=\"urn:x\"/>{first}{second}")),
            body(&format!("{first}{second}")).replace("<w:t>A</w:t>", "<w:t>A & B</w:t>"),
        ] {
            assert!(!crate::xml::reads_as_written(source.as_bytes()));
            assert_whole_part_fallback(
                &source,
                &[(Some(0), first), (None, new), (Some(1), second)],
                Edit {
                    inserted: &[S13SpliceAnchor::After(0)],
                    ..Edit::default()
                },
            );
            assert_whole_part_fallback(
                &source,
                &[(Some(1), second)],
                Edit {
                    removed: &[0],
                    ..Edit::default()
                },
            );
        }
    }

    #[test]
    fn edits_away_from_unusual_xml_copy_it() {
        let first = "<w:p><w:r><w:t>A</w:t></w:r></w:p>";
        let new = "<w:p><w:r><w:t>New</w:t></w:r></w:p>";
        let second = "<w:p><w:r><w:t>B</w:t></w:r></w:p>";
        for (rest, model) in [
            (format!("{second}<!-- note -->"), second),
            (format!("{second}<?pi x?>"), second),
            (format!("{second}<x:mark xmlns:x=\"urn:x\"/>"), second),
            (
                "<w:p kind=\"a\"><w:r><w:t>B</w:t></w:r></w:p>".to_owned(),
                second,
            ),
            (
                "<w:p><x:mark xmlns:x=\"urn:x\"/><w:r><w:t>B</w:t></w:r></w:p>".to_owned(),
                second,
            ),
            (
                "<w:p><w:r><w:t>B </w:t></w:r></w:p>".to_owned(),
                "<w:p><w:r><w:t xml:space=\"preserve\">B </w:t></w:r></w:p>",
            ),
        ] {
            let source = body(&format!("{first}{rest}"));
            assert!(!crate::xml::reads_as_written(source.as_bytes()));
            for (written, edit, start) in [
                (
                    vec![(Some(0), new), (Some(1), model)],
                    Edit {
                        changed: &[0],
                        ..Edit::default()
                    },
                    new.to_owned(),
                ),
                (
                    vec![(Some(0), first), (None, new), (Some(1), model)],
                    Edit {
                        inserted: &[S13SpliceAnchor::After(0)],
                        ..Edit::default()
                    },
                    format!("{first}{new}"),
                ),
                (
                    vec![(Some(1), model)],
                    Edit {
                        removed: &[0],
                        ..Edit::default()
                    },
                    String::new(),
                ),
            ] {
                assert_eq!(
                    splice_written(&source, &written, edit, &[], ("", "")),
                    Some(body(&format!("{start}{rest}")))
                );
            }
        }
    }

    #[test]
    fn insertions_beside_body_bookmark_pairs_keep_every_source_byte() {
        let first = "<w:p><w:r><w:t>A</w:t></w:r></w:p>";
        let second = "<w:p><w:r><w:t>B</w:t></w:r></w:p>";
        let markers = "<w:bookmarkStart w:id=\"1\" w:name=\"mark\"/><w:bookmarkEnd w:id=\"1\"/>";
        let source = body(&format!("{first}{markers}{second}"));
        for anchor in [S13SpliceAnchor::After(0), S13SpliceAnchor::Before(1)] {
            let saved = saved_document(
                &source,
                |content| {
                    let new = new_paragraph(&content[0], "00000010", "new");
                    content.insert(1, new);
                },
                Some(json!({"paragraphs": [0, 1], "inserted": [anchor]})),
            );
            let at = match anchor {
                S13SpliceAnchor::After(_) => source.find(markers).unwrap(),
                S13SpliceAnchor::Before(_) => source.find(second).unwrap(),
            };
            assert!(saved.starts_with(&source[..at]), "{saved}");
            assert!(saved.ends_with(&source[at..]), "{saved}");
            let added = &saved[at..saved.len() - source[at..].len()];
            assert!(
                added.starts_with("<w:p ") && added.ends_with("</w:p>"),
                "{added}"
            );
            assert!(added.contains("<w:t>new</w:t>"), "{added}");
        }
    }

    #[test]
    fn insertions_with_ambiguous_neighbours_fall_back_to_the_whole_part() {
        let first = "<w:p><w:r><w:t>A</w:t></w:r></w:p>";
        let second = "<w:p><w:r><w:t>B</w:t></w:r></w:p>";
        let new = "<w:p><w:r><w:t>New</w:t></w:r></w:p>";
        let source = body(&format!("{first}{second}"));
        for anchor in [S13SpliceAnchor::After(0), S13SpliceAnchor::Before(0)] {
            assert_whole_part_fallback(
                &source,
                &[(Some(0), first), (Some(1), second), (None, new)],
                Edit {
                    inserted: &[anchor],
                    ..Edit::default()
                },
            );
        }
        assert_whole_part_fallback(
            &source,
            &[
                (Some(0), first),
                (None, new),
                (None, new),
                (Some(1), second),
            ],
            Edit {
                inserted: &[S13SpliceAnchor::After(0), S13SpliceAnchor::Before(1)],
                ..Edit::default()
            },
        );
    }

    #[test]
    fn insertions_from_both_sides_of_a_gap_keep_their_order() {
        crate::xml::read_fields_in_changes(true);
        let first = "<w:p><w:r><w:t>A</w:t></w:r></w:p>";
        let second = "<w:p><w:r><w:t>B</w:t></w:r></w:p>";
        let behind = "<w:p><w:r><w:t>behind A</w:t></w:r></w:p>";
        let before = "<w:p><w:r><w:t>before B</w:t></w:r></w:p>";
        let edit = Edit {
            inserted: &[S13SpliceAnchor::After(0), S13SpliceAnchor::Before(1)],
            ..Edit::default()
        };
        let written = [
            (Some(0), first),
            (None, behind),
            (None, before),
            (Some(1), second),
        ];
        assert_eq!(
            splice_written(
                &body(&format!("{first}\n{second}")),
                &written,
                edit,
                &[],
                ("", "")
            ),
            Some(body(&format!("{first}{behind}\n{before}{second}")))
        );
    }

    #[test]
    fn a_paragraph_goes_in_front_of_one_that_loses_a_comment_in_the_same_save() {
        crate::xml::read_fields_in_changes(true);
        let text = "<w:r><w:t>B</w:t></w:r>";
        let range = |kind: &str| format!("<w:{kind} w:id=\"1\"/>");
        let [start, end] = ["commentRangeStart", "commentRangeEnd"].map(range);
        let reference = range("commentReference");
        let noted = format!("<w:p>{start}{text}{end}<w:r>{reference}</w:r></w:p>");
        let plain = format!("<w:p>{text}</w:p>");
        let new = "<w:p><w:r><w:t>New</w:t></w:r></w:p>";
        let first = "<w:p><w:r><w:t>A</w:t></w:r></w:p>";
        let comments = SavedComments {
            deleted: &HashSet::from(["1".to_owned()]),
            held: &CommentKeys::new(),
            rewritten_outside_changes: None,
        };
        for front in ["", first] {
            let ordinal = u32::from(!front.is_empty());
            let mut written = vec![(None, new), (Some(ordinal), plain.as_str())];
            if !front.is_empty() {
                written.insert(0, (Some(0), front));
            }
            let edit = Edit {
                inserted: &[S13SpliceAnchor::Before(ordinal)],
                ..Edit::default()
            };
            assert_eq!(
                splice_beside(
                    &body(&format!("{front}{noted}")),
                    &written,
                    edit,
                    &[],
                    ("", ""),
                    comments
                ),
                Some(body(&format!("{front}{new}{plain}")))
            );
        }
    }

    #[test]
    fn inserts_new_paragraphs_at_their_anchors_and_drops_removed_ones() {
        let first =
            "<w:p w14:paraId=\"0000000A\"><w:r><w:t>first half second half</w:t></w:r></w:p>";
        let middle = "<w:p w14:paraId=\"0000000B\"><w:r><w:t>removed</w:t></w:r></w:p>";
        let last =
            "<w:p w14:paraId=\"0000000C\" w:rsidR=\"00AB12CD\"><w:r><w:t>kept</w:t></w:r></w:p>";
        let source = body(&format!("{first}\n{middle}\n  {last}"));
        let split = "<w:p w14:paraId=\"0000000A\"><w:r><w:t>first half</w:t></w:r></w:p>";
        let new = "<w:p w14:paraId=\"0000000D\"><w:r><w:t>second half</w:t></w:r></w:p>";
        let written_last = "<w:p w14:paraId=\"0000000C\"><w:r><w:t>kept</w:t></w:r></w:p>";
        let edit = Edit {
            changed: &[0],
            inserted: &[S13SpliceAnchor::After(0)],
            removed: &[1],
        };
        assert_eq!(
            splice_written(
                &source,
                &[(Some(0), split), (None, new), (Some(2), written_last)],
                edit,
                &[],
                ("", "")
            ),
            Some(body(&format!("{split}{new}\n\n  {last}")))
        );
    }

    #[test]
    fn a_paragraph_inserted_first_in_a_cell_goes_after_the_cell_properties() {
        let cell = "<w:p w14:paraId=\"0000000A\"><w:r><w:t>cell</w:t></w:r></w:p>";
        let source = body(&format!(
            "<w:tbl><w:tr><w:tc><w:tcPr><w:tcW w:w=\"10\" w:type=\"dxa\"/></w:tcPr>{cell}</w:tc></w:tr></w:tbl><w:p w14:paraId=\"0000000B\"/>"
        ));
        let new = "<w:p w14:paraId=\"0000000C\"><w:r><w:t>new</w:t></w:r></w:p>";
        let edit = Edit {
            inserted: &[S13SpliceAnchor::Before(0)],
            ..Edit::default()
        };
        let spliced = splice_written(
            &source,
            &[
                (None, new),
                (Some(0), cell),
                (Some(1), "<w:p w14:paraId=\"0000000B\"/>"),
            ],
            edit,
            &[],
            ("", ""),
        );
        assert_eq!(spliced, Some(source.replace(cell, &format!("{new}{cell}"))));
    }

    /// The `word/document.xml` a save writes for `source` once `edit` changed its model: spliced
    /// as `spliced` describes, or whole without it.
    fn saved_document(
        source: &str,
        edit: impl FnOnce(&mut Vec<serde_json::Value>),
        spliced: Option<serde_json::Value>,
    ) -> String {
        saved_document_with_warnings(source, edit, spliced).0
    }

    fn saved_document_with_warnings(
        source: &str,
        edit: impl FnOnce(&mut Vec<serde_json::Value>),
        spliced: Option<serde_json::Value>,
    ) -> (String, Vec<String>) {
        let original = package(source);
        let options = crate::S9ParseOptions {
            source_ordinals: true,
            ..Default::default()
        };
        let parsed = crate::parse_docx_s9_wire(&original, options)
            .unwrap()
            .document
            .package;
        let mut content = serde_json::to_value(&parsed.document.content).unwrap();
        edit(content.as_array_mut().unwrap());
        let mut request = json!({
            "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
            "document": {"content": content},
            "options": {"updateModifiedDate": false},
        });
        if let Some(mut part) = spliced {
            part["part"] = json!("word/document.xml");
            part["sha256"] = json!(format!("{:x}", Sha256::digest(source.as_bytes())));
            request["paragraphIds"] = json!({"splicedParts": [part]});
        }
        let (saved, warnings) =
            write_docx_s13_with_warnings(serde_json::from_value(request).unwrap(), &original)
                .unwrap();
        let (_, xml) = ooxml_opc::unzip_parts(&saved)
            .unwrap()
            .into_iter()
            .find(|(path, _)| path == "word/document.xml")
            .unwrap();
        (String::from_utf8(xml).unwrap(), warnings)
    }

    #[test]
    fn cell_replacement_preserves_every_byte_outside_the_paragraph() {
        let source = concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14">"#,
            r#"<w:body>"#,
            r#"<w:p w14:paraId="10000001" w14:textId="20000001"><w:r><w:t>Supplier questionnaire</w:t></w:r><w:r><w:rPr><w:noProof/></w:rPr><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>"#,
            r#"<wp:anchor distT="45720" distB="45720" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>"#,
            r#"<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>"#,
            r#"<wp:extent cx="2743200" cy="457200"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="1" name="Text Box 1"/>"#,
            r#"<wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">"#,
            r#"<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>"#,
            r#"<wps:txbx><w:txbxContent><w:p><w:r><w:t>Box title</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t" anchorCtr="0"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>"#,
            r#"<mc:Fallback><w:pict><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>"#,
            r##"<v:shape id="Text Box 1" o:spid="_x0000_s1026" type="#_x0000_t202" style="position:absolute;margin-left:0;margin-top:0;width:3in;height:36pt;z-index:251659264">"##,
            r#"<v:textbox><w:txbxContent><w:p><w:r><w:t>Box title</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>"#,
            r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>"#,
            r#"<w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc>"#,
            r#"<w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#,
            r#"<w:p w14:paraId="10000006" w14:textId="20000006"><w:r><w:t>Spacer.</w:t></w:r></w:p>"#,
            r#"<w:p w14:paraId="10000005" w14:textId="20000005"><w:r><w:rPr><w:b/></w:rPr><w:lastRenderedPageBreak/><w:t>End of form.</w:t></w:r></w:p>"#,
            r#"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>"#,
            r#"</w:body>"#,
            r#"</w:document>"#,
        );
        let (before, after) = source.split_once("<w:p/>").unwrap();
        for count in [1, 3] {
            let saved = saved_document(
                source,
                |blocks| {
                    let cells = &mut blocks[1]["rows"][0]["cells"];
                    cells[0]["content"] = json!(
                        (0..count)
                            .map(|n| json!({"type": "paragraph", "content": [
                                {"type": "run", "content": [
                                    {"type": "text", "text": format!("Answer {n}")}
                                ]}
                            ]}))
                            .collect::<Vec<_>>()
                    );
                },
                Some(json!({
                    "paragraphs": [0, 4, 5], "removed": [3], "replaced": [[3, "7:1"]],
                    "inserted": vec![S13SpliceAnchor::After(3); count - 1],
                })),
            );
            let answer = saved
                .strip_prefix(before)
                .unwrap()
                .strip_suffix(after)
                .unwrap();
            let paragraphs = paragraph_occurrences(answer).unwrap();
            assert_eq!(paragraphs.len(), count);
            for (n, paragraph) in paragraphs.iter().enumerate() {
                let xml = &answer[paragraph_span(answer, paragraph).unwrap()];
                assert!(xml.contains(&format!(">Answer {n}</w:t>")), "{xml}");
            }
        }
    }

    #[test]
    fn cell_replacements_patch_the_corresponding_cells_in_order() {
        let source = body(concat!(
            r#"<w:tbl><w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>"#,
            r#"<w:tr w:rsidR='00112233'><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>"#,
            r#"<w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>"#,
            r#"<w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
        ));
        for columns in [&[0usize][..], &[1], &[2], &[0, 2]] {
            let mut expected = source.clone();
            let mut replaced = Vec::new();
            for &column in columns {
                let text = ["A", "B", "C"][column];
                let old = format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>");
                expected = expected.replace(&old, &format!("{{{text}}}"));
                replaced.push((column, format!("1:{column}")));
            }
            let kept: Vec<_> = (0..3).filter(|n| !columns.contains(n)).collect();
            let mut saved = saved_document(
                &source,
                |blocks| {
                    for &column in columns {
                        let p = &mut blocks[0]["rows"][0]["cells"][column]["content"][0];
                        *p = new_paragraph(p, &format!("1000000{column}"), &format!("New{column}"));
                    }
                },
                Some(json!({"paragraphs": kept, "removed": columns, "replaced": replaced})),
            );
            for &column in columns.iter().rev() {
                let p = &paragraph_occurrences(&saved).unwrap()[column];
                let span = paragraph_span(&saved, p).unwrap();
                assert!(saved[span.clone()].contains(&format!(">New{column}</w:t>")));
                saved.replace_range(span, ["{A}", "{B}", "{C}"][column]);
            }
            assert_eq!(saved, expected);
        }
    }

    #[test]
    fn invalid_cell_replacements_write_the_whole_part() {
        let source = body(concat!(
            r#"<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>"#,
            r#"<w:tr w:rsidR='00112233'><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p>"#,
            r#"</w:tc></w:tr></w:tbl>"#,
        ));
        let edit = |blocks: &mut Vec<serde_json::Value>| {
            let p = &mut blocks[0]["rows"][0]["cells"][0]["content"][0];
            *p = new_paragraph(p, "00000010", "new");
        };
        let plan = json!({"removed": [0], "replaced": [[0, "7:1"]]});
        let whole = saved_document(&source, edit, None);
        for bad in [
            json!({"removed": [0], "replaced": [[1, "7:1"]]}),
            json!({"removed": [0], "replaced": [[0, "7:1"], [0, "7:2"]]}),
            json!({"removed": [0], "replaced": [[0, ""]]}),
            json!({"removed": [0], "replaced": [[0, "7:1"]], "formatOnly": [0]}),
            json!({"replaced": [[0, "7:1"]]}),
        ] {
            assert_eq!(saved_document(&source, edit, Some(bad)), whole);
        }
        for (at, extra) in [
            (
                "<w:tr w:rsidR='00112233'>",
                "<w:trPr><w:ins w:id='2'/></w:trPr>",
            ),
            (
                "<w:tr w:rsidR='00112233'>",
                "<w:trPr><w:gridBefore w:val='1'/></w:trPr>",
            ),
            ("<w:tc>", "<w:tcPr><w:cellIns w:id='1'/></w:tcPr>"),
            ("<w:tc>", "<w:tcPr><w:gridSpan w:val='2'/></w:tcPr>"),
            ("<w:tc>", "<w:tcPr><w:vMerge w:val='restart'/></w:tcPr>"),
            ("</w:p>", "<w:p/>"),
            (
                "</w:p>",
                "<w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt>",
            ),
            ("</w:p>", "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"),
            ("<w:tc>", "<!-- retained -->"),
        ] {
            let xml = source.replace(at, &format!("{at}{extra}"));
            assert_eq!(
                saved_document(&xml, edit, Some(plan.clone())),
                saved_document(&xml, edit, None),
                "{extra}"
            );
        }
    }

    #[test]
    fn old_splice_plans_omit_empty_replacements() {
        let part: S13SplicedPart = serde_json::from_value(json!({
            "part": "word/document.xml", "sha256": "", "paragraphs": [0]
        }))
        .unwrap();
        assert!(
            serde_json::to_value(part)
                .unwrap()
                .get("replaced")
                .is_none()
        );
    }

    /// A body paragraph, then a table whose first column merges its two rows, then a paragraph:
    /// ordinals 0, 1 to 4 in reading order with 3 in the continuation cell, and 5.
    fn merged_table_body() -> String {
        let cell = |properties: &str, paragraph: &str| {
            format!(
                "<w:tc><w:tcPr><w:tcW w:w=\"10\" w:type=\"dxa\"/>{properties}</w:tcPr>{paragraph}</w:tc>"
            )
        };
        let paragraph = |id: &str, text: &str| {
            format!("<w:p w14:paraId=\"{id}\"><w:r><w:t>{text}</w:t></w:r></w:p>")
        };
        body(&format!(
            "{}<w:tbl><w:tblGrid><w:gridCol w:w=\"10\"/><w:gridCol w:w=\"10\"/></w:tblGrid><w:tr>{}{}</w:tr><w:tr>{}{}</w:tr></w:tbl>{}",
            paragraph("0000000A", "first"),
            cell(
                "<w:vMerge w:val=\"restart\"/>",
                &paragraph("0000000B", "merged")
            ),
            cell("", &paragraph("0000000C", "right")),
            cell("<w:vMerge/>", "<w:p w14:paraId=\"0000000D\"/>"),
            cell("", &paragraph("0000000E", "below")),
            paragraph("0000000F", "last"),
        ))
    }

    /// The model of [`merged_table_body`] as a save projects it: the continuation cell's
    /// paragraph is not read, so that cell has no content.
    fn without_continued_content(content: &mut [serde_json::Value]) {
        content[1]["rows"][1]["cells"][0]["content"] = json!([]);
    }

    /// `source`, a one-run paragraph, with no `sourceOrdinal`, the paragraph ID `id` and `text`.
    fn new_paragraph(source: &serde_json::Value, id: &str, text: &str) -> serde_json::Value {
        let mut paragraph = source.clone();
        paragraph.as_object_mut().unwrap().remove("sourceOrdinal");
        paragraph["paraId"] = json!(id);
        *paragraph.pointer_mut("/content/0/content/0/text").unwrap() = json!(text);
        paragraph
    }

    fn single_column_merged_table_body() -> String {
        body(concat!(
            "<w:p w14:paraId=\"0000000A\"><w:r><w:t>first</w:t></w:r></w:p>",
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"10\"/></w:tblGrid>",
            "<w:tr><w:tc><w:tcPr><w:vMerge w:val=\"restart\"/></w:tcPr>",
            "<w:p w14:paraId=\"0000000B\"><w:r><w:t>merged</w:t></w:r></w:p>",
            "</w:tc></w:tr>",
            "<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr>",
            "<w:p w14:paraId=\"0000000C\"/></w:tc></w:tr></w:tbl>",
            "<w:p w14:paraId=\"0000000D\"><w:r><w:t>last</w:t></w:r></w:p>",
        ))
    }

    #[test]
    fn untouched_nested_continuation_keeps_the_legacy_body_splice() {
        let hidden = concat!(
            "<w:tbl><w:tr><w:tc><w:p w14:paraId=\"00000010\">",
            "<w:r><w:t>nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
        );
        let source = merged_table_body().replace("<w:p w14:paraId=\"0000000D\"/>", hidden);
        let (saved, warnings) = saved_document_with_warnings(
            &source,
            |content| {
                without_continued_content(content);
                content[2]["content"][0]["content"][0]["text"] = json!("edited");
            },
            Some(json!({"paragraphs": [0, 1, 2, 4, 5], "changed": [5]})),
        );
        assert_eq!(saved, source.replace(">last</w:t>", ">edited</w:t>"));
        assert!(warnings.is_empty(), "{warnings:?}");
    }

    #[test]
    fn nested_table_row_insertion_keeps_legacy_table_metadata() {
        let source = body(concat!(
            "<w:tbl><w:tblPr><w:tblCaption w:val=\"caption\"/>",
            "<w:tblDescription w:val=\"description\"/></w:tblPr>",
            "<w:tr><w:tc><w:tbl><w:tr><w:tc>",
            "<w:p w14:paraId=\"00000001\"><w:r><w:t>inner</w:t></w:r></w:p>",
            "</w:tc></w:tr></w:tbl>",
            "<w:p w14:paraId=\"00000002\"><w:r><w:t>outer</w:t></w:r></w:p>",
            "</w:tc></w:tr><w:tr><w:tc>",
            "<w:p w14:paraId=\"00000003\"><w:r><w:t>ordinary</w:t></w:r></w:p>",
            "</w:tc></w:tr></w:tbl>",
        ));
        let (saved, warnings) = saved_document_with_warnings(
            &source,
            |content| {
                let rows = content[0]["rows"].as_array_mut().unwrap();
                let mut row = rows[1].clone();
                row["cells"][0]["content"][0] =
                    new_paragraph(&row["cells"][0]["content"][0], "00000004", "added");
                rows.push(row);
            },
            Some(json!({
                "paragraphs": [0, 1, 2], "inserted": [S13SpliceAnchor::After(2)],
            })),
        );
        let at = source.rfind("</w:tbl>").unwrap();
        assert!(saved.starts_with(&source[..at]), "{saved}");
        assert!(saved.ends_with(&source[at..]), "{saved}");
        assert_eq!(saved.matches("<w:t>added</w:t>").count(), 1);
        assert!(warnings.is_empty(), "{warnings:?}");
    }

    #[test]
    fn crossing_body_comment_beside_a_spanned_table_keeps_legacy_fallback() {
        let source = merged_table_body()
            .replace("<w:vMerge w:val=\"restart\"/>", "<w:gridSpan w:val=\"2\"/>");
        let edit = |content: &mut Vec<serde_json::Value>| {
            content[0]["content"]
                .as_array_mut()
                .unwrap()
                .insert(0, json!({"type": "commentRangeStart", "id": 7}));
            content[2]["content"]
                .as_array_mut()
                .unwrap()
                .push(json!({"type": "commentRangeEnd", "id": 7}));
        };
        let (saved, warnings) = saved_document_with_warnings(
            &source,
            edit,
            Some(json!({"paragraphs": [0, 1, 2, 3, 4, 5], "changed": [0, 5]})),
        );
        assert_eq!(saved, saved_document(&source, edit, None));
        assert!(saved.contains("<w:commentRangeStart w:id=\"7\"/>"));
        assert!(warnings.is_empty(), "{warnings:?}");
    }

    #[test]
    fn textbox_table_does_not_split_its_enclosing_paragraph() {
        let drawing = concat!(
            "<w:p w14:paraId=\"00000001\"><w:r><w:drawing><w:txbxContent>",
            "<w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/></w:tcPr>",
            "<w:p w14:paraId=\"00000002\"><w:r><w:t>inside</w:t></w:r></w:p>",
            "</w:tc></w:tr></w:tbl></w:txbxContent></w:drawing></w:r></w:p>",
        );
        let tail = "<w:p w14:paraId=\"00000003\"><w:r><w:t>tail</w:t></w:r></w:p>";
        let edited = tail.replace(">tail<", ">edited<");
        let source = body(&format!("{drawing}{tail}"));
        assert_eq!(
            splice(&source, &[(0, drawing), (2, &edited)], &[2]),
            Some(body(&format!("{drawing}{edited}"))),
        );
    }

    #[test]
    fn row_spans_list_the_paragraphs_that_start_inside_each_row() {
        let xml = body(concat!(
            "<w:p/><w:tbl><w:tr></w:tr><w:tr/>",
            "<w:tr><w:tc><w:p/><w:tbl><w:tr><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/></w:tc>",
            "<w:tc><w:p/></w:tc></w:tr>",
            "<w:tr><w:tc><w:tcPr><w:vMerge w:val='restart'/></w:tcPr><w:p/></w:tc></w:tr>",
            "<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr>",
            "<w:tr><w:tc><w:sdt><w:sdtContent><w:p/><w:p/></w:sdtContent></w:sdt></w:tc></w:tr>",
            "<w:sdt><w:sdtContent><w:tr><w:tc><w:p/></w:tc></w:tr></w:sdtContent></w:sdt></w:tbl>",
            "<w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt><w:p/>",
        ));
        let rows = row_spans(&xml).unwrap();
        let listed: Vec<_> = rows.iter().map(|row| row.paragraphs.as_slice()).collect();
        let expected: [&[usize]; 7] = [&[], &[1, 2, 3, 4, 5], &[2, 3], &[6], &[7], &[8, 9], &[10]];
        assert_eq!(listed, expected);

        let paragraphs = paragraph_occurrences(&xml).unwrap();
        assert_eq!(paragraphs.len(), 13);
        for row in &rows {
            let walked: Vec<_> = (0..paragraphs.len())
                .filter(|at| row.span.contains(&paragraphs[*at].tag.start))
                .collect();
            assert_eq!(row.paragraphs, walked);
        }
    }

    #[test]
    fn body_insertion_keeps_a_placeholder_only_row_byte_identical() {
        let source = single_column_merged_table_body();
        let saved = saved_document(
            &source,
            |content| {
                without_continued_content(content);
                let new = new_paragraph(&content[0], "00000010", "new");
                content.insert(1, new);
            },
            Some(json!({
                "paragraphs": [0, 1, 3],
                "inserted": [S13SpliceAnchor::After(0)],
            })),
        );
        let (head, tail) = source.split_at(source.find("<w:tbl>").unwrap());
        assert!(saved.starts_with(head) && saved.ends_with(tail), "{saved}");
        let new = &saved[head.len()..saved.len() - tail.len()];
        assert!(new.starts_with("<w:p ") && new.ends_with("</w:p>"), "{new}");
        assert!(new.contains("<w:t>new</w:t>"), "{new}");
    }

    #[test]
    fn row_edits_next_to_placeholder_only_rows_write_the_whole_part() {
        let source = single_column_merged_table_body();
        for insert in [true, false] {
            let edit = |content: &mut Vec<serde_json::Value>| {
                without_continued_content(content);
                if insert {
                    let mut row = content[1]["rows"][0].clone();
                    row["cells"][0]["content"][0] =
                        new_paragraph(&row["cells"][0]["content"][0], "00000010", "added");
                    content[1]["rows"].as_array_mut().unwrap().insert(1, row);
                } else {
                    content[1]["rows"].as_array_mut().unwrap().remove(0);
                }
            };
            let part = if insert {
                json!({"paragraphs": [0, 1, 3], "inserted": [S13SpliceAnchor::After(1)]})
            } else {
                json!({"paragraphs": [0, 3], "removed": [1]})
            };
            let saved = saved_document(&source, edit, Some(part));
            assert_eq!(saved, saved_document(&source, edit, None));
            assert_eq!(saved.contains("<w:t>added</w:t>"), insert);
        }
    }

    #[test]
    fn adding_or_removing_placeholder_only_rows_writes_the_whole_part() {
        let source = single_column_merged_table_body();
        for insert in [true, false] {
            let edit = |content: &mut Vec<serde_json::Value>| {
                without_continued_content(content);
                let rows = content[1]["rows"].as_array_mut().unwrap();
                if insert {
                    rows.push(rows[1].clone());
                } else {
                    rows.remove(1);
                }
                let new = new_paragraph(&content[0], "00000010", "new");
                content.insert(1, new);
            };
            let saved = saved_document(
                &source,
                edit,
                Some(json!({
                    "paragraphs": [0, 1, 3],
                    "inserted": [S13SpliceAnchor::After(0)],
                })),
            );
            assert_eq!(saved, saved_document(&source, edit, None));
            assert_eq!(saved.matches("<w:tr>").count(), if insert { 3 } else { 1 });
        }
    }

    #[test]
    fn row_edits_below_a_row_covered_whole_keep_its_source() {
        let bookmark = r#"<w:bookmarkStart w:id="1" w:name="b"/><w:bookmarkEnd w:id="1"/>"#;
        let below = concat!(
            "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"10\" w:type=\"dxa\"/></w:tcPr>",
            "<w:p w14:paraId=\"0000000F\"><w:r><w:t>below</w:t></w:r></w:p></w:tc></w:tr>",
        );
        let source = single_column_merged_table_body()
            .replace("<w:vMerge/>", "<w:vMerge/><w:noWrap/>")
            .replace("</w:tbl>", &format!("{bookmark}{below}</w:tbl>"));
        let edited = |source: &str, edit: &dyn Fn(&mut Vec<serde_json::Value>), part| {
            saved_document(
                source,
                |content| {
                    without_continued_content(content);
                    edit(content[1]["rows"].as_array_mut().unwrap());
                },
                Some(part),
            )
        };
        let saved = edited(
            &source,
            &|rows| {
                let mut row = rows[2].clone();
                row.as_object_mut().unwrap().remove("leadingBookmarks");
                row["cells"][0]["content"][0] =
                    new_paragraph(&row["cells"][0]["content"][0], "00000010", "added");
                rows.insert(2, row);
            },
            json!({"paragraphs": [0, 1, 3, 4], "inserted": [S13SpliceAnchor::After(1)]}),
        );
        let (head, tail) = source.split_at(source.find("<w:bookmarkStart").unwrap());
        assert!(saved.starts_with(head) && saved.ends_with(tail), "{saved}");
        let new = &saved[head.len()..saved.len() - tail.len()];
        assert!(
            new.starts_with("<w:tr>") && new.contains("<w:t>added</w:t>"),
            "{new}"
        );
        let plain = source.replace(bookmark, "");
        let saved = edited(
            &plain,
            &|rows| drop(rows.remove(2)),
            json!({"paragraphs": [0, 1, 4], "removed": [3]}),
        );
        assert_eq!(saved, plain.replace(below, ""));
        let saved = edited(
            &source,
            &|rows| drop(rows.drain(..2)),
            json!({"paragraphs": [0, 3, 4], "removed": [1]}),
        );
        let merged = source.find("<w:tr>").unwrap()..head.len();
        assert_eq!(saved, source.replace(&source[merged], ""));
    }

    #[test]
    fn paragraphs_added_beside_a_row_covered_whole_keep_its_source() {
        let source = single_column_merged_table_body().replace(
            "<w:p w14:paraId=\"0000000C\"/>",
            "<w:p w14:paraId=\"0000000C\"/><w:p w14:paraId=\"0000000E\"/>",
        );
        let saved = saved_document(
            &source,
            |content| {
                without_continued_content(content);
                let cell = content[1]["rows"][0]["cells"][0]["content"]
                    .as_array_mut()
                    .unwrap();
                let new = new_paragraph(&cell[0], "00000010", "new");
                cell.push(new);
            },
            Some(json!({
                "paragraphs": [0, 1, 4],
                "inserted": [S13SpliceAnchor::After(1)],
            })),
        );
        let (head, tail) = source.split_at(source.find("</w:tc>").unwrap());
        assert!(saved.starts_with(head) && saved.ends_with(tail), "{saved}");
        assert!(saved.contains("<w:t>new</w:t>"), "{saved}");
    }

    #[test]
    fn placeholder_only_row_cell_count_changes_write_the_whole_part() {
        let source = single_column_merged_table_body();
        let edit = |content: &mut Vec<serde_json::Value>| {
            without_continued_content(content);
            let cells = content[1]["rows"][1]["cells"].as_array_mut().unwrap();
            cells.push(cells[0].clone());
            let new = new_paragraph(&content[0], "00000010", "new");
            content.insert(1, new);
        };
        let saved = saved_document(
            &source,
            edit,
            Some(json!({
                "paragraphs": [0, 1, 3],
                "inserted": [S13SpliceAnchor::After(0)],
            })),
        );
        assert_eq!(saved, saved_document(&source, edit, None));
        assert_eq!(saved.matches("<w:tc>").count(), 3);
    }

    #[test]
    fn paragraphs_and_rows_inserted_around_cells_without_content_splice() {
        let source = merged_table_body();
        let saved = saved_document(
            &source,
            |content| {
                without_continued_content(content);
                let new = new_paragraph(&content[0], "00000010", "new");
                content.insert(1, new);
            },
            Some(json!({
                "paragraphs": [0, 1, 2, 4, 5],
                "inserted": [S13SpliceAnchor::After(0)],
            })),
        );
        let (head, tail) = source.split_at(source.find("<w:tbl>").unwrap());
        assert!(saved.starts_with(head) && saved.ends_with(tail), "{saved}");
        let new = &saved[head.len()..saved.len() - tail.len()];
        assert!(new.starts_with("<w:p ") && new.ends_with("</w:p>"), "{new}");
        assert!(new.contains("<w:t>new</w:t>"), "{new}");

        let saved = saved_document(
            &source,
            |content| {
                without_continued_content(content);
                let mut row = content[1]["rows"][1].clone();
                let added = new_paragraph(&row["cells"][1]["content"][0], "00000010", "added");
                row["cells"][1]["content"][0] = added;
                content[1]["rows"].as_array_mut().unwrap().insert(1, row);
            },
            Some(json!({
                "paragraphs": [0, 1, 2, 4, 5],
                "inserted": [S13SpliceAnchor::After(2)],
            })),
        );
        let (head, tail) = source.split_at(source.find("</w:tr>").unwrap() + "</w:tr>".len());
        assert!(saved.starts_with(head) && saved.ends_with(tail), "{saved}");
        let row = &saved[head.len()..saved.len() - tail.len()];
        assert!(
            row.starts_with("<w:tr") && row.ends_with("</w:tr>"),
            "{row}"
        );
        assert!(
            row.contains("<w:p/>") && row.contains("<w:t>added</w:t>"),
            "{row}"
        );
    }

    #[test]
    fn removing_a_row_with_a_paragraph_the_model_does_not_read_writes_the_whole_part() {
        let source = merged_table_body();
        let remove_row = |content: &mut Vec<serde_json::Value>| {
            content[1]["rows"].as_array_mut().unwrap().remove(1);
        };
        let spliced = saved_document(
            &source,
            remove_row,
            Some(json!({"paragraphs": [0, 1, 2, 5], "removed": [4]})),
        );
        assert_eq!(spliced, saved_document(&source, remove_row, None));
        assert!(!spliced.contains("below"), "{spliced}");
    }

    #[test]
    fn refuses_insertions_next_to_range_markers_or_away_from_their_anchor() {
        let first = "<w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t></w:r></w:p>";
        let second = "<w:p w14:paraId=\"0000000B\"><w:r><w:t>b</w:t></w:r></w:p>";
        let new = "<w:p w14:paraId=\"0000000C\"><w:r><w:t>new</w:t></w:r></w:p>";
        let after_first = Edit {
            inserted: &[S13SpliceAnchor::After(0)],
            ..Edit::default()
        };
        let marked = body(&format!(
            "<w:bookmarkStart w:id=\"1\" w:name=\"b\"/>{first}<w:bookmarkEnd w:id=\"1\"/>{second}"
        ));
        assert_eq!(
            splice_written(
                &marked,
                &[(Some(0), first), (None, new), (Some(1), second)],
                after_first,
                &[],
                ("", "")
            ),
            None
        );
        let plain = body(&format!("{first}{second}"));
        let after_first = || Edit {
            inserted: &[S13SpliceAnchor::After(0)],
            ..Edit::default()
        };
        assert!(
            splice_written(
                &plain,
                &[(Some(0), first), (None, new), (Some(1), second)],
                after_first(),
                &[],
                ("", "")
            )
            .is_some()
        );
        assert_eq!(
            splice_written(
                &plain,
                &[(Some(0), first), (Some(1), second), (None, new)],
                after_first(),
                &[],
                ("", "")
            ),
            None
        );
        assert_eq!(
            splice_written(
                &plain,
                &[(Some(0), first), (None, new), (Some(1), second)],
                Edit::default(),
                &[],
                ("", "")
            ),
            None
        );
    }

    #[test]
    fn refuses_removing_or_inserting_a_paragraph_with_one_end_of_a_range() {
        let opening =
            "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"b\"/><w:r><w:t>a</w:t></w:r></w:p>";
        let middle = "<w:p><w:r><w:t>b</w:t></w:r></w:p>";
        let closing = "<w:p><w:r><w:t>c</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>";
        let source = body(&format!("{opening}{middle}{closing}"));
        let removed = Edit {
            removed: &[0],
            ..Edit::default()
        };
        assert_eq!(
            splice_written(
                &source,
                &[(Some(1), middle), (Some(2), closing)],
                removed,
                &[],
                ("", "")
            ),
            None
        );
        let removed = Edit {
            removed: &[1],
            ..Edit::default()
        };
        assert_eq!(
            splice_written(
                &source,
                &[(Some(0), opening), (Some(2), closing)],
                removed,
                &[],
                ("", "")
            ),
            Some(body(&format!("{opening}{closing}")))
        );
        let new = "<w:p><w:bookmarkStart w:id=\"2\" w:name=\"n\"/><w:r><w:t>new</w:t></w:r></w:p>";
        let inserted = Edit {
            inserted: &[S13SpliceAnchor::After(1)],
            ..Edit::default()
        };
        assert_eq!(
            splice_written(
                &source,
                &[
                    (Some(0), opening),
                    (Some(1), middle),
                    (None, new),
                    (Some(2), closing)
                ],
                inserted,
                &[],
                ("", "")
            ),
            None
        );
    }

    #[test]
    fn keeps_unchanged_paragraphs_and_rewrites_changed_ones() {
        let source = concat!(
            "<?xml version=\"1.0\"?>\n<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"><w:body>",
            "<w:p w14:paraId=\"0000000A\" w:rsidR=\"00AB12CD\"><w:r><w:t>keep</w:t></w:r></w:p>",
            "\n  ",
            "<w:p w14:paraId=\"0000000B\"><w:r><w:t>old</w:t></w:r></w:p>",
            "<w:sectPr><w:pgSz w:w=\"11906\"/></w:sectPr></w:body></w:document>"
        );
        let new = "<w:p w14:paraId=\"0000000B\"><w:r><w:t>new</w:t></w:r></w:p>";
        let spliced = splice(
            source,
            &[
                (
                    0,
                    "<w:p w14:paraId=\"0000000A\"><w:pPr><w:spacing w:after=\"200\"/></w:pPr><w:r><w:t>keep</w:t></w:r></w:p>",
                ),
                (1, new),
            ],
            &[1],
        );
        assert_eq!(
            spliced,
            Some(source.replace(
                "<w:p w14:paraId=\"0000000B\"><w:r><w:t>old</w:t></w:r></w:p>",
                new
            ))
        );
    }

    #[test]
    fn rewrites_an_unchanged_paragraph_whose_comment_markers_moved() {
        let source = format!(
            "{ROOT}<w:body><w:p w14:paraId=\"0000000A\"><w:commentRangeStart w:id=\"1\"/><w:r><w:t>ab</w:t></w:r><w:commentRangeEnd w:id=\"1\"/></w:p></w:body></w:document>"
        );
        let moved = "<w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t></w:r><w:commentRangeStart w:id=\"1\"/><w:r><w:t>b</w:t></w:r><w:commentRangeEnd w:id=\"1\"/></w:p>";
        assert!(splice(&source, &[(0, moved)], &[]).is_some_and(|xml| xml.contains(moved)));
        let same = "<w:p w14:paraId=\"0000000A\"><w:commentRangeStart w:id=\"1\"/><w:r><w:t>a</w:t><w:t>b</w:t></w:r><w:commentRangeEnd w:id=\"1\"/></w:p>";
        assert_eq!(splice(&source, &[(0, same)], &[]), Some(source.clone()));
    }

    #[test]
    fn rewrites_an_unchanged_paragraph_that_gains_a_page_or_column_break() {
        let source = format!(
            "{ROOT}<w:body><w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t></w:r></w:p><w:p w14:paraId=\"0000000B\"><w:r><w:t>b</w:t></w:r></w:p></w:body></w:document>"
        );
        for kind in ["page", "column"] {
            let gained = format!(
                "<w:p w14:paraId=\"0000000B\"><w:r><w:br w:type=\"{kind}\"/><w:t>b</w:t></w:r></w:p>"
            );
            let edited = "<w:p w14:paraId=\"0000000A\"><w:r><w:t>ax</w:t></w:r></w:p>";
            let spliced = splice(&source, &[(0, edited), (1, &gained)], &[0]).unwrap();
            let inserted = format!(
                "<w:p w14:paraId=\"0000000B\"><w:r><w:br w:type=\"{kind}\"/></w:r><w:r><w:t>b</w:t></w:r></w:p>"
            );
            assert!(spliced.contains(&inserted), "{kind}: {spliced}");
            assert!(spliced.contains(edited));
        }
        let with_break = format!(
            "{ROOT}<w:body><w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t><w:br w:type=\"page\"/></w:r></w:p></w:body></w:document>"
        );
        let lost = "<w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t></w:r></w:p>";
        assert_eq!(
            splice(&with_break, &[(0, lost)], &[]),
            Some(with_break.clone())
        );
        let moved =
            "<w:p w14:paraId=\"0000000A\"><w:r><w:br w:type=\"page\"/><w:t>a</w:t></w:r></w:p>";
        assert_eq!(
            splice(&with_break, &[(0, moved)], &[]),
            Some(with_break.clone())
        );
        let rendered = "<w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t></w:r><w:r><w:br w:type=\"page\"/><w:lastRenderedPageBreak/></w:r></w:p>";
        assert_eq!(
            splice(&with_break, &[(0, rendered)], &[]),
            Some(with_break.clone())
        );
        let line = "<w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t><w:br/><w:br w:type=\"textWrapping\"/><w:br w:type=\"page\"/></w:r></w:p>";
        assert_eq!(
            splice(&with_break, &[(0, line)], &[]),
            Some(with_break.clone())
        );
        let nested = format!(
            "{ROOT}<w:body><w:p w14:paraId=\"0000000A\"><w:hyperlink w:anchor=\"x\"><w:r><w:br w:type=\"page\"/><w:t>a</w:t></w:r></w:hyperlink></w:p></w:body></w:document>"
        );
        let unmodelled = "<w:p w14:paraId=\"0000000A\"><w:hyperlink w:anchor=\"x\"><w:r><w:t>a</w:t></w:r></w:hyperlink></w:p>";
        assert_eq!(
            splice(&nested, &[(0, unmodelled)], &[]),
            Some(nested.clone())
        );
    }

    #[test]
    fn an_unprefixed_break_type_counts_as_the_break_the_model_holds() {
        let edited = "<w:p><w:r><w:t>ax</w:t></w:r></w:p>";
        for kind in ["page", "column"] {
            let rest = format!("<w:p><w:r><w:br type=\"{kind}\"/><w:t>b</w:t></w:r></w:p>");
            let model = rest.replace(" type", " w:type");
            let source = body(&format!("<w:p><w:r><w:t>a</w:t></w:r></w:p>{rest}"));
            assert_eq!(
                splice(&source, &[(0, edited), (1, &model)], &[0]),
                Some(body(&format!("{edited}{rest}")))
            );
        }
    }

    #[test]
    fn finds_page_and_column_breaks_outside_a_paragraphs_own_runs() {
        for own in [
            "<w:p><w:r><w:t>a</w:t><w:br w:type=\"page\"/></w:r></w:p>",
            "<w:p><w:r><w:br w:type=\"page\"></w:br></w:r></w:p>",
            "<w:p><w:r><w:br w:type='column'/></w:r></w:p>",
            "<w:p><!-- <w:hyperlink> --><?pi <w:sdt>?><w:r><w:br w:type=\"column\"/></w:r></w:p>",
            "<w:p><w:hyperlink><w:r><w:br/><w:br w:type=\"textWrapping\"/></w:r></w:hyperlink></w:p>",
            "<w:p><w:r><w:pict><w:txbxContent><w:p><w:r><w:br w:type=\"page\"/></w:r></w:p></w:txbxContent></w:pict></w:r></w:p>",
        ] {
            assert_eq!(breaks_on_own_runs(own), Some(true), "{own}");
        }
        for wrapper in [
            ("<w:hyperlink w:anchor=\"x\">", "</w:hyperlink>"),
            ("<w:smartTag w:element=\"x\">", "</w:smartTag>"),
            ("<w:customXml w:element=\"x\">", "</w:customXml>"),
            ("<w:sdt><w:sdtContent>", "</w:sdtContent></w:sdt>"),
            ("<w:ins w:id=\"1\">", "</w:ins>"),
            ("<w:del w:id=\"1\">", "</w:del>"),
            ("<w:fldSimple w:instr=\" PAGE \">", "</w:fldSimple>"),
            ("<w:dir w:val=\"rtl\">", "</w:dir>"),
            (
                "<mc:AlternateContent><mc:Choice Requires=\"w14\">",
                "</mc:Choice></mc:AlternateContent>",
            ),
        ] {
            for brk in ["<w:br w:type=\"page\"/>", "<w:br w:type=\"page\"></w:br>"] {
                let xml = format!("<w:p>{}<w:r>{brk}</w:r>{}</w:p>", wrapper.0, wrapper.1);
                assert_eq!(breaks_on_own_runs(&xml), Some(false), "{xml}");
            }
        }
        for stray in [
            "<w:p><w:r><mc:AlternateContent><mc:Fallback><w:pict><w:txbxContent><w:p><w:r><w:br w:type=\"page\"/></w:r></w:p></w:txbxContent></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>",
            "<x:p><x:r><x:br x:type=\"page\"/></x:r></x:p>",
            "<p><r><br type=\"column\"/></r></p>",
            "<w:body><w:br w:type=\"page\"/></w:body>",
        ] {
            assert_eq!(breaks_on_own_runs(stray), Some(false), "{stray}");
        }
    }

    #[test]
    fn a_part_with_a_break_outside_own_runs_keeps_unchanged_paragraphs_without_counting_breaks() {
        let wrappers: [(&str, &str); 7] = [
            ("<w:hyperlink w:anchor=\"x\">", "</w:hyperlink>"),
            ("<w:smartTag w:element=\"x\">", "</w:smartTag>"),
            ("<w:customXml w:element=\"x\">", "</w:customXml>"),
            ("<w:sdt><w:sdtContent>", "</w:sdtContent></w:sdt>"),
            (
                "<w:ins w:id=\"9\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">",
                "</w:ins>",
            ),
            ("<w:fldSimple w:instr=\" PAGE \">", "</w:fldSimple>"),
            ("<w:hyperlink w:anchor=\"y\">", "</w:hyperlink>"),
        ];
        let edited = "<w:p w14:paraId=\"0000000A\"><w:r><w:t>ax</w:t></w:r></w:p>";
        let next = "<w:p w14:paraId=\"0000000C\"><w:r><w:t>n</w:t></w:r></w:p>";
        let handed =
            "<w:p w14:paraId=\"0000000C\"><w:r><w:br w:type=\"page\"/><w:t>n</w:t></w:r></w:p>";
        for (index, (open, close)) in wrappers.into_iter().enumerate() {
            let brk = if index == 6 {
                "<w:br w:type=\"page\"></w:br>"
            } else {
                "<w:br w:type=\"page\"/>"
            };
            let wrapped = |inner: &str| {
                format!(
                    "<w:p w14:paraId=\"0000000B\">{open}<w:r>{inner}<w:t>b</w:t></w:r>{close}</w:p>"
                )
            };
            let kept = wrapped(brk);
            let source = format!(
                "{ROOT}<w:body><w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t></w:r></w:p>{kept}{next}</w:body></w:document>"
            );
            let projected = wrapped("");
            let spliced = splice(&source, &[(0, edited), (1, &projected), (2, handed)], &[0])
                .unwrap_or_else(|| panic!("{open}: no splice"));
            assert_eq!(
                spliced,
                source.replace(
                    "<w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t></w:r></w:p>",
                    edited
                ),
                "{open}"
            );
        }
        let own = format!(
            "{ROOT}<w:body><w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t></w:r></w:p><w:p w14:paraId=\"0000000B\"><w:r><w:t>b</w:t><w:br w:type=\"page\"/></w:r></w:p>{next}</w:body></w:document>"
        );
        let moved = "<w:p w14:paraId=\"0000000B\"><w:r><w:t>b</w:t></w:r></w:p>";
        assert_eq!(
            splice(&own, &[(0, edited), (1, moved), (2, handed)], &[0]),
            Some(own.replace(
                "<w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t></w:r></w:p>",
                edited
            ))
        );
    }

    /// Saves `source` through each of the three splice paths with `written` as the model's
    /// paragraphs and `patched` as the precise patches of the changed ones.
    fn splice_paths(
        source: &str,
        written: &[(u32, &str)],
        changed: &[u32],
        removed: &[u32],
        patched: &[(u32, &str)],
    ) -> [Option<String>; 3] {
        let mut recorded = RecordedParagraphs::default();
        for (ordinal, xml) in written {
            recorded.written.insert(*ordinal, (*xml).to_owned());
            recorded.order.push(Some(*ordinal));
        }
        let body: String = written.iter().map(|(_, xml)| *xml).collect();
        let serialized = format!("{SERIALIZED_ROOT}<w:body>{body}</w:body></w:document>");
        let part = S13SplicedPart {
            breaks: None,
            format_only: Vec::new(),
            part: "word/document.xml".to_owned(),
            sha256: String::new(),
            paragraphs: written.iter().map(|(ordinal, _)| *ordinal).collect(),
            changed: changed.to_vec(),
            inserted: Vec::new(),
            removed: removed.to_vec(),
            paragraph_patches: Vec::new(),
            legacy_paragraphs: Vec::new(),
            replaced: Vec::new(),
            table_patches: Vec::new(),
            stayed: Vec::new(),
        };
        let patched: BTreeMap<u32, String> = patched
            .iter()
            .map(|(ordinal, xml)| (*ordinal, (*xml).to_owned()))
            .collect();
        let none = BTreeMap::new();
        [
            splice_story_part(
                source,
                &serialized,
                &recorded,
                &part,
                &none,
                &patched,
                &mut Vec::new(),
                no_comments(),
            ),
            replace_story_part(
                source,
                &serialized,
                &recorded,
                &part,
                &none,
                &patched,
                &mut Vec::new(),
                no_comments(),
            ),
            splice_source_direct(
                source,
                &serialized,
                &recorded,
                &part,
                &none,
                &patched,
                &mut Vec::new(),
            ),
        ]
    }

    #[test]
    fn a_patch_that_keeps_a_break_the_model_moved_on_keeps_the_part_as_before() {
        let source = format!(
            "{ROOT}<w:body><w:p w14:paraId=\"0000000B\"><w:hyperlink w:anchor=\"x\"><w:r><w:t>h</w:t></w:r></w:hyperlink><w:r><w:t>AB</w:t><w:br w:type=\"page\"/></w:r></w:p><w:p w14:paraId=\"0000000C\"><w:r><w:t>n</w:t></w:r></w:p></w:body></w:document>"
        );
        let patch = "<w:p w14:paraId=\"0000000B\"><w:hyperlink w:anchor=\"x\"><w:r><w:t>h</w:t></w:r></w:hyperlink><w:r><w:t>AxB</w:t><w:br w:type=\"page\"/></w:r></w:p>";
        let projected = "<w:p w14:paraId=\"0000000B\"><w:hyperlink w:anchor=\"x\"><w:r><w:t>h</w:t></w:r></w:hyperlink><w:r><w:t>AxB</w:t></w:r></w:p>";
        let handed =
            "<w:p w14:paraId=\"0000000C\"><w:r><w:br w:type=\"page\"/><w:t>n</w:t></w:r></w:p>";
        let mut spliced = 0;
        for (path, saved) in splice_paths(
            &source,
            &[(0, projected), (1, handed)],
            &[0],
            &[],
            &[(0, patch)],
        )
        .into_iter()
        .enumerate()
        {
            let Some(saved) = saved else { continue };
            spliced += 1;
            assert_eq!(
                saved.matches("w:type=\"page\"").count(),
                1,
                "path {path}: {saved}"
            );
            assert!(
                saved.contains("<w:p w14:paraId=\"0000000C\"><w:r><w:t>n</w:t></w:r></w:p>"),
                "path {path}: {saved}"
            );
        }
        assert!(spliced > 0);
    }

    #[test]
    fn a_patch_that_keeps_a_break_the_model_lost_keeps_the_part_as_before() {
        let source = format!(
            "{ROOT}<w:body><w:p w14:paraId=\"0000000B\"><w:r><w:t>AC</w:t><w:br w:type=\"page\"/></w:r></w:p><w:p w14:paraId=\"0000000C\"><w:r><w:t>N</w:t></w:r></w:p></w:body></w:document>"
        );
        let patch = "<w:p w14:paraId=\"0000000B\"><w:r><w:t>AC</w:t><w:br w:type=\"page\"/><w:t>N</w:t></w:r></w:p>";
        let projected = "<w:p w14:paraId=\"0000000B\"><w:r><w:t>ACN</w:t></w:r></w:p>";
        let mut spliced = 0;
        for (path, saved) in splice_paths(&source, &[(0, projected)], &[0], &[1], &[(0, patch)])
            .into_iter()
            .enumerate()
        {
            let Some(saved) = saved else { continue };
            spliced += 1;
            assert!(saved.contains(patch), "path {path}: {saved}");
        }
        assert!(spliced > 0);
    }

    #[test]
    fn a_break_lost_from_a_paragraph_the_model_cannot_place_it_in_stays() {
        let kept = "<w:p w14:paraId=\"0000000B\"><w:hyperlink w:anchor=\"x\"><w:r><w:t>h</w:t></w:r></w:hyperlink><w:r><w:t>A</w:t><w:br w:type=\"page\"/></w:r></w:p>";
        let source = format!(
            "{ROOT}<w:body><w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t></w:r></w:p>{kept}</w:body></w:document>"
        );
        let edited = "<w:p w14:paraId=\"0000000A\"><w:r><w:t>ax</w:t></w:r></w:p>";
        let dropped = "<w:p w14:paraId=\"0000000B\"><w:hyperlink w:anchor=\"x\"><w:r><w:t>h</w:t></w:r></w:hyperlink><w:r><w:t>A</w:t></w:r></w:p>";
        let saved = splice(&source, &[(0, edited), (1, dropped)], &[0]).expect("saved");
        assert!(saved.contains(kept), "{saved}");
    }

    #[test]
    fn a_gained_break_is_inserted_into_the_source_paragraph() {
        let edited = "<w:p w14:paraId=\"0000000A\"><w:r><w:t>ax</w:t></w:r></w:p>";
        let source_of = |next: &str| {
            format!(
                "{ROOT}<w:body><w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t></w:r></w:p>{next}</w:body></w:document>"
            )
        };
        let vertical = "<w:p w14:paraId=\"0000000B\"><w:pPr><w:textDirection w:val=\"tbRl\"/></w:pPr><w:r><w:t>b</w:t></w:r></w:p>";
        let gained = "<w:p w14:paraId=\"0000000B\"><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:br w:type=\"page\"/><w:br w:type=\"column\"/><w:t>b</w:t></w:r></w:p>";
        let expected = vertical.replace(
            "</w:pPr>",
            "</w:pPr><w:r><w:br w:type=\"page\"/></w:r><w:r><w:br w:type=\"column\"/></w:r>",
        );
        let mut spliced = 0;
        for saved in splice_paths(
            &source_of(vertical),
            &[(0, edited), (1, gained)],
            &[0],
            &[],
            &[],
        )
        .into_iter()
        .flatten()
        {
            spliced += 1;
            assert!(saved.contains(&expected), "{saved}");
            assert_eq!(saved.matches("w:type=\"page\"").count(), 1, "{saved}");
        }
        assert!(spliced > 0);
        for properties in [
            "<w:pPr><w:pStyle w:val=\"Heading1\"/><w:rPr><w:b/><w:color w:val=\"FF0000\"/></w:rPr></w:pPr>",
            "<w:pPr><mc:AlternateContent><mc:Choice Requires=\"w14\"><w:jc w:val=\"center\"/></mc:Choice><mc:Fallback><w:jc w:val=\"left\"/></mc:Fallback></mc:AlternateContent><w:spacing w:after=\"0\"/></w:pPr>",
            "<w:pPr/>",
        ] {
            let next =
                format!("<w:p w14:paraId=\"0000000B\">{properties}<w:r><w:t>b</w:t></w:r></w:p>");
            let projected = format!(
                "<w:p w14:paraId=\"0000000B\">{properties}<w:r><w:br w:type=\"page\"/><w:t>b</w:t></w:r></w:p>"
            );
            let expected = format!(
                "<w:p w14:paraId=\"0000000B\">{properties}<w:r><w:br w:type=\"page\"/></w:r><w:r><w:t>b</w:t></w:r></w:p>"
            );
            let saved =
                splice(&source_of(&next), &[(0, edited), (1, &projected)], &[0]).expect(properties);
            assert!(saved.contains(&expected), "{properties}: {saved}");
            assert_eq!(saved.matches("w:type=\"page\"").count(), 1, "{properties}");
        }
        let source = source_of("<w:p w14:paraId=\"0000000B\"><w:r><w:t>b</w:t></w:r></w:p>");
        let trailing =
            "<w:p w14:paraId=\"0000000B\"><w:r><w:t>b</w:t><w:br w:type=\"page\"/></w:r></w:p>";
        assert_eq!(
            splice(&source, &[(0, edited), (1, trailing)], &[0]),
            Some(source.replace("<w:t>a</w:t>", "<w:t>ax</w:t>"))
        );
    }

    #[test]
    fn a_gained_break_is_found_behind_the_page_marker_and_put_into_an_empty_paragraph() {
        let edited = "<w:p w14:paraId=\"0000000A\"><w:r><w:t>ax</w:t></w:r></w:p>";
        let page = "<w:r><w:br w:type=\"page\"/></w:r>";
        let marker = "<w:lastRenderedPageBreak/>";
        for (next, projected, expected) in [
            (
                format!("<w:p w14:paraId=\"0000000B\"><w:r>{marker}<w:t>b</w:t></w:r></w:p>"),
                format!(
                    "<w:p w14:paraId=\"0000000B\"><w:r>{marker}<w:br w:type=\"page\"/></w:r><w:r><w:t>b</w:t></w:r></w:p>"
                ),
                format!("<w:p w14:paraId=\"0000000B\">{page}<w:r>{marker}<w:t>b</w:t></w:r></w:p>"),
            ),
            (
                "<w:p w14:paraId=\"0000000B\"/>".to_owned(),
                format!("<w:p w14:paraId=\"0000000B\">{page}</w:p>"),
                format!("<w:p w14:paraId=\"0000000B\">{page}</w:p>"),
            ),
        ] {
            let source = format!(
                "{ROOT}<w:body><w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t></w:r></w:p>{next}</w:body></w:document>"
            );
            assert_eq!(
                splice(&source, &[(0, edited), (1, &projected)], &[0]),
                Some(
                    source
                        .replace("<w:t>a</w:t>", "<w:t>ax</w:t>")
                        .replace(&next, &expected)
                ),
                "{next}"
            );
        }
    }

    #[test]
    fn a_gained_break_goes_before_whatever_the_source_paragraph_starts_with() {
        let edited = "<w:p w14:paraId=\"0000000A\"><w:r><w:t>ax</w:t></w:r></w:p>";
        let revision = "w:id=\"1\" w:author=\"A\"";
        let run = "<w:r><w:t>b</w:t></w:r>";
        for first in [
            "<w:bookmarkStart w:id=\"1\" w:name=\"m\"/>".to_owned(),
            "<w:bookmarkEnd w:id=\"1\"/>".to_owned(),
            "<w:commentRangeStart w:id=\"1\"/>".to_owned(),
            "<w:commentRangeEnd w:id=\"1\"/>".to_owned(),
            "<w:proofErr w:type=\"spellStart\"/>".to_owned(),
            "<w:permStart w:id=\"1\" w:edGrp=\"everyone\"/>".to_owned(),
            format!("<w:hyperlink w:anchor=\"m\">{run}</w:hyperlink>"),
            format!("<w:ins {revision}>{run}</w:ins>"),
            format!("<w:del {revision}><w:r><w:delText>b</w:delText></w:r></w:del>"),
            format!("<w:moveFrom {revision}>{run}</w:moveFrom>"),
            format!("<w:moveTo {revision}>{run}</w:moveTo>"),
            format!("<w:sdt><w:sdtContent>{run}</w:sdtContent></w:sdt>"),
            format!("<w:fldSimple w:instr=\" PAGE \">{run}</w:fldSimple>"),
            format!("<w:smartTag w:element=\"e\">{run}</w:smartTag>"),
        ] {
            for properties in ["", "<w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr>"] {
                let source = format!(
                    "{ROOT}<w:body><w:p w14:paraId=\"0000000A\"><w:r><w:t>a</w:t></w:r></w:p><w:p w14:paraId=\"0000000B\">{properties}{first}{run}</w:p></w:body></w:document>"
                );
                let written = format!(
                    "<w:p w14:paraId=\"0000000B\">{properties}<w:r><w:br w:type=\"page\"/></w:r><w:r><w:br w:type=\"column\"/></w:r>{first}{run}</w:p>"
                );
                let kept = format!("<w:p w14:paraId=\"0000000B\">{properties}{first}{run}</w:p>");
                let saved = splice(&source, &[(0, edited), (1, &written)], &[0]).expect(&first);
                assert_eq!(
                    saved,
                    source
                        .replace("<w:t>a</w:t>", "<w:t>ax</w:t>")
                        .replace(&kept, &written),
                    "{first}"
                );
            }
        }
    }

    #[test]
    fn a_break_in_front_of_a_table_is_not_written_behind_it() {
        let lone = "<w:p w14:paraId=\"0000000A\"><w:r><w:br w:type=\"page\"/></w:r></w:p>";
        let edited = "<w:p w14:paraId=\"0000000A\"><w:r><w:t>x</w:t></w:r></w:p>";
        let refilled =
            "<w:p w14:paraId=\"0000000A\"><w:r><w:br w:type=\"page\"/><w:t>x</w:t></w:r></w:p>";
        let cell = "<w:p w14:paraId=\"0000000C\"><w:r><w:t>c</w:t></w:r></w:p>";
        let table = format!("<w:tbl><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>");
        let gained = "<w:r><w:br w:type=\"page\"/></w:r>";
        let text = "<w:r><w:t>b</w:t></w:r>";
        let marker = "<w:lastRenderedPageBreak/>";
        let start = "<w:p w14:paraId=\"0000000B\">";
        let bookmark = "<w:bookmarkStart w:id=\"1\" w:name=\"m\"/>";
        for (next, written) in [
            (
                "<w:p w14:paraId=\"0000000B\"/>".to_owned(),
                format!("{start}{gained}</w:p>"),
            ),
            (
                format!("{start}<w:r>{marker}<w:t>b</w:t></w:r></w:p>"),
                format!("{start}<w:r>{marker}<w:br w:type=\"page\"/></w:r>{text}</w:p>"),
            ),
            (
                format!("{start}{bookmark}{text}</w:p>"),
                format!("{start}{gained}{bookmark}{text}</w:p>"),
            ),
        ] {
            let source = format!("{ROOT}<w:body>{lone}{table}{next}</w:body></w:document>");
            for front in [edited, refilled] {
                assert_eq!(
                    splice(&source, &[(0, front), (1, cell), (2, &written)], &[0]),
                    Some(source.replace(lone, front)),
                    "{next}"
                );
            }
            for saved in splice_paths(&source, &[(1, cell), (2, &written)], &[], &[0], &[]) {
                assert_eq!(saved.unwrap(), source.replace(lone, ""), "{next}");
            }
            let second = lone.replace("0000000A", "0000000D");
            let both = format!("{ROOT}<w:body>{lone}{table}{second}{next}</w:body></w:document>");
            let page = "<w:br w:type=\"page\"/>";
            let two = written.replace(page, &page.repeat(2));
            let texts = [(0, edited), (1, cell), (3, two.as_str())];
            for saved in splice_paths(&both, &texts, &[0], &[2], &[(0, edited)]) {
                let kept = both.replace(&second, "").replace(lone, edited);
                assert_eq!(saved.unwrap(), kept, "{next}");
            }
            let direct = format!("{ROOT}<w:body>{lone}{next}</w:body></w:document>");
            let saved = splice(&direct, &[(0, edited), (1, &written)], &[0]).expect(&next);
            assert!(saved.contains(&format!("{start}{gained}")), "{saved}");
        }
    }

    #[test]
    fn rewrites_an_unchanged_paragraph_only_when_it_gains_note_numbers() {
        let numbers = [
            ("", 0, 0),
            ("<w:footnoteRef/>", 1, 0),
            ("<w:footnoteRef/><w:footnoteRef/>", 2, 0),
            ("<w:endnoteRef/>", 0, 1),
            ("<w:endnoteRef/><w:endnoteRef/>", 0, 2),
            ("<w:footnoteRef/><w:endnoteRef/>", 1, 1),
        ];
        for (source_numbers, source_footnotes, source_endnotes) in numbers {
            let source = body(&format!(
                "<w:p w:rsidR=\"00AB12CD\"><w:r>{source_numbers}<w:t>x</w:t></w:r></w:p>"
            ));
            for (written_numbers, written_footnotes, written_endnotes) in numbers {
                let written = format!("<w:p><w:r>{written_numbers}<w:t>x</w:t></w:r></w:p>");
                let expected =
                    if written_footnotes > source_footnotes || written_endnotes > source_endnotes {
                        body(&written)
                    } else {
                        source.clone()
                    };
                assert_eq!(
                    splice(&source, &[(0, &written)], &[]),
                    Some(expected),
                    "source: {source_numbers}, written: {written_numbers}"
                );
            }
        }
    }

    #[test]
    fn rewrites_an_unchanged_paragraph_whose_revision_or_note_ids_differ() {
        let root = ROOT.replace(
            "<w:document ",
            "<w:document xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" ",
        );
        let source = format!(
            "{root}<w:body><w:p><w:hyperlink r:id=\"rId4\"><w:ins w:id=\"7\"><w:r><w:t>x</w:t></w:r></w:ins></w:hyperlink><w:r><w:footnoteReference w:id=\"2\"/></w:r></w:p></w:body></w:document>"
        );
        for other in [
            "<w:p><w:hyperlink r:id=\"rId4\"><w:ins w:id=\"8\"><w:r><w:t>x</w:t></w:r></w:ins></w:hyperlink><w:r><w:footnoteReference w:id=\"2\"/></w:r></w:p>",
            "<w:p><w:hyperlink r:id=\"rId4\"><w:ins w:id=\"7\"><w:r><w:t>x</w:t></w:r></w:ins></w:hyperlink><w:r><w:footnoteReference w:id=\"3\"/></w:r></w:p>",
        ] {
            let spliced = splice(&source, &[(0, other)], &[]);
            assert!(spliced.is_some_and(|xml| xml.contains(other)), "{other}");
        }
        let same = "<w:p><w:hyperlink r:id=\"rId9\"><w:ins w:id=\"7\"><w:r><w:t>x</w:t></w:r></w:ins></w:hyperlink><w:r><w:footnoteReference w:id=\"2\"/></w:r></w:p>";
        assert_eq!(splice(&source, &[(0, same)], &[]), Some(source.clone()));
        let fewer = "<w:p><w:hyperlink r:id=\"rId4\"><w:r><w:t>x</w:t></w:r></w:hyperlink></w:p>";
        assert_eq!(splice(&source, &[(0, fewer)], &[]), Some(source.clone()));
    }

    #[test]
    fn patches_written_and_assigned_paragraph_ids_into_kept_paragraphs() {
        let source = format!(
            "{ROOT}<w:body><w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r></w:p></w:body></w:document>"
        );
        let patch = |source: &str| {
            splice_around(
                source,
                &[(
                    0,
                    "<w:p w14:paraId=\"1234ABCD\"><w:r><w:t>a</w:t></w:r></w:p>",
                )],
                &[],
                &[(1, "0BCD1234")],
                ("", "<w:p><w:r><w:t>b</w:t></w:r></w:p>"),
            )
        };
        let spliced = patch(&source).expect("spliced");
        let occurrences = paragraph_occurrences(&spliced).expect("occurrences");
        assert_eq!(occurrences[0].para_id.as_deref(), Some("1234ABCD"));
        assert_eq!(occurrences[1].para_id.as_deref(), Some("0BCD1234"));
        assert!(spliced.starts_with(ROOT));
        assert!(spliced.contains("<w:r><w:t>a</w:t></w:r></w:p><w:p "));

        let undeclared = source.replace(ROOT, W_ONLY_ROOT);
        assert_eq!(patch(&undeclared), None);
    }

    #[test]
    fn patches_the_root_when_a_rewritten_paragraph_needs_a_paragraph_id_declaration() {
        let source = concat!(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>",
            "<w:p><w:r><w:t>a</w:t></w:r></w:p>",
            "</w:body></w:document>"
        );
        let rewritten = "<w:p w14:paraId=\"1234ABCD\"><w:r><w:t>new</w:t></w:r></w:p>";
        assert_eq!(
            splice(source, &[(0, rewritten)], &[0]),
            Some(
                source
                    .replace(W_ONLY_ROOT, &patched_w_only_root())
                    .replace("<w:p><w:r><w:t>a</w:t></w:r></w:p>", rewritten)
            )
        );
        assert_eq!(
            splice(source, &[(0, "<w:p><w:r><w:t>new</w:t></w:r></w:p>")], &[0]),
            Some(source.replace("<w:t>a</w:t>", "<w:t>new</w:t>"))
        );
    }

    #[test]
    fn namespace_aliases_keep_replaced_and_inserted_paragraphs_byte_for_byte() {
        let first = "<w:p w:rsidR=\"00112233\"><w:r w:rsidR=\"00223344\"><w:rPr><w:lang w:val=\"en-CA\"/></w:rPr><w:t>First words</w:t></w:r></w:p>";
        let last = "<w:p w:rsidR=\"00334455\"><w:proofErr w:type=\"spellStart\"/><w:r><w:rPr><w:color w:val=\"auto\"/></w:rPr><w:t>Retained words</w:t></w:r><w:proofErr w:type=\"spellEnd\"/></w:p>";
        let edited = first.replace("First words", "Changed words");
        let new = "<w:p w14:paraId=\"00000001\"><w:r><w:t>Inserted</w:t></w:r></w:p>";
        for declarations in [
            format!("xmlns:ve=\"{MC_NAMESPACE}\""),
            format!("xmlns:ve=\"{MC_NAMESPACE}\" xmlns:v=\"urn:schemas-microsoft-com:vml\" ve:Ignorable='v'"),
            format!("xmlns:ve=\"{MC_NAMESPACE}\" xmlns:mc=\"{MC_NAMESPACE}\""),
            "xmlns:draw=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\" xmlns:legacy=\"urn:schemas-microsoft-com:office:word\"".to_owned(),
            "xmlns=\"http://schemas.microsoft.com/office/tasks/2019/documenttasks\"".to_owned(),
        ] {
            let root = format!("<w:document xmlns:w=\"{W_NAMESPACE}\" {declarations}>");
            let source = format!("{root}<w:body>{first}{last}</w:body></w:document>");
            assert_eq!(
                splice(&source, &[(0, &edited), (1, last)], &[0]),
                Some(source.replace(first, &edited))
            );
            let inserted = splice_written(
                &source,
                &[(Some(0), first), (None, new), (Some(1), last)],
                Edit {
                    inserted: &[S13SpliceAnchor::After(0)],
                    ..Edit::default()
                },
                &[],
                ("", ""),
            )
            .expect("namespace aliases splice");
            assert!(inserted.contains(&format!("<w:body>{first}{new}{last}</w:body>")));
            let kept_declarations = declarations.replace("ve:Ignorable='v'", "ve:Ignorable='v w14'");
            assert!(inserted.contains(&kept_declarations));
            assert!(crate::xml::reads_as_written(inserted.as_bytes()));
            assert_eq!(
                splice(&inserted, &[(0, first), (1, new), (2, last)], &[]),
                Some(inserted.clone())
            );
        }
    }

    #[test]
    fn root_prefix_patches_reuse_the_mc_namespace_and_declare_it_once() {
        let serialized = SERIALIZED_ROOT;
        for prefixes in [BTreeSet::from(["w14"]), BTreeSet::from(["mc", "w14"])] {
            let patched = root_with_prefixes(W_ONLY_ROOT, serialized, &prefixes).unwrap();
            assert_eq!(patched, patched_w_only_root());
            assert!(crate::xml::reads_as_written(
                patched.replace('>', "/>").as_bytes()
            ));
        }
        let root = format!(
            "<w:document xmlns:w=\"{W_NAMESPACE}\" xmlns:ve=\"{MC_NAMESPACE}\" ve:Ignorable=''>"
        );
        let patched = root_with_prefixes(&root, serialized, &BTreeSet::from(["w14"])).unwrap();
        assert_eq!(
            patched,
            root.replace("ve:Ignorable=''", "ve:Ignorable='w14'")
                .replace('>', &format!(" xmlns:w14=\"{W14_NAMESPACE}\">"))
        );
        assert!(!patched.contains("xmlns:mc="));
    }

    #[test]
    fn a_prefix_declared_on_one_element_does_not_cover_its_siblings() {
        assert_eq!(
            required_prefixes("<w:p><w:r><a:x xmlns:a=\"urn:a\"><a:y/></a:x><a:z/></w:r></w:p>"),
            Some(BTreeSet::from(["a", "w"]))
        );
        assert_eq!(
            required_prefixes("<w:p xmlns:w=\"urn:w\"><w:r xml:space=\"preserve\"/></w:p>"),
            Some(BTreeSet::new())
        );
    }

    #[test]
    fn a_comment_range_moved_across_tabs_rewrites_the_paragraph() {
        let source = format!(
            "{ROOT}<w:body><w:p><w:commentRangeStart w:id=\"1\"/><w:r><w:tab/><w:tab/></w:r><w:commentRangeEnd w:id=\"1\"/><w:r><w:commentReference w:id=\"1\"/></w:r></w:p></w:body></w:document>"
        );
        let narrowed = "<w:p><w:r><w:tab/></w:r><w:commentRangeStart w:id=\"1\"/><w:r><w:tab/></w:r><w:commentRangeEnd w:id=\"1\"/><w:r><w:commentReference w:id=\"1\"/></w:r></w:p>";
        assert!(splice(&source, &[(0, narrowed)], &[]).is_some_and(|xml| xml.contains(narrowed)));
        let tabs = "<w:p><w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"720\"/></w:tabs></w:pPr><w:commentRangeStart w:id=\"1\"/><w:r><w:tab/><w:tab/></w:r><w:commentRangeEnd w:id=\"1\"/><w:r><w:commentReference w:id=\"1\"/></w:r></w:p>";
        assert_eq!(splice(&source, &[(0, tabs)], &[]), Some(source.clone()));
    }

    #[test]
    fn a_paragraph_with_an_equation_is_not_kept_stale_or_rewritten() {
        let math = "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x</m:t></m:r></m:oMath>";
        let source = format!(
            "{ROOT}<w:body><w:p><w:commentRangeStart w:id=\"1\"/>{math}{math}<w:commentRangeEnd w:id=\"1\"/><w:r><w:commentReference w:id=\"1\"/></w:r></w:p></w:body></w:document>"
        );
        let narrowed = format!(
            "<w:p>{math}<w:commentRangeStart w:id=\"1\"/>{math}<w:commentRangeEnd w:id=\"1\"/><w:r><w:commentReference w:id=\"1\"/></w:r></w:p>"
        );
        assert_eq!(splice(&source, &[(0, narrowed.as_str())], &[]), None);
    }

    #[test]
    fn refuses_rewriting_a_paragraph_with_field_characters_however_they_are_spelled() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First</w:t></w:r></w:p>";
        let closing = "<w:p><w:r><w:t>Second</w:t></w:r><w:r><w:fldChar w:fldCharType=\"e&#110;d\"/></w:r></w:p>";
        let after = "<w:p><w:r><w:t>After</w:t></w:r></w:p>";
        let source = format!("{ROOT}<w:body>{opening}{closing}{after}</w:body></w:document>");
        let written_opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let written_closing = "<w:p><w:r><w:t>Second, edited</w:t></w:r></w:p>";
        assert_eq!(
            splice(
                &source,
                &[(0, written_opening), (1, written_closing), (2, after)],
                &[1]
            ),
            None
        );
        let aliased = source
            .replacen(
                "<w:body>",
                "<w:body xmlns:x=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">",
                1,
            )
            .replace("<w:fldChar", "<x:fldChar");
        let edited_after = "<w:p><w:r><w:t>After, edited</w:t></w:r></w:p>";
        assert_eq!(
            splice(
                &aliased,
                &[
                    (0, written_opening),
                    (1, written_closing),
                    (2, edited_after)
                ],
                &[2]
            ),
            None
        );
        let field = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let source = format!("{ROOT}<w:body>{field}</w:body></w:document>");
        assert_eq!(splice(&source, &[(0, field)], &[0]), None);
    }

    #[test]
    fn ranges_across_paragraphs_keep_their_ends() {
        let opening =
            "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"a\"/><w:r><w:t>a</w:t></w:r></w:p>";
        let inside = "<w:p><w:r><w:t>b</w:t></w:r></w:p>";
        let closing = "<w:p><w:r><w:t>c</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>";
        let source = format!("{ROOT}<w:body>{opening}{inside}{closing}</w:body></w:document>");
        let rewrite = |xml: &str| xml.replace("</w:p>", "<w:r/></w:p>");
        let edited_inside = "<w:p><w:bookmarkStart w:id=\"2\" w:name=\"b\"/><w:r><w:t>b, edited</w:t></w:r><w:bookmarkEnd w:id=\"2\"/></w:p>";
        assert_eq!(
            splice(
                &source,
                &[
                    (0, rewrite(opening).as_str()),
                    (1, edited_inside),
                    (2, rewrite(closing).as_str())
                ],
                &[1]
            ),
            Some(format!(
                "{ROOT}<w:body>{opening}{edited_inside}{closing}</w:body></w:document>"
            ))
        );
        let edited_closing =
            "<w:p><w:r><w:t>c, edited</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>";
        assert_eq!(
            splice(
                &source,
                &[(0, opening), (1, inside), (2, edited_closing)],
                &[2]
            ),
            Some(format!(
                "{ROOT}<w:body>{opening}{inside}{edited_closing}</w:body></w:document>"
            ))
        );
        let crossed = "<w:p><w:bookmarkEnd w:id=\"3\"/><w:r><w:t>b</w:t></w:r><w:bookmarkStart w:id=\"3\" w:name=\"c\"/></w:p>";
        assert_eq!(
            splice(&source, &[(0, opening), (1, crossed), (2, closing)], &[1]),
            None
        );
    }

    /// Splices an edit to either end of a pair spanning two paragraphs, `start` in the first and
    /// `end` in the second, written with the marker kept or dropped, giving each result beside
    /// the part with only that paragraph replaced. Asserts first that an edit to a third paragraph
    /// keeps both ends.
    fn rewrite_one_end(start: &str, end: &str, keep: bool) -> [(Option<String>, String); 2] {
        let opening = format!("<w:p>{start}<w:r><w:t>a</w:t></w:r></w:p>");
        let closing = format!("<w:p><w:r><w:t>b</w:t></w:r>{end}</w:p>");
        let outside = "<w:p><w:r><w:t>c</w:t></w:r></w:p>";
        let part = |paragraphs: [&str; 3]| body(&paragraphs.concat());
        let source = part([&opening, &closing, outside]);
        let edited = |xml: &str| xml.replace("</w:t>", ", edited</w:t>");
        let outside_edited = edited(outside);
        assert_eq!(
            splice(
                &source,
                &[(0, &opening), (1, &closing), (2, &outside_edited)],
                &[2]
            ),
            Some(part([&opening, &closing, &outside_edited])),
            "{start} {end}"
        );
        let drop = |xml: String, marker: &str| if keep { xml } else { xml.replace(marker, "") };
        let opening_edited = drop(edited(&opening), start);
        let closing_edited = drop(edited(&closing), end);
        [
            (
                splice(
                    &source,
                    &[(0, &opening_edited), (1, &closing), (2, outside)],
                    &[0],
                ),
                part([&opening_edited, &closing, outside]),
            ),
            (
                splice(
                    &source,
                    &[(0, &opening), (1, &closing_edited), (2, outside)],
                    &[1],
                ),
                part([&opening, &closing_edited, outside]),
            ),
        ]
    }

    /// Asserts that a paragraph holding `start` or `end` of a pair spanning two paragraphs is
    /// rewritten alone when its written XML keeps the marker, and not when it drops it.
    fn rewrites_one_end_only_with_its_marker(start: &str, end: &str) {
        for (spliced, part) in rewrite_one_end(start, end, true) {
            assert_eq!(spliced, Some(part), "{start} {end}");
        }
        for (spliced, _) in rewrite_one_end(start, end, false) {
            assert_eq!(spliced, None, "{start} {end}");
        }
    }

    #[test]
    fn a_bookmark_across_paragraphs_is_rewritten_at_one_end_that_keeps_it() {
        rewrites_one_end_only_with_its_marker(
            "<w:bookmarkStart w:id=\"1\" w:name=\"b\"/>",
            "<w:bookmarkEnd w:id=\"1\"/>",
        );
    }

    #[test]
    fn a_comment_range_across_paragraphs_is_rewritten_at_one_end_that_keeps_it() {
        rewrites_one_end_only_with_its_marker(
            "<w:commentRangeStart w:id=\"1\"/>",
            "<w:commentRangeEnd w:id=\"1\"/><w:r><w:commentReference w:id=\"1\"/></w:r>",
        );
    }

    #[test]
    fn a_permission_across_paragraphs_is_rewritten_at_one_end_that_keeps_it() {
        rewrites_one_end_only_with_its_marker(
            "<w:permStart w:id=\"1\" w:edGrp=\"everyone\"/>",
            "<w:permEnd w:id=\"1\"/>",
        );
    }

    #[test]
    fn a_custom_xml_range_across_paragraphs_is_rewritten_at_one_end_that_keeps_it() {
        rewrites_one_end_only_with_its_marker(
            "<w:customXmlInsRangeStart w:id=\"1\" w:author=\"A\"/>",
            "<w:customXmlInsRangeEnd w:id=\"1\"/>",
        );
    }

    #[test]
    fn a_new_local_pair_cannot_duplicate_a_range_in_retained_tracked_changes() {
        let opening = "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"crossing\"/><w:ins w:id=\"3\" w:author=\"A\"><w:bookmarkStart w:id=\"2\" w:name=\"retained\"/><w:r><w:t>a</w:t></w:r><w:bookmarkEnd w:id=\"2\"/></w:ins></w:p>";
        let written_opening = "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"crossing\"/><w:ins w:id=\"3\" w:author=\"A\"><w:r><w:t>a</w:t></w:r></w:ins></w:p>";
        let closing = "<w:p><w:r><w:t>b</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>";
        let rebuilt = "<w:p><w:bookmarkStart w:id=\"2\" w:name=\"added\"/><w:r><w:t>b, edited</w:t></w:r><w:bookmarkEnd w:id=\"2\"/><w:bookmarkEnd w:id=\"1\"/></w:p>";
        assert_whole_part_fallback(
            &body(&format!("{opening}{closing}")),
            &[(Some(0), written_opening), (Some(1), rebuilt)],
            Edit {
                changed: &[1],
                ..Edit::default()
            },
        );
        let source = body(&format!("{opening}{closing}"));
        assert_eq!(splice(&source, &[(1, rebuilt)], &[1]), None);
        assert_eq!(
            splice(&source, &[(0, written_opening), (1, rebuilt)], &[0, 1]),
            Some(body(&format!("{written_opening}{rebuilt}")))
        );
    }

    #[test]
    fn an_added_same_id_pair_cannot_cancel_out_of_a_crossing_range() {
        for (start, end) in [
            (
                "<w:bookmarkStart w:id=\"1\" w:name=\"crossing\"/>",
                "<w:bookmarkEnd w:id=\"1\"/>",
            ),
            ("<w:permStart w:id=\"1\"/>", "<w:permEnd w:id=\"1\"/>"),
            (
                "<w:commentRangeStart w:id=\"1\"/>",
                "<w:commentRangeEnd w:id=\"1\"/>",
            ),
            (
                "<w:customXmlInsRangeStart w:id=\"1\"/>",
                "<w:customXmlInsRangeEnd w:id=\"1\"/>",
            ),
        ] {
            let opening = format!("<w:p>{start}<w:r><w:t>a</w:t></w:r></w:p>");
            let closing = format!("<w:p><w:r><w:t>b</w:t></w:r>{end}</w:p>");
            let source = body(&format!("{opening}{closing}"));
            for (ordinal, original) in [(0, &opening), (1, &closing)] {
                let rebuilt = original.replace("</w:p>", &format!("{start}{end}</w:p>"));
                assert_eq!(keeps_ranges(original, &rebuilt), Some(false), "{rebuilt}");
                let written = if ordinal == 0 {
                    [(0, rebuilt.as_str()), (1, closing.as_str())]
                } else {
                    [(0, opening.as_str()), (1, rebuilt.as_str())]
                };
                assert_eq!(splice(&source, &written, &[ordinal]), None, "{rebuilt}");
            }
        }
    }

    /// Splices `xml` as paragraph `changed` of the body holding `paragraphs`, both through the
    /// planned splice and through the direct one, giving each result.
    fn splice_both(paragraphs: &[&str], changed: u32, xml: &str) -> [Option<String>; 2] {
        let source = body(&paragraphs.concat());
        let mut written = paragraphs.to_vec();
        written[changed as usize] = xml;
        let numbered: Vec<(u32, &str)> = (0..).zip(written.iter().copied()).collect();
        let ordinals: Vec<u32> = numbered.iter().map(|&(ordinal, _)| ordinal).collect();
        let recorded = RecordedParagraphs {
            written: numbered
                .iter()
                .map(|&(ordinal, xml)| (ordinal, xml.to_owned()))
                .collect(),
            order: ordinals.iter().copied().map(Some).collect(),
            ..RecordedParagraphs::default()
        };
        let part = S13SplicedPart {
            breaks: None,
            format_only: Vec::new(),
            part: "word/document.xml".to_owned(),
            sha256: String::new(),
            paragraphs: ordinals,
            changed: vec![changed],
            inserted: Vec::new(),
            removed: Vec::new(),
            paragraph_patches: Vec::new(),
            legacy_paragraphs: Vec::new(),
            replaced: Vec::new(),
            table_patches: Vec::new(),
            stayed: Vec::new(),
        };
        [
            splice(&source, &numbered, &[changed]),
            splice_source_direct(
                &source,
                &body(&written.concat()),
                &recorded,
                &part,
                &BTreeMap::new(),
                &BTreeMap::from([(changed, xml.to_owned())]),
                &mut Vec::new(),
            ),
        ]
    }

    fn bookmarked(id: u32, text: &str) -> String {
        format!(
            "<w:p><w:bookmarkStart w:id=\"{id}\" w:name=\"{text}\"/><w:r><w:t>{text}</w:t></w:r>\
             <w:bookmarkEnd w:id=\"{id}\"/></w:p>"
        )
    }

    #[test]
    fn a_range_id_the_source_holds_twice_does_not_refuse_the_splice() {
        let first = bookmarked(4, "a");
        let third = bookmarked(4, "c");
        let edited = PLAIN.replace("Plain<", "Plain, edited<");
        let expected = body(&format!("{first}{edited}{third}"));
        for (route, spliced) in
            ["planned", "direct"]
                .into_iter()
                .zip(splice_both(&[&first, PLAIN, &third], 1, &edited))
        {
            let spliced = spliced.unwrap_or_else(|| panic!("{route}: refused"));
            assert!(spliced == expected, "{route}: not paragraph 2 alone");
            assert_eq!(spliced.matches("<w:bookmarkStart w:id=\"4\"").count(), 2);
            assert_eq!(spliced.matches("<w:bookmarkEnd w:id=\"4\"/>").count(), 2);
        }
    }

    #[test]
    fn a_splice_cannot_add_an_occurrence_of_a_range_id() {
        let first = bookmarked(4, "a");
        let third = bookmarked(4, "c");
        let reused = bookmarked(4, "b");
        for spliced in splice_both(&[&first, PLAIN, &third], 1, &reused) {
            assert!(spliced.is_none(), "a third pair of id 4 was spliced");
        }
        for spliced in splice_both(&[&first, PLAIN], 1, &reused) {
            assert!(spliced.is_none(), "a second pair of id 4 was spliced");
        }
    }

    #[test]
    fn a_range_added_by_an_edit_is_spliced_once() {
        let first = bookmarked(4, "a");
        let added = bookmarked(9, "b");
        let expected = body(&format!("{first}{added}"));
        for (route, spliced) in
            ["planned", "direct"]
                .into_iter()
                .zip(splice_both(&[&first, PLAIN], 1, &added))
        {
            assert!(
                spliced.as_ref() == Some(&expected),
                "{route}: added bookmark not spliced"
            );
        }
        let twice = format!("{added}{added}").replace("</w:p><w:p>", "");
        for spliced in splice_both(&[&first, PLAIN], 1, &twice) {
            assert!(spliced.is_none(), "an added id written twice was spliced");
        }
    }

    fn padded(text: &str) -> String {
        bookmarked(5, text).replace("w:id=\"5\"", "w:id=\"05\"")
    }

    #[test]
    fn a_splice_cannot_add_an_occurrence_of_a_range_id_spelled_another_way() {
        let first = padded("a");
        let third = padded("c");
        let reused = bookmarked(5, "b");
        for spliced in splice_both(&[&first, PLAIN, &third], 1, &reused) {
            assert!(spliced.is_none(), "a third pair of id 5 was spliced");
        }
    }

    #[test]
    fn a_range_written_again_in_another_spelling_is_spliced() {
        let first = padded("a");
        let second = padded("b");
        let respelled = bookmarked(5, "b");
        let expected = body(&format!("{first}{respelled}"));
        for (route, spliced) in
            ["planned", "direct"]
                .into_iter()
                .zip(splice_both(&[&first, &second], 1, &respelled))
        {
            assert!(
                spliced.as_ref() == Some(&expected),
                "{route}: respelled pair not spliced"
            );
        }
    }

    #[test]
    fn range_ids_too_large_to_read_exactly_are_told_apart_by_their_text() {
        let first = bookmarked(4, "a").replace("w:id=\"4\"", "w:id=\"9007199254740992\"");
        let added = bookmarked(4, "b").replace("w:id=\"4\"", "w:id=\"9007199254740993\"");
        let expected = body(&format!("{first}{added}"));
        for (route, spliced) in
            ["planned", "direct"]
                .into_iter()
                .zip(splice_both(&[&first, PLAIN], 1, &added))
        {
            assert!(
                spliced.as_ref() == Some(&expected),
                "{route}: a pair with another id not spliced"
            );
        }
    }

    #[test]
    fn a_proofing_mark_across_paragraphs_does_not_hold_back_rewriting_one_end() {
        for keep in [true, false] {
            for (spliced, part) in rewrite_one_end(
                "<w:proofErr w:type=\"spellStart\"/>",
                "<w:proofErr w:type=\"spellEnd\"/>",
                keep,
            ) {
                assert_eq!(spliced, Some(part), "{keep}");
            }
        }
    }

    #[test]
    fn a_move_is_not_rewritten_at_either_half() {
        for (spliced, _) in rewrite_one_end(
            "<w:moveFromRangeStart w:id=\"0\" w:name=\"m\" w:author=\"A\"/><w:moveFrom w:id=\"1\" w:author=\"A\"><w:r><w:delText>x</w:delText></w:r></w:moveFrom><w:moveFromRangeEnd w:id=\"0\"/>",
            "<w:moveToRangeStart w:id=\"2\" w:name=\"m\" w:author=\"A\"/><w:moveTo w:id=\"3\" w:author=\"A\"><w:r><w:t>x</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id=\"2\"/>",
            true,
        ) {
            assert_eq!(spliced, None);
        }
        let whole_move = "<w:p><w:moveFrom w:id=\"1\" w:author=\"A\"><w:r><w:delText>x</w:delText></w:r></w:moveFrom><w:moveTo w:id=\"3\" w:author=\"A\"><w:r><w:t>x</w:t></w:r></w:moveTo></w:p>";
        let source = format!("{ROOT}<w:body>{whole_move}</w:body></w:document>");
        let rewritten = "<w:p><w:del w:id=\"1\" w:author=\"A\"><w:r><w:delText>x</w:delText></w:r></w:del><w:ins w:id=\"3\" w:author=\"A\"><w:r><w:t>x, edited</w:t></w:r></w:ins></w:p>";
        assert_eq!(splice(&source, &[(0, rewritten)], &[0]), None);
    }

    #[test]
    fn an_end_written_with_another_id_is_not_rewritten_alone() {
        let opening =
            "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"b\"/><w:r><w:t>a</w:t></w:r></w:p>";
        let closing = "<w:p><w:r><w:t>b</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>";
        let renumbered = "<w:p><w:r><w:t>b, edited</w:t></w:r><w:bookmarkEnd w:id=\"2\"/></w:p>";
        assert_eq!(
            splice(
                &body(&format!("{opening}{closing}")),
                &[(0, opening), (1, renumbered)],
                &[1]
            ),
            None
        );
    }

    #[test]
    fn cell_paragraphs_holding_one_end_of_a_range_are_rewritten_alone() {
        let table = |cell: &str| {
            format!(
                "<w:tbl><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>"
            )
        };
        let opening = "<w:p w14:paraId=\"00000001\"><w:bookmarkStart w:id=\"0\" w:name=\"mark\"/><w:r><w:t>Intro</w:t></w:r></w:p>";
        let marked = "<w:p w14:paraId=\"00000002\"><w:r><w:t>Cell</w:t></w:r><w:bookmarkEnd w:id=\"0\"/></w:p>";
        let noted = "<w:p w14:paraId=\"00000003\"><w:commentRangeStart w:id=\"0\"/><w:r><w:t>Note</w:t></w:r></w:p>";
        let closing = "<w:p w14:paraId=\"00000004\"><w:r><w:t>Tail</w:t></w:r><w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r></w:p>";
        let edited = "<w:p w14:paraId=\"00000002\"><w:bookmarkStart w:id=\"7\" w:name=\"own\"/><w:r><w:t>Cell, edited</w:t></w:r><w:bookmarkEnd w:id=\"7\"/><w:bookmarkEnd w:id=\"0\"/></w:p>";
        let moved = "<w:p w14:paraId=\"00000003\"><w:r><w:t>No</w:t></w:r><w:commentRangeStart w:id=\"0\"/><w:r><w:t>te</w:t></w:r></w:p>";
        let part = |cell: &str| body(&format!("{opening}{}{closing}", table(cell)));
        assert_eq!(
            splice(
                &part(&format!("{marked}{noted}")),
                &[(0, opening), (1, edited), (2, moved), (3, closing)],
                &[1]
            ),
            Some(part(&format!("{edited}{moved}")))
        );
    }

    #[test]
    fn dropping_an_unpaired_proofing_mark_keeps_every_range_marker() {
        let first = "<w:p><w:bookmarkStart w:id=\"0\" w:name=\"mark\"/><w:permStart w:id=\"5\" w:edGrp=\"everyone\"/><w:commentRangeStart w:id=\"3\"/><w:r><w:t>One</w:t></w:r></w:p>";
        let second = "<w:p><w:r><w:t>Two</w:t></w:r><w:bookmarkEnd w:id=\"0\"/><w:proofErr w:type=\"spellStart\"/><w:r><w:t>teh</w:t></w:r></w:p>";
        let third = "<w:p><w:r><w:t>wrd</w:t></w:r><w:proofErr w:type=\"spellEnd\"/><w:permEnd w:id=\"5\"/><w:commentRangeEnd w:id=\"3\"/><w:r><w:commentReference w:id=\"3\"/></w:r></w:p>";
        let rewritten = "<w:p><w:r><w:t>Two, edited</w:t></w:r><w:bookmarkEnd w:id=\"0\"/><w:r><w:t>the</w:t></w:r></w:p>";
        let source = body(&format!("{first}{second}{third}"));
        let spliced =
            splice(&source, &[(0, first), (1, rewritten), (2, third)], &[1]).expect("spliced");
        assert_eq!(spliced, body(&format!("{first}{rewritten}{third}")));
        crate::parse_docx_s9_wire(&package(&spliced), Default::default()).expect("parses");
        let markers = |xml: &str| -> Vec<String> {
            tags(xml)
                .unwrap()
                .into_iter()
                .filter(|tag| {
                    ["w:bookmark", "w:commentRange", "w:perm"]
                        .iter()
                        .any(|kind| tag.name.starts_with(kind))
                })
                .map(|tag| xml[tag.range].to_owned())
                .collect()
        };
        assert_eq!(markers(&spliced), markers(&source));
    }

    #[test]
    fn saving_an_edit_to_a_cell_paragraph_that_ends_a_bookmark_keeps_every_other_byte() {
        let marked = "<w:p w14:paraId=\"00000002\"><w:r><w:t>Cell</w:t></w:r><w:bookmarkEnd w:id=\"0\"/></w:p>";
        let source = body(&format!(
            "<w:p w14:paraId=\"00000001\"><w:bookmarkStart w:id=\"0\" w:name=\"mark\"/><w:r><w:t>Intro</w:t></w:r></w:p><w:tbl><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc>{marked}</w:tc></w:tr></w:tbl><w:p w14:paraId=\"00000003\"><w:r><w:t>Tail</w:t></w:r></w:p><w:sectPr/>"
        ));
        let original = package(&source);
        let parsed = crate::parse_docx_s9_wire(
            &original,
            crate::S9ParseOptions {
                source_ordinals: true,
                ..Default::default()
            },
        )
        .unwrap();
        let content = serde_json::to_string(&parsed.document.package.document.content)
            .unwrap()
            .replace("\"Cell\"", "\"Cell, edited\"");
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
            "document": {"content": serde_json::from_str::<serde_json::Value>(&content).unwrap()},
            "options": {"updateModifiedDate": false},
            "paragraphIds": {"splicedParts": [{
                "part": "word/document.xml",
                "sha256": format!("{:x}", Sha256::digest(source.as_bytes())),
                "paragraphs": [0, 1, 2],
                "changed": [1],
            }]},
        }))
        .unwrap();
        let saved =
            String::from_utf8(document_part(&write_docx_s13(request, &original).unwrap())).unwrap();
        let at = source.find(marked).unwrap();
        let rest = &source[at + marked.len()..];
        assert!(saved.starts_with(&source[..at]), "{saved}");
        assert!(saved.ends_with(rest), "{saved}");
        let written = &saved[at..saved.len() - rest.len()];
        assert!(
            written.contains("Cell, edited") && written.contains("<w:bookmarkEnd w:id=\"0\"/>"),
            "{written}"
        );
    }

    #[test]
    fn a_field_spanning_paragraphs_is_kept_around_an_edit_elsewhere() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r></w:p>";
        let closing = "<w:p><w:r><w:t>Second entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let source = format!("{ROOT}<w:body>{opening}{closing}{outside}</w:body></w:document>");
        let written_opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let written_closing = "<w:p><w:r><w:t>Second entry</w:t></w:r></w:p>";
        assert_eq!(
            splice(
                &source,
                &[(0, written_opening), (1, written_closing), (2, outside)],
                &[]
            ),
            Some(source.clone())
        );
        let edited_outside = "<w:p><w:r><w:t>Outside, edited</w:t></w:r></w:p>";
        assert_eq!(
            splice(
                &source,
                &[
                    (0, written_opening),
                    (1, written_closing),
                    (2, edited_outside)
                ],
                &[2]
            ),
            Some(format!(
                "{ROOT}<w:body>{opening}{closing}{edited_outside}</w:body></w:document>"
            ))
        );
    }

    /// The replacing splice's save of `source` with `written` as the paragraphs the serializer
    /// wrote, in order, and those at `changed` rewritten.
    fn replaced(source: &str, written: &[&str], changed: &[u32]) -> Option<String> {
        let ordinals: Vec<u32> = (0..written.len() as u32).collect();
        let mut recorded = RecordedParagraphs::default();
        for (&ordinal, xml) in ordinals.iter().zip(written) {
            recorded.written.insert(ordinal, (*xml).to_owned());
            recorded.order.push(Some(ordinal));
        }
        let serialized = format!(
            "{SERIALIZED_ROOT}<w:body>{}</w:body></w:document>",
            written.concat()
        );
        let part: S13SplicedPart = serde_json::from_value(json!({
            "part": "word/document.xml", "sha256": "",
            "paragraphs": ordinals, "changed": changed
        }))
        .unwrap();
        let none = BTreeMap::new();
        replace_story_part(
            source,
            &serialized,
            &recorded,
            &part,
            &none,
            &none,
            &mut Vec::new(),
            no_comments(),
        )
    }

    #[test]
    fn replacing_a_paragraph_of_a_field_spanning_paragraphs_keeps_the_field_balanced() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r></w:p>";
        let middle = "<w:p><w:r><w:t>Second entry</w:t></w:r></w:p>";
        let closing = "<w:p><w:r><w:t>Third entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let source = body(&format!("{opening}{middle}{closing}{outside}"));
        let written_opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let written_closing = "<w:p><w:r><w:t>Third entry</w:t></w:r></w:p>";
        let edited_closing = "<w:p><w:r><w:t>Third entry, edited</w:t></w:r></w:p>";
        let carried_closing = "<w:p><w:r><w:t>Third entry, edited</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        assert_eq!(
            replaced(
                &source,
                &[written_opening, middle, edited_closing, outside],
                &[2]
            ),
            Some(body(&format!(
                "{opening}{middle}{carried_closing}{outside}"
            )))
        );
        let edited_middle = "<w:p><w:r><w:t>Second entry, edited</w:t></w:r></w:p>";
        assert_eq!(
            replaced(
                &source,
                &[written_opening, edited_middle, written_closing, outside],
                &[1]
            ),
            Some(body(&format!("{opening}{edited_middle}{closing}{outside}")))
        );
    }

    #[test]
    fn replacing_the_opening_paragraph_of_a_field_spanning_paragraphs_leaves_the_field_open() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r></w:p>";
        let closing = "<w:p><w:r><w:t>Second entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let source = body(&format!("{opening}{closing}{outside}"));
        let edited_opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry, edited</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let left_open = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry, edited</w:t></w:r></w:p>";
        let written_closing = "<w:p><w:r><w:t>Second entry</w:t></w:r></w:p>";
        assert_eq!(
            replaced(&source, &[edited_opening, written_closing, outside], &[0]),
            Some(body(&format!("{left_open}{closing}{outside}")))
        );
    }

    #[test]
    fn replacing_a_closing_paragraph_with_text_after_the_field_end_is_declined() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r></w:p>";
        let closing = "<w:p><w:r><w:t>Second entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:t>After the end</w:t></w:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let source = body(&format!("{opening}{closing}{outside}"));
        let edited_closing = "<w:p><w:r><w:t>Second entry, edited</w:t></w:r><w:r><w:t>After the end</w:t></w:r></w:p>";
        assert_eq!(
            replaced(&source, &[opening, edited_closing, outside], &[1]),
            None
        );
    }

    #[test]
    fn replacing_a_closing_paragraph_that_holds_the_field_separate_is_declined() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> IF 1 = 1 </w:instrText></w:r></w:p>";
        let closing = "<w:p><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>yes</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let source = body(&format!("{opening}{closing}{outside}"));
        let edited_closing = "<w:p><w:r><w:t>yes, edited</w:t></w:r></w:p>";
        assert_eq!(
            replaced(&source, &[opening, edited_closing, outside], &[1]),
            None
        );
    }

    #[test]
    fn replacing_a_middle_paragraph_that_holds_the_field_separate_is_declined() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r></w:p>";
        let middle = "<w:p><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r></w:p>";
        let closing = "<w:p><w:r><w:t>Second entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let source = body(&format!("{opening}{middle}{closing}{outside}"));
        let edited_middle = "<w:p><w:r><w:t>First entry, edited</w:t></w:r></w:p>";
        assert_eq!(
            replaced(&source, &[opening, edited_middle, closing, outside], &[1]),
            None
        );
    }

    #[test]
    fn replacing_a_closing_paragraph_that_declares_the_prefix_of_its_field_end_is_declined() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r></w:p>";
        let closing = "<w:p xmlns:x=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Second entry</w:t></w:r><x:r><x:fldChar w:fldCharType=\"end\"/></x:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let source = body(&format!("{opening}{closing}{outside}"));
        let written_opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let edited_closing = "<w:p><w:r><w:t>Second entry, edited</w:t></w:r></w:p>";
        assert_eq!(
            replaced(&source, &[written_opening, edited_closing, outside], &[1]),
            None
        );
    }

    #[test]
    fn a_stray_field_character_leaves_a_closing_paragraph_edit_declined() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r></w:p>";
        let closing = "<w:p><w:r><w:t>Second entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:t>After the end</w:t></w:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let edited_closing = "<w:p><w:r><w:t>Second entry, edited</w:t></w:r><w:r><w:t>After the end</w:t></w:r></w:p>";
        for kind in ["separate", "begin", "end"] {
            let stray = format!(
                "<w:p><w:r><w:fldChar w:fldCharType=\"{kind}\"/></w:r><w:r><w:t>Stray</w:t></w:r></w:p>"
            );
            let source = body(&format!("{opening}{closing}{stray}{outside}"));
            assert_eq!(
                replaced(&source, &[opening, edited_closing, &stray, outside], &[1]),
                None,
                "{kind}"
            );
        }
    }

    #[test]
    fn replacing_an_opening_paragraph_that_ends_in_another_whole_field_is_declined() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r></w:p>";
        let closing = "<w:p><w:r><w:t>Second entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let source = body(&format!("{opening}{closing}{outside}"));
        let edited_opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry, edited</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let written_closing = "<w:p><w:r><w:t>Second entry</w:t></w:r></w:p>";
        assert_eq!(
            replaced(&source, &[edited_opening, written_closing, outside], &[0]),
            None
        );
    }

    #[test]
    fn a_line_whose_change_opens_a_field_gets_the_opening_back_into_that_change() {
        let part = |kind: &str| format!("<w:r><w:fldChar w:fldCharType=\"{kind}\"/></w:r>");
        let text = |text: &str| format!("<w:r><w:t>{text}</w:t></w:r>");
        let change = |id: u8, content: &str| {
            format!("<w:ins w:id=\"{id}\" w:author=\"A\">{content}</w:ins>")
        };
        let mark = "<w:bookmarkStart w:id=\"3\" w:name=\"Mark\"/>";
        let page = |result: &str| {
            let code = "<w:r><w:instrText> PAGEREF Mark </w:instrText></w:r>";
            part("begin") + code + &part("separate") + &text(result) + &part("end")
        };
        let closing = format!("<w:p>{}{}</w:p>", text("Last"), part("end"));
        let line = |content: &str| format!("<w:p>{mark}{content}</w:p>");
        let code = "<w:r><w:instrText> TOC \\o 1</w:instrText></w:r><w:r><w:noBreakHyphen/><w:instrText>3 </w:instrText></w:r>";
        let opening = format!("{}{code}{}", part("begin"), part("separate"));
        let saved = |source: &str, written: &str| {
            let source = body(&(line(source) + &closing));
            replaced(&source, &[&line(written), &closing], &[0])
        };
        let source = |opening: &str| change(1, &(opening.to_owned() + &text("First") + &page("2")));
        let typed = text("X") + &change(1, &(text("First") + &page("2")));
        let kept = text("X") + &change(1, &(opening.clone() + &text("First") + &page("2")));
        assert_eq!(
            saved(&source(&opening), &typed),
            Some(body(&(line(&kept) + &closing)))
        );
        let accepted = text("First") + &page("2");
        let of_another = change(1, &accepted).replace("w:author=\"A\"", "w:author=\"B\"");
        let resolved = [
            accepted.clone(),
            change(2, &accepted),
            text("Other"),
            of_another,
        ];
        for resolved in resolved {
            assert_eq!(saved(&source(&opening), &resolved), None, "{resolved}");
        }
        let separate = "<w:fldChar w:fldCharType=\"separate\"/>";
        let shown = opening.replace(separate, &format!("{separate}<w:t>Shown</w:t>"));
        for opening in [text("Before") + &opening, shown] {
            assert_eq!(saved(&source(&opening), &typed), None, "{opening}");
        }
        let twice = change(1, &text("Before")) + &source(&opening);
        assert_eq!(saved(&twice, &typed), None);
        let cut = |first: &str| change(1, first) + &text("between") + &change(1, &text("Second"));
        let source = cut(&(opening.clone() + &text("First")));
        assert_eq!(
            saved(&source, &(text("X") + &cut(&text("First")))),
            Some(body(&(line(&(text("X") + &source)) + &closing)))
        );
        let touching = change(1, &(opening.clone() + &text("First"))) + &change(1, &text("Second"));
        let merged = |opening: &str| {
            text("X") + &change(1, &(opening.to_owned() + &text("First") + &text("Second")))
        };
        assert_eq!(
            saved(&touching, &merged("")),
            Some(body(&(line(&merged(&opening)) + &closing)))
        );
        let first_gone = text("between") + &change(1, &text("Second"));
        assert_eq!(saved(&source, &first_gone), None);
        let behind_a_field = change(1, &(page("1") + &opening + &text("First")));
        let field_kept = page("1") + &change(1, &text("First"));
        assert_eq!(saved(&behind_a_field, &field_kept), None);
    }

    #[test]
    fn replacing_an_opening_paragraph_leaves_its_field_open_around_a_whole_inner_field() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let closing = "<w:p><w:r><w:t>Second entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let source = body(&format!("{opening}{closing}{outside}"));
        let edited_opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry, edited</w:t></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let left_open = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry, edited</w:t></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let written_closing = "<w:p><w:r><w:t>Second entry</w:t></w:r></w:p>";
        assert_eq!(
            replaced(&source, &[edited_opening, written_closing, outside], &[0]),
            Some(body(&format!("{left_open}{closing}{outside}")))
        );
    }

    #[test]
    fn replacing_a_closing_paragraph_whose_field_end_precedes_a_bookmark_end_is_declined() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r></w:p>";
        let closing = "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"appendix\"/><w:r><w:t>Second entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let source = body(&format!("{opening}{closing}{outside}"));
        let written_opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let edited_closing = "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"appendix\"/><w:r><w:t>Second entry, edited</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>";
        assert_eq!(
            replaced(&source, &[written_opening, edited_closing, outside], &[1]),
            None
        );
    }

    #[test]
    fn replacing_a_closing_paragraph_carries_its_field_end_with_the_run_properties() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r></w:p>";
        let closing = "<w:p><w:r><w:t>Second entry</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let source = body(&format!("{opening}{closing}{outside}"));
        let written_opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let edited_closing = "<w:p><w:r><w:t>Second entry, edited</w:t></w:r></w:p>";
        let carried_closing = "<w:p><w:r><w:t>Second entry, edited</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        assert_eq!(
            replaced(&source, &[written_opening, edited_closing, outside], &[1]),
            Some(body(&format!("{opening}{carried_closing}{outside}")))
        );
    }

    #[test]
    fn replacing_a_closing_paragraph_whose_field_end_is_wrapped_is_declined() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let written_opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let edited_closing = "<w:p><w:r><w:t>Second entry, edited</w:t></w:r></w:p>";
        for (open, close) in [
            ("<w:hyperlink w:anchor=\"entry\">", "</w:hyperlink>"),
            ("<w:ins w:id=\"1\" w:author=\"Editor\">", "</w:ins>"),
            ("<w:del w:id=\"1\" w:author=\"Editor\">", "</w:del>"),
            ("<w:sdt><w:sdtContent>", "</w:sdtContent></w:sdt>"),
        ] {
            let closing = format!(
                "<w:p><w:r><w:t>Second entry</w:t></w:r>{open}<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>{close}</w:p>"
            );
            let source = body(&format!("{opening}{closing}{outside}"));
            assert_eq!(
                replaced(&source, &[written_opening, edited_closing, outside], &[1]),
                None,
                "{open}"
            );
        }
    }

    #[test]
    fn replacing_a_paragraph_that_closes_one_spanning_field_and_opens_another_is_declined() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>First entry</w:t></w:r></w:p>";
        let middle = "<w:p><w:r><w:t>Second entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>Next entry</w:t></w:r></w:p>";
        let closing = "<w:p><w:r><w:t>Third entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let source = body(&format!("{opening}{middle}{closing}{outside}"));
        let edited_middle = "<w:p><w:r><w:t>Second entry, edited</w:t></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>Next entry</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        assert_eq!(
            replaced(&source, &[opening, edited_middle, closing, outside], &[1]),
            None
        );
    }

    #[test]
    fn replacing_a_paragraph_of_a_part_whose_fields_never_balanced_is_written_in_place() {
        let dangling =
            "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/><w:t>Dangling</w:t></w:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside the field</w:t></w:r></w:p>";
        let source = body(&format!("{dangling}{outside}"));
        let edited = "<w:p><w:r><w:t>Edited</w:t></w:r></w:p>";
        assert_eq!(
            replaced(&source, &[edited, outside], &[0]),
            Some(body(&format!("{edited}{outside}")))
        );
    }

    #[test]
    fn refuses_rewriting_a_paragraph_that_starts_inside_a_field() {
        let opening = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> IF 1 = 1 </w:instrText></w:r></w:p>";
        let code =
            "<w:p><w:r><w:instrText xml:space=\"preserve\">\"yes\" </w:instrText></w:r></w:p>";
        let closing = "<w:p><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>yes</w:t></w:r><w:r><w:fldChar w:fldCharType=\"e&#110;d\"/></w:r></w:p>";
        let outside = "<w:p><w:r><w:t>Outside</w:t></w:r></w:p>";
        let source =
            format!("{ROOT}<w:body>{opening}{code}{closing}{outside}</w:body></w:document>");
        let typed = "<w:p><w:r><w:t>typed</w:t></w:r></w:p>";
        assert_eq!(
            splice(
                &source,
                &[(0, opening), (1, typed), (2, closing), (3, outside)],
                &[1]
            ),
            None
        );
        let edited_outside = "<w:p><w:r><w:t>Outside, edited</w:t></w:r></w:p>";
        assert_eq!(
            splice(
                &source,
                &[(0, opening), (1, code), (2, closing), (3, edited_outside)],
                &[3]
            ),
            Some(format!(
                "{ROOT}<w:body>{opening}{code}{closing}{edited_outside}</w:body></w:document>"
            ))
        );
    }

    #[test]
    fn refuses_rewriting_a_paragraph_whose_range_ends_outside_every_paragraph_or_whose_prefix_an_ancestor_rebinds()
     {
        let paragraph = "<w:p><w:r><w:t>a</w:t></w:r><w:bookmarkEnd w:id=\"3\"/></w:p>";
        let start = r#"<w:bookmarkStart w:id="3" w:name="b"/>"#;
        let source = format!("{ROOT}<w:body>{start}{paragraph}</w:body></w:document>");
        let edited = "<w:p><w:r><w:t>b</w:t></w:r><w:bookmarkEnd w:id=\"3\"/></w:p>";
        assert_eq!(
            splice_around(&source, &[(0, edited)], &[0], &[], (start, "")),
            Some(source.replace(paragraph, edited))
        );
        let dropped = "<w:p><w:r><w:t>b</w:t></w:r></w:p>";
        assert!(splice_around(&source, &[(0, dropped)], &[0], &[], (start, "")).is_none());
        assert_eq!(
            splice_around(&source, &[(0, paragraph)], &[], &[], (start, "")),
            Some(source.clone())
        );

        let rebound = format!(
            "{SERIALIZED_ROOT}<w:body xmlns:r=\"urn:other\"><w:p><w:hyperlink xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId1\"><w:r><w:t>Link</w:t></w:r></w:hyperlink></w:p></w:body></w:document>"
        );
        let link = "<w:p><w:hyperlink r:id=\"rId1\"><w:r><w:t>Link, edited</w:t></w:r></w:hyperlink></w:p>";
        assert!(splice(&rebound, &[(0, link)], &[0]).is_none());
    }

    #[test]
    fn writes_the_whole_part_when_a_prefix_the_rewrite_needs_is_not_bound_on_the_root_alone() {
        let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let photo = "<w:p><w:r><w:t>Photo</w:t></w:r></w:p>";
        let pictured = "<w:p><w:r><w:t>Photo</w:t></w:r><w:r><w:drawing><a:blip xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" r:embed=\"rId9\"/></w:drawing></w:r></w:p>";
        let shadowed =
            format!("{ROOT}<w:body xmlns:r=\"urn:unused\">{photo}</w:body></w:document>");
        assert_eq!(splice(&shadowed, &[(0, pictured)], &[0]), None);
        let below_root = shadowed.replace("urn:unused", rel);
        assert_eq!(splice(&below_root, &[(0, pictured)], &[0]), None);
        let rooted = format!(
            "{}<w:body>{photo}</w:body></w:document>",
            ROOT.replace("<w:document ", &format!("<w:document xmlns:r=\"{rel}\" "))
        );
        let rebound = rooted.replace("<w:body>", "<w:body xmlns:r=\"urn:unused\">");
        assert_eq!(splice(&rebound, &[(0, pictured)], &[0]), None);
        assert_eq!(
            splice(&rooted, &[(0, pictured)], &[0]),
            Some(rooted.replace(photo, pictured))
        );
    }

    #[test]
    fn patches_the_root_when_patched_ids_and_a_rewrite_need_a_paragraph_id_declaration() {
        let source = format!(
            "{W_ONLY_ROOT}<w:body><w:p><w:r><w:t>A</w:t></w:r></w:p><w:p><w:r><w:t>B</w:t></w:r></w:p></w:body></w:document>"
        );
        let paragraphs = [
            (0, "<w:p><w:r><w:t>A</w:t></w:r></w:p>"),
            (
                1,
                "<w:p w14:paraId=\"0BCD1234\"><w:r><w:t>B, edited</w:t></w:r></w:p>",
            ),
        ];
        let assigned = [(0, "1234ABCD")];
        let declared = source.replace(W_ONLY_ROOT, ROOT);
        let spliced =
            splice_around(&declared, &paragraphs, &[1], &assigned, ("", "")).expect("spliced");
        assert!(spliced.starts_with(ROOT));
        assert_eq!(spliced.matches("xmlns:w14=").count(), 1);
        let occurrences = paragraph_occurrences(&spliced).expect("occurrences");
        assert_eq!(occurrences[0].para_id.as_deref(), Some("1234ABCD"));
        assert_eq!(occurrences[1].para_id.as_deref(), Some("0BCD1234"));
        assert_eq!(
            splice_around(&source, &paragraphs, &[1], &assigned, ("", "")),
            Some(spliced.replacen(ROOT, &patched_w_only_root(), 1))
        );
    }

    #[test]
    fn refuses_parts_it_cannot_splice() {
        let source = format!(
            "{ROOT}<w:body><w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r></w:p></w:body></w:document>"
        );
        assert!(splice(&source, &[(5, "<w:p/>")], &[]).is_none());
        let rebound = source.replace(
            "xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"",
            "xmlns:w14=\"urn:other\"",
        );
        let rewritten = "<w:p w14:paraId=\"1234ABCD\"><w:r><w:t>new</w:t></w:r></w:p>";
        assert!(splice(&rebound, &[(0, rewritten)], &[0]).is_none());
        let nested = format!(
            "{ROOT}<w:body><w:p><w:r><w:txbxContent><w:p><w:r><w:t>in</w:t></w:r></w:p></w:txbxContent></w:r></w:p></w:body></w:document>"
        );
        let outer = "<w:p><w:r><w:txbxContent><w:p><w:r><w:t>IN</w:t></w:r></w:p></w:txbxContent></w:r></w:p>";
        assert!(
            splice(
                &nested,
                &[(0, outer), (1, "<w:p><w:r><w:t>IN</w:t></w:r></w:p>")],
                &[0, 1]
            )
            .is_none()
        );
    }

    #[test]
    fn refuses_comment_markers_between_paragraphs_that_the_save_no_longer_writes() {
        let (start, end) = (
            "<w:commentRangeStart w:id=\"1\"/>",
            "<w:commentRangeEnd w:id=\"1\"/>",
        );
        let paragraph = "<w:p><w:r><w:t>a</w:t></w:r></w:p>";
        let source = format!("{ROOT}<w:body>{start}{paragraph}{end}</w:body></w:document>");
        assert!(splice(&source, &[(0, paragraph)], &[]).is_none());
        assert_eq!(
            splice_around(&source, &[(0, paragraph)], &[], &[], (start, end)),
            Some(source.clone())
        );
    }

    #[test]
    fn unchanged_paragraphs_take_added_comment_ranges_into_their_source() {
        let field = "<w:r><w:t xml:space=\"preserve\">Page </w:t><w:fldChar w:fldCharType=\"begin\"/><w:instrText xml:space=\"preserve\"> PAGE </w:instrText><w:fldChar w:fldCharType=\"separate\"/><w:t>1</w:t><w:fldChar w:fldCharType=\"end\"/></w:r>";
        let first = |reply: &str| {
            format!(
                "<w:p w14:paraId=\"00000001\"><w:commentRangeStart w:id=\"1\"/>{reply}{field}</w:p>"
            )
        };
        let second = |reply: &str| {
            format!(
                "<w:p w14:paraId=\"00000002\"><w:r><w:t>Tail</w:t></w:r><w:commentRangeEnd w:id=\"1\"/>{reply}<w:r><w:commentReference w:id=\"1\"/></w:r></w:p>"
            )
        };
        let start = "<w:commentRangeStart w:id=\"2\"/>";
        let end = "<w:commentRangeEnd w:id=\"2\"/><w:r><w:rPr><w:rStyle w:val=\"CommentReference\"/></w:rPr><w:commentReference w:id=\"2\"/></w:r>";
        let written_first = format!(
            "<w:p w14:paraId=\"00000001\"><w:commentRangeStart w:id=\"1\"/>{start}<w:r><w:t xml:space=\"preserve\">Page 1</w:t></w:r></w:p>"
        );
        let written_second = second(end).replace("<w:t>Tail</w:t>", "<w:t>Tail</w:t><w:t/>");
        assert_eq!(
            splice(
                &body(&format!("{}{}", first(""), second(""))),
                &[(0, &written_first), (1, &written_second)],
                &[]
            ),
            Some(body(&format!("{}{}", first(start), second(end))))
        );
    }

    #[test]
    fn a_comment_range_that_follows_no_source_range_rewrites_its_paragraph() {
        let source = "<w:p w14:paraId=\"00000001\"><w:r><w:t>Plain</w:t></w:r></w:p>";
        let written = "<w:p w14:paraId=\"00000001\"><w:commentRangeStart w:id=\"2\"/><w:r><w:t>Plain</w:t></w:r><w:commentRangeEnd w:id=\"2\"/></w:p>";
        assert_eq!(
            splice(&body(source), &[(0, written)], &[]),
            Some(body(written))
        );
    }

    const PLAIN: &str = "<w:p><w:r><w:t>Plain</w:t></w:r></w:p>";
    const EDITED: &str = "<w:p><w:r><w:t>Plain, edited</w:t></w:r></w:p>";
    const START: &str = "<w:commentRangeStart w:id=\"0\"/>";

    /// A comment range end on `id` with its reference run.
    fn range_end(id: u32) -> String {
        format!(
            "<w:commentRangeEnd w:id=\"{id}\"/><w:r><w:rPr><w:rStyle w:val=\"CommentReference\"/></w:rPr><w:commentReference w:id=\"{id}\"/></w:r>"
        )
    }

    /// A source paragraph with what a rewrite from the model drops.
    fn rich(rsid: &str, head: &str, text: &str) -> String {
        format!(
            "<w:p w:rsidR=\"{rsid}\" w:rsidRDefault=\"{rsid}\"><w:pPr><w:pageBreakBefore/><w:bidi/><w:rPr><w:rtl/></w:rPr></w:pPr>{head}<w:r w:rsidRPr=\"{rsid}\"><w:rPr><w:rtl/></w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>"
        )
    }

    /// A paragraph as the model writes it.
    fn modelled(head: &str, text: &str, tail: &str) -> String {
        format!(
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>{head}<w:r><w:t>{text}</w:t></w:r>{tail}</w:p>"
        )
    }

    /// Each splice path's save of `source` then `PLAIN`, written as `written` then `EDITED`,
    /// and the source with only that last paragraph edited.
    fn saved_beside_an_edit(
        source: &[String],
        written: &[String],
    ) -> ([Option<String>; 3], String) {
        let last = source.len() as u32;
        let mut paragraphs: Vec<(u32, &str)> = written
            .iter()
            .enumerate()
            .map(|(ordinal, xml)| (ordinal as u32, xml.as_str()))
            .collect();
        paragraphs.push((last, EDITED));
        let saved = splice_paths(
            &body(&format!("{}{PLAIN}", source.concat())),
            &paragraphs,
            &[last],
            &[],
            &[(last, EDITED)],
        );
        (saved, body(&format!("{}{EDITED}", source.concat())))
    }

    fn end_at_a_paragraph_head() -> ([Option<String>; 3], String) {
        saved_beside_an_edit(
            &[
                rich("00A10001", START, "One"),
                rich("00A10002", &range_end(0), "Two"),
            ],
            &[
                modelled(START, "One", &range_end(0)),
                modelled("", "Two", ""),
            ],
        )
    }

    fn range_over_three_paragraphs() -> ([Option<String>; 3], String) {
        saved_beside_an_edit(
            &[
                rich("00A10001", START, "One"),
                rich("00A10002", "", "Two"),
                rich("00A10003", &range_end(0), "Three"),
            ],
            &[
                modelled(START, "One", ""),
                modelled("", "Two", &range_end(0)),
                modelled("", "Three", ""),
            ],
        )
    }

    fn two_ends_at_one_paragraph_head() -> ([Option<String>; 3], String) {
        let starts = "<w:commentRangeStart w:id=\"1\"/><w:commentRangeStart w:id=\"2\"/>";
        let ends = format!("{}{}", range_end(1), range_end(2));
        saved_beside_an_edit(
            &[
                rich("00A10001", starts, "One"),
                rich("00A10002", &ends, "Two"),
            ],
            &[modelled(starts, "One", &ends), modelled("", "Two", "")],
        )
    }

    #[test]
    fn a_range_end_held_at_a_paragraph_head_keeps_both_paragraphs_on_the_story_splice() {
        let ([saved, _, _], kept) = end_at_a_paragraph_head();
        assert_eq!(saved, Some(kept));
    }

    #[test]
    fn a_range_end_held_at_a_paragraph_head_keeps_both_paragraphs_on_the_replacing_splice() {
        let ([_, saved, _], kept) = end_at_a_paragraph_head();
        assert_eq!(saved, Some(kept));
    }

    #[test]
    fn a_range_end_held_at_a_paragraph_head_keeps_both_paragraphs_on_the_direct_splice() {
        let ([_, _, saved], kept) = end_at_a_paragraph_head();
        assert_eq!(saved, Some(kept));
    }

    #[test]
    fn a_range_over_three_paragraphs_keeps_them_on_the_story_splice() {
        let ([saved, _, _], kept) = range_over_three_paragraphs();
        assert_eq!(saved, Some(kept));
    }

    #[test]
    fn a_range_over_three_paragraphs_keeps_them_on_the_replacing_splice() {
        let ([_, saved, _], kept) = range_over_three_paragraphs();
        assert_eq!(saved, Some(kept));
    }

    #[test]
    fn a_range_over_three_paragraphs_keeps_them_on_the_direct_splice() {
        let ([_, _, saved], kept) = range_over_three_paragraphs();
        assert_eq!(saved, Some(kept));
    }

    #[test]
    fn two_range_ends_at_one_paragraph_head_keep_both_paragraphs_on_the_story_splice() {
        let ([saved, _, _], kept) = two_ends_at_one_paragraph_head();
        assert_eq!(saved, Some(kept));
    }

    #[test]
    fn two_range_ends_at_one_paragraph_head_keep_both_paragraphs_on_the_replacing_splice() {
        let ([_, saved, _], kept) = two_ends_at_one_paragraph_head();
        assert_eq!(saved, Some(kept));
    }

    #[test]
    fn two_range_ends_at_one_paragraph_head_keep_both_paragraphs_on_the_direct_splice() {
        let ([_, _, saved], kept) = two_ends_at_one_paragraph_head();
        assert_eq!(saved, Some(kept));
    }

    /// Asserts that each story path that saves puts every comment marker where `written` has it.
    fn assert_written_where_moved(source: &[String], written: &[String]) {
        let (saved, _) = saved_beside_an_edit(source, written);
        let comments = |xml: &str| -> Vec<Vec<(String, String, usize)>> {
            paragraph_occurrences(xml)
                .unwrap()
                .iter()
                .map(|occurrence| {
                    marks(&xml[paragraph_span(xml, occurrence).unwrap()])
                        .unwrap()
                        .comments
                })
                .collect()
        };
        let mut wanted = comments(&written.concat());
        wanted.push(Vec::new());
        let mut writes = 0;
        for (path, saved) in saved.iter().take(2).enumerate() {
            let Some(saved) = saved else { continue };
            writes += 1;
            assert_eq!(comments(saved), wanted, "path {path}: {saved}");
        }
        assert!(writes > 0);
    }

    #[test]
    fn a_range_end_moved_into_the_first_paragraph_text_is_written_where_it_moved() {
        let shortened = format!(
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>{START}<w:r><w:t>On</w:t></w:r>{}<w:r><w:t>e</w:t></w:r></w:p>",
            range_end(0)
        );
        assert_written_where_moved(
            &[
                rich("00A10001", START, "One"),
                rich("00A10002", &range_end(0), "Two"),
            ],
            &[shortened, modelled("", "Two", "")],
        );
    }

    #[test]
    fn a_range_end_moved_past_the_next_paragraph_text_is_written_where_it_moved() {
        assert_written_where_moved(
            &[
                rich("00A10001", START, "One"),
                rich("00A10002", &range_end(0), "Two"),
            ],
            &[
                modelled(START, "One", ""),
                modelled("", "Two", &range_end(0)),
            ],
        );
    }

    /// Each paragraph's comment markers in `xml`, in order.
    fn comment_marks(xml: &str) -> Vec<Vec<(String, String, usize)>> {
        paragraph_occurrences(xml)
            .unwrap()
            .iter()
            .map(|occurrence| {
                marks(&xml[paragraph_span(xml, occurrence).unwrap()])
                    .unwrap()
                    .comments
            })
            .collect()
    }

    /// Asserts that the direct splice puts every comment marker where `written` has it.
    fn assert_direct_where_moved(source: &[String], written: &[String]) {
        let ([_, _, saved], _) = saved_beside_an_edit(source, written);
        let mut wanted = comment_marks(&written.concat());
        wanted.push(Vec::new());
        assert_eq!(saved.as_deref().map(comment_marks), Some(wanted));
    }

    #[test]
    #[ignore = "the direct splice keeps the source positions of comment markers"]
    fn a_range_end_moved_into_the_first_paragraph_text_is_written_where_it_moved_on_the_direct_splice()
     {
        let shortened = format!(
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>{START}<w:r><w:t>On</w:t></w:r>{}<w:r><w:t>e</w:t></w:r></w:p>",
            range_end(0)
        );
        assert_direct_where_moved(
            &[
                rich("00A10001", START, "One"),
                rich("00A10002", &range_end(0), "Two"),
            ],
            &[shortened, modelled("", "Two", "")],
        );
    }

    #[test]
    #[ignore = "the direct splice keeps the source positions of comment markers"]
    fn a_range_end_moved_past_the_next_paragraph_text_is_written_where_it_moved_on_the_direct_splice()
     {
        assert_direct_where_moved(
            &[
                rich("00A10001", START, "One"),
                rich("00A10002", &range_end(0), "Two"),
            ],
            &[
                modelled(START, "One", ""),
                modelled("", "Two", &range_end(0)),
            ],
        );
    }

    /// Each splice path's save of `source` written as `written` in order, `None` for a new
    /// paragraph after the one before it, with `removed` dropped.
    fn saved_as_written(
        source: &str,
        written: &[(Option<u32>, &str)],
        removed: &[u32],
    ) -> [Option<String>; 3] {
        let mut recorded = RecordedParagraphs::default();
        let mut inserted = Vec::new();
        let mut previous = 0;
        for (ordinal, xml) in written {
            match ordinal {
                Some(ordinal) => {
                    recorded.written.insert(*ordinal, (*xml).to_owned());
                    previous = *ordinal;
                }
                None => {
                    recorded.inserted.push((*xml).to_owned());
                    inserted.push(S13SpliceAnchor::After(previous));
                }
            }
            recorded.order.push(*ordinal);
        }
        let body: String = written.iter().map(|(_, xml)| *xml).collect();
        let serialized = format!("{SERIALIZED_ROOT}<w:body>{body}</w:body></w:document>");
        let part = S13SplicedPart {
            breaks: None,
            format_only: Vec::new(),
            part: "word/document.xml".to_owned(),
            sha256: String::new(),
            paragraphs: written.iter().filter_map(|(ordinal, _)| *ordinal).collect(),
            changed: Vec::new(),
            inserted,
            removed: removed.to_vec(),
            paragraph_patches: Vec::new(),
            legacy_paragraphs: Vec::new(),
            replaced: Vec::new(),
            table_patches: Vec::new(),
            stayed: Vec::new(),
        };
        let none = BTreeMap::new();
        [
            splice_story_part(
                source,
                &serialized,
                &recorded,
                &part,
                &none,
                &none,
                &mut Vec::new(),
                no_comments(),
            ),
            replace_story_part(
                source,
                &serialized,
                &recorded,
                &part,
                &none,
                &none,
                &mut Vec::new(),
                no_comments(),
            ),
            splice_source_direct(
                source,
                &serialized,
                &recorded,
                &part,
                &none,
                &none,
                &mut Vec::new(),
            ),
        ]
    }

    const NEW: &str = "<w:p><w:r><w:t>New</w:t></w:r></w:p>";

    fn inserted_after_a_held_end() -> ([Option<String>; 3], String) {
        let first = modelled(START, "One", &range_end(0));
        let second = modelled("", "Two", "");
        let source = body(&format!(
            "{}{}",
            rich("00A10001", START, "One"),
            rich("00A10002", &range_end(0), "Two")
        ));
        let saved = saved_as_written(
            &source,
            &[(Some(0), &first), (None, NEW), (Some(1), &second)],
            &[],
        );
        (saved, body(&format!("{first}{NEW}{second}")))
    }

    #[test]
    fn a_paragraph_inserted_after_a_held_range_end_stays_outside_the_comment_on_the_story_splice() {
        let ([saved, _, _], _) = inserted_after_a_held_end();
        assert_eq!(saved, None);
    }

    #[test]
    fn a_paragraph_inserted_after_a_held_range_end_stays_outside_the_comment_on_the_replacing_splice()
     {
        let ([_, saved, _], written) = inserted_after_a_held_end();
        assert_eq!(saved, Some(written));
    }

    fn deleted_inside_a_range() -> ([Option<String>; 3], String, String) {
        let first = modelled(START, "One", &range_end(0));
        let third = modelled("", "Two", "");
        let (kept_first, kept_third) = (
            rich("00A10001", START, "One"),
            rich("00A10003", &range_end(0), "Two"),
        );
        let source = body(&format!(
            "{kept_first}{}{kept_third}",
            rich("00A10002", "", "Mid")
        ));
        let saved = saved_as_written(&source, &[(Some(0), &first), (Some(2), &third)], &[1]);
        (
            saved,
            body(&format!("{first}{third}")),
            body(&format!("{kept_first}{kept_third}")),
        )
    }

    #[test]
    fn a_mark_is_placed_by_the_text_a_comment_or_cdata_section_stands_in() {
        let page = r#"<w:r><w:br w:type="page"/></w:r>"#;
        let marks = |text: &str| {
            let xml = format!("<w:p><w:r><w:t>{text}</w:t></w:r>{page}</w:p>");
            let marks = placed_marks(&xml, &CommentKeys::default(), true).unwrap();
            marks.into_keys().map(|(place, ..)| place).next().unwrap()
        };
        for text in [
            "A&amp;<!-- note -->B",
            "A<?note text?>&amp;B",
            "<![CDATA[A&]]>B",
        ] {
            assert_eq!(marks(text), marks("A&amp;B"), "{text}");
        }
        assert_ne!(marks("<![CDATA[A&amp;]]>B"), marks("A&amp;B"));
    }

    #[test]
    fn a_page_break_is_placed_by_the_empty_lines_before_it() {
        fn marks(xml: &str) -> BTreeMap<((usize, usize), &str, String), usize> {
            placed_marks(xml, &CommentKeys::default(), true).unwrap()
        }
        let page = r#"<w:r><w:br w:type="page"/></w:r>"#;
        let one = r#"<w:r><w:t>One</w:t></w:r>"#;
        let two = r#"<w:r><w:t>Two</w:t></w:r>"#;
        let line = |inner: &str| format!("<w:p>{inner}</w:p>");
        let behind = line(&format!("{one}{page}"));
        let before = line(&format!("{page}{two}"));
        assert_eq!(
            marks(&format!("{behind}{}", line(two))),
            marks(&format!("{}{before}", line(one)))
        );
        for empty in ["<w:p/>", "<w:p></w:p>", "<w:p><w:pPr><w:b/></w:pPr></w:p>"] {
            assert_ne!(
                marks(&format!("{behind}{empty}{}", line(two))),
                marks(&format!("{}{empty}{before}", line(one)))
            );
        }
        assert_ne!(
            marks(&format!("{}<w:p/>{before}", line(one))),
            marks(&format!("{}<w:p/><w:p/>{before}", line(one)))
        );
    }

    #[test]
    fn a_paragraph_deleted_inside_a_range_leaves_the_model_placement_on_the_story_splice() {
        let ([saved, _, _], _, _) = deleted_inside_a_range();
        assert_eq!(saved, None);
    }

    #[test]
    fn a_paragraph_deleted_inside_a_range_leaves_the_model_placement_on_the_replacing_splice() {
        let ([_, saved, _], written, _) = deleted_inside_a_range();
        assert_eq!(saved, Some(written));
    }

    #[test]
    fn a_paragraph_deleted_inside_a_range_leaves_the_model_placement_on_the_direct_splice() {
        let ([_, _, saved], _, kept) = deleted_inside_a_range();
        assert_eq!(saved, Some(kept));
    }
}
