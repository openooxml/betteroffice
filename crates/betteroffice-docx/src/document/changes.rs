use std::collections::{BTreeMap, BTreeSet, VecDeque};
use std::sync::Arc;

use docx_edit::{DocumentVersion, EditFailure, EditFailureCode, EditRefusal};
use docx_parse::document::DocumentBody;
use docx_parse::inline::{InlineNode, Run, RunContent};
use docx_parse::paragraph::{Paragraph, ParagraphContent, TrackedInline};
use ooxml_edit::{
    ChangeItem, ChangeItemKind, ChangeSummary, SummaryBuilder, SummaryOptions, changed_span, clip,
};
use serde::{Deserialize, Serialize};

use super::{Document, collect_paragraphs};
use crate::Result;

const MAX_LOG_ENTRIES: usize = 16;
const MAX_LOG_BYTES: usize = 64 * 1024 * 1024;
const HEADING_LABEL_CHARS: usize = 40;

/// Where a change is: a body paragraph, by Word paragraph id when it has one.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphAnchor {
    pub story: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub para_id: Option<String>,
    /// The paragraph's position among the body paragraphs of the state it is read from.
    pub index: usize,
}

#[derive(Clone, Debug, Eq, PartialEq)]
struct TrackedRun {
    insertion: bool,
    author: String,
    text: String,
}

#[derive(Clone, Debug, Eq, PartialEq)]
struct Para {
    key: String,
    para_id: Option<String>,
    label: String,
    text: String,
    tracked: Vec<TrackedRun>,
}

/// The body paragraphs of one state, by key, as a summary reads them.
#[derive(Debug, Default)]
pub(super) struct Projection {
    paragraphs: Vec<Para>,
    bytes: usize,
}

impl Projection {
    pub(super) fn of(body: &DocumentBody) -> Self {
        let mut paragraphs = Vec::new();
        collect_paragraphs(&body.content, &mut paragraphs);
        let mut counters = [0u32; 9];
        let mut in_section = 0usize;
        let mut seen: BTreeMap<String, usize> = BTreeMap::new();
        let mut bytes = 0;
        let paragraphs = paragraphs
            .into_iter()
            .enumerate()
            .map(|(index, paragraph)| {
                let (text, tracked) = read(paragraph);
                let label = match heading_level(paragraph) {
                    Some(level) => {
                        counters[level - 1] += 1;
                        counters[level..].fill(0);
                        in_section = 0;
                        format!(
                            "§{} \"{}\"",
                            section_number(&counters, level),
                            clip(text.trim(), HEADING_LABEL_CHARS)
                        )
                    }
                    None => {
                        in_section += 1;
                        match counters.iter().position(|count| *count > 0) {
                            None => format!("¶{in_section}"),
                            Some(_) => {
                                let level = counters.iter().rposition(|count| *count > 0).unwrap();
                                format!("§{} ¶{in_section}", section_number(&counters, level + 1))
                            }
                        }
                    }
                };
                let base = paragraph
                    .para_id
                    .clone()
                    .unwrap_or_else(|| format!("#{index}"));
                let occurrence = seen.entry(base.clone()).or_default();
                *occurrence += 1;
                let key = match *occurrence {
                    1 => base,
                    n => format!("{base}~{n}"),
                };
                bytes += text.len() + key.len() + label.len();
                bytes += tracked.iter().map(|run| run.text.len()).sum::<usize>();
                Para {
                    key,
                    para_id: paragraph.para_id.clone(),
                    label,
                    text,
                    tracked,
                }
            })
            .collect();
        Self { paragraphs, bytes }
    }
}

fn section_number(counters: &[u32; 9], level: usize) -> String {
    counters[..level]
        .iter()
        .map(u32::to_string)
        .collect::<Vec<_>>()
        .join(".")
}

fn heading_level(paragraph: &Paragraph) -> Option<usize> {
    let formatting = paragraph.formatting.as_ref()?;
    let by_style = formatting.style_id.as_deref().and_then(|style| {
        let style = style.to_ascii_lowercase().replace(' ', "");
        style.strip_prefix("heading")?.parse::<usize>().ok()
    });
    by_style
        .or_else(|| {
            let level = formatting.outline_level?;
            (0.0..9.0).contains(&level).then(|| level as usize + 1)
        })
        .filter(|level| (1..=9).contains(level))
}

fn read(paragraph: &Paragraph) -> (String, Vec<TrackedRun>) {
    let mut text = String::new();
    let mut tracked = Vec::new();
    for content in &paragraph.content {
        match content {
            ParagraphContent::Inline(node) => read_inline(node, &mut text, &mut tracked),
            ParagraphContent::Tracked(change) => read_tracked(change, &mut text, &mut tracked),
            _ => {}
        }
    }
    (text, tracked)
}

fn read_tracked(change: &TrackedInline, text: &mut String, tracked: &mut Vec<TrackedRun>) {
    let insertion = matches!(change.node_type.as_str(), "insertion" | "moveTo");
    let mut inner = String::new();
    let mut nested = Vec::new();
    for node in &change.content {
        read_inline(node, &mut inner, &mut nested);
    }
    if insertion {
        text.push_str(&inner);
    }
    tracked.push(TrackedRun {
        insertion,
        author: change.info.author.clone(),
        text: inner,
    });
    tracked.extend(nested);
}

fn read_inline(node: &InlineNode, text: &mut String, tracked: &mut Vec<TrackedRun>) {
    match node {
        InlineNode::Run(run) => read_run(run, text),
        InlineNode::Hyperlink(link) => {
            for child in &link.children {
                read_inline(child, text, tracked);
            }
        }
        InlineNode::SimpleField(field) => field.content.iter().for_each(|run| read_run(run, text)),
        InlineNode::ComplexField(field) => {
            field
                .field_result
                .iter()
                .for_each(|run| read_run(run, text));
        }
        InlineNode::InlineSdt(sdt) => {
            for child in &sdt.content {
                read_inline(child, text, tracked);
            }
        }
        InlineNode::Tracked(change) => read_tracked(change, text, tracked),
        _ => {}
    }
}

fn read_run(run: &Run, text: &mut String) {
    for content in &run.content {
        match content {
            RunContent::Text { text: part, .. } => text.push_str(part),
            RunContent::Tab => text.push('\t'),
            RunContent::Break { .. } => text.push('\n'),
            _ => {}
        }
    }
}

/// Who produced a step: the Yrs clients behind it.
#[derive(Clone, Debug)]
pub(super) struct Actor(Vec<u64>);

impl Actor {
    pub(super) fn local(client_id: u64) -> Self {
        Self(vec![client_id])
    }

    pub(super) fn remote(clients: Vec<u64>) -> Self {
        Self(clients)
    }

    /// The one client behind the step, when the step establishes exactly one.
    fn client(&self) -> Option<u64> {
        match self.0.as_slice() {
            [client] => Some(*client),
            _ => None,
        }
    }
}

struct Step {
    version: DocumentVersion,
    before: Arc<Projection>,
    actor: Actor,
    touched: BTreeSet<String>,
}

/// The states a document held, each with what the edit after it touched and who made it.
#[derive(Default)]
pub(super) struct ChangeLog {
    steps: VecDeque<Step>,
    bytes: usize,
    current: Option<(u64, Arc<Projection>)>,
}

pub(super) struct Pending {
    version: DocumentVersion,
    before: Arc<Projection>,
}

impl Document {
    pub(super) fn begin_change(&mut self) -> Pending {
        let before = match &self.change_log.current {
            Some((generation, projection)) if *generation == self.generation => {
                Arc::clone(projection)
            }
            _ => Arc::new(Projection::of(&self.model.body)),
        };
        Pending {
            version: self.version(),
            before,
        }
    }

    /// Records the step `pending` began, after the model and generation took its result.
    pub(super) fn end_change(&mut self, pending: Pending, actor: Actor) {
        let after = Arc::new(Projection::of(&self.model.body));
        let touched = touched(&pending.before, &after);
        self.change_log.current = Some((self.generation, after));
        let log = &mut self.change_log;
        log.bytes += pending.before.bytes;
        log.steps.push_back(Step {
            version: pending.version,
            before: pending.before,
            actor,
            touched,
        });
        while log.steps.len() > MAX_LOG_ENTRIES || log.bytes > MAX_LOG_BYTES {
            let Some(step) = log.steps.pop_front() else {
                break;
            };
            log.bytes -= step.before.bytes;
        }
    }

    /// The body paragraph changes from the state at `version` to now, one item per paragraph,
    /// refused as stale when `version` is not among the last 16 states this document edited
    /// from. Header, footer and note stories are not summarised.
    pub fn changes_since(
        &self,
        version: &DocumentVersion,
        options: &SummaryOptions,
    ) -> Result<std::result::Result<ChangeSummary<ParagraphAnchor>, EditRefusal>> {
        let after = docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            Projection::of(&self.model.body)
        });
        if *version == self.version() {
            return Ok(Ok(diff(&after, &after, options, &|_| None)));
        }
        let Some(from) = self
            .change_log
            .steps
            .iter()
            .position(|step| step.version == *version)
        else {
            return Ok(Err(self.refusal(EditFailure {
                code: EditFailureCode::StaleVersion,
                reason: None,
                step_index: None,
                conflicting_step_index: None,
                target: None,
                message: "the version is not one this document can summarise from".to_owned(),
            })));
        };
        let steps = self.change_log.steps.range(from..);
        let attribute = |key: &str| {
            steps
                .clone()
                .rev()
                .find(|step| step.touched.contains(key))
                .and_then(|step| step.actor.client())
        };
        Ok(Ok(diff(
            &self.change_log.steps[from].before,
            &after,
            options,
            &attribute,
        )))
    }
}

fn touched(before: &Projection, after: &Projection) -> BTreeSet<String> {
    let old: BTreeMap<_, _> = before.paragraphs.iter().map(|p| (&p.key, p)).collect();
    let new: BTreeMap<_, _> = after.paragraphs.iter().map(|p| (&p.key, p)).collect();
    old.keys()
        .chain(new.keys())
        .filter(|key| match (old.get(*key), new.get(*key)) {
            (Some(left), Some(right)) => differs(left, right),
            _ => true,
        })
        .map(|key| (*key).clone())
        .collect()
}

fn differs(before: &Para, after: &Para) -> bool {
    before.text != after.text || before.tracked != after.tracked
}

fn new_tracked<'a>(before: &[TrackedRun], after: &'a [TrackedRun]) -> Vec<&'a TrackedRun> {
    let mut unmatched = before.to_vec();
    after
        .iter()
        .filter(|run| match unmatched.iter().position(|old| old == *run) {
            Some(at) => {
                unmatched.swap_remove(at);
                false
            }
            None => true,
        })
        .collect()
}

fn anchor(paragraph: &Para, index: usize) -> ParagraphAnchor {
    ParagraphAnchor {
        story: "body".to_owned(),
        para_id: paragraph.para_id.clone(),
        index,
    }
}

fn authors(runs: &[&TrackedRun]) -> Option<String> {
    let names: BTreeSet<&str> = runs.iter().map(|run| run.author.as_str()).collect();
    (!names.is_empty()).then(|| names.into_iter().collect::<Vec<_>>().join(", "))
}

fn diff(
    before: &Projection,
    after: &Projection,
    options: &SummaryOptions,
    attribute: &dyn Fn(&str) -> Option<u64>,
) -> ChangeSummary<ParagraphAnchor> {
    let mut builder = SummaryBuilder::new(options);
    let old: BTreeMap<&str, &Para> = before
        .paragraphs
        .iter()
        .map(|paragraph| (paragraph.key.as_str(), paragraph))
        .collect();
    let new: BTreeSet<&str> = after
        .paragraphs
        .iter()
        .map(|paragraph| paragraph.key.as_str())
        .collect();
    for (index, paragraph) in after.paragraphs.iter().enumerate() {
        let added = new_tracked(
            old.get(paragraph.key.as_str())
                .map_or(&[][..], |old| &old.tracked),
            &paragraph.tracked,
        );
        let (kind, before_text, after_text) = match old.get(paragraph.key.as_str()) {
            None => (ChangeItemKind::Added, None, Some(paragraph.text.clone())),
            Some(old) if !differs(old, paragraph) => continue,
            Some(old) => {
                let (left, right) = changed_span(&old.text, &paragraph.text);
                if left.is_empty() && right.is_empty() {
                    (
                        ChangeItemKind::Modified,
                        Some(old.text.clone()),
                        Some(paragraph.text.clone()),
                    )
                } else {
                    (
                        ChangeItemKind::Modified,
                        Some(left.to_owned()),
                        Some(right.to_owned()),
                    )
                }
            }
        };
        builder.push(ChangeItem {
            kind,
            anchor: anchor(paragraph, index),
            location: paragraph.label.clone(),
            before: before_text,
            after: after_text,
            author: authors(&added),
            client_id: attribute(&paragraph.key),
            tracked: !added.is_empty(),
        });
    }
    for (index, paragraph) in before.paragraphs.iter().enumerate() {
        if new.contains(paragraph.key.as_str()) {
            continue;
        }
        builder.push(ChangeItem {
            kind: ChangeItemKind::Removed,
            anchor: anchor(paragraph, index),
            location: paragraph.label.clone(),
            before: Some(paragraph.text.clone()),
            after: None,
            author: None,
            client_id: attribute(&paragraph.key),
            tracked: false,
        });
    }
    builder.finish()
}

/// The paragraph changes a compare result holds over `original`, the bytes it compared from:
/// the same summary [`Document::changes_since`] gives for the edits that would write them.
/// A refused comparison is [`crate::Error::CompareRefused`].
pub fn summarize_compare(
    original: &[u8],
    result: &docx_edit::compare::CompareResult,
    options: &SummaryOptions,
) -> Result<ChangeSummary<ParagraphAnchor>> {
    let docx_edit::compare::CompareResult::Compared { docx, .. } = result else {
        return Err(crate::Error::CompareRefused);
    };
    let project = |bytes: &[u8]| -> Result<Projection> {
        let document = Document::open(bytes)?;
        Ok(docx_parse::nesting::with_nesting_stack(
            document.nesting_depth,
            || Projection::of(&document.model.body),
        ))
    };
    Ok(diff(&project(original)?, &project(docx)?, options, &|_| {
        None
    }))
}
