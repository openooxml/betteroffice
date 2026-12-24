//! What the layout checks of all formats share.

use std::collections::{BTreeMap, HashSet};
use std::fmt::{self, Debug, Write};

use serde::{Deserialize, Serialize};

use crate::{DocumentToolError, Rect, Result};

/// Findings one check lists.
const MAX_LISTED: usize = 1_000;
/// Findings one check collects and a baseline remembers.
const MAX_FOUND: usize = 100_000;
const PT_PER_PX: f64 = 0.75;

#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum Severity {
    /// Content is missing or unreadable.
    Error,
    Warning,
    Info,
}

/// What is wrong. Each format reports the kinds its `check` names.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(
    tag = "type",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
#[non_exhaustive]
pub enum ProblemKind {
    TextOverflow,
    TextShrunkBelow,
    ShapeOffSlide,
    OverlapsTitle,
    CellShowsHashes,
    TextCutOff,
    FormulaError { code: String },
    TableWiderThanPage,
    ImageWiderThanPage,
    HeadingAtPageBottom,
    EmptyParagraphRun,
    PageCountChanged { before: u32, after: u32 },
    FontSubstituted { requested: String, used: String },
    PictureNotDrawn,
    EffectNotDrawn { name: String },
    BrokenLink,
    BrokenReference,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Problem<A> {
    pub kind: ProblemKind,
    #[serde(rename = "ref", skip_serializing_if = "Option::is_none")]
    pub reference: Option<String>,
    /// Where it is, as `locate` and `render_around` take it; `None` for the whole document or page.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub anchor: Option<A>,
    /// One-based page or slide, the first one that shows the problem.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub page: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bounds: Option<Rect>,
    pub detail: String,
    pub severity: Severity,
    /// The earlier check had this problem at this place too.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub preexisting: bool,
}

impl<A> Problem<A> {
    pub(crate) fn new(kind: ProblemKind, severity: Severity, detail: impl Into<String>) -> Self {
        Self {
            kind,
            reference: None,
            anchor: None,
            page: None,
            bounds: None,
            detail: detail.into(),
            severity,
            preexisting: false,
        }
    }

    pub(crate) fn at(mut self, reference: impl Into<String>, anchor: A) -> Self {
        self.reference = Some(reference.into());
        self.anchor = Some(anchor);
        self
    }

    pub(crate) fn page(mut self, page: u32) -> Self {
        self.page = Some(page);
        self
    }

    pub(crate) fn bounds(mut self, bounds: Rect) -> Self {
        self.bounds = Some(bounds);
        self
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields, default)]
pub struct CheckOptions {
    /// Slide text that autofit shrank below this size is reported.
    pub min_font_pt: f64,
    /// How far something may reach past its box, slide, or page.
    pub bounds_tolerance_pt: f64,
    /// How far a shape may reach over the title, in both directions.
    pub title_overlap_pt: f64,
}

impl Default for CheckOptions {
    fn default() -> Self {
        Self {
            min_font_pt: 10.0,
            bounds_tolerance_pt: 1.0,
            title_overlap_pt: 4.0,
        }
    }
}

impl CheckOptions {
    pub(crate) fn tolerance_px(&self) -> f64 {
        self.bounds_tolerance_pt / PT_PER_PX
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CheckRequest<A> {
    /// Checks only these places; without it, the whole document.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub anchors: Option<Vec<A>>,
    /// The baseline of an earlier check. Problems it had are left out unless something around them
    /// changed since.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub since: Option<CheckBaseline<A>>,
    #[serde(default)]
    pub options: CheckOptions,
}

impl<A> Default for CheckRequest<A> {
    fn default() -> Self {
        Self {
            anchors: None,
            since: None,
            options: CheckOptions::default(),
        }
    }
}

/// All a check found, in a form a later check compares with. Keep it as it is.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CheckBaseline<A> {
    #[serde(skip_serializing_if = "Option::is_none")]
    anchors: Option<Vec<A>>,
    options: CheckOptions,
    #[serde(skip_serializing_if = "Option::is_none")]
    pages: Option<u32>,
    complete: bool,
    /// The states of the problems found, by kind and place.
    seen: BTreeMap<String, Vec<String>>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CheckResult<A> {
    pub version: String,
    /// Pages or slides; `None` for a workbook.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub page_count: Option<u32>,
    pub problems: Vec<Problem<A>>,
    /// How many problems there are; `problems` lists the first 1,000, the most severe first when
    /// there are more.
    pub total: u32,
    /// What the check could not cover or can only estimate.
    pub warnings: Vec<String>,
    pub baseline: CheckBaseline<A>,
}

/// Hashes text the same way in every build, so that a stored baseline stays comparable.
#[derive(Clone, Copy)]
pub(crate) struct State(u64);

impl State {
    pub(crate) fn new() -> Self {
        Self(0xcbf2_9ce4_8422_2325)
    }

    pub(crate) fn add(&mut self, value: &dyn Debug) {
        let _ = write!(self, "{value:?}\0");
    }

    pub(crate) fn add_bytes(&mut self, bytes: &[u8]) {
        for byte in bytes {
            self.0 = (self.0 ^ u64::from(*byte)).wrapping_mul(0x0100_0000_01b3);
        }
    }
}

impl Write for State {
    fn write_str(&mut self, text: &str) -> fmt::Result {
        self.add_bytes(text.as_bytes());
        Ok(())
    }
}

impl fmt::Display for State {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "{:016x}", self.0)
    }
}

pub(crate) struct Findings<'a, A> {
    request: &'a CheckRequest<A>,
    /// The problems, each with its place and what surrounds it there.
    problems: Vec<(Problem<A>, State, State)>,
    known: HashSet<u64>,
    warnings: Vec<String>,
    /// What was not looked at: where first, and all its places.
    skipped: BTreeMap<&'static str, (String, HashSet<u64>)>,
    complete: bool,
}

impl<'a, A: Clone + Debug + PartialEq> Findings<'a, A> {
    pub(crate) fn new(request: &'a CheckRequest<A>) -> Result<Self> {
        let options = &request.options;
        let sizes = [
            options.min_font_pt,
            options.bounds_tolerance_pt,
            options.title_overlap_pt,
        ];
        if sizes.iter().any(|size| !size.is_finite() || *size < 0.0) {
            return Err(DocumentToolError::new(
                "INVALID_ARGUMENT",
                "check options must be finite and nonnegative",
            ));
        }
        if let Some(since) = &request.since
            && (since.options != *options
                || since.anchors.is_some() && since.anchors != request.anchors)
        {
            return Err(DocumentToolError::new(
                "INVALID_ARGUMENT",
                "the earlier check had other options or anchors; repeat it with these",
            ));
        }
        Ok(Self {
            request,
            problems: Vec::new(),
            known: HashSet::new(),
            warnings: Vec::new(),
            skipped: BTreeMap::new(),
            complete: true,
        })
    }

    /// Adds a problem unless the same one was added. `state` stands for what surrounds it.
    pub(crate) fn push(&mut self, problem: Problem<A>, state: State) {
        let place = problem.anchor.clone();
        self.push_at(problem, &place, state);
    }

    /// `push` for an anchor that can stand for something else in a later document: `place` cannot.
    pub(crate) fn push_at(&mut self, problem: Problem<A>, place: &dyn Debug, mut state: State) {
        let mut at = State::new();
        at.add(&(&problem.kind, place));
        state.add(&problem.detail);
        let mut whole = state;
        whole.add(&at.0);
        if !self.known.insert(whole.0) {
            return;
        }
        if self.problems.len() == MAX_FOUND {
            return self.incomplete(format!("The check stopped at {MAX_FOUND} problems."));
        }
        self.problems.push((problem, at, state));
    }

    /// Reports a stand-in font once per document.
    pub(crate) fn font(&mut self, requested: &str, used: &str, page: Option<u32>) {
        let mut problem = Problem::new(
            ProblemKind::FontSubstituted {
                requested: requested.to_owned(),
                used: used.to_owned(),
            },
            Severity::Info,
            format!("{requested} is drawn with {used}"),
        );
        problem.page = page;
        self.push(problem, State::new());
        self.warn(
            "Fonts were substituted, so widths, line breaks, and page breaks are only near the \
             ones Office shows.",
        );
    }

    pub(crate) fn warn(&mut self, warning: impl Into<String>) {
        let warning = warning.into();
        if !self.warnings.contains(&warning) {
            self.warnings.push(warning);
        }
    }

    /// Names in the warnings something that no check of this document looks at.
    pub(crate) fn skip(&mut self, what: &'static str, place: String) {
        let mut state = State::new();
        state.add(&place);
        let skipped = self.skipped.entry(what);
        skipped
            .or_insert_with(|| (place, HashSet::new()))
            .1
            .insert(state.0);
    }

    /// Warns that part of the document was not checked, though a later check may reach it.
    pub(crate) fn incomplete(&mut self, warning: impl Into<String>) {
        self.complete = false;
        self.warn(warning);
    }

    pub(crate) fn finish(mut self, version: String, page_count: Option<u32>) -> CheckResult<A> {
        let since = self.request.since.as_ref();
        if since.is_some_and(|since| !since.complete) {
            self.warn("The earlier check was incomplete, so older problems can look new.");
        }
        for (what, (first, places)) in std::mem::take(&mut self.skipped) {
            let count = places.len();
            self.warn(format!(
                "Not checked: {what} (places: {count}, first: {first})."
            ));
        }
        let mut earlier = since.map(|since| since.seen.clone()).unwrap_or_default();
        let mut seen = BTreeMap::<String, Vec<String>>::new();
        let mut changed = Vec::new();
        for (problem, place, state) in self.problems {
            let (place, state) = (place.to_string(), state.to_string());
            let states = earlier.get_mut(&place);
            let same = states.and_then(|states| {
                let index = states.iter().position(|before| *before == state)?;
                Some(states.swap_remove(index))
            });
            if same.is_none() {
                changed.push((place.clone(), problem));
            }
            seen.entry(place).or_default().push(state);
        }
        let mut problems: Vec<_> = changed
            .into_iter()
            .map(|(place, mut problem)| {
                problem.preexisting = earlier
                    .get_mut(&place)
                    .is_some_and(|states| states.pop().is_some());
                problem
            })
            .collect();
        let pages_before = since.and_then(|since| since.pages);
        if let (Some(before), Some(after)) = (pages_before, page_count)
            && before != after
        {
            problems.push(Problem::new(
                ProblemKind::PageCountChanged { before, after },
                Severity::Info,
                format!("the document went from {before} to {after} pages"),
            ));
        }
        let total = problems.len();
        if total > MAX_LISTED {
            problems.sort_by_key(|problem| problem.severity);
            problems.truncate(MAX_LISTED);
            self.warnings.push(format!(
                "Only the {MAX_LISTED} most severe of {total} problems are listed."
            ));
        }
        CheckResult {
            version,
            page_count,
            problems,
            total: total as u32,
            warnings: self.warnings,
            baseline: CheckBaseline {
                anchors: self.request.anchors.clone(),
                options: self.request.options,
                pages: page_count,
                complete: self.complete,
                seen,
            },
        }
    }
}

/// What follows the name in the tags of one kind, whatever their prefix.
pub(crate) fn tags<'a>(xml: &'a str, name: &str) -> impl Iterator<Item = &'a str> {
    xml.split('<').skip(1).filter_map(move |tag| {
        let end = tag.find(|c: char| c.is_whitespace() || c == '>' || c == '/')?;
        let (own, rest) = tag.split_at(end);
        (own.rsplit(':').next() == Some(name)).then_some(rest)
    })
}

/// The attribute of a tag from [`tags`], whatever its prefix.
pub(crate) fn attribute<'a>(tag: &'a str, name: &str) -> Option<&'a str> {
    let mut rest = tag;
    loop {
        let (own, value) = rest.split_once('=')?;
        let value = value.trim_start();
        let quote = value.chars().next().filter(|c| matches!(c, '"' | '\''))?;
        let (value, after) = value[1..].split_once(quote)?;
        if own.contains('>') {
            return None;
        }
        if own.trim().rsplit(':').next() == Some(name) {
            return Some(value);
        }
        rest = after;
    }
}

/// A length for people: points, without a fraction.
pub(crate) fn pt(px: f64) -> String {
    format!("{:.0} pt", px * PT_PER_PX)
}
