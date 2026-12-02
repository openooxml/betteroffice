//! Layout problems a format reports, and the bounded baselines `ChangedSince` compares against.

use std::collections::{BTreeMap, BTreeSet, VecDeque};
use std::fmt;
use std::sync::{Mutex, PoisonError};

use serde::{Deserialize, Serialize};

use crate::DocumentVersion;

/// A box in points from the top-left of its slide, page or sheet.
#[derive(Clone, Copy, Debug, Default, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Rect {
    pub x: f32,
    pub y: f32,
    pub w: f32,
    pub h: f32,
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum Severity {
    Error,
    Warning,
    Info,
}

/// What is wrong. Each format emits only the kinds it documents.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(
    tag = "type",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
#[non_exhaustive]
pub enum ProblemKind {
    TextOverflow,
    TextShrunkBelow {
        min_pt: f32,
    },
    ShapeOffSlide,
    OverlapsTitle,
    CellShowsHashes,
    TextCutOff,
    FormulaError {
        code: String,
    },
    /// A formula error the baseline version did not have.
    NewFormulaError {
        code: String,
    },
    TableWiderThanPage,
    ImageWiderThanPage,
    HeadingAtPageBottom,
    PageCountChanged {
        before: u32,
        after: u32,
    },
    FontSubstituted {
        requested: String,
        used: String,
    },
    PictureNotDrawn,
    EffectNotDrawn {
        name: String,
    },
    BrokenLink,
    BrokenReference,
}

/// One finding. `A` is the format's anchor type.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Problem<A> {
    pub kind: ProblemKind,
    pub anchor: A,
    /// One-based page, slide or sheet position.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub page: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bounds: Option<Rect>,
    pub detail: String,
    pub severity: Severity,
    /// Set by `ChangedSince` when the baseline version had the same problem.
    #[serde(default, skip_serializing_if = "is_false")]
    pub preexisting: bool,
}

fn is_false(value: &bool) -> bool {
    !*value
}

impl<A> Problem<A> {
    pub fn new(
        kind: ProblemKind,
        anchor: A,
        severity: Severity,
        detail: impl Into<String>,
    ) -> Self {
        Self {
            kind,
            anchor,
            page: None,
            bounds: None,
            detail: detail.into(),
            severity,
            preexisting: false,
        }
    }

    pub fn page(mut self, page: u32) -> Self {
        self.page = Some(page);
        self
    }

    pub fn bounds(mut self, bounds: Rect) -> Self {
        self.bounds = Some(bounds);
        self
    }
}

/// What a check covers.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum CheckScope<A> {
    /// Every problem in the document.
    All,
    /// Problems on the slides, sheets or paragraphs the anchors name.
    Anchors(Vec<A>),
    /// Problems in units that changed since a version this handle checked before, each marked
    /// `preexisting` when that version had it too.
    ChangedSince(DocumentVersion),
}

/// Thresholds with their defaults.
#[derive(Clone, Copy, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", default)]
pub struct CheckOptions {
    /// Text shrunk below this size by autofit is reported. Default 10 pt.
    pub min_font_pt: f32,
    /// Slack before a box counts as off the slide, page or column. Default 1 pt.
    pub bounds_tolerance_pt: f32,
    /// Overlap on both axes before a shape counts as over the title. Default 4 pt.
    pub title_overlap_pt: f32,
    /// A heading ending within this distance of the page's bottom margin, with nothing after
    /// it on the page, is stranded. Default 36 pt.
    pub heading_bottom_pt: f32,
}

impl Default for CheckOptions {
    fn default() -> Self {
        Self {
            min_font_pt: 10.0,
            bounds_tolerance_pt: 1.0,
            title_overlap_pt: 4.0,
            heading_bottom_pt: 36.0,
        }
    }
}

/// Why a check could not run.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(
    tag = "code",
    rename_all = "kebab-case",
    rename_all_fields = "camelCase"
)]
#[non_exhaustive]
pub enum CheckError {
    /// `ChangedSince` named a version this handle never checked, so no past state exists.
    UnknownVersion { version: DocumentVersion },
}

impl fmt::Display for CheckError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::UnknownVersion { version } => write!(
                f,
                "version {version} has no check baseline; run check(All) at that version first"
            ),
        }
    }
}

impl std::error::Error for CheckError {}

/// The problems and per-unit fingerprints a check saw at one version.
#[derive(Clone, Debug)]
pub struct CheckBaseline<A> {
    pub version: DocumentVersion,
    pub problems: Vec<Problem<A>>,
    /// Content hash by unit (slide, sheet, story).
    pub units: BTreeMap<String, u64>,
    pub pages: Option<u32>,
}

const MAX_BASELINES: usize = 16;

/// The last [`MAX_BASELINES`] full checks of a handle, newest last.
#[derive(Debug)]
pub struct CheckHistory<A> {
    baselines: Mutex<VecDeque<CheckBaseline<A>>>,
}

impl<A> Default for CheckHistory<A> {
    fn default() -> Self {
        Self {
            baselines: Mutex::new(VecDeque::new()),
        }
    }
}

impl<A: Clone> CheckHistory<A> {
    pub fn record(&self, baseline: CheckBaseline<A>) {
        let mut baselines = self
            .baselines
            .lock()
            .unwrap_or_else(PoisonError::into_inner);
        baselines.retain(|held| held.version != baseline.version);
        if baselines.len() == MAX_BASELINES {
            baselines.pop_front();
        }
        baselines.push_back(baseline);
    }

    pub fn get(&self, version: &DocumentVersion) -> Result<CheckBaseline<A>, CheckError> {
        self.baselines
            .lock()
            .unwrap_or_else(PoisonError::into_inner)
            .iter()
            .find(|held| &held.version == version)
            .cloned()
            .ok_or_else(|| CheckError::UnknownVersion {
                version: version.clone(),
            })
    }
}

/// The problems of `current` in units that changed since `baseline`, marked `preexisting` when
/// the baseline had them. A unit changed when its fingerprint differs or when one of its problems
/// appeared or went away.
pub fn changed_since<A: Clone + PartialEq>(
    current: &[Problem<A>],
    current_units: &BTreeMap<String, u64>,
    baseline: &CheckBaseline<A>,
    unit_of: impl Fn(&A) -> String,
) -> Vec<Problem<A>> {
    changed_since_by(current, current_units, baseline, unit_of, A::eq)
}

/// [`changed_since`] with `same_anchor` deciding whether two anchors name one place, for anchors
/// whose equality includes details that can change without the place changing.
pub fn changed_since_by<A: Clone>(
    current: &[Problem<A>],
    current_units: &BTreeMap<String, u64>,
    baseline: &CheckBaseline<A>,
    unit_of: impl Fn(&A) -> String,
    same_anchor: impl Fn(&A, &A) -> bool,
) -> Vec<Problem<A>> {
    let same = |left: &Problem<A>, right: &Problem<A>| {
        left.kind == right.kind && same_anchor(&left.anchor, &right.anchor)
    };
    let mut dirty = BTreeSet::new();
    for problem in current {
        if !baseline.problems.iter().any(|held| same(held, problem)) {
            dirty.insert(unit_of(&problem.anchor));
        }
    }
    for held in &baseline.problems {
        if !current.iter().any(|problem| same(held, problem)) {
            dirty.insert(unit_of(&held.anchor));
        }
    }
    for (unit, hash) in current_units {
        if baseline.units.get(unit) != Some(hash) {
            dirty.insert(unit.clone());
        }
    }
    current
        .iter()
        .filter(|problem| dirty.contains(&unit_of(&problem.anchor)))
        .map(|problem| {
            let mut problem = problem.clone();
            problem.preexisting = baseline.problems.iter().any(|held| same(held, &problem));
            problem
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn problem(anchor: &str) -> Problem<String> {
        Problem::new(
            ProblemKind::TextOverflow,
            anchor.to_owned(),
            Severity::Warning,
            "",
        )
    }

    #[test]
    fn only_dirty_units_are_reported() {
        let baseline = CheckBaseline {
            version: "v1".into(),
            problems: vec![problem("a:1")],
            units: BTreeMap::from([("a".into(), 1), ("b".into(), 1)]),
            pages: None,
        };
        let current = vec![problem("a:1"), problem("b:1"), problem("b:2")];
        let units = BTreeMap::from([("a".into(), 1), ("b".into(), 2)]);
        let found = changed_since(&current, &units, &baseline, |anchor| {
            anchor.split(':').next().unwrap().to_owned()
        });
        assert_eq!(found.len(), 2);
        assert!(found.iter().all(|problem| !problem.preexisting));
    }

    #[test]
    fn history_refuses_unknown_versions() {
        let history = CheckHistory::<String>::default();
        assert!(history.get(&"v".into()).is_err());
    }

    #[test]
    fn problems_serialize_in_camel_case() {
        let json = serde_json::to_value(Problem::new(
            ProblemKind::TextShrunkBelow { min_pt: 8.0 },
            "x".to_owned(),
            Severity::Info,
            "d",
        ))
        .unwrap();
        assert_eq!(json["kind"]["type"], "textShrunkBelow");
        assert_eq!(json["kind"]["minPt"], 8.0);
        assert_eq!(json["severity"], "info");
    }
}
