use std::fmt;

use serde::Serialize;
use serde_json::{Value, json};

pub type Result<T> = std::result::Result<T, DocumentToolError>;

#[derive(Debug, Clone, PartialEq, Serialize)]
pub struct DocumentToolError {
    pub code: String,
    pub message: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub details: Option<Value>,
}

/// The story and the paragraphs that a target names.
fn named(target: &docx_edit::EditTarget) -> Option<(&str, [&str; 2])> {
    use docx_edit::{EditTarget, SearchScope};
    let (story, first, last) = match target {
        EditTarget::Paragraph(target)
        | EditTarget::Search {
            within: SearchScope::Paragraph(target),
            ..
        } => (&target.story, &target.para_id, &target.para_id),
        EditTarget::Range(range) => (&range.story, &range.start.para_id, &range.end.para_id),
        EditTarget::Paragraphs {
            story,
            first_para_id,
            last_para_id,
        } => (story, first_para_id, last_para_id),
        _ => return None,
    };
    Some((story, [first, last]))
}

/// Whether `target` names paragraphs of a header, a footer or a note that are all there, by an ID
/// that no edit finds since it stands in another part too.
fn unreachable(
    document: &betteroffice_docx::Document,
    target: &docx_edit::EditTarget,
) -> Result<bool> {
    use docx_edit::StoryInfoKind::{Endnote, Footer, Footnote, Header};
    let Some((story, asked)) = named(target) else {
        return Ok(false);
    };
    document.with_session(|doc, ids| {
        let stories = doc.list_stories().stories;
        let find = |id: &str| stories.iter().find(|one| one.story == id);
        let root = find(story).and_then(|one| find(&one.root));
        if !root.is_some_and(|one| matches!(one.kind, Header | Footer | Footnote | Endnote)) {
            return Ok(false);
        }
        let lines = doc.paragraphs(story).unwrap_or_default();
        let found = |id: &str| lines.iter().any(|line| line.para_id == id);
        let there = |id: &str| lines.iter().any(|line| ids(story, &line.para_id) == id);
        Ok(asked.iter().all(|id| there(id)) && !asked.iter().all(|id| found(id)))
    })
}

impl DocumentToolError {
    pub(crate) fn new(code: &str, message: impl Into<String>) -> Self {
        Self {
            code: code.to_owned(),
            message: message.into(),
            details: None,
        }
    }

    /// The refusal of a step, for a request that holds the steps as `edits`.
    pub(crate) fn placed(self) -> Self {
        let step = self
            .details
            .as_ref()
            .and_then(|details| details.get("stepIndex"));
        match step.and_then(Value::as_u64) {
            Some(step) => self.at(format!("/edits/{step}")),
            None => self,
        }
    }

    /// The refusal of the field at `pointer`, a JSON Pointer into the request.
    pub(crate) fn at(mut self, pointer: String) -> Self {
        let details = self.details.get_or_insert_with(|| json!({}));
        if let Some(details) = details.as_object_mut() {
            details.insert("pointer".to_owned(), json!(pointer));
        }
        self
    }

    /// The refusal of a part of a request, which stands there at `above`.
    pub(crate) fn under(self, above: &str) -> Self {
        let pointer = self
            .details
            .as_ref()
            .and_then(|held| held["pointer"].as_str());
        let pointer = format!("{above}{}", pointer.unwrap_or_default());
        self.at(pointer)
    }

    pub(crate) fn engine(error: impl fmt::Display) -> Self {
        Self::new("ENGINE_ERROR", error.to_string())
    }

    pub(crate) fn refusal(
        document: &betteroffice_docx::Document,
        refusal: docx_edit::EditRefusal,
    ) -> Result<Self> {
        use betteroffice_docx::Error;
        use docx_edit::{ChangeKind, EditFailureCode, EditTarget, FindTextRequest, SearchScope};

        let target = refusal.failure.target.as_deref();
        if refusal.failure.code == EditFailureCode::MissingTarget
            && let Some(target) = target
            && unreachable(document, target)?
        {
            let message = "Headers, footers and notes cannot be changed here. Change the body.";
            let mut error = Self::new("UNSUPPORTED", message);
            error.details = Self::from(refusal).details;
            if let Some(details) = error.details.as_mut().and_then(Value::as_object_mut) {
                details.retain(|name, _| !["code", "message"].contains(&name.as_str()));
            }
            return Ok(error);
        }
        if refusal.failure.code != EditFailureCode::TrackedRevisionConflict {
            return Ok(refusal.into());
        }
        // A target's offsets are in its own view, so every change in its paragraphs is named.
        let conflicts = document.with_session(|doc, ids| -> Result<Vec<Value>> {
            let (story, targets) = match target {
                Some(EditTarget::Paragraph(p))
                | Some(EditTarget::Search {
                    within: SearchScope::Paragraph(p),
                    ..
                }) => (&p.story, vec![p.para_id.clone()]),
                Some(EditTarget::Search {
                    text,
                    within: SearchScope::Story { story },
                    view,
                }) => {
                    let found = doc.find_text(&FindTextRequest {
                        text: text.clone(),
                        within: SearchScope::Story {
                            story: story.clone(),
                        },
                        view: *view,
                        limit: Some(1),
                    })?;
                    let targets = found
                        .matches
                        .iter()
                        .map(|hit| ids(story, &hit.range.start.para_id))
                        .collect();
                    (story, targets)
                }
                Some(EditTarget::Range(r)) => (&r.story, vec![r.start.para_id.clone()]),
                Some(EditTarget::Paragraphs {
                    story,
                    first_para_id,
                    last_para_id,
                }) => {
                    let mut targets: Vec<_> = doc
                        .paragraphs(story)
                        .map_err(Error::Edit)?
                        .iter()
                        .map(|p| ids(story, &p.para_id))
                        .skip_while(|id| id != first_para_id)
                        .take_while(|id| id != last_para_id)
                        .collect();
                    targets.push(last_para_id.clone());
                    (story, targets)
                }
                _ => return Ok(Vec::new()),
            };
            let mut conflicts = Vec::new();
            for change in doc.list_changes(story).map_err(Error::Operation)? {
                let range = change.range;
                let first = ids(story, &range.start.para);
                let last = ids(story, &range.end.para);
                // Paragraph formatting is the paragraph's own; a revised mark also holds the next one.
                let formatting = change.kind == ChangeKind::ParagraphPropertiesChanged;
                if targets.contains(&first) || !formatting && targets.contains(&last) {
                    let kind = match change.kind {
                        ChangeKind::Insertion => "insertion",
                        ChangeKind::Deletion => "deletion",
                        ChangeKind::ParagraphMarkInsertion => "pPrIns",
                        ChangeKind::ParagraphMarkDeletion => "pPrDel",
                        ChangeKind::ParagraphPropertiesChanged => "pPrChange",
                        ChangeKind::RunPropertiesChanged => "rPrChange",
                        ChangeKind::TableRowInsertion => "trIns",
                        ChangeKind::TableRowDeletion => "trDel",
                        ChangeKind::TableInsertion => "tableIns",
                        ChangeKind::TableDeletion => "tableDel",
                    };
                    conflicts.push(json!({
                        "revisionId": change.revision_id, "author": change.author,
                        "kind": kind, "ref": first, "range": {
                            "story": story,
                            "start": { "paraId": first, "offset": range.start.offset },
                            "end": { "paraId": last, "offset": range.end.offset },
                        }
                    }));
                }
            }
            Ok(conflicts)
        })?;
        if conflicts.is_empty() {
            return Ok(refusal.into());
        }
        Ok(Self {
            details: Some(json!({ "conflicts": conflicts })),
            ..Self::new("TRACKED_REVISION_CONFLICT", refusal.failure.message)
        })
    }
}

impl From<docx_edit::EditRefusal> for DocumentToolError {
    fn from(refusal: docx_edit::EditRefusal) -> Self {
        use docx_edit::EditFailureCode;

        let failure = refusal.failure;
        let code = match failure.code {
            EditFailureCode::StaleVersion => "STALE_TARGET",
            EditFailureCode::TrackedRevisionConflict => "PROTECTED_CONTENT",
            EditFailureCode::MissingTarget => "missing-target",
            EditFailureCode::AmbiguousTarget => "ambiguous-target",
            EditFailureCode::ContentMismatch => "content-mismatch",
            EditFailureCode::OverlappingSteps => "overlapping-steps",
            EditFailureCode::LockedTarget => "locked-target",
            EditFailureCode::Unsupported => "unsupported",
            EditFailureCode::InvalidStep => "invalid-step",
            EditFailureCode::LimitExceeded => "limit-exceeded",
            _ => "ENGINE_ERROR",
        };
        Self {
            details: Some(json!(failure)),
            ..Self::new(code, failure.message)
        }
    }
}

impl From<betteroffice_pptx::EditRefusal> for DocumentToolError {
    fn from(refusal: betteroffice_pptx::EditRefusal) -> Self {
        let failure = refusal.failure;
        let code = json!(failure.code);
        Self {
            details: Some(json!(failure)),
            ..Self::new(code.as_str().unwrap_or("ENGINE_ERROR"), failure.message)
        }
    }
}

impl From<betteroffice_xlsx::EditRefusal> for DocumentToolError {
    fn from(refusal: betteroffice_xlsx::EditRefusal) -> Self {
        let mut failure = refusal.failure;
        // Its sheet id is the engine's own, not one an agent can use.
        failure.target = None;
        let code = json!(failure.code);
        Self {
            details: Some(json!(failure)),
            ..Self::new(code.as_str().unwrap_or("ENGINE_ERROR"), failure.message)
        }
    }
}

impl fmt::Display for DocumentToolError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&self.message)
    }
}

impl std::error::Error for DocumentToolError {}

impl From<betteroffice_docx::Error> for DocumentToolError {
    fn from(error: betteroffice_docx::Error) -> Self {
        use betteroffice_docx::structured::ExportFailureCode;
        use betteroffice_docx::{EditError, Error, OpError, SessionSaveError};
        use docx_parse::ParseError;

        let code = match &error {
            Error::SessionConflict => {
                return Self::new(
                    "UNSUPPORTED",
                    "The editing session is unavailable after a direct model change.",
                );
            }
            Error::SessionSave(SessionSaveError::Unsupported(_)) => "UNSUPPORTED",
            Error::ParagraphNotFound(_)
            | Error::Edit(EditError::ParagraphNotFound(_))
            | Error::Operation(OpError::UnknownPara(_)) => "UNKNOWN_REF",
            Error::Edit(EditError::StoryNotFound(_) | EditError::CellHasNoStory(_))
            | Error::Operation(OpError::UnknownStory(_) | OpError::CellHasNoStory(_)) => {
                "UNKNOWN_STORY"
            }
            Error::Edit(EditError::InvalidRange { .. } | EditError::OutOfBounds { .. })
            | Error::Operation(
                OpError::EmptyRange | OpError::InvalidRange { .. } | OpError::OutOfBounds { .. },
            ) => "INVALID_RANGE",
            Error::RenderTooLarge { .. } | Error::RenderAreaTooLarge { .. } => "PAGE_TOO_LARGE",
            #[cfg(feature = "fonts")]
            Error::FontSource(_) => "FONT_UNAVAILABLE",
            Error::ResourceLimit(_) | Error::Parse(ParseError::ResourceLimit { .. }) => {
                "LIMIT_EXCEEDED"
            }
            Error::Export(failure) => {
                let code = match failure.code {
                    ExportFailureCode::InvalidOptions => "INVALID_ARGUMENT",
                    ExportFailureCode::LimitExceeded => "LIMIT_EXCEEDED",
                    ExportFailureCode::Unsupported
                    | ExportFailureCode::UnsupportedRevisionLayout => "UNSUPPORTED",
                    _ => "ENGINE_ERROR",
                };
                return Self::new(code, &failure.message);
            }
            _ => "ENGINE_ERROR",
        };
        Self::new(code, error.to_string())
    }
}

impl From<betteroffice_pptx::Error> for DocumentToolError {
    fn from(error: betteroffice_pptx::Error) -> Self {
        use betteroffice_pptx::{
            EditError, Error, ExportError, ExportFailureCode, PptxError, ProposalError, RenderError,
        };

        let code = match &error {
            Error::Proposal(ProposalError::NotFound(_)) => return crate::proposals::closed(),
            Error::Proposal(ProposalError::Stale(refs)) => return crate::proposals::stale(refs),
            Error::Proposal(ProposalError::Invalid(_)) => "INVALID_ARGUMENT",
            Error::Proposal(ProposalError::PictureMediaTooLarge { .. }) => "EDIT_LIMIT",
            Error::Edit(edit) | Error::Proposal(ProposalError::Edit(edit)) => match edit {
                EditError::SlideNotFound(_) => "UNKNOWN_SLIDE",
                EditError::ShapeNotFound(_) => "UNKNOWN_SHAPE",
                EditError::StoryNotFound(_) => "UNKNOWN_STORY",
                EditError::OutOfBounds { .. } | EditError::ParagraphBoundary { .. } => {
                    "INVALID_RANGE"
                }
                EditError::InvalidGeometry(_)
                | EditError::InvalidText(_)
                | EditError::InvalidFill(_)
                | EditError::InvalidAdjustment(_)
                | EditError::InvalidTable(_) => "INVALID_ARGUMENT",
                EditError::CollaborativeStructureOperation => "UNSUPPORTED",
                _ => "ENGINE_ERROR",
            },
            #[cfg(feature = "fonts")]
            Error::FontSource(_) => "FONT_UNAVAILABLE",
            Error::Render(RenderError::NoFont) => "FONT_UNAVAILABLE",
            Error::Render(RenderError::SlideNotFound(index)) => {
                let page = index.saturating_add(1);
                return Self::new("SLIDE_OUT_OF_RANGE", format!("slide {page} does not exist"));
            }
            Error::Parse(PptxError::ResourceLimit { .. })
            | Error::Render(RenderError::ResourceLimit(_)) => "LIMIT_EXCEEDED",
            Error::Export(ExportError::Refused(failure)) => match failure.code {
                ExportFailureCode::InvalidOptions => "INVALID_ARGUMENT",
                ExportFailureCode::LimitExceeded => "LIMIT_EXCEEDED",
                ExportFailureCode::InvalidContent => "ENGINE_ERROR",
            },
            _ => "ENGINE_ERROR",
        };
        Self::new(code, error.to_string())
    }
}

impl From<betteroffice_xlsx::Error> for DocumentToolError {
    fn from(error: betteroffice_xlsx::Error) -> Self {
        use betteroffice_xlsx::{Error, RenderError};
        use xlsx_parse::ParseError;

        let code = match &error {
            Error::ProposalNotFound(_) => return crate::proposals::closed(),
            Error::StaleProposal(cells) => {
                let refs: Vec<_> = cells
                    .iter()
                    .map(|at| format!("sheet:{}!{}", at.sheet.0, at.cell.to_a1()))
                    .collect();
                return crate::proposals::stale(&refs);
            }
            Error::LockedTarget(_) => "LOCKED_SHEET",
            Error::InvalidOperation(_) => "invalid-step",
            Error::Operation(_) | Error::Spreadsheet(ParseError::UnsupportedEdit(_)) => {
                "unsupported"
            }
            Error::SheetOutOfRange(_) => "UNKNOWN_SHEET",
            Error::CellOutOfRange(_) => "INVALID_RANGE",
            Error::InvalidScale(_) => "INVALID_SCALE",
            #[cfg(feature = "fonts")]
            Error::FontSource(_) => "FONT_UNAVAILABLE",
            Error::FontUnavailable { .. } => "FONT_UNAVAILABLE",
            Error::InvalidViewport | Error::InvalidRequest(_) => "INVALID_ARGUMENT",
            Error::RenderTooLarge { .. } | Error::RenderAreaTooLarge { .. } => "PREVIEW_LIMIT",
            Error::RangeTooLarge { .. } => "RANGE_LIMIT",
            Error::DisplayTooLarge { .. }
            | Error::CollaborationDataTooLarge { .. }
            | Error::CollaborationPendingUpdatesTooMany { .. }
            | Error::RecoveryCheckpointTooLarge { .. }
            | Error::DisplayList(RenderError::ChartOpBudgetExceeded { .. })
            | Error::Spreadsheet(
                ParseError::DepthExceeded
                | ParseError::TooManyCells
                | ParseError::TooManyStrings
                | ParseError::TooManyDefinedNames
                | ParseError::TooManyHyperlinks
                | ParseError::TooManyColumnStyles
                | ParseError::TooManyRowStyles
                | ParseError::TooManyStyles
                | ParseError::TreeTooLarge
                | ParseError::TooManyCharts,
            ) => "LIMIT_EXCEEDED",
            _ => "ENGINE_ERROR",
        };
        Self::new(code, error.to_string())
    }
}

#[cfg(test)]
mod tests {
    use serde_json::json;

    use super::*;

    #[test]
    fn error_codes_follow_variants_and_absent_details_are_omitted() {
        let error = DocumentToolError::from(betteroffice_docx::Error::Render("too large".into()));
        assert_eq!(error.to_string(), "too large");
        assert_eq!(
            serde_json::to_value(error).unwrap(),
            json!({ "code": "ENGINE_ERROR", "message": "too large" })
        );
        let error = DocumentToolError::from(betteroffice_docx::Error::RenderTooLarge {
            width: 16_385,
            height: 1,
            max: 16_384,
        });
        assert_eq!(error.code, "PAGE_TOO_LARGE");
        let render = betteroffice_pptx::RenderError::SlideNotFound(9);
        let error = DocumentToolError::from(betteroffice_pptx::Error::Render(render));
        assert_eq!(error.code, "SLIDE_OUT_OF_RANGE");
        assert_eq!(error.message, "slide 10 does not exist");
        let render = betteroffice_pptx::RenderError::NoFont;
        let error = DocumentToolError::from(betteroffice_pptx::Error::Render(render));
        assert_eq!(error.code, "FONT_UNAVAILABLE");
        let render = betteroffice_pptx::RenderError::ResourceLimit("too large".into());
        let error = DocumentToolError::from(betteroffice_pptx::Error::Render(render));
        assert_eq!(error.code, "LIMIT_EXCEEDED");
        let error = DocumentToolError::from(betteroffice_xlsx::Error::RenderTooLarge {
            width: 16_385,
            height: 1,
            max: 16_384,
        });
        assert_eq!(error.code, "PREVIEW_LIMIT");
        let error = DocumentToolError::from(betteroffice_xlsx::Error::RangeTooLarge {
            rows: 2,
            cols: 2,
            max: 3,
        });
        assert_eq!(error.code, "RANGE_LIMIT");
        let pictures = betteroffice_pptx::ProposalError::PictureMediaTooLarge {
            total_bytes: 2,
            limit_bytes: 1,
        };
        let error = DocumentToolError::from(betteroffice_pptx::Error::Proposal(pictures));
        assert_eq!(error.code, "EDIT_LIMIT");
    }
}
