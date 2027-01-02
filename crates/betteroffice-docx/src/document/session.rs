use std::borrow::Cow;
#[cfg(test)]
use std::cell::Cell;
use std::collections::{BTreeMap, BTreeSet};
use std::sync::Arc;
use std::sync::atomic::{AtomicU64, Ordering};

use docx_edit::save::session::{SessionSaveError, SessionSaveOptions, Unsupported};
use docx_edit::structured::Anchor;
use docx_edit::{
    ChangeTarget, DocumentVersion, EditApplication, EditCtx, EditError, EditFailure,
    EditFailureCode, EditOperation, EditRefusal, EditRequest, EditTarget, EditValidation,
    EditingDoc, MAX_UPDATE_BYTES, ParagraphIdentities, ParagraphIdentity, ParagraphRef,
    ParagraphTarget, PeerMetadataError, Receipt, ResolvedControl, SearchScope, TextRange,
    TextTarget, UndoSession, seed_from_docx_with_generation_and_limits,
};
use docx_parse::block::BlockContent;
use docx_parse::document::DocumentBody;
use docx_parse::inline::{Hyperlink, InlineNode, RunContent};
use docx_parse::paragraph::{Paragraph, ParagraphContent};
use docx_parse::paragraph_identity::{
    ParagraphOccurrence, UnusualSpots, paragraph_occurrences, patch_paragraph_ids,
};
use docx_parse::relationships::{
    RelationshipTarget, office_document_path, relationship_types, resolve_relationship_target,
};
use docx_parse::s9::{S9ParseOptions, parse_docx_s9_wire_with_limits};
use docx_parse::serializer::s13::{element_span, write_docx_s13_parts_with_used_patches};
use docx_parse::serializer::{
    DroppedStructure, S13ParagraphId, S13ParagraphIds, S13SaveRequest, S13SpliceAnchor,
};
use docx_parse::xml::{ParseBudget, XmlElement, namespaces, parse_xml};
use sha2::{Digest, Sha256};

use super::{
    Dirty, Document, EmptyInsertion, Locator, SAVE_SEED_MAX_INFLATED_BYTES,
    SAVE_SEED_MAX_PARAGRAPHS, body_part, collect_paragraphs, part_path, plain_run_template,
    story_paragraph_range, visit_paragraphs_mut,
};
use crate::{Error, Result, SaveReport};

static OPENED: AtomicU64 = AtomicU64::new(0);

#[cfg(test)]
thread_local! {
    static FAIL_NEXT_SESSION_PACKAGE_WRITE: Cell<bool> = const { Cell::new(false) };
}

const STANDALONE_CLIENT_ID: u64 = 1;
const SEED_CLIENT_START: u64 = (1 << 53) - (1 << 49);
const MAX_CLIENT_ID: u64 = SEED_CLIENT_START - 1;

/// Runs work on an editing session with the localized Normal name of the document's opening,
/// which every later read of the source needs.
fn on_session_stack<T>(depth: usize, localized_normal: &str, run: impl FnOnce() -> T) -> T {
    docx_parse::nesting::with_nesting_stack(depth, || {
        docx_parse::styles::with_localized_normal_name(localized_normal, run)
    })
}

pub(super) fn validate_client_id(client_id: u64) -> Result<()> {
    if !(2..=MAX_CLIENT_ID).contains(&client_id) {
        return Err(Error::InvalidClientId {
            client_id,
            max: MAX_CLIENT_ID,
        });
    }
    Ok(())
}

fn invalid_sync(message: impl Into<String>) -> Error {
    Error::Edit(EditError::InvalidUpdate(message.into()))
}

fn invalid_state_vector(message: impl Into<String>) -> Error {
    Error::Edit(EditError::InvalidStateVector(message.into()))
}

fn check_sync_size(bytes: &[u8], kind: &str) -> Result<()> {
    if bytes.len() > MAX_UPDATE_BYTES {
        return Err(invalid_sync(format!(
            "{kind} exceeds {MAX_UPDATE_BYTES} bytes"
        )));
    }
    Ok(())
}

fn read_vector_var(bytes: &mut &[u8], bits: u32) -> Result<u64> {
    let mut value = 0;
    for shift in (0..bits).step_by(7) {
        let (&byte, rest) = bytes
            .split_first()
            .ok_or_else(|| invalid_state_vector("truncated state vector"))?;
        *bytes = rest;
        let payload = u64::from(byte & 0x7f);
        if payload >= 1 << (bits - shift).min(7) {
            break;
        }
        value |= payload << shift;
        if byte & 0x80 == 0 {
            return Ok(value);
        }
    }
    Err(invalid_state_vector("state-vector integer out of range"))
}

fn visit_state_vector(
    mut bytes: &[u8],
    mut visit: impl FnMut(u64, u32) -> Result<()>,
) -> Result<()> {
    if bytes.len() > MAX_UPDATE_BYTES {
        return Err(invalid_state_vector(format!(
            "state vector exceeds {MAX_UPDATE_BYTES} bytes"
        )));
    }
    let count = read_vector_var(&mut bytes, 32)?;
    if count as usize > bytes.len() / 2 {
        return Err(invalid_state_vector("invalid state-vector entry count"));
    }
    for _ in 0..count {
        let client = read_vector_var(&mut bytes, 53)?;
        let clock = read_vector_var(&mut bytes, 32)? as u32;
        visit(client, clock)?;
    }
    if !bytes.is_empty() {
        return Err(invalid_state_vector("trailing bytes in state vector"));
    }
    Ok(())
}

fn contains_comment_marker<'a>(element: &'a XmlElement, parents: &mut Vec<&'a XmlElement>) -> bool {
    parents.push(element);
    let marker = matches!(
        element.local_name(),
        "commentRangeStart" | "commentRangeEnd" | "commentReference"
    ) && {
        let prefix = element.namespace_prefix();
        let declaration =
            prefix.map_or_else(|| "xmlns".to_owned(), |prefix| format!("xmlns:{prefix}"));
        parents
            .iter()
            .rev()
            .find_map(|scope| scope.attributes.get(&declaration))
            .map_or(prefix == Some("w"), |uri| {
                matches!(
                    uri.as_str(),
                    namespaces::W | "http://purl.oclc.org/ooxml/wordprocessingml/main"
                )
            })
    };
    let found = marker
        || element
            .child_elements()
            .any(|child| contains_comment_marker(child, parents));
    parents.pop();
    found
}

/// A version-token nonce no other document opened by this process shares.
pub(super) fn version_nonce(seed: &str) -> u64 {
    let digest = u64::from_str_radix(&seed[..16], 16).unwrap_or_default();
    digest ^ OPENED.fetch_add(1, Ordering::Relaxed).rotate_left(32)
}

/// An edit run on the editing session.
#[cfg_attr(test, derive(Clone))]
enum SessionOp<'a> {
    Batch(Cow<'a, EditRequest>),
    Accept(ChangeTarget),
    Reject(ChangeTarget),
    Replace {
        story: String,
        key: String,
        text: String,
        context: EditCtx,
        preserve_link: Option<(u32, &'a str)>,
    },
    Remote(&'a [u8]),
}

/// The editing session of a document's current state.
struct Replica {
    doc: EditingDoc,
    undo: UndoSession,
    /// The state digest and vector of the seeded source.
    base: Vec<u8>,
    aliases: BTreeMap<String, BTreeMap<String, String>>,
    model_ids: ModelIds,
}

impl Replica {
    fn request(&self, request: &EditRequest) -> EditRequest {
        let mut request = request.clone();
        request.expect_version = self.doc.version();
        if self.aliases.is_empty() {
            return request;
        }
        let translate = |story: &str, id: &mut String| {
            if let Some(key) = self
                .aliases
                .get(story)
                .and_then(|keys| keys.get(id.as_str()))
            {
                id.clone_from(key);
            }
        };
        for step in &mut request.steps {
            match &mut step.operation {
                EditOperation::InsertText { target, .. }
                | EditOperation::ReplaceText { target, .. }
                | EditOperation::DeleteText { target }
                | EditOperation::FormatText { target, .. } => match target {
                    TextTarget::Paragraph(target)
                    | TextTarget::Search {
                        within: SearchScope::Paragraph(target),
                        ..
                    } => translate(&target.story, &mut target.para_id),
                    TextTarget::Range(range) => {
                        translate(&range.story, &mut range.start.para_id);
                        translate(&range.story, &mut range.end.para_id);
                    }
                    _ => {}
                },
                EditOperation::InsertParagraphs { target, .. }
                | EditOperation::SetParagraphStyle { target, .. }
                | EditOperation::InsertPageBreakAfter { target }
                | EditOperation::InsertSectionBreakAfter { target, .. } => {
                    translate(&target.story, &mut target.para_id);
                }
                EditOperation::DeleteParagraphs {
                    story,
                    first_para_id,
                    last_para_id,
                } => {
                    translate(story, first_para_id);
                    translate(story, last_para_id);
                }
                _ => {}
            }
        }
        request
    }

    fn run(&self, op: &SessionOp<'_>) -> Result<Outcome> {
        #[cfg(test)]
        tests::count_run();
        Ok(match op {
            SessionOp::Batch(request) => self.apply_batch(&self.request(request))?,
            SessionOp::Accept(target) => {
                Outcome::Resolved(self.doc.accept_change(&resolve_context(), target)?)
            }
            SessionOp::Reject(target) => {
                Outcome::Resolved(self.doc.reject_change(&resolve_context(), target)?)
            }
            SessionOp::Replace {
                story,
                key,
                text,
                context,
                ..
            } => {
                let range = story_paragraph_range(&self.doc, story, key)?
                    .ok_or_else(|| Error::ParagraphNotFound(key.clone()))?;
                Outcome::Resolved(self.doc.replace_range(context, range, text)?)
            }
            SessionOp::Remote(update) => {
                let before = self.doc.encode_state_as_update_v1();
                self.doc.apply_update_v1(update)?;
                if self.doc.holds_pending_update() {
                    return Err(Error::MissingUpdateDependencies);
                }
                Outcome::Synced(self.doc.encode_state_as_update_v1() != before)
            }
        })
    }

    fn apply_batch(&self, request: &EditRequest) -> Result<Outcome> {
        Ok(match self.doc.apply_edits(request, &self.undo)? {
            Ok(application) if application.applied => Outcome::Applied(application),
            Ok(application) => Outcome::Unchanged(application),
            Err(refusal) => Outcome::Refused(refusal),
        })
    }
}

#[cfg_attr(test, derive(Debug))]
enum Outcome {
    Applied(EditApplication),
    Unchanged(EditApplication),
    Refused(EditRefusal),
    Resolved(Receipt),
    /// Whether a remote update changed the state.
    Synced(bool),
}

#[derive(Default)]
struct ModelIds(BTreeMap<String, BTreeMap<String, Option<String>>>);

impl ModelIds {
    fn translate(&self, story: &str, id: &mut String) -> Result<()> {
        if let Some(Some(model_id)) = self.0.get(story).and_then(|ids| ids.get(id.as_str())) {
            id.clone_from(model_id);
        }
        Ok(())
    }

    fn paragraph(&self, target: &mut ParagraphTarget) -> Result<()> {
        self.translate(&target.story, &mut target.para_id)
    }

    fn range(&self, range: &mut TextRange) -> Result<()> {
        self.translate(&range.story, &mut range.start.para_id)?;
        self.translate(&range.story, &mut range.end.para_id)
    }

    fn target(&self, target: &mut EditTarget) -> Result<()> {
        match target {
            EditTarget::Paragraph(target)
            | EditTarget::Search {
                within: SearchScope::Paragraph(target),
                ..
            } => self.paragraph(target),
            EditTarget::Range(range) => self.range(range),
            EditTarget::Paragraphs {
                story,
                first_para_id,
                last_para_id,
            } => {
                self.translate(story, first_para_id)?;
                self.translate(story, last_para_id)
            }
            _ => Ok(()),
        }
    }

    fn control(&self, control: &mut Option<ResolvedControl>) -> Result<()> {
        match control.as_mut().map(|control| &mut control.anchor) {
            Some(Anchor::Paragraph { story, para_id }) => self.translate(story, para_id),
            Some(Anchor::Range(range)) => self.range(range),
            _ => Ok(()),
        }
    }

    fn failure(&self, failure: &mut EditFailure) -> Result<()> {
        if let Some(target) = failure.target.as_deref_mut() {
            self.target(target)?;
        }
        Ok(())
    }

    fn outcome(&self, outcome: &mut Outcome, request: &EditRequest) -> Result<()> {
        let application = match outcome {
            Outcome::Applied(application) | Outcome::Unchanged(application) => application,
            Outcome::Refused(refusal) => return self.failure(&mut refusal.failure),
            Outcome::Resolved(_) | Outcome::Synced(_) => return Ok(()),
        };
        for receipt in &mut application.receipts {
            if let Some(range) = &mut receipt.range {
                self.range(range)?;
            }
            for paragraph in receipt
                .new_paragraphs
                .iter_mut()
                .chain(&mut receipt.removed_paragraphs)
            {
                self.paragraph(paragraph)?;
            }
            if let EditOperation::FormatText { target, .. } =
                &request.steps[receipt.step_index as usize].operation
            {
                let story = match target {
                    TextTarget::Paragraph(target)
                    | TextTarget::Search {
                        within: SearchScope::Paragraph(target),
                        ..
                    } => Some(target.story.as_str()),
                    TextTarget::Search {
                        within: SearchScope::Story { story },
                        ..
                    } => Some(story.as_str()),
                    TextTarget::Range(range) => Some(range.story.as_str()),
                    _ => None,
                };
                if let Some(story) = story {
                    for skipped in &mut receipt.skipped {
                        self.translate(story, &mut skipped.para_id)?;
                    }
                }
            }
            self.control(&mut receipt.control)?;
        }
        Ok(())
    }
}

struct PreparedSave {
    request: S13SaveRequest,
    write_body: Option<DocumentBody>,
    empty_insertions: BTreeMap<u32, EmptyInsertion>,
    authored_ids: BTreeMap<usize, (String, String)>,
    issued_ids: Vec<(String, Option<String>)>,
}

fn resolve_context() -> EditCtx {
    EditCtx::local(String::new(), String::new())
}

fn empty_hyperlink(link: &Hyperlink) -> bool {
    let children = link.structured_children.as_ref().unwrap_or(&link.children);
    match children.as_slice() {
        [] => true,
        [InlineNode::Run(run)] => run
            .content
            .iter()
            .all(|item| matches!(item, RunContent::Text { text, .. } if text.is_empty())),
        _ => false,
    }
}

impl EmptyInsertion {
    fn hyperlink_xml(&self, limits: &docx_parse::ParseLimits) -> Option<&str> {
        if self.kept_markup.is_some() {
            return None;
        }
        let parsed = parse_xml(self.xml.as_bytes(), "w:p", &mut ParseBudget::new(limits)).ok()?;
        let index = parsed
            .root()?
            .child_elements()
            .position(|child| child.matches_name("w", "hyperlink"))?;
        Some(&self.xml[element_span(&self.xml, &[index as u32])?])
    }
}

fn tracked_marks_in_part(
    part: &str,
    xml: &[u8],
    budget: &mut ParseBudget<'_>,
    exclude_fallback: bool,
) -> Result<BTreeSet<u32>> {
    let mut marks = BTreeSet::new();
    if !String::from_utf8_lossy(xml).contains("rPrChange") {
        return Ok(marks);
    }
    budget.record_source_ordinals();
    let document = parse_xml(xml, part, budget)?;
    let mut pending = document
        .root()
        .into_iter()
        .map(|node| (node, false))
        .collect::<Vec<_>>();
    while let Some((node, in_fallback)) = pending.pop() {
        let in_fallback = in_fallback || node.matches_name("mc", "Fallback");
        if !(exclude_fallback && in_fallback)
            && let Some(id) = node.paragraph_ordinal
            && node
                .child("w", "pPr")
                .and_then(|properties| properties.child("w", "rPr"))
                .is_some_and(|mark| mark.child("w", "rPrChange").is_some())
        {
            marks.insert(id);
        }
        pending.extend(node.child_elements().map(|child| (child, in_fallback)));
    }
    Ok(marks)
}

impl Document {
    /// The optimistic-concurrency token of the current state. It changes with every edit and
    /// every [`Document::model_mut`] borrow; compare for equality only.
    pub fn version(&self) -> DocumentVersion {
        DocumentVersion::from(format!("{:016x}-{}", self.version_nonce, self.generation))
    }

    /// Checks `request` as [`Document::apply_edits`] would, saving included, without
    /// changing the document.
    pub fn validate_edits(
        &self,
        request: &EditRequest,
    ) -> Result<std::result::Result<EditValidation, EditRefusal>> {
        if let Some(refusal) = self.batch_refusal(request)? {
            return Ok(Err(refusal));
        }
        on_session_stack(self.nesting_depth, &self.localized_normal, || {
            let mut replica = self.replica(1)?;
            let session_request = replica.request(request);
            let mut validation = match replica.doc.validate_edits(&session_request)? {
                Ok(validation) => validation,
                Err(mut refusal) => {
                    replica.model_ids.failure(&mut refusal.failure)?;
                    return Ok(Err(self.refusal(refusal.failure)));
                }
            };
            validation.base_version = self.version();
            if validation.would_apply {
                let mut outcome = replica.apply_batch(&session_request)?;
                if let Outcome::Refused(mut refusal) = outcome {
                    replica.model_ids.failure(&mut refusal.failure)?;
                    return Ok(Err(self.refusal(refusal.failure)));
                }
                if self.prepare_session_save(&replica.doc, None)?.is_some() {
                    replica.doc.checkpoint(&replica.base)?;
                    self.record_paragraph_ids(&replica.doc, &mut replica.model_ids)?;
                }
                replica.model_ids.outcome(&mut outcome, request)?;
            }
            for preview in &mut validation.previews {
                replica.model_ids.target(&mut preview.target)?;
                replica.model_ids.control(&mut preview.control)?;
            }
            Ok(Ok(validation))
        })
    }

    /// Applies every step of `request` or none, through the editing session. A step in
    /// suggesting mode records an attributed tracked change. A batch the save cannot write is
    /// refused with [`Error::SessionSave`] and changes nothing.
    ///
    /// `ReplaceText`, `InsertText` and `DeleteText` steps on a `Range` or `Search` target edit
    /// text also in paragraphs of several runs, with hyperlinks and bookmarks, and keep what
    /// stands outside the range. Where a range meets structure:
    ///
    /// | The range | Result |
    /// | --- | --- |
    /// | spans runs | the new text looks like the first of them; a suggestion is one deletion and one insertion |
    /// | lies in a hyperlink, or beside one | the link stays, with its target |
    /// | lies in a bookmark, or beside one | both of its marks stay |
    /// | crosses the edge of a hyperlink, touches the edge of a bookmark, or is a suggestion beside one | `Unsupported::Paragraph` |
    /// | lies in a paragraph with a bookmark inside a hyperlink, or with neighbours that differ only in what a session does not hold, such as a character border | `Unsupported::Paragraph` |
    /// | lies beside a hyperlink or bookmark in a document with a permission range, or in a paragraph with a tracked change | `Unsupported::Paragraph` |
    /// | holds a field or content control | `EditFailureCode::Unsupported`, which names it |
    /// | overlaps the tracked change of another author | `EditFailureCode::TrackedRevisionConflict` |
    /// | lies in a document with a comment on some text | `Unsupported::Comments` |
    pub fn apply_edits(
        &mut self,
        request: &EditRequest,
    ) -> Result<std::result::Result<EditApplication, EditRefusal>> {
        if let Some(refusal) = self.batch_refusal(request)? {
            return Ok(Err(refusal));
        }
        let base_version = self.version();
        match self.commit(1, true, |_, _| Ok(SessionOp::Batch(Cow::Borrowed(request))))? {
            Outcome::Applied(mut application) => {
                application.base_version = base_version;
                application.version = self.version();
                Ok(Ok(application))
            }
            Outcome::Unchanged(mut application) => {
                application.base_version = base_version.clone();
                application.version = base_version;
                Ok(Ok(application))
            }
            Outcome::Refused(refusal) => Ok(Err(self.refusal(refusal.failure))),
            Outcome::Resolved(_) | Outcome::Synced(_) => {
                unreachable!("a batch is applied, unchanged or refused")
            }
        }
    }

    /// The Yrs client this document edits as: its collaboration client id, or the seed's.
    pub fn client_id(&self) -> u64 {
        self.client_id.unwrap_or(STANDALONE_CLIENT_ID)
    }

    pub fn is_collaborative(&self) -> bool {
        self.client_id.is_some()
    }

    fn seed_client_id(&self) -> u64 {
        let hash = u64::from_str_radix(&self.seed[..16], 16).expect("source SHA-256");
        SEED_CLIENT_START | (hash & ((1 << 49) - 1))
    }

    pub(super) fn check_replacement_client(&self, client_id: u64) -> Result<()> {
        if let Some(expected) = self.client_id
            && expected != client_id
        {
            return Err(Error::InvalidClientId {
                client_id,
                max: MAX_CLIENT_ID,
            });
        }
        Ok(())
    }

    pub(super) fn tracked_mark_ordinals(&mut self) -> Result<&BTreeSet<u32>> {
        if self.dirty == Dirty::ModelChanged {
            static EMPTY: BTreeSet<u32> = BTreeSet::new();
            return Ok(&EMPTY);
        }
        if let Some(ref mut marks) = self.tracked_marks {
            return Ok(marks);
        }
        let mut budget = ParseBudget::new(&self.parse_limits);
        let path = office_document_path(&self.original_parts, &mut budget)?;
        let marks = match self
            .original_parts
            .iter()
            .find(|(part, _)| part.eq_ignore_ascii_case(&path))
        {
            Some((part, xml)) => tracked_marks_in_part(part, xml, &mut budget, false)?,
            None => BTreeSet::new(),
        };
        Ok(self.tracked_marks.insert(marks))
    }

    pub(super) fn marks_before_box_edit(&mut self) -> Option<usize> {
        let cached = self.tracked_marks.is_some();
        if self.tracked_mark_ordinals().ok()?.is_empty() {
            return Some(0);
        }
        if !cached {
            self.tracked_marks = None;
        }
        self.saved_mark_count(self.save_report())
    }

    pub(super) fn saved_mark_count(&self, saved: Result<SaveReport>) -> Option<usize> {
        let report = saved.ok()?;
        let mut budget = ParseBudget::new(&self.parse_limits);
        let path = office_document_path(&self.original_parts, &mut budget).ok()?;
        let parts = ooxml_opc::unzip_parts_where(
            &report.bytes,
            ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES,
            |part| part.eq_ignore_ascii_case(&path),
        )
        .ok()?;
        match parts.first() {
            Some((part, xml)) => tracked_marks_in_part(part, xml, &mut budget, true)
                .ok()
                .map(|marks| marks.len()),
            None => Some(0),
        }
    }

    pub(super) fn check_collaborative_source(&self) -> Result<()> {
        on_session_stack(self.nesting_depth, &self.localized_normal, || {
            let mut budget = ParseBudget::new(&self.parse_limits);
            let path = office_document_path(&self.original_parts, &mut budget)?;
            let mut stories = BTreeSet::from([
                path.to_ascii_lowercase(),
                "word/footnotes.xml".to_owned(),
                "word/endnotes.xml".to_owned(),
            ]);
            for (_, relationship) in &self.model.relationships {
                if matches!(
                    relationship.relationship_type.as_str(),
                    relationship_types::HEADER
                        | relationship_types::FOOTER
                        | relationship_types::FOOTNOTES
                        | relationship_types::ENDNOTES
                ) && let RelationshipTarget::Internal(target) =
                    resolve_relationship_target(&path, relationship)?
                {
                    stories.insert(target.to_ascii_lowercase());
                }
            }
            for story in stories {
                let Some((part, xml)) = self
                    .original_parts
                    .iter()
                    .find(|(part, _)| part.eq_ignore_ascii_case(&story))
                else {
                    continue;
                };
                let xml = parse_xml(xml, part, &mut budget)?;
                let Some(root) = xml.root() else {
                    continue;
                };
                let has_marker = if story.eq_ignore_ascii_case(&path) {
                    root.child("w", "body")
                        .is_some_and(|body| contains_comment_marker(body, &mut vec![root]))
                } else {
                    contains_comment_marker(root, &mut Vec::new())
                };
                if has_marker {
                    return Err(Error::SessionSave(Unsupported::Comments.into()));
                }
            }
            let peer = self.joined_replica(self.client_id())?;
            if self
                .model
                .body
                .comments
                .as_ref()
                .is_some_and(|comments| !comments.is_empty())
                && !peer.list_comments()?.is_empty()
            {
                return Err(Error::SessionSave(Unsupported::Comments.into()));
            }
            Ok(())
        })
    }

    /// The Yrs state vector of the editing session.
    pub fn encode_state_vector_v1(&self) -> Result<Vec<u8>> {
        self.read_session(|replica| Ok(replica.doc.encode_state_vector_v1()))
    }

    /// The editing session's whole state, the seeded source included, as one Yrs update.
    pub fn encode_state_as_update_v1(&self) -> Result<Vec<u8>> {
        self.read_session(|replica| {
            let doc = &replica.doc;
            self.emit_update(doc, 0, doc.encode_state_as_update_v1())
        })
    }

    /// The Yrs update a peer at `remote_state_vector` lacks. A peer whose library version seeded
    /// this file differently is refused.
    pub fn encode_diff_v1(&self, remote_state_vector: &[u8]) -> Result<Vec<u8>> {
        let mut clients = BTreeSet::new();
        let mut reserved = BTreeSet::new();
        let mut remote_own_clock = 0;
        let parsed = visit_state_vector(remote_state_vector, |client, clock| {
            if !clients.insert(client) {
                return Err(invalid_state_vector("duplicate state-vector client"));
            }
            if let Some(own_client) = self.client_id {
                if client == STANDALONE_CLIENT_ID {
                    return Err(invalid_sync("state vector names another source"));
                }
                if client >= SEED_CLIENT_START {
                    reserved.insert(client);
                }
                if client == own_client {
                    if clock > self.emitted_client_clock.load(Ordering::Relaxed) {
                        return Err(invalid_sync(
                            "state vector exceeds this replica's emitted clock",
                        ));
                    }
                    remote_own_clock = clock;
                }
            }
            Ok(())
        });
        parsed.map_err(|error| match error {
            Error::Edit(EditError::InvalidStateVector(message)) if !self.is_collaborative() => {
                invalid_sync(message)
            }
            error => error,
        })?;
        self.read_session(|replica| {
            if !reserved.is_empty() {
                visit_state_vector(&replica.base[32..], |client, _| {
                    reserved.remove(&client);
                    Ok(())
                })?;
                if !reserved.is_empty() {
                    return Err(invalid_sync("state vector names another source"));
                }
            }
            let diff = replica.doc.encode_diff_v1(remote_state_vector)?;
            self.emit_update(&replica.doc, remote_own_clock, diff)
        })
    }

    fn emit_update(
        &self,
        doc: &EditingDoc,
        remote_own_clock: u32,
        update: Vec<u8>,
    ) -> Result<Vec<u8>> {
        check_sync_size(&update, "update")?;
        if let Some(own_client) = self.client_id {
            let mut own_clock = 0;
            visit_state_vector(&doc.encode_state_vector_v1(), |client, clock| {
                if client == own_client {
                    own_clock = clock;
                }
                Ok(())
            })?;
            if own_clock > remote_own_clock {
                self.emitted_client_clock
                    .fetch_max(own_clock, Ordering::Relaxed);
            }
        }
        Ok(update)
    }

    /// Applies a peer's Yrs update and returns whether it changed the document. The update is
    /// adopted only when it integrates completely and the session save can write the result;
    /// otherwise the error is returned and the document is unchanged.
    /// An update is refused when it shows that another library version seeded the file differently,
    /// or that its sender holds only part of the seed.
    /// An update that only names shared positions does not show it: pass the peer's state vector to
    /// [`Self::encode_diff_v1`] first. A relay's merge of both versions cannot be recognised.
    pub fn apply_update_v1(&mut self, update: &[u8]) -> Result<bool> {
        let Some(client_id) = self.client_id else {
            return Err(Error::NotCollaborative);
        };
        check_sync_size(update, "update")?;
        match self.commit(client_id, false, |_, _| Ok(SessionOp::Remote(update)))? {
            Outcome::Synced(changed) => Ok(changed),
            _ => unreachable!("a remote update is synced"),
        }
    }

    fn read_session<T>(&self, read: impl FnOnce(&Replica) -> Result<T>) -> Result<T> {
        on_session_stack(self.nesting_depth, &self.localized_normal, || {
            read(&self.replica(self.client_id())?)
        })
    }

    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn remember_paragraph_ids(&mut self) {
        self.issued_ids.get_or_insert_default();
    }

    /// Runs `read` on a private editing session of the current state. Its second argument turns
    /// a story's session paragraph id into the id the model shows.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn with_session<T, E: From<Error>>(
        &self,
        read: impl FnOnce(&EditingDoc, &dyn Fn(&str, &str) -> String) -> std::result::Result<T, E>,
    ) -> std::result::Result<T, E> {
        self.read_session(|replica| {
            Ok(read(&replica.doc, &|story, id| {
                let ids = replica.model_ids.0.get(story);
                ids.and_then(|ids| ids.get(id)?.as_deref())
                    .unwrap_or(id)
                    .to_owned()
            }))
        })?
    }

    /// Accepts the tracked changes `target` names, source revisions and session suggestions alike.
    pub fn accept_change(&mut self, target: &ChangeTarget) -> Result<Receipt> {
        self.resolve(1, |_, _| Ok(SessionOp::Accept(target.clone())))
    }

    /// Rejects the tracked changes `target` names; see [`Document::accept_change`].
    pub fn reject_change(&mut self, target: &ChangeTarget) -> Result<Receipt> {
        self.resolve(1, |_, _| Ok(SessionOp::Reject(target.clone())))
    }

    fn resolve<'a>(
        &mut self,
        client_id: u64,
        op: impl FnOnce(&Self, &EditingDoc) -> Result<SessionOp<'a>>,
    ) -> Result<Receipt> {
        match self.commit(client_id, false, op)? {
            Outcome::Resolved(receipt) => Ok(receipt),
            _ => unreachable!("a resolve returns its receipt"),
        }
    }

    fn check_session_replacement(&self, paragraph: &Paragraph, label: &str) -> Result<Option<u32>> {
        let content = paragraph.content.as_slice();
        if plain_run_template(content).is_some() {
            return Ok(None);
        }
        if let [ParagraphContent::Inline(InlineNode::Hyperlink(link)), _] = content
            && let Some(ordinal) = paragraph.source_ordinal
            && self
                .empty_insertions
                .get(&ordinal)
                .is_some_and(|entry| entry.kept_markup.is_none())
            && empty_hyperlink(link)
            && plain_run_template(&content[1..]).is_some()
            && !docx_parse::get_paragraph_text(paragraph).is_empty()
        {
            return Ok(Some(ordinal));
        }
        Err(Error::UnsupportedParagraphEdit(label.to_owned()))
    }

    /// Replaces the located paragraph's text through the editing session. An ID the model lacks
    /// is taken as a session paragraph key.
    pub(super) fn replace_in_session(
        &mut self,
        locator: Locator<'_>,
        label: &str,
        text: &str,
        client_id: u64,
        context: &EditCtx,
    ) -> Result<Receipt> {
        let unsupported = || Error::UnsupportedParagraphEdit(label.to_owned());
        let mut preserve_link = None;
        let target = match (self.unique_located(locator, label), locator) {
            (Ok(paragraph), _) => {
                preserve_link = self.check_session_replacement(paragraph, label)?;
                match (paragraph.source_ordinal, &paragraph.para_id) {
                    (Some(ordinal), _) => SessionTarget::Ordinal(ordinal),
                    (None, Some(para_id)) => SessionTarget::ParaId(para_id.clone()),
                    (None, None) => return Err(unsupported()),
                }
            }
            (Err(Error::ParagraphNotFound(_)), Locator::Id(key)) => SessionTarget::Key(key),
            (Err(error), _) => return Err(error),
        };
        self.resolve(client_id, |document, session| {
            let identity = target
                .find(&session.paragraph_identities(), document.is_collaborative())
                .ok_or_else(|| Error::ParagraphNotFound(label.to_owned()))?;
            if matches!(target, SessionTarget::Key(_)) {
                let para_id = identity
                    .ooxml_para_id
                    .as_ref()
                    .ok_or_else(|| Error::ParagraphNotFound(label.to_owned()))?;
                let locator = identity
                    .source
                    .as_ref()
                    .map_or(Locator::Id(para_id), |source| {
                        Locator::Ordinal(source.paragraph_ordinal)
                    });
                let paragraph = document.unique_located(locator, label)?;
                if paragraph.para_id.is_none() {
                    return Err(Error::ParagraphNotFound(label.to_owned()));
                }
                preserve_link = document.check_session_replacement(paragraph, label)?;
            }
            let ParagraphRef::Session { story, para_id } = identity.paragraph else {
                return Err(Error::ParagraphNotFound(label.to_owned()));
            };
            Ok(SessionOp::Replace {
                story,
                key: para_id,
                text: text.to_owned(),
                context: context.clone(),
                preserve_link: preserve_link.map(|ordinal| (ordinal, label)),
            })
        })
    }

    /// Runs the op `op` builds on the session of the current state and adopts the result only
    /// when it changed the session and the session save can write it.
    fn commit<'a>(
        &mut self,
        client_id: u64,
        report_model_ids: bool,
        op: impl FnOnce(&Self, &EditingDoc) -> Result<SessionOp<'a>>,
    ) -> Result<Outcome> {
        let localized_normal = self.localized_normal.clone();
        on_session_stack(self.nesting_depth, &localized_normal, || {
            let mut replica = self.replica(client_id)?;
            let op = op(self, &replica.doc)?;
            let preserve_link = match &op {
                SessionOp::Replace { preserve_link, .. } => *preserve_link,
                _ => None,
            };
            let before = replica.doc.version();
            let mut outcome = replica.run(&op)?;
            let prepared = if matches!(
                outcome,
                Outcome::Refused(_) | Outcome::Unchanged(_) | Outcome::Synced(false)
            ) || (!matches!(outcome, Outcome::Synced(_))
                && replica.doc.version() == before)
            {
                None
            } else {
                let read_back = preserve_link.map(|(ordinal, _)| ordinal);
                self.prepare_session_save(&replica.doc, read_back)?
            };
            if report_model_ids && let SessionOp::Batch(batch) = &op {
                if prepared.is_some() {
                    self.record_paragraph_ids(&replica.doc, &mut replica.model_ids)?;
                }
                replica.model_ids.outcome(&mut outcome, batch)?;
            }
            let Some(PreparedSave {
                request,
                write_body,
                empty_insertions,
                authored_ids,
                issued_ids,
            }) = prepared
            else {
                return Ok(outcome);
            };
            if let Some((ordinal, label)) = preserve_link {
                let before = self
                    .empty_insertions
                    .get(&ordinal)
                    .and_then(|entry| entry.hyperlink_xml(&self.parse_limits));
                let after = empty_insertions
                    .get(&ordinal)
                    .and_then(|entry| entry.hyperlink_xml(&self.parse_limits));
                if before.is_none() || before != after {
                    return Err(Error::UnsupportedParagraphEdit(label.to_owned()));
                }
            }
            let checkpoint = replica.doc.checkpoint(&replica.base)?;
            if !issued_ids.is_empty()
                && let Some(known) = &mut self.issued_ids
            {
                Arc::make_mut(known).extend(issued_ids);
            }
            self.authored_ids = authored_ids;
            let model = &mut self.model;
            model.body = request.document;
            model.headers = request.header_entries;
            model.footers = request.footer_entries;
            model.footnotes = request.footnotes;
            model.endnotes = request.endnotes;
            model.footnote_separators = request.footnote_separators;
            model.endnote_separators = request.endnote_separators;
            model.relationships = request.relationship_entries;
            if let Some(numbering) = request.numbering {
                model.numbering = numbering;
            }
            self.session_plan = request.paragraph_ids;
            self.session_write_body = write_body;
            self.empty_insertions = empty_insertions;
            self.session_checkpoint = Some(Arc::new((checkpoint, replica.base)));
            self.session_edits = Vec::new();
            self.dirty = Dirty::Session;
            self.changed();
            Ok(outcome)
        })
    }

    fn prepare_session_save(
        &self,
        session: &EditingDoc,
        read_back: Option<u32>,
    ) -> Result<Option<PreparedSave>> {
        match self.prepare_session_save_by(session, read_back, true) {
            // A line written for a like citation can stand in the way of another edit.
            Err(Error::SessionSave(SessionSaveError::Unsupported(_)))
                if session.tells_like_fields() =>
            {
                self.prepare_session_save_by(session, read_back, false)
            }
            prepared => prepared,
        }
    }

    fn prepare_session_save_by(
        &self,
        session: &EditingDoc,
        read_back: Option<u32>,
        like_fields: bool,
    ) -> Result<Option<PreparedSave>> {
        let Some((mut request, kept)) = session
            .save_docx_request_with_kept_markup(&SessionSaveOptions::default(), like_fields)
            .map_err(Error::SessionSave)?
        else {
            return Ok(None);
        };
        let failure = |error| match kept.first() {
            Some((_, refusal)) => Error::SessionSave(refusal.clone().into()),
            None => error,
        };
        let source = self.session_source_body().map_err(failure)?;
        let identities = session.paragraph_identities();
        let body_part = body_part(&identities);
        let required: BTreeMap<_, _> = kept.iter().map(|(id, reason)| (*id, reason)).collect();
        request.document = keep_source_blocks(
            request.document,
            request.paragraph_ids.as_ref(),
            &body_part,
            source,
        );
        let authored_ids = self
            .adopt_paragraph_ids(
                &mut request.document,
                &mut request.paragraph_ids,
                &body_part,
            )
            .map_err(failure)?;
        let mut write_request = request.clone();
        write_request.document = Self::with_authored_ids(write_request.document, &authored_ids);
        write_request
            .numbering
            .get_or_insert_with(|| self.model.numbering.clone());
        #[cfg(test)]
        if FAIL_NEXT_SESSION_PACKAGE_WRITE.replace(false) {
            write_request.determinism.now = "invalid clock".to_owned();
        }
        let (bytes, report, used) = write_docx_s13_parts_with_used_patches(
            write_request,
            &self.original_parts,
            Some(&self.source),
        )
        .map_err(|error| {
            failure(Error::SessionSave(SessionSaveError::Write(
                error.to_string(),
            )))
        })?;
        for (ordinal, refusal) in &kept {
            if !used
                .get(&body_part)
                .is_some_and(|set| set.contains(ordinal))
            {
                return Err(Error::SessionSave(refusal.clone().into()));
            }
        }
        let saved =
            ooxml_opc::unzip_parts_where(&bytes, ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES, |part| {
                part == body_part
            })
            .map_err(|error| failure(Error::SessionSave(SessionSaveError::Write(error))))?;
        if self.is_collaborative()
            && let Some((_, body)) = saved.first()
            && !std::str::from_utf8(body).is_ok_and(|xml| {
                xml.chars().all(|scalar| {
                    matches!(
                        scalar,
                        '\t' | '\n' | '\r' | '\u{20}'..='\u{d7ff}' | '\u{e000}'..='\u{fffd}'
                            | '\u{10000}'..='\u{10ffff}'
                    )
                })
            })
        {
            return Err(failure(Error::SessionSave(SessionSaveError::Write(
                "body projection contains invalid XML characters".to_owned(),
            ))));
        }
        let original = self
            .original_parts
            .iter()
            .find(|(part, _)| part == &body_part);
        let splices = original
            .zip(saved.first())
            .and_then(|((_, before), (_, after))| {
                preserved_body_splices(
                    before,
                    after,
                    request.paragraph_ids.as_ref()?,
                    &identities,
                    &body_part,
                    read_back,
                )
            })
            .filter(|_| !report.kept_unchanged.contains_key(&body_part));
        let Some(splices) = splices else {
            return Err(failure(Error::SessionSave(
                Unsupported::WholePart { part: body_part }.into(),
            )));
        };
        if report
            .structure_dropped
            .iter()
            .any(|part| part.part == body_part && drops_structure(part))
            && let Some(part) = request.paragraph_ids.as_ref().and_then(|plan| {
                plan.spliced_parts
                    .iter()
                    .find(|part| part.part == body_part)
            })
        {
            let body_ordinals: BTreeSet<_> = source
                .content
                .iter()
                .filter_map(|block| match block {
                    BlockContent::Paragraph(paragraph)
                        if paragraph.section_properties.is_none() =>
                    {
                        paragraph.source_ordinal
                    }
                    _ => None,
                })
                .collect();
            if part
                .changed
                .iter()
                .any(|ordinal| !body_ordinals.contains(ordinal))
            {
                return Err(failure(Error::SessionSave(
                    Unsupported::WholePart { part: body_part }.into(),
                )));
            }
        }
        let replacements = read_splices(
            source,
            &splices,
            &bytes,
            &self.parse_limits,
            &self.empty_insertions,
            &required,
        );
        let empty_insertions = match replacements {
            Some(entries) => entries,
            None if kept.is_empty() => BTreeMap::new(),
            None => return Err(failure(Error::SessionConflict)),
        };
        let write_body = apply_splices(&mut request.document, &empty_insertions);
        if !kept.is_empty() {
            verify_markup(session, source, &request.document, &kept, &empty_insertions)?;
        }
        let mut issued_ids = Vec::new();
        if let Some(known) = &self.issued_ids {
            for identity in identities.paragraphs {
                if identity.source.is_none()
                    && let ParagraphRef::Session { para_id, .. } = identity.paragraph
                {
                    let pair = (para_id, identity.ooxml_para_id);
                    if !known.contains(&pair) {
                        issued_ids.push(pair);
                    }
                }
            }
        }
        Ok(Some(PreparedSave {
            request,
            write_body,
            empty_insertions,
            authored_ids,
            issued_ids,
        }))
    }

    /// The editing session of the current state: the source seeded as a save seeds it, then
    /// continued from the last session edit's checkpoint, or with the logged direct edits
    /// replayed before the first.
    fn replica(&self, client_id: u64) -> Result<Replica> {
        if self.dirty == Dirty::ModelChanged || self.session_baseline.is_none() {
            return Err(Error::SessionConflict);
        }
        let doc = match self.client_id {
            None => {
                let seeded = EditingDoc::new(client_id);
                self.seed_replica(&seeded)?;
                seeded
                    .prime_save_seed_states(SAVE_SEED_MAX_PARAGRAPHS, SAVE_SEED_MAX_INFLATED_BYTES);
                seeded
            }
            Some(client_id) => self.joined_replica(client_id)?,
        };
        let base = match self.session_checkpoint.as_deref() {
            Some((checkpoint, base)) => {
                doc.restore_checkpoint(checkpoint)?;
                base.clone()
            }
            None => {
                let mut base = Sha256::digest(doc.encode_state_as_update_v1()).to_vec();
                base.extend(doc.encode_state_vector_v1());
                let identities = doc.paragraph_identities();
                let body_part = body_part(&identities);
                for edit in &self.session_edits {
                    edit.replay(&doc, &identities, &body_part)?;
                }
                base
            }
        };
        if self.reserve_ids
            && let Some(known) = &self.issued_ids
            && !known.is_empty()
        {
            doc.reserve_paragraph_ids(known);
        }
        let mut model_ids = ModelIds::default();
        let aliases = self.record_paragraph_ids(&doc, &mut model_ids)?;
        Ok(Replica {
            doc,
            undo: UndoSession::new(),
            base,
            aliases,
            model_ids,
        })
    }

    fn joined_replica(&self, client_id: u64) -> Result<EditingDoc> {
        let seeded = EditingDoc::new(self.seed_client_id());
        if !self.default_limits {
            self.seed_replica(&seeded)?;
        }
        let peer = EditingDoc::new(client_id);
        peer.join_seeded(&seeded, self.source.to_vec().into(), client_id)
            .map_err(|error| match error {
                PeerMetadataError::InvalidState(ref message)
                    if message == "the replica's client ID is already in the seed" =>
                {
                    Error::InvalidClientId {
                        client_id,
                        max: MAX_CLIENT_ID,
                    }
                }
                error => invalid_sync(error.to_string()),
            })?;
        Ok(peer)
    }

    fn seed_replica(&self, seeded: &EditingDoc) -> Result<()> {
        seed_from_docx_with_generation_and_limits(
            seeded,
            &self.source,
            &self.seed[..32],
            &self.parse_limits,
            true,
        )
        .map_err(invalid_sync)
    }

    fn record_paragraph_ids(
        &self,
        doc: &EditingDoc,
        model_ids: &mut ModelIds,
    ) -> Result<BTreeMap<String, BTreeMap<String, String>>> {
        let source_ids = self.source_paragraph_ids(self.session_source_body()?);
        let identities = doc.paragraph_identities();
        let body = body_part(&identities);
        let mut aliases = BTreeMap::new();
        for identity in identities.paragraphs {
            let ParagraphRef::Session { story, para_id } = identity.paragraph else {
                continue;
            };
            let fresh = identity
                .source
                .as_ref()
                .filter(|source| part_path(&source.part_uri) == body)
                .and_then(|source| source_ids.get(&source.paragraph_ordinal))
                .map(|ids| &ids.0);
            let id = fresh.cloned().or(identity.ooxml_para_id);
            if (fresh.is_some() || identity.source.is_none())
                && let Some(id) = &id
                && id != &para_id
            {
                aliases
                    .entry(story.clone())
                    .or_insert_with(BTreeMap::new)
                    .insert(id.clone(), para_id.clone());
            }
            model_ids.0.entry(story).or_default().insert(para_id, id);
        }
        Ok(aliases)
    }

    fn session_source_body(&self) -> Result<&DocumentBody> {
        self.source_body
            .as_ref()
            .or_else(|| {
                self.session_baseline
                    .as_ref()
                    .map(|baseline| &baseline.body)
            })
            .ok_or(Error::SessionConflict)
    }

    fn source_paragraph_ids(&self, body: &DocumentBody) -> BTreeMap<u32, &(String, String)> {
        if self.opened_ids.is_empty() {
            return BTreeMap::new();
        }
        let mut paragraphs = Vec::new();
        collect_paragraphs(&body.content, &mut paragraphs);
        self.opened_ids
            .iter()
            .filter_map(|(&index, ids)| Some((paragraphs.get(index)?.source_ordinal?, ids)))
            .collect()
    }

    fn adopt_paragraph_ids(
        &self,
        body: &mut DocumentBody,
        plan: &mut Option<S13ParagraphIds>,
        body_part: &str,
    ) -> Result<BTreeMap<usize, (String, String)>> {
        if self.opened_ids.is_empty() {
            return Ok(BTreeMap::new());
        }
        let ids = self.source_paragraph_ids(self.session_source_body()?);
        let plan = plan.as_mut().ok_or(Error::SessionConflict)?;
        let spliced = plan
            .spliced_parts
            .iter()
            .find(|part| part.part == body_part);
        let written: BTreeSet<_> = spliced
            .into_iter()
            .flat_map(|part| part.changed.iter().copied())
            .collect();
        let unpublished: BTreeSet<_> = self.authored_ids.values().map(|(fresh, _)| fresh).collect();
        let fresh_ids: BTreeSet<_> = ids.values().map(|(fresh, _)| fresh).collect();
        let mut authored_ids = BTreeMap::new();
        let mut published = BTreeMap::new();
        let mut index = 0;
        let mut collision = false;
        let set_id = |paragraph: &mut Arc<Paragraph>, fresh: &String| {
            if paragraph.para_id.as_ref() != Some(fresh) {
                let paragraph = Arc::make_mut(paragraph);
                paragraph.para_id = Some(fresh.clone());
                paragraph.repeated_para_id = None;
            }
        };
        visit_paragraphs_mut(&mut body.content, &mut |paragraph| {
            if let Some(ordinal) = paragraph.source_ordinal
                && let Some((fresh, authored)) = ids.get(&ordinal).copied()
            {
                set_id(paragraph, fresh);
                if written.contains(&ordinal) || !unpublished.contains(fresh) {
                    published.insert(ordinal, fresh.clone());
                } else {
                    authored_ids.insert(index, (fresh.clone(), authored.clone()));
                }
            } else if paragraph
                .para_id
                .as_ref()
                .is_some_and(|id| fresh_ids.contains(id))
            {
                collision = true;
            }
            index += 1;
        });
        if collision {
            return Err(Error::SessionConflict);
        }
        for section in body.sections.iter_mut().flatten() {
            visit_paragraphs_mut(&mut section.content, &mut |paragraph| {
                if let Some(ordinal) = paragraph.source_ordinal
                    && let Some((fresh, _)) = ids.get(&ordinal).copied()
                {
                    set_id(paragraph, fresh);
                }
            });
        }
        if !published.is_empty() {
            if let Some(part) = plan
                .patched_parts
                .iter_mut()
                .find(|part| part.part == body_part)
            {
                part.para_ids
                    .retain(|(ordinal, _)| !published.contains_key(ordinal));
                part.para_ids.extend(published);
                part.para_ids.sort_by_key(|(ordinal, _)| *ordinal);
            } else if spliced.is_some() {
                plan.assignments
                    .retain(|id| id.part != body_part || !published.contains_key(&id.ordinal));
                plan.assignments
                    .extend(
                        published
                            .into_iter()
                            .map(|(ordinal, para_id)| S13ParagraphId {
                                part: body_part.to_owned(),
                                ordinal,
                                para_id,
                            }),
                    );
            } else {
                return Err(Error::SessionConflict);
            }
        }
        Ok(authored_ids)
    }

    fn stale(&self, request: &EditRequest) -> Option<EditRefusal> {
        (request.expect_version != self.version()).then(|| {
            self.refusal(EditFailure {
                code: EditFailureCode::StaleVersion,
                reason: None,
                step_index: None,
                conflicting_step_index: None,
                target: None,
                message: "the document changed since the expected version was read".to_owned(),
            })
        })
    }

    fn batch_refusal(&self, request: &EditRequest) -> Result<Option<EditRefusal>> {
        if let Some(refusal) = self.stale(request) {
            return Ok(Some(refusal));
        }
        // The empty editor checks the budget before checking the request version.
        let probe = EditingDoc::new(1);
        match probe.validate_edits(request)? {
            Err(refusal)
                if refusal.failure.code == EditFailureCode::LimitExceeded
                    && refusal.failure.step_index.is_none() =>
            {
                Ok(Some(self.refusal(refusal.failure)))
            }
            _ => Ok(None),
        }
    }

    fn refusal(&self, failure: EditFailure) -> EditRefusal {
        EditRefusal {
            version: self.version(),
            failure,
        }
    }
}

struct WrittenParagraph<'a> {
    ordinal: u32,
    tail: &'a str,
}

fn paragraph_xml(tail: &str) -> Option<&str> {
    Some(&tail[element_span(tail, &[])?])
}

#[derive(PartialEq)]
enum Markup<'a> {
    Link {
        id: Option<&'a str>,
        href: Option<&'a str>,
        anchor: Option<&'a str>,
        tooltip: Option<&'a str>,
        target: Option<&'a str>,
        history: Option<bool>,
        location: Option<&'a str>,
    },
    EndLink,
    Start(f64, &'a str, Option<f64>, Option<f64>),
    End(f64),
}

fn markup(paragraph: &Paragraph) -> Option<Vec<Markup<'_>>> {
    fn visit<'a>(node: &'a InlineNode, result: &mut Vec<Markup<'a>>) -> Option<()> {
        match node {
            InlineNode::Run(_) => {}
            InlineNode::Hyperlink(link) => {
                result.push(Markup::Link {
                    id: link.relationship_id.as_deref(),
                    href: link.href.as_deref(),
                    anchor: link.anchor.as_deref(),
                    tooltip: link.tooltip.as_deref(),
                    target: link.target.as_deref(),
                    history: link.history,
                    location: link.doc_location.as_deref(),
                });
                for child in link.structured_children.as_ref().unwrap_or(&link.children) {
                    visit(child, result)?;
                }
                result.push(Markup::EndLink);
            }
            InlineNode::BookmarkStart(mark) => result.push(Markup::Start(
                mark.id,
                &mark.name,
                mark.col_first,
                mark.col_last,
            )),
            InlineNode::BookmarkEnd(mark) => result.push(Markup::End(mark.id)),
            _ => return None,
        }
        Some(())
    }

    let mut result = Vec::new();
    for item in &paragraph.content {
        let ParagraphContent::Inline(node) = item else {
            return None;
        };
        visit(node, &mut result)?;
    }
    (!result.is_empty()).then_some(result)
}

fn verify_markup(
    session: &EditingDoc,
    source: &DocumentBody,
    adopted: &DocumentBody,
    kept: &[(u32, Unsupported)],
    replacements: &BTreeMap<u32, EmptyInsertion>,
) -> Result<()> {
    fn paragraphs(body: &DocumentBody) -> BTreeMap<u32, &Paragraph> {
        body.content
            .iter()
            .filter_map(|block| match block {
                BlockContent::Paragraph(p) => Some((p.source_ordinal?, p.as_ref())),
                _ => None,
            })
            .collect()
    }

    let originals = paragraphs(source);
    let model = paragraphs(adopted);
    let live = session.paragraphs("body").ok();
    for (ordinal, refusal) in kept {
        if let Unsupported::Paragraph { paragraph, .. } = refusal
            && let Some(expected) = live.as_ref().and_then(|body| body.get(*paragraph))
            && let Some(original) = originals.get(ordinal)
            && let Some(saved) = replacements.get(ordinal)
            && let Some(current) = model.get(ordinal)
            && current.content == saved.paragraph.content
            && let Some(marks) = markup(original)
            && markup(current).as_ref() == Some(&marks)
            && docx_parse::get_paragraph_text(current) == expected.text
        {
            continue;
        }
        return Err(Error::SessionSave(refusal.clone().into()));
    }
    Ok(())
}

fn read_splices(
    source: &DocumentBody,
    splices: &BTreeMap<u32, WrittenParagraph<'_>>,
    bytes: &[u8],
    limits: &docx_parse::ParseLimits,
    previous: &BTreeMap<u32, EmptyInsertion>,
    required: &BTreeMap<u32, &Unsupported>,
) -> Option<BTreeMap<u32, EmptyInsertion>> {
    if splices.is_empty() {
        return None;
    }
    let mut originals = Vec::new();
    collect_paragraphs(&source.content, &mut originals);
    let mut wanted = BTreeMap::new();
    for paragraph in originals {
        if let Some(ordinal) = paragraph.source_ordinal
            && let Some(saved) = splices.get(&ordinal)
            && (required.contains_key(&ordinal)
                || docx_parse::get_paragraph_text(paragraph).is_empty())
        {
            let xml = paragraph_xml(saved.tail)?;
            wanted.insert(saved.ordinal, (ordinal, xml));
        }
    }
    if required.is_empty()
        && let Some(cached) = wanted
            .values()
            .map(|&(ordinal, xml)| {
                let entry = previous.get(&ordinal)?;
                (entry.xml.as_ref() == xml).then(|| (ordinal, entry.clone()))
            })
            .collect::<Option<BTreeMap<_, _>>>()
    {
        return Some(cached);
    }
    let options = S9ParseOptions {
        source_ordinals: true,
        parse_headers_footers: false,
        parse_notes: false,
        detect_variables: false,
        ..S9ParseOptions::default()
    };
    let parsed = parse_docx_s9_wire_with_limits(bytes, options, limits).ok()?;
    let mut content = parsed.document.package.document.content;
    let mut replacements = BTreeMap::new();
    visit_paragraphs_mut(&mut content, &mut |paragraph| {
        if let Some(saved) = paragraph.source_ordinal
            && let Some(&(ordinal, xml)) = wanted.get(&saved)
        {
            replacements.insert(
                ordinal,
                EmptyInsertion {
                    xml: Arc::from(xml),
                    paragraph: Arc::clone(paragraph),
                    kept_markup: required.get(&ordinal).copied().cloned(),
                },
            );
        }
    });
    (replacements.len() == wanted.len()).then_some(replacements)
}

fn apply_splices(
    body: &mut DocumentBody,
    replacements: &BTreeMap<u32, EmptyInsertion>,
) -> Option<DocumentBody> {
    if replacements.is_empty() {
        return None;
    }
    let write_body = body.clone();
    let mut changed = false;
    let mut replace = |paragraph: &mut Arc<Paragraph>| {
        if let Some(ordinal) = paragraph.source_ordinal
            && let Some(written) = replacements.get(&ordinal)
            && paragraph.content != written.paragraph.content
        {
            Arc::make_mut(paragraph)
                .content
                .clone_from(&written.paragraph.content);
            changed = true;
        }
    };
    visit_paragraphs_mut(&mut body.content, &mut replace);
    for section in body.sections.iter_mut().flatten() {
        visit_paragraphs_mut(&mut section.content, &mut replace);
    }
    changed.then_some(write_body)
}

/// `projected` with the body blocks the save keeps as source bytes taken from `source`, as the
/// projection defers or drops content they hold, such as page breaks.
fn keep_source_blocks(
    mut projected: DocumentBody,
    plan: Option<&S13ParagraphIds>,
    body_part: &str,
    source: &DocumentBody,
) -> DocumentBody {
    let Some(plan) = plan else {
        return projected;
    };
    let written: BTreeSet<u32> = plan
        .spliced_parts
        .iter()
        .filter(|part| part.part == body_part)
        .flat_map(|part| part.changed.iter().copied())
        .collect();
    let paragraphs: BTreeMap<u32, &BlockContent> = source
        .content
        .iter()
        .filter_map(|block| match block {
            BlockContent::Paragraph(paragraph) => Some((paragraph.source_ordinal?, block)),
            _ => None,
        })
        .collect();
    let standalone = |blocks: &[BlockContent]| {
        blocks
            .iter()
            .filter(|block| !matches!(block, BlockContent::Paragraph(_)))
            .count()
    };
    let others: Vec<&BlockContent> = source
        .content
        .iter()
        .filter(|block| !matches!(block, BlockContent::Paragraph(_)))
        .collect();
    let swap = |blocks: &mut [BlockContent], next: &mut usize, aligned: bool| {
        for block in blocks {
            let kept = match block {
                BlockContent::Paragraph(paragraph) => paragraph
                    .source_ordinal
                    .filter(|ordinal| !written.contains(ordinal))
                    .and_then(|ordinal| paragraphs.get(&ordinal).copied()),
                _ => {
                    *next += 1;
                    others.get(*next - 1).copied().filter(|_| {
                        if !aligned {
                            return false;
                        }
                        let mut nested = Vec::new();
                        collect_paragraphs(std::slice::from_ref(block), &mut nested);
                        !nested.iter().any(|paragraph| {
                            paragraph
                                .source_ordinal
                                .is_some_and(|ordinal| written.contains(&ordinal))
                        })
                    })
                }
            };
            if let Some(kept) = kept {
                *block = kept.clone();
            }
        }
    };
    let aligned = standalone(&projected.content) == others.len();
    swap(&mut projected.content, &mut 0, aligned);
    let in_sections: usize = projected
        .sections
        .iter()
        .flatten()
        .map(|section| standalone(&section.content))
        .sum();
    let mut next = 0;
    for section in projected.sections.iter_mut().flatten() {
        swap(&mut section.content, &mut next, in_sections == others.len());
    }
    projected
}

/// Maps source ordinals to written ordinals after checking all unedited bytes, and that no edited
/// paragraph loses what its unusual XML holds.
fn preserved_body_splices<'a>(
    original: &[u8],
    saved: &'a [u8],
    plan: &S13ParagraphIds,
    identities: &ParagraphIdentities,
    body_part: &str,
    read_back: Option<u32>,
) -> Option<BTreeMap<u32, WrittenParagraph<'a>>> {
    let original = std::str::from_utf8(original).ok()?;
    let saved = std::str::from_utf8(saved).ok()?;
    let original_paragraphs = paragraph_occurrences(original)?;
    let saved_paragraphs = paragraph_occurrences(saved)?;
    let splice = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == body_part);
    let removed: BTreeSet<_> = splice
        .into_iter()
        .flat_map(|part| &part.removed)
        .copied()
        .collect();
    let edited_original: BTreeSet<_> = splice
        .into_iter()
        .flat_map(|part| &part.changed)
        .copied()
        .chain(removed.iter().copied())
        .collect();
    let mut anchors = splice
        .into_iter()
        .flat_map(|part| &part.inserted)
        .peekable();
    let mut saved_order = saved_paragraphs.iter();
    let mut edited_saved = BTreeSet::new();
    let mut splices = BTreeMap::new();
    let mut ids = BTreeMap::new();
    let spots = UnusualSpots::find(original).unwrap_or_default();
    for paragraph in &original_paragraphs {
        let ordinal = paragraph.ordinal;
        while anchors
            .next_if(|anchor| **anchor == S13SpliceAnchor::Before(ordinal))
            .is_some()
        {
            edited_saved.insert(saved_order.next()?.ordinal);
        }
        if !removed.contains(&ordinal) {
            let written = saved_order.next()?;
            let edited = edited_original.contains(&ordinal);
            if edited {
                edited_saved.insert(written.ordinal);
                if spots.holds(ordinal) {
                    let before = &original[paragraph.tag.start..];
                    let after = &saved[written.tag.start..];
                    let before = &before[element_span(before, &[])?];
                    let after = &after[element_span(after, &[])?];
                    if !spots.edit_keeps(ordinal, before, Some(after)) {
                        return None;
                    }
                }
            } else if paragraph.para_id != written.para_id {
                ids.insert(ordinal, written.para_id.clone()?);
            }
            let tail = &saved[written.tag.start..];
            if edited
                || (read_back == Some(ordinal)
                    && written.ordinal == ordinal
                    && paragraph_xml(&original[paragraph.tag.start..])? == paragraph_xml(tail)?)
            {
                splices.insert(
                    ordinal,
                    WrittenParagraph {
                        ordinal: written.ordinal,
                        tail,
                    },
                );
            }
        } else if spots.holds(ordinal) {
            let before = &original[paragraph.tag.start..];
            if !spots.edit_keeps(ordinal, &before[element_span(before, &[])?], None) {
                return None;
            }
        }
        while anchors
            .next_if(|anchor| **anchor == S13SpliceAnchor::After(ordinal))
            .is_some()
        {
            edited_saved.insert(saved_order.next()?.ordinal);
        }
    }
    if saved_order.next().is_some() || anchors.next().is_some() {
        return None;
    }
    let patched;
    let (original, original_paragraphs) = if ids.is_empty() {
        (original, original_paragraphs)
    } else {
        let mut allowed: BTreeMap<_, _> = identities
            .paragraphs
            .iter()
            .filter_map(|identity| {
                let source = identity.source.as_ref()?;
                (part_path(&source.part_uri) == body_part)
                    .then_some((source.paragraph_ordinal, identity.ooxml_para_id.as_ref()?))
            })
            .collect();
        allowed.extend(
            plan.assignments
                .iter()
                .filter(|id| id.part == body_part)
                .map(|id| (id.ordinal, &id.para_id)),
        );
        allowed.extend(
            plan.patched_parts
                .iter()
                .filter(|part| part.part == body_part)
                .flat_map(|part| part.para_ids.iter().map(|(ordinal, id)| (*ordinal, id))),
        );
        if !ids
            .iter()
            .all(|(ordinal, id)| allowed.get(ordinal) == Some(&id))
        {
            return None;
        }
        patched = patch_paragraph_ids(original, &ids, true)?;
        (patched.as_str(), paragraph_occurrences(&patched)?)
    };
    let mut original_slices =
        unedited_body_slices(original, &original_paragraphs, &edited_original)?;
    let mut saved_slices = unedited_body_slices(saved, &saved_paragraphs, &edited_saved)?;
    let same_bytes = |before: &[&str], after: &[&str]| {
        before
            .iter()
            .copied()
            .flat_map(str::bytes)
            .eq(after.iter().copied().flat_map(str::bytes))
    };
    if same_bytes(&original_slices, &saved_slices) {
        return Some(splices);
    }
    let saved_id = edited_saved
        .iter()
        .find_map(|&ordinal| saved_paragraphs[ordinal as usize].para_id.as_ref())?;
    let original_child = element_span(original, &[0])?;
    let saved_child = element_span(saved, &[0])?;
    let root_sample = format!(
        "{}<w:p/>{}",
        &original[..original_child.start],
        &original[original_child.end..],
    );
    let root_sample =
        patch_paragraph_ids(&root_sample, &BTreeMap::from([(0, saved_id.clone())]), true)?;
    let sample_child = element_span(&root_sample, &[0])?;
    if root_sample[..sample_child.start] != saved[..saved_child.start] {
        return None;
    }
    original_slices[0] = original_slices[0].get(original_child.start..)?;
    saved_slices[0] = saved_slices[0].get(saved_child.start..)?;
    same_bytes(&original_slices, &saved_slices).then_some(splices)
}

fn unedited_body_slices<'a>(
    xml: &'a str,
    paragraphs: &[ParagraphOccurrence],
    edited: &BTreeSet<u32>,
) -> Option<Vec<&'a str>> {
    let mut slices = Vec::new();
    let mut end = 0;
    for &ordinal in edited {
        let start = paragraphs.get(ordinal as usize)?.tag.start;
        if start >= end {
            slices.push(&xml[end..start]);
            end = start + element_span(&xml[start..], &[])?.end;
        }
    }
    slices.push(&xml[end..]);
    Some(slices)
}

/// How the session finds a body paragraph.
enum SessionTarget<'a> {
    /// The `w:p` occurrence in the source body part.
    Ordinal(u32),
    /// The Word paragraph ID it saves with.
    ParaId(String),
    Key(&'a str),
}

impl SessionTarget<'_> {
    /// The one body-part paragraph this target names.
    fn find(
        &self,
        identities: &ParagraphIdentities,
        collaborative: bool,
    ) -> Option<ParagraphIdentity> {
        let body_part = body_part(identities);
        let mut found = identities.paragraphs.iter().filter(|identity| {
            let session_body = collaborative
                && matches!(&identity.paragraph, ParagraphRef::Session { story, .. } if story == "body");
            let in_body = session_body
                || identity
                    .source_story
                    .as_ref()
                    .is_some_and(|story| part_path(&story.part_uri) == body_part);
            in_body
                && match (self, &identity.paragraph) {
                    (Self::Ordinal(ordinal), ParagraphRef::Session { .. }) => {
                        identity.source.as_ref().is_some_and(|source| {
                            source.paragraph_ordinal == *ordinal
                                && part_path(&source.part_uri) == body_part
                        })
                    }
                    (Self::ParaId(para_id), ParagraphRef::Session { .. }) => {
                        identity.ooxml_para_id.as_ref() == Some(para_id)
                    }
                    (Self::Key(key), ParagraphRef::Session { para_id, .. }) => para_id == *key,
                    (_, ParagraphRef::Source(_)) => false,
                }
        });
        let identity = found.next()?;
        found.next().is_none().then(|| identity.clone())
    }
}

/// Whether a save dropped more of `part` than marks of editable passages inside its paragraphs, which
/// it only reports.
fn drops_structure(part: &DroppedStructure) -> bool {
    part.dropped.iter().any(|name| {
        !matches!(name.as_str(), "w:permStart" | "w:permEnd")
            || !(part.paragraphs.iter()).any(|paragraph| paragraph.dropped.contains(name))
    })
}

#[cfg(test)]
mod tests {
    use std::borrow::Cow;
    use std::cell::Cell;

    use docx_edit::{
        ChangeTarget, EditApplication, EditCtx, EditFailureCode, EditOperation, EditRequest,
        ParagraphRef, StoryRange, project_story,
    };
    use docx_parse::block::BlockContent;
    use docx_parse::document::get_paragraph_text;
    use docx_parse::paragraph::ParagraphContent;
    use serde_json::{Value, json};

    use super::{
        Document, DroppedStructure, Outcome, SessionOp, SessionSaveError, SessionSaveOptions,
        Unsupported, drops_structure,
    };
    use crate::Error;
    use crate::document::collect_paragraphs;

    thread_local! {
        static RUNS: Cell<usize> = const { Cell::new(0) };
    }

    pub(super) fn count_run() {
        RUNS.with(|runs| runs.set(runs.get() + 1));
    }

    fn package() -> Vec<u8> {
        let paragraph = |id: &str, text: &str| {
            format!(r#"<w:p w14:paraId="{id}"><w:r><w:t>{text}</w:t></w:r></w:p>"#)
        };
        let body = [
            paragraph("1A000001", "Alpha"),
            paragraph("1A000002", "Bravo"),
            r#"<w:p w14:paraId="1A000004" w:rsidR="00A1B2C3"><w:r w:rsidRPr="00D4E5F6"><w:t>Gam</w:t></w:r><w:r><w:t>ma</w:t></w:r></w:p>"#.to_owned(),
            r#"<w:p w14:paraId="1A000003"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r><w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins></w:p>"#.to_owned(),
        ]
        .concat();
        let parts = [
            (
                "[Content_Types].xml",
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_owned(),
            ),
            (
                "_rels/.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned(),
            ),
            (
                "word/document.xml",
                format!(
                    r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>{body}<w:sectPr/></w:body></w:document>"#
                ),
            ),
        ];
        ooxml_opc::rezip_parts(
            &parts
                .into_iter()
                .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
                .collect::<Vec<_>>(),
        )
        .unwrap()
    }

    fn batch(steps: Value) -> SessionOp<'static> {
        let request = json!({ "expectVersion": "", "steps": steps });
        SessionOp::Batch(Cow::Owned(
            EditRequest::from_json(&request.to_string())
                .unwrap()
                .unwrap(),
        ))
    }

    fn paragraph(para_id: &str) -> Value {
        json!({ "kind": "paragraph", "story": "body", "paraId": para_id })
    }

    fn suggest() -> Value {
        json!({ "author": "Reviewer", "date": "2026-01-01T00:00:00Z" })
    }

    fn application(outcome: &Outcome) -> &EditApplication {
        match outcome {
            Outcome::Applied(application) => application,
            other => panic!("{other:?}"),
        }
    }

    /// What an outcome reports apart from its replica's version tokens.
    fn reported(outcome: &Outcome) -> String {
        match outcome {
            Outcome::Applied(application) => {
                format!(
                    "{:?} {:?}",
                    application.changed_stories, application.receipts
                )
            }
            other => format!("{other:?}"),
        }
    }

    #[test]
    fn marks_of_passages_inside_paragraphs_are_only_reported() {
        let names = |names: &[&str]| names.iter().map(|name| (*name).to_owned()).collect();
        let drops = |part: &[&str], inside: &[&str]| {
            drops_structure(&DroppedStructure {
                part: "word/document.xml".to_owned(),
                dropped: names(part),
                paragraphs: vec![docx_parse::serializer::DroppedParagraph {
                    ordinal: 1,
                    para_id: String::new(),
                    text: String::new(),
                    dropped: names(inside),
                }],
            })
        };
        let marks = ["w:permStart", "w:permEnd"];
        assert!(!drops(&marks, &marks));
        assert!(drops(&marks, &[]));
        assert!(drops(&marks, &marks[..1]));
        assert!(drops(&["w:permStart", "w:smartTag"], &marks));
    }

    #[test]
    fn mf07_writer_cap_refuses_a_session_edit_before_adoption() {
        let mut parts = ooxml_opc::unzip_parts(&package()).unwrap();
        parts.push((
            "word/Numbering.xml".to_owned(),
            concat!(
                r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
                r#"<w:abstractNum w:abstractNumId="0"/>"#,
                "</w:numbering>",
            )
            .as_bytes()
            .to_vec(),
        ));
        parts.extend((parts.len()..5000).map(|index| (format!("opaque/{index}.bin"), Vec::new())));
        let source = ooxml_opc::rezip_parts(&parts).unwrap();
        let mut document = Document::open(&source).unwrap();
        let version = document.version();
        let SessionOp::Batch(mut request) = batch(json!([{
            "op": "insertText", "target": paragraph("1A000001"), "at": "end", "text": " appended",
        }])) else {
            unreachable!();
        };
        request.to_mut().expect_version = version.clone();
        for result in [
            document.validate_edits(&request).map(|_| ()),
            document.apply_edits(&request).map(|_| ()),
        ] {
            assert!(
                matches!(&result, Err(Error::SessionSave(SessionSaveError::Write(message)))
                    if message.contains("zip entry count exceeds")),
                "{result:?}"
            );
        }
        assert_eq!(document.version(), version);
        assert_eq!(document.save().unwrap(), source);
    }

    #[test]
    fn failed_batch_write_keeps_checkpoint_and_saved_revision_id() {
        let mut document = Document::open(&package()).unwrap();
        let insertion = |document: &Document, para_id: &str, text: &str| {
            let SessionOp::Batch(mut request) = batch(json!([{
                "op": "insertText", "target": paragraph(para_id), "at": "end",
                "text": text, "suggest": suggest(),
            }])) else {
                unreachable!();
            };
            request.to_mut().expect_version = document.version();
            request
        };
        let first = insertion(&document, "1A000001", " accepted");
        let applied = document.apply_edits(&first).unwrap().unwrap();
        let version = document.version();
        let saved = document.save().unwrap();
        let reopened = Document::open(&saved).unwrap();
        let saved_id = reopened
            .paragraph("1A000001")
            .unwrap()
            .content
            .iter()
            .find_map(|content| match content {
                ParagraphContent::Tracked(change) if change.node_type == "insertion" => {
                    Some(change.info.id.to_string())
                }
                _ => None,
            })
            .unwrap();
        assert!(document.session_checkpoint.is_some());
        let checkpoint_state = document.replica(1).unwrap().doc.encode_state_vector_v1();

        let refused = insertion(&document, "1A000002", " discarded");
        super::FAIL_NEXT_SESSION_PACKAGE_WRITE.set(true);
        assert!(matches!(
            document.apply_edits(&refused),
            Err(Error::SessionSave(SessionSaveError::Write(message)))
                if message.contains("serializer clock")
        ));
        assert_eq!(document.version(), version);
        assert_eq!(document.save().unwrap(), saved);
        assert_eq!(
            document.replica(1).unwrap().doc.encode_state_vector_v1(),
            checkpoint_state
        );

        let accepted = document
            .accept_change(&ChangeTarget::Revision(saved_id))
            .unwrap();
        assert_eq!(accepted.revision_ids, applied.receipts[0].revision_ids);
        let reopened = Document::open(&document.save().unwrap()).unwrap();
        assert_eq!(
            get_paragraph_text(reopened.paragraph("1A000001").unwrap()),
            "Alpha accepted"
        );
        assert_eq!(
            get_paragraph_text(reopened.paragraph("1A000002").unwrap()),
            "Bravo"
        );
    }

    #[test]
    fn m1_refuse_lossy_equation_deletion() {
        let body_part = "word/document.xml";
        let mut parts = ooxml_opc::unzip_parts(&package()).unwrap();
        let (_, document) = parts
            .iter_mut()
            .find(|(part, _)| part == body_part)
            .unwrap();
        *document = concat!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
            r#"xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>"#,
            r#"<w:p w14:paraId="10000001"><m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath></w:p>"#,
            r#"<w:p w14:paraId="10000002"><w:r><w:t>&#x41;</w:t></w:r></w:p>"#,
            "</w:body></w:document>",
        )
        .as_bytes()
        .to_vec();
        let source = ooxml_opc::rezip_parts(&parts).unwrap();
        let document = Document::open(&source).unwrap();
        let replica = document.replica(7).unwrap();
        let first = &replica.doc.paragraphs("body").unwrap()[0].para_id;
        let end = replica.doc.paragraph_mark_position(first).unwrap().index + 1;
        let context = EditCtx::local("Reviewer", "2026-01-01T00:00:00Z");
        let deletion = replica
            .doc
            .delete_range(
                &context.clone().suggesting(),
                StoryRange::new("body", 0, end),
            )
            .unwrap();
        replica
            .doc
            .accept_change(
                &context,
                &ChangeTarget::Revision(deletion.revision_ids[0].clone()),
            )
            .unwrap();
        let request = replica
            .doc
            .save_docx_request(&SessionSaveOptions::default())
            .unwrap()
            .unwrap();
        assert!(
            request
                .paragraph_ids
                .unwrap()
                .spliced_parts
                .iter()
                .any(|part| {
                    part.part == body_part && part.removed == [0] && part.changed.is_empty()
                })
        );

        assert!(matches!(
            document.prepare_session_save(&replica.doc, None),
            Err(Error::SessionSave(SessionSaveError::Unsupported(Unsupported::WholePart { part })))
                if part == body_part
        ));
    }

    #[test]
    fn m1_validate_unchanged_save_clock() {
        let document = Document::open(&package()).unwrap();
        let replica = document.replica(1).unwrap();
        let options = SessionSaveOptions {
            now: "invalid clock".to_owned(),
            ..SessionSaveOptions::default()
        };
        assert!(matches!(
            replica.doc.save_docx_request(&options),
            Err(SessionSaveError::Write(_))
        ));
    }

    #[test]
    fn r2_retained_save_request_does_not_write_the_package() {
        let mut parts = ooxml_opc::unzip_parts(&package()).unwrap();
        let (_, document) = parts
            .iter_mut()
            .find(|(path, _)| path == "word/document.xml")
            .unwrap();
        *document = std::str::from_utf8(document)
            .unwrap()
            .replace(
                r#"<w:p w14:paraId="1A000001">"#,
                concat!(
                    r#"<w:p w14:paraId="1A000001"><w:pPr><w:sectPr>"#,
                    r#"<w:type w:val="nextPage"/></w:sectPr></w:pPr>"#,
                ),
            )
            .into_bytes();
        let source = ooxml_opc::rezip_parts(&parts).unwrap();
        let document = Document::open(&source).unwrap();
        let replica = document.replica(1).unwrap();
        replica
            .run(&SessionOp::Replace {
                story: "body".to_owned(),
                key: "1A000001".to_owned(),
                text: "Updated".to_owned(),
                context: EditCtx::local("Reviewer", "2026-01-01T00:00:00Z"),
                preserve_link: None,
            })
            .unwrap();
        let options = SessionSaveOptions {
            now: "invalid clock".to_owned(),
            ..SessionSaveOptions::default()
        };
        let request = replica.doc.save_docx_request(&options).unwrap().unwrap();
        assert!(request.determinism.validate().is_err());
    }

    #[test]
    fn r2_batch_budget_is_checked_before_replica_creation() {
        let mut document = Document::open(&package()).unwrap();
        document.model_mut();
        let version = document.version();
        let SessionOp::Batch(mut request) = batch(json!([{
            "op": "insertText", "target": paragraph("1A000001"), "at": "end", "text": "a",
        }])) else {
            unreachable!();
        };
        let request = request.to_mut();
        request.expect_version = version.clone();
        assert!(matches!(
            document.validate_edits(request),
            Err(Error::SessionConflict)
        ));
        let EditOperation::InsertText { text, .. } = &mut request.steps[0].operation else {
            unreachable!();
        };
        *text = "a".repeat((1 << 20) + 1);
        let validation = document.validate_edits(request).unwrap().unwrap_err();
        assert_eq!(validation.version, version);
        assert_eq!(validation.failure.code, EditFailureCode::LimitExceeded);
        assert_eq!(
            document.apply_edits(request).unwrap().unwrap_err(),
            validation
        );
        assert_eq!(document.version(), version);
    }

    /// Step `step` of a cycle of edits, built from what the session reported for earlier steps.
    fn step(step: usize, outcomes: &[Outcome]) -> SessionOp<'static> {
        let back = |back: usize| application(&outcomes[outcomes.len() - back]);
        let inserted = |at: usize| back(at).receipts[0].new_paragraphs[0].para_id.clone();
        let revision = |at: usize| back(at).receipts[0].revision_ids[0].clone();
        match step % 14 {
            0 => batch(json!([{
                "op": "insertParagraphs",
                "target": { "story": "body", "paraId": "1A000002" },
                "at": "end",
                "paragraphs": [{ "text": format!("Inserted {step}") }],
            }])),
            1 => batch(json!([{
                "op": "insertText", "target": paragraph("1A000001"), "at": "end",
                "text": format!(" {step}"),
            }])),
            2 => batch(json!([{
                "op": "replaceText", "target": paragraph(&inserted(2)),
                "text": format!("Suggested {step}"), "suggest": suggest(),
            }])),
            3 => SessionOp::Reject(ChangeTarget::Revision(revision(1))),
            4 => SessionOp::Replace {
                story: "body".to_owned(),
                key: inserted(4),
                text: format!("Replaced {step}"),
                context: EditCtx::local("Reviewer", "2026-01-01T00:00:00Z").suggesting(),
                preserve_link: None,
            },
            5 => batch(json!([{
                "op": "insertText", "target": paragraph("1A000001"), "at": "end",
                "text": format!(" suggested {step}"), "suggest": suggest(),
            }])),
            6 => SessionOp::Reject(ChangeTarget::Revision(revision(1))),
            7 => batch(json!([{
                "op": "replaceText", "target": paragraph("1A000002"),
                "text": format!("Bravo {step}"), "suggest": suggest(),
            }])),
            8 => SessionOp::Accept(ChangeTarget::Revision(revision(1))),
            9 => batch(json!([{
                "op": "insertParagraphs",
                "target": { "story": "body", "paraId": "1A000002" },
                "at": "end",
                "paragraphs": [{ "text": format!("Deleted {step}") }],
            }])),
            10 => batch(json!([{
                "op": "deleteParagraphs", "story": "body",
                "firstParaId": inserted(1), "lastParaId": inserted(1),
            }])),
            11 => batch(json!([{
                "op": "replaceText", "target": paragraph("1A000001"), "text": "Alpha",
            }])),
            12 => batch(json!([{
                "op": "insertText", "target": paragraph("1A000004"), "at": "end",
                "text": format!(" {step}"),
            }])),
            _ => batch(json!([{
                "op": "replaceText", "target": paragraph("1A000004"), "text": "Gamma",
            }])),
        }
    }

    #[test]
    fn a_checkpointed_session_continues_as_one_live_session() {
        let mut document = Document::open(&package()).unwrap();
        document
            .replace_paragraph_text("1A000002", "Bravo direct")
            .unwrap();
        let live = document.replica(1).unwrap();
        let options = SessionSaveOptions::default();
        let mut outcomes = vec![];
        for index in 0..224 {
            let op = step(index, &outcomes);
            let before = live.doc.version();
            let expected = live.run(&op).unwrap();
            if live.doc.version() != before {
                let _ = live.doc.save_docx_request(&options).unwrap();
            }
            RUNS.with(|runs| runs.set(0));
            let actual = document.commit(1, false, |_, _| Ok(op)).unwrap();
            assert_eq!(RUNS.with(Cell::get), 1, "step {index}");
            assert_eq!(reported(&actual), reported(&expected), "step {index}");
            outcomes.push(actual);
        }
        assert!(document.session_edits.is_empty());

        let restored = document.replica(1).unwrap();
        assert_eq!(
            restored.doc.encode_state_vector_v1(),
            live.doc.encode_state_vector_v1()
        );
        let identities = live.doc.paragraph_identities();
        assert_eq!(restored.doc.paragraph_identities(), identities);
        for identity in identities.paragraphs {
            if let ParagraphRef::Session { story, .. } = identity.paragraph {
                assert_eq!(
                    project_story(&restored.doc, &story).unwrap(),
                    project_story(&live.doc, &story).unwrap(),
                    "{story}"
                );
            }
        }
        let saved = live.doc.save_docx_request(&options).unwrap().unwrap();
        assert_eq!(
            restored.doc.save_docx_request(&options).unwrap().unwrap(),
            saved
        );
        let texts = |blocks: &[BlockContent]| {
            let mut paragraphs = Vec::new();
            collect_paragraphs(blocks, &mut paragraphs);
            paragraphs
                .into_iter()
                .map(|paragraph| (paragraph.source_ordinal, get_paragraph_text(paragraph)))
                .collect::<Vec<_>>()
        };
        assert_eq!(
            texts(&document.model.body.content),
            texts(&saved.document.content)
        );
        assert_eq!(document.session_plan, saved.paragraph_ids);
    }
}
