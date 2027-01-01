use std::collections::{BTreeMap, BTreeSet, btree_map::Entry};
use std::sync::Arc;
#[cfg(any(feature = "fonts", feature = "raster", feature = "pdf"))]
use std::sync::Mutex;
#[cfg(feature = "fonts")]
use std::sync::PoisonError;
use std::sync::atomic::{AtomicU32, Ordering};

#[cfg(feature = "fonts")]
use betteroffice_fonts::FontManager;

use docx_edit::content_controls::{
    ContentControlQuery, ContentControlsOptions, ContentControlsSnapshot,
    find_package_content_controls, list_package_content_controls,
};
use docx_edit::save::session::{SessionSaveError, Unsupported};
use docx_edit::structured::{
    DocxStructuredContent, ExportOptions, MarkdownContent, MarkdownOptions,
    export_package_markdown, export_package_structured,
};
use docx_edit::{
    EditCtx, EditingDoc, OpError, ParagraphIdentities, ParagraphRef, ParagraphSavePlan, Receipt,
    SegmentContent, SessionCheckpoint, SpliceAnchor, StoryRange, StorySegment,
    control_locks_contents, seed_from_docx_with_generation_and_limits,
};
use docx_layout::types::Input as LayoutInput;
use docx_parse::block::BlockContent;
use docx_parse::document::{DocumentBody, Section, get_paragraph_text};
use docx_parse::inline::{InlineNode, Run, RunContent, RunType};
use docx_parse::notes::Note;
use docx_parse::numbering::NumberingDefinitions;
use docx_parse::paragraph::{Paragraph, ParagraphContent};
use docx_parse::paragraph_identity::{
    allocate_paragraph_id, format_paragraph_id, package_paragraph_ids,
};
use docx_parse::relationships::Relationship;
use docx_parse::s9::{
    S9DocumentBodyWire, S9DocumentWire, S9PackageWire, S9ParseOptions, S9SectionWire,
    S9WireEnvelope,
};
use docx_parse::serializer::paragraph_ids::{S13TouchedPart, S13WholePart};
use docx_parse::serializer::s13::write_docx_s13_parts_with_used_patches;
use docx_parse::serializer::{
    FieldOrigins, S13ParagraphId, S13ParagraphIds, S13PatchedPart, S13SaveOptions, S13SaveReport,
    S13SaveRequest, S13SpliceAnchor, S13SplicedPart, SerializerDeterminism,
    write_docx_s13_parts_with_complete_changes, write_docx_s13_parts_with_report,
};
use docx_parse::table::Table;
use docx_parse::xml::ParseLimits;
use sha2::{Digest, Sha256};

use crate::types::DEFAULT_SERIALIZATION_TIME;
use crate::{
    DocumentModel, DocumentStructure, Error, KeptUnchanged, LayoutResult, OpenOptions, Result,
    SaveOptions, SaveReport,
};

mod model_save;
mod session;
mod text_box_edit;

/// The product worker's save seed caps (`residentEngineWorker.ts`).
const SAVE_SEED_MAX_PARAGRAPHS: u32 = 4096;
const SAVE_SEED_MAX_INFLATED_BYTES: u32 = 16 * 1024 * 1024;

type IssuedIds = BTreeSet<(String, Option<String>)>;

pub struct Document {
    /// Inflated package parts retained from open for `save` to reuse.
    pub(crate) original_parts: Arc<Vec<(String, Vec<u8>)>>,
    source: Arc<Vec<u8>>,
    tracked_marks: Option<BTreeSet<u32>>,
    seed: String,
    model: ModelSlot,
    pub(crate) nesting_depth: usize,
    pub(crate) source_depth: usize,
    /// By body paragraph ordinal, the fresh ID handed to a paragraph that
    /// repeats an earlier paragraph's ID and the authored ID it saves with
    /// until it is edited or the model is changed.
    authored_ids: BTreeMap<usize, (String, String)>,
    opened_ids: BTreeMap<usize, (String, String)>,
    /// What a save writes when the model holds only the session edits; `None` once it cannot.
    session_baseline: Option<SavedFields>,
    source_body: Option<DocumentBody>,
    session_edits: Vec<SessionEdit>,
    /// The editing session after the last session edit, which the next one continues.
    session_checkpoint: Option<Arc<(SessionCheckpoint, Vec<u8>)>>,
    /// Session keys and Word ids issued across all restores, including deleted paragraphs.
    issued_ids: Option<Arc<IssuedIds>>,
    reserve_ids: bool,
    /// The paragraph save plan of the session state the model holds.
    session_plan: Option<S13ParagraphIds>,
    /// The writer's input when reading back a splice changed the model.
    session_write_body: Option<DocumentBody>,
    empty_insertions: BTreeMap<u32, EmptyInsertion>,
    /// The Yrs client this replica edits as when it collaborates.
    client_id: Option<u64>,
    emitted_client_clock: AtomicU32,
    version_nonce: u64,
    generation: u64,
    dirty: Dirty,
    pub(crate) parse_limits: ParseLimits,
    /// The localized Normal name in effect at open, for every later parse of this document.
    localized_normal: String,
    default_limits: bool,
    #[cfg(any(feature = "fonts", feature = "raster", feature = "pdf"))]
    pub(crate) fonts: Arc<Mutex<crate::font::FontRegistry>>,
    #[cfg(feature = "fonts")]
    pub(crate) font_manager: Arc<FontManager>,
    #[cfg(feature = "raster")]
    pub(crate) images: crate::render::ImageRegistry,
    #[cfg(feature = "raster")]
    pub(crate) kept_layouts: Mutex<crate::kept_layout::KeptLayouts>,
}

#[derive(Clone)]
struct EmptyInsertion {
    xml: Arc<str>,
    paragraph: Arc<Paragraph>,
    kept_markup: Option<Unsupported>,
}

struct ModelSlot(Option<DocumentModel>);

impl std::ops::Deref for ModelSlot {
    type Target = DocumentModel;

    fn deref(&self) -> &DocumentModel {
        self.0.as_ref().unwrap()
    }
}

impl std::ops::DerefMut for ModelSlot {
    fn deref_mut(&mut self) -> &mut DocumentModel {
        self.0.as_mut().unwrap()
    }
}

impl Drop for Document {
    fn drop(&mut self) {
        let (model, baseline) = (self.model.0.take(), self.session_baseline.take());
        let source_body = self.source_body.take();
        let write_body = self.session_write_body.take();
        let insertions = std::mem::take(&mut self.empty_insertions);
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            drop((model, baseline, source_body, write_body, insertions))
        });
    }
}

/// What changed since open.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Dirty {
    Clean,
    LoggedEdits,
    /// The model holds what the editing session saves.
    Session,
    /// Set by any `model_mut` borrow.
    ModelChanged,
}

impl Document {
    pub fn open(bytes: &[u8]) -> Result<Self> {
        Self::open_with_limits(bytes, &ParseLimits::default())
    }

    #[cfg(feature = "fonts")]
    pub fn open_with_options(bytes: &[u8], options: &OpenOptions) -> Result<Self> {
        Self::open_with_limits_and_options(bytes, &ParseLimits::default(), options)
    }

    /// [`Document::open`] under a caller-supplied parse budget. A document that
    /// exceeds any limit is rejected rather than truncated.
    pub fn open_with_limits(bytes: &[u8], limits: &ParseLimits) -> Result<Self> {
        Self::open_with_limits_and_options(bytes, limits, &OpenOptions::default())
    }

    /// Opens a replica that edits as Yrs client `client_id`. Never reuse an ID across opens.
    /// Replicas opened from the same bytes share one base state.
    pub fn open_collaborative(bytes: &[u8], client_id: u64) -> Result<Self> {
        Self::open_collaborative_with_limits(bytes, client_id, &ParseLimits::default())
    }

    /// [`Document::open_collaborative`] under a caller-supplied parse budget.
    pub fn open_collaborative_with_limits(
        bytes: &[u8],
        client_id: u64,
        limits: &ParseLimits,
    ) -> Result<Self> {
        session::validate_client_id(client_id)?;
        let mut document = Self::open_with_limits(bytes, limits)?;
        document.client_id = Some(client_id);
        document.check_collaborative_source()?;
        Ok(document)
    }

    fn open_with_limits_and_options(
        bytes: &[u8],
        limits: &ParseLimits,
        options: &OpenOptions,
    ) -> Result<Self> {
        #[cfg(not(feature = "fonts"))]
        let _ = options;
        #[cfg(feature = "fonts")]
        let font_manager = FontManager::new(&options.font_source, options.font_loading)?;
        let (parsed, original_parts, nesting_depth, _) =
            docx_parse::s9::parse_docx_s9_wire_parts_with_depth(
                bytes,
                S9ParseOptions {
                    source_ordinals: true,
                    ..S9ParseOptions::default()
                },
                limits,
                |_| None,
            )?;
        docx_parse::nesting::with_nesting_stack(nesting_depth, || {
            let mut document = parsed.document;
            let authored_ids = address_repeated_paragraphs(
                &mut document.package.document.content,
                &original_parts,
            );
            let model = model_from_package(
                document.package,
                document.template_variables.unwrap_or_default(),
                document.warnings.unwrap_or_default(),
            );
            let document = Self {
                original_parts: Arc::new(original_parts),
                source: Arc::new(bytes.to_vec()),
                tracked_marks: None,
                seed: format!("{:x}", Sha256::digest(bytes)),
                session_baseline: Some(SavedFields::of(&model)),
                source_body: None,
                session_edits: Vec::new(),
                session_checkpoint: None,
                issued_ids: None,
                reserve_ids: false,
                session_plan: None,
                session_write_body: None,
                empty_insertions: BTreeMap::new(),
                client_id: None,
                emitted_client_clock: AtomicU32::new(0),
                version_nonce: 0,
                generation: 0,
                dirty: Dirty::Clean,
                parse_limits: limits.clone(),
                localized_normal: docx_parse::styles::localized_normal_name(),
                default_limits: *limits == ParseLimits::default(),
                model: ModelSlot(Some(model)),
                nesting_depth,
                source_depth: nesting_depth,
                opened_ids: authored_ids.clone(),
                authored_ids,
                #[cfg(any(feature = "fonts", feature = "raster", feature = "pdf"))]
                fonts: Arc::default(),
                #[cfg(feature = "fonts")]
                font_manager: Arc::new(font_manager),
                #[cfg(feature = "raster")]
                images: crate::render::ImageRegistry::default(),
                #[cfg(feature = "raster")]
                kept_layouts: Mutex::default(),
            };
            let mut document = document;
            document.version_nonce = session::version_nonce(&document.seed);
            #[cfg(feature = "fonts")]
            document.load_embedded_fonts()?;
            #[cfg(feature = "fonts")]
            for font in &options.fonts {
                document.register_font(&font.family, font.bold, font.italic, &font.data)?;
            }
            Ok(document)
        })
    }

    pub fn model(&self) -> &DocumentModel {
        &self.model
    }

    /// The model, for any change. Paragraphs that repeat an earlier
    /// paragraph's ID then save with the fresh IDs they read with, and the
    /// session edits ([`Document::apply_edits`]) are refused from then on. This ends collaboration.
    pub fn model_mut(&mut self) -> &mut DocumentModel {
        if self.dirty == Dirty::Session {
            docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
                self.session_write_body = None;
                self.empty_insertions.clear();
            });
        }
        self.dirty = Dirty::ModelChanged;
        self.client_id = None;
        self.changed();
        self.nesting_depth = self
            .nesting_depth
            .max(docx_parse::nesting::MAX_NESTING_CEILING);
        self.authored_ids.clear();
        &mut self.model
    }

    /// A copy at the same version, with the same paragraph ids, limits and images, that shares
    /// this document's fonts.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn fork(&self) -> Self {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || Self {
            original_parts: Arc::clone(&self.original_parts),
            source: Arc::clone(&self.source),
            tracked_marks: self.tracked_marks.clone(),
            seed: self.seed.clone(),
            model: ModelSlot(self.model.0.clone()),
            nesting_depth: self.nesting_depth,
            source_depth: self.source_depth,
            authored_ids: self.authored_ids.clone(),
            opened_ids: self.opened_ids.clone(),
            session_baseline: self.session_baseline.clone(),
            source_body: self.source_body.clone(),
            session_edits: self.session_edits.clone(),
            session_checkpoint: self.session_checkpoint.clone(),
            issued_ids: self.issued_ids.clone(),
            reserve_ids: self.reserve_ids,
            session_plan: self.session_plan.clone(),
            session_write_body: self.session_write_body.clone(),
            empty_insertions: self.empty_insertions.clone(),
            client_id: self.client_id,
            emitted_client_clock: AtomicU32::new(self.emitted_client_clock.load(Ordering::Relaxed)),
            version_nonce: self.version_nonce,
            generation: self.generation,
            dirty: self.dirty,
            parse_limits: self.parse_limits.clone(),
            localized_normal: self.localized_normal.clone(),
            default_limits: self.default_limits,
            #[cfg(any(feature = "fonts", feature = "raster", feature = "pdf"))]
            fonts: Arc::clone(&self.fonts),
            #[cfg(feature = "fonts")]
            font_manager: Arc::clone(&self.font_manager),
            #[cfg(feature = "raster")]
            images: self.images.fork(),
            #[cfg(feature = "raster")]
            kept_layouts: Mutex::default(),
        })
    }

    /// Puts the state of `earlier`, a fork of this document, in place of the current one under a
    /// new version. Fonts and registered images stay as they are.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn replace_state(&mut self, earlier: &Self) {
        let mut next = earlier.fork();
        next.generation = self.generation.max(earlier.generation) + 1;
        next.issued_ids = self.issued_ids.clone();
        next.reserve_ids = true;
        #[cfg(feature = "raster")]
        std::mem::swap(&mut next.images, &mut self.images);
        *self = next;
    }

    pub fn into_model(mut self) -> DocumentModel {
        self.model.0.take().unwrap()
    }

    /// Moves the document on to its next version and lets go of what was laid out before.
    pub(crate) fn changed(&mut self) {
        self.generation += 1;
        #[cfg(feature = "raster")]
        {
            self.kept_layouts = Mutex::default();
        }
    }

    /// Whether the model is unchanged since an open under the default limits.
    pub(crate) fn renders_from_model(&self) -> bool {
        self.dirty == Dirty::Clean && self.default_limits
    }

    /// Runs `parse` with the localized Normal name this document was opened with.
    pub(crate) fn parse_as_opened<T>(&self, parse: impl FnOnce() -> T) -> T {
        docx_parse::styles::with_localized_normal_name(&self.localized_normal, parse)
    }

    /// The file this document was opened from.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn source_bytes(&self) -> &[u8] {
        &self.source
    }

    pub fn body(&self) -> &DocumentBody {
        &self.model.body
    }

    pub fn headers(&self) -> &[(String, docx_parse::HeaderFooter)] {
        &self.model.headers
    }

    pub fn footers(&self) -> &[(String, docx_parse::HeaderFooter)] {
        &self.model.footers
    }

    pub fn sections(&self) -> &[Section] {
        self.model.body.sections.as_deref().unwrap_or_default()
    }

    /// Every body paragraph in document order, table cells and content controls
    /// included. One that repeats an earlier paragraph's ID carries a fresh ID,
    /// which a save writes once the paragraph is edited.
    pub fn paragraphs(&self) -> Vec<&Paragraph> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            let mut paragraphs = Vec::new();
            collect_paragraphs(&self.model.body.content, &mut paragraphs);
            paragraphs
        })
    }

    pub fn tables(&self) -> Vec<&Table> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            let mut tables = Vec::new();
            collect_tables(&self.model.body.content, &mut tables);
            tables
        })
    }

    /// The body paragraph with `para_id`; `None` when no paragraph or several have it.
    pub fn paragraph(&self, para_id: &str) -> Option<&Paragraph> {
        self.unique_paragraph(para_id).ok()
    }

    fn unique_paragraph(&self, para_id: &str) -> Result<&Paragraph> {
        self.unique_located(Locator::Id(para_id), para_id)
    }

    fn unique_located(&self, locator: Locator<'_>, label: &str) -> Result<&Paragraph> {
        let mut matches = self
            .paragraphs()
            .into_iter()
            .filter(|paragraph| locator.matches(paragraph));
        let found = matches
            .next()
            .ok_or_else(|| Error::ParagraphNotFound(label.to_owned()))?;
        match matches.next() {
            Some(_) => Err(Error::AmbiguousParagraph(label.to_owned())),
            None => Ok(found),
        }
    }

    pub fn structure(&self) -> DocumentStructure {
        DocumentStructure {
            body_paragraphs: self.paragraphs().len(),
            body_tables: self.tables().len(),
            sections: self.sections().len(),
            headers: self.model.headers.len(),
            footers: self.model.footers.len(),
            footnotes: self.model.footnotes.len(),
            endnotes: self.model.endnotes.len(),
        }
    }

    pub fn replace_paragraph_text(&mut self, para_id: &str, text: &str) -> Result<Receipt> {
        let context = EditCtx::local("betteroffice-docx", DEFAULT_SERIALIZATION_TIME);
        self.replace_paragraph_text_with(para_id, text, self.client_id(), &context)
    }

    /// [`Self::replace_paragraph_text`] with an explicit client ID and edit context. A
    /// suggesting context records the replacement as tracked changes.
    pub fn replace_paragraph_text_with(
        &mut self,
        para_id: &str,
        text: &str,
        client_id: u64,
        context: &EditCtx,
    ) -> Result<Receipt> {
        self.replace_located_text(Locator::Id(para_id), para_id, text, client_id, context)
    }

    /// Replaces paragraph `index`'s text in [`Self::paragraphs`]; an ID-less one's key is no ID.
    pub fn replace_paragraph_text_at(&mut self, index: usize, text: &str) -> Result<Receipt> {
        let context = EditCtx::local("betteroffice-docx", DEFAULT_SERIALIZATION_TIME);
        self.replace_paragraph_text_at_with(index, text, self.client_id(), &context)
    }

    /// [`Self::replace_paragraph_text_at`] with an explicit client ID and edit context; see
    /// [`Self::replace_paragraph_text_with`].
    pub fn replace_paragraph_text_at_with(
        &mut self,
        index: usize,
        text: &str,
        client_id: u64,
        context: &EditCtx,
    ) -> Result<Receipt> {
        self.check_replacement_client(client_id)?;
        let paragraphs = self.paragraphs();
        let len = paragraphs.len();
        let paragraph = paragraphs
            .get(index)
            .ok_or(Error::ParagraphIndexOutOfRange { index, len })?;
        let label = format!("at index {index}");
        match (paragraph.source_ordinal, paragraph.para_id.clone()) {
            (Some(ordinal), _) => self.replace_located_text(
                Locator::Ordinal(ordinal),
                &label,
                text,
                client_id,
                context,
            ),
            (None, Some(para_id)) if self.dirty == Dirty::Session || self.client_id.is_some() => {
                self.replace_located_text(Locator::Id(&para_id), &label, text, client_id, context)
            }
            (None, _) => Err(Error::UnsupportedParagraphEdit(label)),
        }
    }

    fn replace_located_text(
        &mut self,
        locator: Locator<'_>,
        label: &str,
        text: &str,
        client_id: u64,
        context: &EditCtx,
    ) -> Result<Receipt> {
        self.check_replacement_client(client_id)?;
        let collaborative = self.client_id.is_some();
        let session = context.suggesting.is_some() || self.dirty == Dirty::Session || collaborative;
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            match (self.unique_located(locator, label), locator) {
                (Err(Error::ParagraphNotFound(_)), Locator::Id(id)) => {
                    let refusal_context = (collaborative && context.suggesting.is_none())
                        .then(|| context.clone().suggesting());
                    match self.replace_text_box_paragraph(
                        id,
                        text,
                        client_id,
                        refusal_context.as_ref().unwrap_or(context),
                    ) {
                        Ok(Some(receipt)) => return Ok(receipt),
                        Err(Error::SuggestingEditUnsupported) if collaborative => {
                            return Err(Error::UnsupportedParagraphEdit(label.to_owned()));
                        }
                        Err(error) => return Err(error),
                        Ok(None) => {}
                    }
                    if session {
                        return self.replace_in_session(locator, label, text, client_id, context);
                    }
                    return Err(Error::ParagraphNotFound(id.to_owned()));
                }
                (Ok(_), _) if session => {
                    return self.replace_in_session(locator, label, text, client_id, context);
                }
                (Err(error), _) => return Err(error),
                (Ok(paragraph), _) => {
                    if content_locked(&self.model.body.content, locator, false) == Some(true) {
                        return Err(OpError::LockedSdt.into());
                    }
                    if let Some(ordinal) = paragraph.source_ordinal
                        && get_paragraph_text(paragraph) != text
                        && self.tracked_mark_ordinals()?.contains(&ordinal)
                    {
                        return Err(Error::UnsupportedParagraphEdit(label.to_owned()));
                    }
                }
            }
            let paragraph = find_paragraph_mut(&mut self.model.body.content, locator)
                .ok_or_else(|| Error::ParagraphNotFound(label.to_owned()))?;
            let edited_id = paragraph.para_id.clone();
            let (receipt, edited) =
                edit_plain_paragraph(paragraph, label, text, client_id, context)?;
            let replacement = paragraph.clone();
            replace_section_paragraphs(&mut self.model.body, locator, &replacement);
            if self.dirty == Dirty::Clean {
                self.dirty = Dirty::LoggedEdits;
            }
            self.changed();
            self.authored_ids
                .retain(|_, (fresh, _)| edited_id.as_ref() != Some(&*fresh));
            let mirrored = match (&mut self.session_baseline, replacement.source_ordinal) {
                (Some(baseline), Some(ordinal)) => {
                    self.source_body
                        .get_or_insert_with(|| baseline.body.clone());
                    baseline
                        .replace_text(locator, &edited)
                        .then(|| SessionEdit {
                            para_id: edited_id,
                            ordinal,
                            text: text.to_owned(),
                            expected: edited,
                            context: context.clone(),
                        })
                }
                _ => None,
            };
            match mirrored {
                Some(edit) => self.session_edits.push(edit),
                None => self.session_baseline = None,
            }
            Ok(receipt)
        })
    }

    /// Exports the current model as read-only structured content. Anchors address the returned
    /// snapshot; source-part provenance is kept only where the opened package still matches.
    pub fn export_structured(&self, options: &ExportOptions) -> Result<DocxStructuredContent> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            Ok(export_package_structured(
                self.envelope(),
                &self.original_parts,
                options,
            )?)
        })
    }

    /// [`Document::export_structured`] rendered as Markdown.
    /// Only direct Markdown export includes the text of text boxes and the state
    /// of empty checkbox and drop-down fields and empty checkbox controls.
    pub fn export_markdown(&self, options: &ExportOptions) -> Result<MarkdownContent> {
        self.export_markdown_with_options(options, &MarkdownOptions::default())
    }

    /// [`Document::export_markdown`] with Markdown options. The smaller `max_bytes` applies.
    pub fn export_markdown_with_options(
        &self,
        options: &ExportOptions,
        markdown_options: &MarkdownOptions,
    ) -> Result<MarkdownContent> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            Ok(export_package_markdown(
                self.envelope(),
                &self.original_parts,
                options,
                markdown_options,
            )?)
        })
    }

    /// Lists the content controls of the current model in document order. Control ids and
    /// anchors address the returned snapshot; controls whose source content no longer matches
    /// the opened package cannot be shown fillable. An editing session fills them.
    pub fn list_content_controls(
        &self,
        options: &ContentControlsOptions,
    ) -> Result<ContentControlsSnapshot> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            Ok(list_package_content_controls(
                self.envelope(),
                &self.original_parts,
                options,
            )?)
        })
    }

    /// The content controls of the current model that match `query` exactly.
    pub fn find_content_controls(
        &self,
        query: &ContentControlQuery,
        options: &ContentControlsOptions,
    ) -> Result<ContentControlsSnapshot> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            Ok(find_package_content_controls(
                self.envelope(),
                &self.original_parts,
                query,
                options,
            )?)
        })
    }

    /// The current model as the parsed package seeding reads.
    pub(crate) fn envelope(&self) -> S9WireEnvelope {
        let model = self.model.clone();
        S9WireEnvelope {
            wire_version: 1,
            document: S9DocumentWire {
                package: S9PackageWire {
                    document: S9DocumentBodyWire::from(Self::with_authored_ids(
                        model.body,
                        &self.authored_ids,
                    )),
                    styles: model.styles,
                    theme: model.theme,
                    numbering: model.numbering,
                    settings: model.settings,
                    font_table: model.font_table,
                    header_entries: Some(model.headers),
                    footer_entries: Some(model.footers),
                    footnotes: Some(model.footnotes),
                    endnotes: Some(model.endnotes),
                    footnote_separators: Some(model.footnote_separators),
                    endnote_separators: Some(model.endnote_separators),
                    relationship_entries: model.relationships,
                    media_entries: Vec::new(),
                    chart_entries: model.charts,
                },
                template_variables: None,
                warnings: (!model.warnings.is_empty()).then_some(model.warnings),
            },
            embedded_font_parts: Vec::new(),
            font_table_relationships_xml: None,
            canonical_base64: None,
            canonical_sha256: None,
        }
    }

    fn prepare_layout_input(&self, input: &mut LayoutInput) {
        input.options.document_has_notes.get_or_insert_with(|| {
            self.model
                .footnotes
                .iter()
                .chain(&self.model.endnotes)
                .any(|note| !note.is_separator())
        });
        input.clamp_column_counts();
    }

    #[cfg(feature = "fonts")]
    pub fn layout(&self, mut input: LayoutInput) -> Result<LayoutResult> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            self.prepare_layout_input(&mut input);
            let requirements =
                self.font_requirements(input.measured.iter().map(|measured| &measured.block));
            let mut fonts = self.fonts.lock().unwrap_or_else(PoisonError::into_inner);
            fonts.resolve(&self.font_manager, &requirements)?;
            if fonts.chains.is_empty() {
                let layout = docx_layout::compute_layout_input(&mut input)?;
                let display_list =
                    docx_layout::build_display_list(&input, &layout).map_err(Error::DisplayList)?;
                return Ok(LayoutResult {
                    layout,
                    display_list,
                });
            }
            let chains = fonts.layout_chains(&requirements);
            let package = serde_json::json!({
                "settings": { "compatibilityFlags": &self.model.settings.compatibility_flags }
            });
            let mut config: docx_layout::measure_blocks::MeasurementConfig =
                serde_json::from_value(docx_edit::layout_request::measurement(&package))
                    .map_err(|error| Error::Render(error.to_string()))?;
            config.font_chains = chains.clone();
            let widths = crate::font::measurement_widths(&input)?;
            docx_layout::with_measure_font_store(&mut fonts.store, || {
                let has_floats =
                    input
                        .measured
                        .iter()
                        .zip(&widths)
                        .any(|(measured, (width, _))| {
                            has_floating_zones(&measured.block, *width, &config)
                        });
                if has_floats {
                    return;
                }
                for (measured, (width, remeasure)) in input.measured.iter_mut().zip(widths) {
                    if !remeasure {
                        continue;
                    }
                    let mut block = measured.block.clone();
                    if let Ok(measure) =
                        docx_layout::measure_blocks::measure_block(&mut block, width, &config)
                        && !docx_layout::measure_blocks::measured_synthetically([&measure])
                    {
                        measured.block = block;
                        measured.measure = measure;
                    }
                }
            });
            let layout = docx_layout::compute_layout_input(&mut input)?;
            let extras = serde_json::json!({ "fontChains": chains }).to_string();
            let display_list =
                docx_layout::display_list::build_display_list_value_from_resident_with_fonts(
                    &input,
                    &layout,
                    &extras,
                    &fonts.store,
                )
                .map_err(Error::DisplayList)?;
            Ok(LayoutResult {
                layout,
                display_list,
            })
        })
    }

    /// The fonts `blocks` need, with the document's own CJK script first as the
    /// editing engine orders them for the browser and `render_png`.
    #[cfg(feature = "fonts")]
    fn font_requirements<'a>(
        &self,
        blocks: impl IntoIterator<Item = &'a docx_layout::types::LayoutBlock>,
    ) -> Vec<docx_layout::measure_blocks::FontRequirement> {
        let mut collector = docx_layout::measure_blocks::FontRequirementCollector::default();
        collector.prefer_east_asian_language(self.default_east_asian_language());
        collector.collect(blocks, "Calibri");
        collector.finish().into_values().collect()
    }

    #[cfg(feature = "fonts")]
    fn default_east_asian_language(&self) -> Option<&str> {
        self.model
            .styles
            .as_ref()?
            .doc_defaults
            .as_ref()?
            .r_pr
            .as_ref()?
            .language
            .as_ref()?
            .east_asia
            .as_deref()
    }

    #[cfg(not(feature = "fonts"))]
    pub fn layout(&self, mut input: LayoutInput) -> Result<LayoutResult> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            self.prepare_layout_input(&mut input);
            let layout = docx_layout::compute_layout_input(&mut input)?;
            let display_list =
                docx_layout::build_display_list(&input, &layout).map_err(Error::DisplayList)?;
            Ok(LayoutResult {
                layout,
                display_list,
            })
        })
    }

    pub fn save(&self) -> Result<Vec<u8>> {
        self.save_with_options(SaveOptions::default())
    }

    pub fn save_with_options(&self, options: SaveOptions) -> Result<Vec<u8>> {
        self.save_report_with_options(options)
            .map(|report| report.bytes)
    }

    /// [`Document::save`] with what the save kept as source bytes or dropped.
    pub fn save_report(&self) -> Result<SaveReport> {
        self.save_report_with_options(SaveOptions::default())
    }

    /// [`Document::save_with_options`] with what the save kept as source bytes or dropped.
    pub fn save_report_with_options(&self, options: SaveOptions) -> Result<SaveReport> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            if self.dirty == Dirty::ModelChanged {
                return self.save_model_report(self.model.body.clone(), options);
            }
            let determinism = SerializerDeterminism {
                seed: self.seed.clone(),
                now: options.now,
            };
            if self.dirty == Dirty::Session {
                if options.update_modified_date || options.modified_by.is_some() {
                    determinism.validate()?;
                    if !self
                        .original_parts
                        .iter()
                        .any(|(part, _)| part == "docProps/core.xml")
                    {
                        return Err(Error::SessionSave(SessionSaveError::Unsupported(
                            Unsupported::PackageMetadata,
                        )));
                    }
                }
                let body = self.session_write_body.as_ref().unwrap_or(&self.model.body);
                let request = self.save_request(
                    Self::with_authored_ids(body.clone(), &self.authored_ids),
                    determinism,
                    options.update_modified_date,
                    options.modified_by,
                    self.session_plan.clone(),
                );
                let (bytes, report, used) = write_docx_s13_parts_with_used_patches(
                    request,
                    &self.original_parts,
                    Some(&self.source),
                )?;
                let patched = self
                    .session_plan
                    .iter()
                    .flat_map(|plan| &plan.spliced_parts)
                    .find(|part| !part.changed.is_empty())
                    .and_then(|part| used.get(&part.part));
                for (ordinal, entry) in &self.empty_insertions {
                    if let Some(refusal) = &entry.kept_markup
                        && !patched.is_some_and(|set| set.contains(ordinal))
                    {
                        return Err(Error::SessionSave(refusal.clone().into()));
                    }
                }
                return Ok(save_report(bytes, report, false));
            }
            if self.dirty == Dirty::Clean
                && !options.update_modified_date
                && options.modified_by.is_none()
            {
                determinism.validate()?;
                return Ok(SaveReport {
                    bytes: self.source.to_vec(),
                    kept_unchanged: None,
                    structure_dropped: None,
                    whole_model_write: false,
                });
            }
            let (paragraph_ids, origins) =
                self.parse_as_opened(|| self.session_save_plan())?.unzip();
            let whole_model_write = paragraph_ids.is_none();
            let mut body = Self::with_authored_ids(self.model.body.clone(), &self.authored_ids);
            for (ordinal, origins) in origins.into_iter().flatten() {
                let line = find_paragraph_mut(&mut body.content, Locator::Ordinal(ordinal));
                if let Some(line) = line {
                    line.field_origins = Some(origins);
                }
            }
            let request = self.save_request(
                body,
                determinism,
                options.update_modified_date,
                options.modified_by,
                paragraph_ids,
            );
            #[cfg(test)]
            session_save_tests::count_package_write();
            let write = if self.dirty == Dirty::LoggedEdits && !whole_model_write {
                write_docx_s13_parts_with_complete_changes
            } else {
                write_docx_s13_parts_with_report
            };
            let (bytes, report) = write(request, &self.original_parts, None)?;
            Ok(save_report(bytes, report, whole_model_write))
        })
    }

    fn save_request(
        &self,
        document: DocumentBody,
        determinism: SerializerDeterminism,
        update_modified_date: bool,
        modified_by: Option<String>,
        paragraph_ids: Option<S13ParagraphIds>,
    ) -> S13SaveRequest {
        S13SaveRequest {
            determinism,
            document,
            header_entries: self.model.headers.clone(),
            footer_entries: self.model.footers.clone(),
            footnotes: self.model.footnotes.clone(),
            endnotes: self.model.endnotes.clone(),
            footnote_separators: self.model.footnote_separators.clone(),
            endnote_separators: self.model.endnote_separators.clone(),
            relationship_entries: self.model.relationships.clone(),
            numbering: Some(self.model.numbering.clone()),
            options: S13SaveOptions {
                update_modified_date,
                modified_by,
            },
            selective: None,
            paragraph_ids,
        }
    }

    /// The editing session's paragraph save plan for the current model, as the
    /// product's session save writes it, with which opened fields those of the lines it writes anew
    /// are, by the ordinals of the lines; `None` saves the whole model.
    fn session_save_plan(&self) -> Result<Option<(S13ParagraphIds, LineOrigins)>> {
        if self.dirty == Dirty::ModelChanged {
            return Ok(None);
        }
        let Some(baseline) = &self.session_baseline else {
            return Ok(None);
        };
        if !baseline.saves_as(&self.model) {
            return Ok(None);
        }
        let Some(reassigned) = self.reassigned_ids() else {
            return Ok(None);
        };
        let session = EditingDoc::new(1);
        #[cfg(test)]
        session_save_tests::count_session_seed();
        let seeded = seed_from_docx_with_generation_and_limits(
            &session,
            &self.source,
            &self.seed[..32],
            &self.parse_limits,
            false,
        );
        #[cfg(test)]
        let seeded = seeded.and_then(|()| session_save_tests::injected_seed_error());
        if seeded.is_err() {
            return Ok(None);
        }
        session.prime_save_seed_states(SAVE_SEED_MAX_PARAGRAPHS, SAVE_SEED_MAX_INFLATED_BYTES);
        let identities = session.paragraph_identities();
        let body_part = body_part(&identities);
        let Some(seeded) = session_paragraphs(&session, &body_part) else {
            return Ok(None);
        };
        let replayed = self
            .session_edits
            .iter()
            .all(|edit| edit.replay(&session, &identities, &body_part).is_ok());
        if !replayed {
            return Ok(None);
        }
        match session_paragraphs(&session, &body_part) {
            Some(replayed) if self.session_agrees(baseline, &seeded, &replayed) => {}
            _ => return Ok(None),
        }
        let mut plan = session.paragraph_save_plan();
        let mut origins: BTreeMap<_, _> = std::mem::take(&mut plan.field_origins)
            .into_iter()
            .collect();
        let lines = plan
            .spliced_parts
            .iter()
            .filter(|part| part.part == body_part);
        let lines = lines.flat_map(|part| &part.paragraphs);
        let origins: Vec<_> = lines
            .filter_map(|(ordinal, key)| Some((*ordinal, origins.remove(key)?)))
            .collect();
        let mut plan = session_paragraph_ids(plan);
        if !origins.is_empty() {
            plan.opened_fields.push((body_part.clone(), None));
        }
        if !reassigned.is_empty() {
            if let Some(patched) = plan
                .patched_parts
                .iter_mut()
                .find(|patched| patched.part == body_part)
            {
                patched
                    .para_ids
                    .retain(|(ordinal, _)| !reassigned.iter().any(|(source, _)| source == ordinal));
                patched.para_ids.extend(reassigned);
                patched.para_ids.sort_by_key(|(ordinal, _)| *ordinal);
            } else if plan
                .spliced_parts
                .iter()
                .any(|spliced| spliced.part == body_part)
            {
                let moved: BTreeSet<u32> = reassigned.iter().map(|(ordinal, _)| *ordinal).collect();
                plan.assignments
                    .retain(|id| id.part != body_part || !moved.contains(&id.ordinal));
                for (ordinal, para_id) in reassigned {
                    plan.assignments.push(S13ParagraphId {
                        part: body_part.clone(),
                        ordinal,
                        para_id,
                    });
                }
            } else {
                return Ok(None);
            }
        }
        Ok(Some((plan, origins)))
    }

    /// Whether each changed body paragraph saves from the session as the model holds it.
    fn session_agrees(
        &self,
        baseline: &SavedFields,
        seeded: &SessionParagraphs,
        replayed: &SessionParagraphs,
    ) -> bool {
        if seeded.count != replayed.count || seeded.body.len() != replayed.body.len() {
            return false;
        }
        let mut model = BTreeMap::new();
        for paragraph in self.paragraphs() {
            if let Some(ordinal) = paragraph.source_ordinal
                && model.insert(ordinal, paragraph).is_some()
            {
                return false;
            }
        }
        let edited: BTreeSet<u32> = self
            .session_edits
            .iter()
            .map(|session_edit| session_edit.ordinal)
            .collect();
        if !edited.iter().all(|at| seeded.body.contains_key(at)) {
            return false;
        }
        let session = baseline.paragraphs_by_ordinal();
        seeded.body.iter().all(|(ordinal, before)| {
            let Some(after) = replayed.body.get(ordinal) else {
                return false;
            };
            if !same_properties(model.get(ordinal).copied(), session.get(ordinal).copied()) {
                return false;
            }
            if after == before && !edited.contains(ordinal) {
                return true;
            }
            model.get(ordinal).is_some_and(|paragraph| {
                // Text in an empty cell gets what it inherits, which a save does not write.
                let inherits = before.runs.is_empty()
                    && paragraph
                        .formatting
                        .as_ref()
                        .is_none_or(|formatting| formatting.run_properties.is_none());
                get_paragraph_text(paragraph) == after.text
                    && (inherits || after.keeps_formatting_of(before))
            })
        })
    }

    /// `(source ordinal, ID)` of each body paragraph that saves with the fresh
    /// ID it was given on open; `None` when one has no source ordinal.
    fn reassigned_ids(&self) -> Option<Vec<(u32, String)>> {
        let paragraphs = self.paragraphs();
        self.opened_ids
            .iter()
            .filter(|(ordinal, _)| !self.authored_ids.contains_key(*ordinal))
            .filter_map(|(ordinal, (fresh, _))| {
                let paragraph = paragraphs.get(*ordinal)?;
                (paragraph.para_id.as_ref() == Some(fresh)).then(|| {
                    paragraph
                        .source_ordinal
                        .map(|source| (source, fresh.clone()))
                })
            })
            .collect()
    }

    /// `body` as it saves: a paragraph still at its ordinal with its fresh ID
    /// keeps its authored ID.
    fn with_authored_ids(
        mut body: DocumentBody,
        authored_ids: &BTreeMap<usize, (String, String)>,
    ) -> DocumentBody {
        if !authored_ids.is_empty() {
            let mut ordinal = 0usize;
            visit_paragraphs_mut(&mut body.content, &mut |paragraph| {
                ordinal += 1;
                let Some((fresh, authored)) = authored_ids.get(&(ordinal - 1)) else {
                    return;
                };
                if paragraph.para_id.as_ref() == Some(fresh) {
                    let paragraph = Arc::make_mut(paragraph);
                    paragraph.para_id = Some(authored.clone());
                    paragraph.repeated_para_id = Some(true);
                }
            });
        }
        body
    }
}

/// The model fields a save writes.
#[derive(Clone)]
struct SavedFields {
    body: DocumentBody,
    headers: Vec<(String, docx_parse::HeaderFooter)>,
    footers: Vec<(String, docx_parse::HeaderFooter)>,
    footnotes: Vec<Note>,
    endnotes: Vec<Note>,
    footnote_separators: Vec<Note>,
    endnote_separators: Vec<Note>,
    relationships: Vec<(String, Relationship)>,
    numbering: NumberingDefinitions,
}

impl SavedFields {
    fn of(model: &DocumentModel) -> Self {
        Self {
            body: model.body.clone(),
            headers: model.headers.clone(),
            footers: model.footers.clone(),
            footnotes: model.footnotes.clone(),
            endnotes: model.endnotes.clone(),
            footnote_separators: model.footnote_separators.clone(),
            endnote_separators: model.endnote_separators.clone(),
            relationships: model.relationships.clone(),
            numbering: model.numbering.clone(),
        }
    }

    fn saves_as(&self, model: &DocumentModel) -> bool {
        self.body == model.body
            && self.headers == model.headers
            && self.footers == model.footers
            && self.footnotes == model.footnotes
            && self.endnotes == model.endnotes
            && self.footnote_separators == model.footnote_separators
            && self.endnote_separators == model.endnote_separators
            && self.relationships == model.relationships
            && self.numbering == model.numbering
    }

    /// Replaces only the text of the located paragraph, as the logged edit did.
    fn replace_text(&mut self, locator: Locator<'_>, text: &str) -> bool {
        let Some(paragraph) = find_paragraph_mut(&mut self.body.content, locator) else {
            return false;
        };
        let Some(template) = plain_run_template(&paragraph.content) else {
            return false;
        };
        replace_plain_run(paragraph, text.to_owned(), template);
        let replacement = paragraph.clone();
        replace_section_paragraphs(&mut self.body, locator, &replacement);
        true
    }

    /// The body paragraphs by source ordinal.
    fn paragraphs_by_ordinal(&self) -> BTreeMap<u32, &Paragraph> {
        let mut paragraphs = Vec::new();
        collect_paragraphs(&self.body.content, &mut paragraphs);
        paragraphs
            .into_iter()
            .filter_map(|paragraph| paragraph.source_ordinal.map(|ordinal| (ordinal, paragraph)))
            .collect()
    }
}

/// How an edit finds its body paragraph: by ID, or by source ordinal for one without an ID.
#[derive(Clone, Copy)]
enum Locator<'a> {
    Id(&'a str),
    Ordinal(u32),
}

impl Locator<'_> {
    fn matches(self, paragraph: &Paragraph) -> bool {
        match self {
            Self::Id(para_id) => paragraph.para_id.as_deref() == Some(para_id),
            Self::Ordinal(ordinal) => paragraph.source_ordinal == Some(ordinal),
        }
    }
}

/// A text replacement the save replays into the editing session.
#[derive(Clone)]
struct SessionEdit {
    para_id: Option<String>,
    /// The paragraph's `w:p` occurrence in the body part.
    ordinal: u32,
    text: String,
    expected: String,
    context: EditCtx,
}

impl SessionEdit {
    fn replay(
        &self,
        session: &EditingDoc,
        identities: &ParagraphIdentities,
        body_part: &str,
    ) -> Result<()> {
        let (story, key) = identities
            .paragraphs
            .iter()
            .find_map(|identity| match (&identity.paragraph, &identity.source) {
                (ParagraphRef::Session { story, para_id }, Some(source))
                    if source.paragraph_ordinal == self.ordinal
                        && part_path(&source.part_uri) == body_part =>
                {
                    Some((story, para_id))
                }
                _ => None,
            })
            .ok_or_else(|| Error::ParagraphNotFound(self.label()))?;
        let range = story_paragraph_range(session, story, key)?
            .ok_or_else(|| Error::ParagraphNotFound(self.label()))?;
        session.replace_range(&self.context, range, &self.text)?;
        let replayed = session
            .paragraphs(story)?
            .into_iter()
            .find(|paragraph| paragraph.para_id == *key)
            .map(|paragraph| paragraph.text);
        if replayed.as_deref() != Some(self.expected.as_str()) {
            return Err(Error::UnsupportedParagraphEdit(self.label()));
        }
        Ok(())
    }

    fn label(&self) -> String {
        self.para_id
            .clone()
            .unwrap_or_else(|| format!("at source ordinal {}", self.ordinal))
    }
}

/// An editing session's paragraphs: how many, and the body part's by source ordinal.
struct SessionParagraphs {
    count: usize,
    body: BTreeMap<u32, SessionParagraph>,
}

#[derive(PartialEq)]
struct SessionParagraph {
    text: String,
    runs: Vec<StorySegment>,
}

impl SessionParagraph {
    fn new(runs: Vec<StorySegment>) -> Self {
        let text: String = runs
            .iter()
            .filter_map(|run| match &run.content {
                SegmentContent::Text(text) => Some(text.as_str()),
                _ => None,
            })
            .collect();
        Self { text, runs }
    }

    /// Every run carries the one formatting `before` had, none when it had no text.
    fn keeps_formatting_of(&self, before: &SessionParagraph) -> bool {
        match before.runs.first() {
            Some(first) => before
                .runs
                .iter()
                .chain(&self.runs)
                .all(|run| run.attributes == first.attributes),
            None => self.runs.iter().all(|run| run.attributes.is_empty()),
        }
    }
}

/// Whether both hold the same paragraph properties and the same runs, run properties included.
fn same_properties(model: Option<&Paragraph>, session: Option<&Paragraph>) -> bool {
    match (model, session) {
        (Some(model), Some(session)) => {
            model.formatting == session.formatting && model.content == session.content
        }
        (model, session) => model.is_none() && session.is_none(),
    }
}

fn session_paragraphs(session: &EditingDoc, body_part: &str) -> Option<SessionParagraphs> {
    let identities = session.paragraph_identities();
    let mut stories: BTreeMap<String, BTreeMap<String, SessionParagraph>> = BTreeMap::new();
    let mut paragraphs = SessionParagraphs {
        count: 0,
        body: BTreeMap::new(),
    };
    for identity in &identities.paragraphs {
        let ParagraphRef::Session { story, para_id } = &identity.paragraph else {
            continue;
        };
        paragraphs.count += 1;
        let Some(source) = identity
            .source
            .as_ref()
            .filter(|source| part_path(&source.part_uri) == body_part)
        else {
            continue;
        };
        let in_story = match stories.entry(story.clone()) {
            Entry::Occupied(entry) => entry.into_mut(),
            Entry::Vacant(entry) => entry.insert(story_paragraphs(session, story).ok()?),
        };
        let paragraph = in_story.remove(para_id)?;
        let ordinal = source.paragraph_ordinal;
        if paragraphs.body.insert(ordinal, paragraph).is_some() {
            return None;
        }
    }
    Some(paragraphs)
}

/// The text runs of each paragraph in `story`, by pilcrow key.
fn story_paragraphs(
    session: &EditingDoc,
    story: &str,
) -> Result<BTreeMap<String, SessionParagraph>> {
    let mut paragraphs = BTreeMap::new();
    let mut runs = Vec::new();
    for segment in session.story_segments(story)? {
        if matches!(segment.content, SegmentContent::Text(_)) {
            runs.push(segment);
        } else if let SegmentContent::Pilcrow(properties) = segment.content {
            paragraphs.insert(
                properties.para_id,
                SessionParagraph::new(std::mem::take(&mut runs)),
            );
        }
    }
    Ok(paragraphs)
}

/// The content of the paragraph closed by the pilcrow `key` in `story`.
fn story_paragraph_range(
    session: &EditingDoc,
    story: &str,
    key: &str,
) -> Result<Option<StoryRange>> {
    let (mut start, mut offset) = (0, 0);
    for segment in session.story_segments(story)? {
        match segment.content {
            SegmentContent::Text(text) => offset += utf16_len(&text),
            SegmentContent::Pilcrow(properties) if properties.para_id == key => {
                return Ok(Some(StoryRange::new(story, start, offset)));
            }
            SegmentContent::Pilcrow(_) => {
                offset += 1;
                start = offset;
            }
            SegmentContent::OtherEmbed { kind, .. } => {
                if start == offset
                    && matches!(
                        kind.as_str(),
                        "table" | "blockSdt" | "pageBreak" | "columnBreak"
                    )
                {
                    start += 1;
                }
                offset += 1;
            }
        }
    }
    Ok(None)
}

fn part_path(uri: &str) -> &str {
    uri.strip_prefix('/').unwrap_or(uri)
}

fn body_part(identities: &ParagraphIdentities) -> String {
    identities
        .paragraphs
        .iter()
        .find_map(|identity| match (&identity.paragraph, &identity.source) {
            (ParagraphRef::Session { story, .. }, Some(source)) if story == "body" => {
                Some(part_path(&source.part_uri).to_owned())
            }
            _ => None,
        })
        .unwrap_or_else(|| "word/document.xml".to_owned())
}

/// Which opened fields those of a line are, by the ordinals of the lines.
type LineOrigins = Vec<(u32, FieldOrigins)>;

/// `plan` as the package writer's request field, every planned part kept.
fn session_paragraph_ids(plan: ParagraphSavePlan) -> S13ParagraphIds {
    S13ParagraphIds {
        removed_comment_ids: Vec::new(),
        section_edits: None,
        assignments: plan
            .assignments
            .into_iter()
            .map(|(part, ordinal, para_id)| S13ParagraphId {
                part,
                ordinal,
                para_id,
            })
            .collect(),
        patched_parts: plan
            .patched_parts
            .into_iter()
            .map(|(part, para_ids)| S13PatchedPart { part, para_ids })
            .collect(),
        spliced_parts: plan
            .spliced_parts
            .into_iter()
            .map(|part| S13SplicedPart {
                part: part.part,
                sha256: part.sha256,
                paragraphs: part
                    .paragraphs
                    .into_iter()
                    .map(|(ordinal, _)| ordinal)
                    .collect(),
                changed: part.changed,
                inserted: part
                    .inserted
                    .into_iter()
                    .map(|anchor| match anchor {
                        SpliceAnchor::Before(ordinal) => S13SpliceAnchor::Before(ordinal),
                        SpliceAnchor::After(ordinal) => S13SpliceAnchor::After(ordinal),
                    })
                    .collect(),
                removed: part.removed,
                replaced: part.replaced,
                paragraph_patches: part.paragraph_patches,
                legacy_paragraphs: part.legacy_paragraphs,
                table_patches: part.table_patches,
                format_only: part.format_only,
                stayed: part.stayed,
                breaks: part.breaks,
            })
            .collect(),
        whole_parts: plan
            .whole_parts
            .into_iter()
            .map(|part| S13WholePart {
                part: part.part,
                sha256: part.sha256,
                changed: part.changed,
            })
            .collect(),
        touched_parts: plan
            .touched_parts
            .into_iter()
            .map(|(part, touched)| {
                let unedited = plan.unedited_parts.iter().find(|(path, _)| *path == part);
                let lines = plan.edited_parts.iter().find(|(path, _)| *path == part);
                S13TouchedPart {
                    unedited: unedited.map_or_else(Vec::new, |(_, lines)| lines.clone()),
                    lines: lines.map(|(_, lines)| lines.clone()),
                    part,
                    touched,
                    opened: None,
                    names: Vec::new(),
                }
            })
            .collect(),
        page_numbers: None,
        opened_watermarks: Vec::new(),
        opened_fields: Vec::new(),
    }
}

fn replace_section_paragraphs(
    body: &mut DocumentBody,
    locator: Locator<'_>,
    replacement: &Paragraph,
) {
    for section in body.sections.iter_mut().flatten() {
        if let Some(paragraph) = find_paragraph_mut(&mut section.content, locator) {
            *paragraph = replacement.clone();
        }
    }
}

/// Gives each paragraph that repeats an earlier paragraph's ID a fresh one no
/// package part uses, returning the fresh and authored IDs by paragraph ordinal.
fn address_repeated_paragraphs(
    blocks: &mut [BlockContent],
    parts: &[(String, Vec<u8>)],
) -> BTreeMap<usize, (String, String)> {
    let mut authored_ids = BTreeMap::new();
    let mut occupied = None;
    let mut next_ordinal = 0usize;
    visit_paragraphs_mut(blocks, &mut |paragraph| {
        let ordinal = next_ordinal;
        next_ordinal += 1;
        if paragraph.repeated_para_id != Some(true) {
            return;
        }
        let occupied = occupied.get_or_insert_with(|| package_paragraph_ids(parts));
        let Some(id) = allocate_paragraph_id(&format!("body#{ordinal}"), occupied) else {
            return;
        };
        occupied.insert(id);
        let paragraph = Arc::make_mut(paragraph);
        let fresh = format_paragraph_id(id);
        if let Some(authored) = paragraph.para_id.replace(fresh.clone()) {
            authored_ids.insert(ordinal, (fresh, authored));
        }
        paragraph.repeated_para_id = None;
    });
    authored_ids
}

fn visit_paragraphs_mut(blocks: &mut [BlockContent], visit: &mut impl FnMut(&mut Arc<Paragraph>)) {
    for block in blocks {
        match block {
            BlockContent::Paragraph(paragraph) => visit(paragraph),
            BlockContent::Table(table) => {
                for row in &mut Arc::make_mut(table).rows {
                    for cell in &mut row.cells {
                        visit_paragraphs_mut(&mut cell.content, visit);
                    }
                }
            }
            BlockContent::BlockSdt(sdt) => {
                visit_paragraphs_mut(&mut Arc::make_mut(sdt).content, visit)
            }
            BlockContent::RawXml(_) => {}
        }
    }
}

/// Renders structured content as Markdown within `options.max_bytes`.
/// Rendering an already exported structure prints hidden text; `export_markdown` leaves it out.
pub fn render_docx_markdown(
    content: &DocxStructuredContent,
    options: &MarkdownOptions,
) -> Result<MarkdownContent> {
    Ok(docx_edit::structured::render_docx_markdown(
        content, options,
    )?)
}

type RunTemplate = Option<(
    Option<docx_parse::TextFormatting>,
    Option<Vec<docx_parse::inline::RunPropertyChange>>,
    Vec<docx_parse::DirectionScope>,
)>;

fn plain_run_template(content: &[ParagraphContent]) -> Option<RunTemplate> {
    if content.is_empty() {
        return Some(None);
    }
    let [ParagraphContent::Inline(InlineNode::Run(run))] = content else {
        return None;
    };
    if !run
        .content
        .iter()
        .all(|content| matches!(content, RunContent::Text { .. }))
    {
        return None;
    }
    Some(Some((
        run.formatting.clone(),
        run.property_changes.clone(),
        run.direction_scopes.clone(),
    )))
}

fn edit_plain_paragraph(
    paragraph: &mut Paragraph,
    label: &str,
    text: &str,
    client_id: u64,
    context: &EditCtx,
) -> Result<(Receipt, String)> {
    let template = plain_run_template(&paragraph.content)
        .ok_or_else(|| Error::UnsupportedParagraphEdit(label.to_owned()))?;
    let current = get_paragraph_text(paragraph);
    let style = paragraph
        .formatting
        .as_ref()
        .and_then(|formatting| formatting.style_id.as_deref())
        .unwrap_or("Normal");
    let alignment = paragraph
        .formatting
        .as_ref()
        .and_then(|formatting| formatting.alignment.as_deref())
        .unwrap_or("left");
    let editor = EditingDoc::new(client_id);
    match paragraph.para_id.as_deref() {
        Some(para_id) => {
            editor.create_story_with_paragraph_id("body", para_id, &current, style, alignment)?
        }
        None => editor.create_story("body", &current, style, alignment)?,
    };
    let receipt = editor.replace_range(
        context,
        StoryRange::new("body", 0, utf16_len(&current)),
        text,
    )?;
    let edited = editor
        .paragraphs("body")?
        .into_iter()
        .next()
        .map(|paragraph| paragraph.text)
        .unwrap_or_default();
    replace_plain_run(paragraph, edited.clone(), template);
    Ok((receipt, edited))
}

fn replace_plain_run(paragraph: &mut Paragraph, text: String, template: RunTemplate) {
    if text.is_empty() {
        paragraph.content.clear();
        return;
    }
    let (formatting, property_changes, direction_scopes) = template.unwrap_or_default();
    paragraph.content = vec![ParagraphContent::Inline(InlineNode::Run(Run {
        node_type: RunType::Run,
        formatting,
        property_changes,
        content: vec![RunContent::Text {
            preserve_space: (text.trim() != text).then_some(true),
            text,
        }],
        direction_scopes,
    }))];
}

fn model_from_package(
    package: S9PackageWire,
    template_variables: Vec<String>,
    warnings: Vec<String>,
) -> DocumentModel {
    let S9PackageWire {
        document,
        styles,
        theme,
        numbering,
        settings,
        font_table,
        header_entries,
        footer_entries,
        footnotes,
        endnotes,
        footnote_separators,
        endnote_separators,
        relationship_entries,
        media_entries,
        chart_entries,
    } = package;
    DocumentModel {
        body: body_from_wire(document),
        styles,
        theme,
        numbering,
        settings,
        font_table,
        headers: header_entries.unwrap_or_default(),
        footers: footer_entries.unwrap_or_default(),
        footnotes: footnotes.unwrap_or_default(),
        endnotes: endnotes.unwrap_or_default(),
        footnote_separators: footnote_separators.unwrap_or_default(),
        endnote_separators: endnote_separators.unwrap_or_default(),
        relationships: relationship_entries,
        media: media_entries
            .into_iter()
            .map(|(key, file)| {
                (
                    key,
                    Arc::try_unwrap(file).unwrap_or_else(|file| (*file).clone()),
                )
            })
            .collect(),
        charts: chart_entries,
        template_variables,
        warnings,
    }
}

fn body_from_wire(wire: S9DocumentBodyWire) -> DocumentBody {
    let sections = wire.sections.map(|sections| {
        sections
            .into_iter()
            .map(|section| section_from_wire(section, &wire.content))
            .collect()
    });
    DocumentBody {
        content: wire.content,
        sections,
        final_section_properties: wire.final_section_properties,
        custom_root_bindings: wire.custom_root_bindings,
        comments: wire.comments,
    }
}

fn section_from_wire(section: S9SectionWire, content: &[BlockContent]) -> Section {
    Section {
        id: section.id,
        properties: section.properties,
        content: content
            .get(section.content_start..section.content_end)
            .unwrap_or_default()
            .to_vec(),
    }
}

fn collect_paragraphs<'a>(blocks: &'a [BlockContent], output: &mut Vec<&'a Paragraph>) {
    for block in blocks {
        match block {
            BlockContent::Paragraph(paragraph) => output.push(paragraph),
            BlockContent::Table(table) => {
                for row in &table.rows {
                    for cell in &row.cells {
                        collect_paragraphs(&cell.content, output);
                    }
                }
            }
            BlockContent::BlockSdt(sdt) => collect_paragraphs(&sdt.content, output),
            BlockContent::RawXml(_) => {}
        }
    }
}

/// Whether the nearest content control around the paragraph at `locator` locks its contents,
/// `around` for one that lies in none of these.
fn content_locked(blocks: &[BlockContent], locator: Locator<'_>, around: bool) -> Option<bool> {
    blocks.iter().find_map(|block| match block {
        BlockContent::Paragraph(paragraph) => locator.matches(paragraph).then_some(around),
        BlockContent::Table(table) => table
            .rows
            .iter()
            .flat_map(|row| &row.cells)
            .find_map(|cell| content_locked(&cell.content, locator, around)),
        BlockContent::BlockSdt(control) => {
            let item = control.properties.repeating_section_item == Some(true);
            let locked = control_locks_contents(control.properties.lock.as_deref(), item);
            content_locked(&control.content, locator, locked.unwrap_or(around))
        }
        BlockContent::RawXml(_) => None,
    })
}

fn collect_tables<'a>(blocks: &'a [BlockContent], output: &mut Vec<&'a Table>) {
    for block in blocks {
        match block {
            BlockContent::Paragraph(_) => {}
            BlockContent::Table(table) => {
                output.push(table);
                for row in &table.rows {
                    for cell in &row.cells {
                        collect_tables(&cell.content, output);
                    }
                }
            }
            BlockContent::BlockSdt(sdt) => collect_tables(&sdt.content, output),
            BlockContent::RawXml(_) => {}
        }
    }
}

fn find_paragraph_mut<'a>(
    blocks: &'a mut [BlockContent],
    locator: Locator<'_>,
) -> Option<&'a mut Paragraph> {
    for block in blocks {
        match block {
            BlockContent::Paragraph(paragraph) if locator.matches(paragraph) => {
                return Some(Arc::make_mut(paragraph));
            }
            BlockContent::Paragraph(_) => {}
            BlockContent::Table(table) => {
                for row in &mut Arc::make_mut(table).rows {
                    for cell in &mut row.cells {
                        if let Some(paragraph) = find_paragraph_mut(&mut cell.content, locator) {
                            return Some(paragraph);
                        }
                    }
                }
            }
            BlockContent::BlockSdt(sdt) => {
                if let Some(paragraph) =
                    find_paragraph_mut(&mut Arc::make_mut(sdt).content, locator)
                {
                    return Some(paragraph);
                }
            }
            BlockContent::RawXml(_) => {}
        }
    }
    None
}

fn utf16_len(text: &str) -> u32 {
    text.encode_utf16().count() as u32
}

fn save_report(bytes: Vec<u8>, report: S13SaveReport, whole_model_write: bool) -> SaveReport {
    let structure = report
        .kept_unchanged
        .values()
        .fold(0u32, |sum, count| sum.saturating_add(*count));
    SaveReport {
        bytes,
        kept_unchanged: (structure > 0).then_some(KeptUnchanged {
            structure,
            paragraphs: report.kept_paragraphs,
        }),
        structure_dropped: (!report.structure_dropped.is_empty())
            .then_some(report.structure_dropped),
        whole_model_write,
    }
}

#[cfg(test)]
mod save_report_tests {
    use std::collections::BTreeMap;

    use docx_parse::serializer::{DroppedStructure, KeptParagraph, S13SaveReport};

    use super::save_report;

    fn kept(part: &str, ordinal: u32) -> KeptParagraph {
        KeptParagraph {
            part: part.to_owned(),
            ordinal,
            para_id: None,
            text: format!("{part} {ordinal}"),
            scope: "paragraph".to_owned(),
            dropped: vec!["w:smartTag".to_owned()],
        }
    }

    fn dropped(part: &str) -> DroppedStructure {
        DroppedStructure {
            part: part.to_owned(),
            dropped: vec!["w:customXml".to_owned()],
            paragraphs: Vec::new(),
        }
    }

    #[test]
    fn kept_counts_of_every_part_are_summed_and_paragraphs_keep_their_order() {
        let report = save_report(
            vec![1, 2, 3],
            S13SaveReport {
                warnings: vec!["ignored".to_owned()],
                kept_unchanged: BTreeMap::from([
                    ("word/document.xml".to_owned(), 3),
                    ("word/header1.xml".to_owned(), 2),
                ]),
                kept_paragraphs: vec![
                    kept("word/header1.xml", 4),
                    kept("word/document.xml", 0),
                    kept("word/document.xml", 7),
                ],
                structure_dropped: vec![dropped("word/footer1.xml"), dropped("word/document.xml")],
            },
            false,
        );
        assert_eq!(report.bytes, [1, 2, 3]);
        let kept_unchanged = report.kept_unchanged.expect("kept is reported");
        assert_eq!(kept_unchanged.structure, 5);
        let order: Vec<_> = kept_unchanged
            .paragraphs
            .iter()
            .map(|paragraph| (paragraph.part.as_str(), paragraph.ordinal))
            .collect();
        assert_eq!(
            order,
            [
                ("word/header1.xml", 4),
                ("word/document.xml", 0),
                ("word/document.xml", 7),
            ]
        );
        let parts: Vec<_> = report
            .structure_dropped
            .expect("dropped structure is reported")
            .into_iter()
            .map(|structure| structure.part)
            .collect();
        assert_eq!(parts, ["word/footer1.xml", "word/document.xml"]);
    }

    #[test]
    fn nothing_kept_or_dropped_is_none() {
        let report = save_report(
            Vec::new(),
            S13SaveReport {
                kept_unchanged: BTreeMap::from([("word/document.xml".to_owned(), 0)]),
                ..S13SaveReport::default()
            },
            false,
        );
        assert!(report.kept_unchanged.is_none());
        assert!(report.structure_dropped.is_none());
        assert!(!report.whole_model_write);
    }
}

#[cfg(feature = "fonts")]
fn has_floating_zones(
    block: &docx_layout::types::LayoutBlock,
    width: f64,
    config: &docx_layout::measure_blocks::MeasurementConfig,
) -> bool {
    use docx_layout::types::LayoutBlock;
    if docx_layout::measure_blocks::has_floating_zones(
        std::slice::from_ref(block),
        width,
        config,
        None,
    )
    .unwrap_or(true)
    {
        return true;
    }
    match block {
        LayoutBlock::Table(table) => table
            .rows
            .iter()
            .flat_map(|row| &row.cells)
            .flat_map(|cell| &cell.blocks)
            .any(|block| has_floating_zones(block, width, config)),
        LayoutBlock::TextBox(text_box) => text_box.content.iter().any(|paragraph| {
            has_floating_zones(&LayoutBlock::Paragraph(paragraph.clone()), width, config)
        }),
        _ => false,
    }
}

#[cfg(test)]
mod session_save_tests {
    use super::{
        Document, EditCtx, InlineNode, Locator, Paragraph, ParagraphContent, SessionEdit,
        find_paragraph_mut, get_paragraph_text, replace_plain_run, replace_section_paragraphs,
    };

    use std::cell::{Cell, RefCell};

    use docx_parse::{TabStop, TextFormatting};

    thread_local! {
        static SEED_ERROR: RefCell<Option<String>> = const { RefCell::new(None) };
        static SESSION_SEEDS: Cell<usize> = const { Cell::new(0) };
        static PACKAGE_WRITES: Cell<usize> = const { Cell::new(0) };
    }

    pub(super) fn injected_seed_error() -> Result<(), String> {
        SEED_ERROR.with(|error| error.borrow().clone().map_or(Ok(()), Err))
    }

    pub(super) fn count_session_seed() {
        SESSION_SEEDS.with(|seeds| seeds.set(seeds.get() + 1));
    }

    pub(super) fn count_package_write() {
        PACKAGE_WRITES.with(|writes| writes.set(writes.get() + 1));
    }

    /// `(session seeds, package writes)` during `run`.
    fn counted(run: impl FnOnce()) -> (usize, usize) {
        SESSION_SEEDS.with(|seeds| seeds.set(0));
        PACKAGE_WRITES.with(|writes| writes.set(0));
        run();
        (
            SESSION_SEEDS.with(|seeds| seeds.get()),
            PACKAGE_WRITES.with(|writes| writes.get()),
        )
    }

    const NAMESPACES: &str = r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14""#;

    fn paragraph(id: &str, content: &str) -> String {
        format!(
            r#"<w:p w14:paraId="{id}" w14:textId="77777777" w:rsidR="00A1B2C3" w:rsidRDefault="00A1B2C3"><w:pPr><w:spacing w:after="120"/></w:pPr>{content}</w:p>"#
        )
    }

    fn run(text: &str) -> String {
        format!(r#"<w:r w:rsidRPr="00D4E5F6"><w:t xml:space="preserve">{text}</w:t></w:r>"#)
    }

    fn source() -> String {
        document_xml(
            &[
                first_paragraph(),
                paragraph("0000000B", &run("Charlie")),
                paragraph("0000000C", &run("Delta")),
            ]
            .concat(),
        )
    }

    fn document_xml(body: &str) -> String {
        format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<w:document {NAMESPACES}><w:body>{body}<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr></w:body></w:document>"
        )
    }

    fn open() -> Document {
        open_with(&source())
    }

    fn open_with(document_xml: &str) -> Document {
        Document::open(&package(document_xml)).unwrap()
    }

    fn package(document_xml: &str) -> Vec<u8> {
        let parts = vec![
            (
                "[Content_Types].xml".to_owned(),
                br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
            ),
            (
                "_rels/.rels".to_owned(),
                br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
            ),
            ("word/document.xml".to_owned(), document_xml.as_bytes().to_vec()),
        ];
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    fn reopened(document: &Document) -> Document {
        Document::open(&document.save().unwrap()).unwrap()
    }

    fn change_model(document: &mut Document, para_id: &str, change: impl FnOnce(&mut Paragraph)) {
        let body = &mut document.model_mut().body;
        let locator = Locator::Id(para_id);
        let paragraph = find_paragraph_mut(&mut body.content, locator).unwrap();
        change(&mut *paragraph);
        let replacement = paragraph.clone();
        replace_section_paragraphs(body, locator, &replacement);
    }

    fn center(paragraph: &mut Paragraph) {
        let formatting = paragraph.formatting.get_or_insert_with(Default::default);
        formatting.alignment = Some("center".to_owned());
    }

    fn tab_stop(paragraph: &mut Paragraph) {
        let formatting = paragraph.formatting.get_or_insert_with(Default::default);
        formatting.tabs = Some(vec![TabStop {
            position: 4320.0,
            alignment: "center".to_owned(),
            leader: None,
        }]);
    }

    fn alignment(paragraph: &Paragraph) -> Option<&str> {
        paragraph.formatting.as_ref()?.alignment.as_deref()
    }

    fn bold_run(paragraph: &mut Paragraph) {
        let Some(ParagraphContent::Inline(InlineNode::Run(run))) = paragraph.content.first_mut()
        else {
            panic!("paragraph without a first run");
        };
        run.formatting = Some(TextFormatting {
            bold: Some(true),
            ..Default::default()
        });
    }

    fn run_bold(paragraph: &Paragraph) -> Option<bool> {
        match paragraph.content.first() {
            Some(ParagraphContent::Inline(InlineNode::Run(run))) => run.formatting.as_ref()?.bold,
            _ => None,
        }
    }

    fn main_part(document: &Document) -> String {
        let parts = ooxml_opc::unzip_parts(&document.save().unwrap()).unwrap();
        let (_, bytes) = parts
            .into_iter()
            .find(|(name, _)| name == "word/document.xml")
            .unwrap();
        String::from_utf8(bytes).unwrap()
    }

    fn full_write(mut document: Document) -> String {
        document.session_baseline = None;
        main_part(&document)
    }

    fn assert_plan_keeps(document: &Document, unchanged: &[&str], edited: &str) {
        assert!(document.session_save_plan().unwrap().is_some());
        let saved = main_part(document);
        assert!(saved.contains(edited), "{saved}");
        let source = source();
        for paragraph in unchanged {
            assert!(
                source.contains(*paragraph) && saved.contains(*paragraph),
                "{saved}"
            );
        }
    }

    fn logged(document: &Document, index: usize, text: &str) -> SessionEdit {
        let paragraph = document.paragraphs()[index];
        SessionEdit {
            para_id: paragraph.para_id.clone(),
            ordinal: paragraph.source_ordinal.unwrap(),
            text: text.to_owned(),
            expected: text.to_owned(),
            context: EditCtx::local("betteroffice-docx", "1970-01-01T00:00:00.000Z"),
        }
    }

    fn first_paragraph() -> String {
        paragraph(
            "0000000A",
            &format!(
                r#"{}<w:proofErr w:type="spellStart"/>{}<w:proofErr w:type="spellEnd"/>"#,
                run("Alpha "),
                run("bravvo")
            ),
        )
    }

    #[test]
    fn replace_paragraph_text_saves_through_the_plan() {
        let mut document = open();
        document
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        let unchanged = [first_paragraph(), paragraph("0000000C", &run("Delta"))];
        let unchanged: Vec<&str> = unchanged.iter().map(String::as_str).collect();
        assert_plan_keeps(&document, &unchanged, "Charlie edited");
    }

    fn open_with_comment(xml: &str, id: &str) -> Document {
        let mut parts = ooxml_opc::unzip_parts(&package(xml)).unwrap();
        let comments = format!(
            r#"<w:comments {NAMESPACES}><w:comment w:id="{id}" w:author="Ada">{}</w:comment></w:comments>"#,
            paragraph("0000000C", &run("Note"))
        );
        parts.push(("word/comments.xml".to_owned(), comments.into_bytes()));
        Document::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
    }

    #[test]
    fn replace_paragraph_text_keeps_padded_comment_ids_in_untouched_paragraphs() {
        let untouched = paragraph(
            "0000000A",
            r#"<w:commentRangeStart w:id="07"/><w:r><w:t>Keep</w:t></w:r><w:commentRangeEnd w:id="07"/><w:r><w:commentReference w:id="07"/></w:r>"#,
        );
        let table = format!(
            r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>{untouched}</w:tc></w:tr></w:tbl>"#
        );
        let edited = paragraph("0000000B", &run("Before"));
        for kept in [&untouched, &table] {
            let xml = document_xml(&format!("{kept}{edited}"));
            for present in [true, false] {
                let mut document = if present {
                    open_with_comment(&xml, "7")
                } else {
                    open_with(&xml)
                };
                assert_eq!(document.model().body.comments.is_some(), present);
                document
                    .replace_paragraph_text("0000000B", "After")
                    .unwrap();
                let saved = main_part(&document);
                assert!(saved.contains("After"), "{saved}");
                assert!(saved.contains(kept), "{saved}");
            }
        }
    }

    #[test]
    fn replace_paragraph_text_restores_an_unloaded_reference_after_an_untouched_range() {
        for (id, expected) in [
            ("7", "7"),
            ("1e3", "1"),
            ("9007199254740993", "9007199254740992"),
        ] {
            let range = paragraph(
                "0000000A",
                &format!(
                    r#"<w:commentRangeStart w:id="{id}"/><w:r><w:t>Keep</w:t></w:r><w:commentRangeEnd w:id="{id}"/>"#
                ),
            );
            let edited = paragraph(
                "0000000B",
                &format!(
                    r#"<w:r><w:t>old</w:t><mc:AlternateContent><mc:Choice Requires="w14"><w:commentReference w:id="{id}"/></mc:Choice><mc:Fallback/></mc:AlternateContent></w:r>"#
                ),
            );
            let mut document = open_with_comment(&document_xml(&format!("{range}{edited}")), id);
            document
                .replace_paragraph_text("0000000B", "After")
                .unwrap();

            let saved = main_part(&document);
            let (first, second) = saved.split_once("</w:p>").unwrap();
            assert!(second.contains("After"), "{saved}");
            assert_eq!(saved.matches("<w:commentReference").count(), 1, "{saved}");
            let reference = format!(r#"<w:commentReference w:id="{expected}""#);
            assert!(first.contains(&reference), "{id}: {saved}");
        }
    }

    #[test]
    fn replace_paragraph_text_with_saves_through_the_plan() {
        let mut document = open();
        let context = EditCtx::local("Reviewer", "2026-01-02T03:04:05.000Z");
        document
            .replace_paragraph_text_with("0000000C", "Delta edited", 7, &context)
            .unwrap();
        document
            .replace_paragraph_text_with("0000000C", "Delta edited twice", 7, &context)
            .unwrap();
        let unchanged = [first_paragraph(), paragraph("0000000B", &run("Charlie"))];
        let unchanged: Vec<&str> = unchanged.iter().map(String::as_str).collect();
        assert_plan_keeps(&document, &unchanged, "Delta edited twice");
    }

    #[test]
    fn model_layout_without_styles_uses_the_paragraph_mark_size_for_unsized_text() {
        let document = open_with(&document_xml(
            r#"<w:p><w:pPr><w:rPr><w:sz w:val="36"/></w:rPr></w:pPr><w:r><w:t>Body</w:t></w:r></w:p>"#,
        ));
        let package = crate::requirements::layout_package(document.model()).unwrap();
        let request = docx_edit::layout_request::region_layout_request(&package, 0.0);
        let env = serde_json::from_value(request["renderEnv"].clone()).unwrap();
        let engine = docx_edit::EngineSession::new(1);
        docx_edit::seed_from_parsed_docx(
            engine.doc(),
            document.envelope(),
            document.original_parts.to_vec(),
            document.source_bytes(),
            document.source_depth,
        )
        .unwrap();
        let blocks = engine.lower_story_json("body", &env).unwrap();
        let blocks: serde_json::Value = serde_json::from_str(&blocks).unwrap();
        assert_eq!(blocks[0]["runs"][0]["fontSize"], 18.0);
    }

    #[test]
    fn an_unedited_save_builds_no_session() {
        let document = open();
        let counts = counted(|| {
            document.save().unwrap();
        });
        assert_eq!(counts, (0, 0));
    }

    #[test]
    fn an_unedited_save_writes_every_source_entry_as_it_is() {
        let source = package(&source());
        let saved = Document::open(&source).unwrap().save().unwrap();
        assert_eq!(
            ooxml_opc::unzip_parts(&saved).unwrap(),
            ooxml_opc::unzip_parts(&source).unwrap()
        );
        assert_eq!(saved, source);
    }

    #[test]
    fn model_mut_borrow_without_change_returns_source_bytes() {
        let source = package(&source());
        let mut document = Document::open(&source).unwrap();
        document.model_mut();
        let counts = counted(|| {
            assert_eq!(document.save().unwrap(), source);
        });
        assert_eq!(counts, (0, 1));
    }

    #[test]
    fn a_logged_edit_saves_through_one_session() {
        let mut document = open();
        document
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        let counts = counted(|| {
            document.save().unwrap();
        });
        assert_eq!(counts, (1, 1));
        let unchanged = [first_paragraph(), paragraph("0000000C", &run("Delta"))];
        let unchanged: Vec<&str> = unchanged.iter().map(String::as_str).collect();
        assert_plan_keeps(&document, &unchanged, "Charlie edited");
    }

    #[test]
    fn diverging_session_takes_the_full_write() {
        let mut document = open();
        document
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        let planted = logged(&document, 2, "Planted");
        document.session_edits.push(planted);
        assert!(document.session_save_plan().unwrap().is_none());
        let saved = main_part(&document);
        assert!(!saved.contains("Planted"), "{saved}");
        let mut expected = open();
        expected
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        assert_eq!(saved, full_write(expected));
    }

    #[test]
    fn failed_seed_takes_the_full_write() {
        let mut document = open();
        document
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        SEED_ERROR.with(|error| {
            *error.borrow_mut() = Some("XML element limit exceeded".to_owned());
        });
        let plan = document.session_save_plan();
        let saved = main_part(&document);
        SEED_ERROR.with(|error| *error.borrow_mut() = None);
        assert!(plan.unwrap().is_none());
        let mut expected = open();
        expected
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        assert_eq!(saved, full_write(expected));
    }

    #[test]
    fn failed_replay_takes_the_full_write() {
        let mut document = open();
        document
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        let mut missing = logged(&document, 2, "Missing");
        missing.ordinal = 99;
        document.session_edits.push(missing);
        assert!(document.session_save_plan().unwrap().is_none());
        let mut expected = open();
        expected
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        assert_eq!(main_part(&document), full_write(expected));
    }

    #[test]
    fn model_mut_edit_after_logged_edits_is_saved() {
        let mut document = open();
        document
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        let body = &mut document.model_mut().body;
        let locator = Locator::Id("0000000C");
        let paragraph = find_paragraph_mut(&mut body.content, locator).unwrap();
        replace_plain_run(paragraph, "Delta by model".to_owned(), None);
        let replacement = paragraph.clone();
        replace_section_paragraphs(body, locator, &replacement);
        assert!(document.session_save_plan().unwrap().is_none());
        let saved = main_part(&document);
        assert!(saved.contains("Charlie edited"), "{saved}");
        assert!(saved.contains("Delta by model"), "{saved}");
    }

    #[test]
    fn model_mut_borrow_takes_the_full_write() {
        let mut document = open();
        document
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        document.model_mut();
        assert!(document.session_save_plan().unwrap().is_none());
        let counts = counted(|| {
            document.save().unwrap();
        });
        assert_eq!(counts, (0, 1));
        let mut expected = open();
        expected
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        assert_eq!(main_part(&document), full_write(expected));
    }

    #[test]
    fn model_alignment_then_logged_edit_on_one_paragraph_both_survive() {
        let mut document = open();
        change_model(&mut document, "0000000B", center);
        document
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        assert!(document.session_save_plan().unwrap().is_none());
        let saved = reopened(&document);
        let edited = saved.paragraph("0000000B").unwrap();
        assert_eq!(get_paragraph_text(edited), "Charlie edited");
        assert_eq!(alignment(edited), Some("center"));
    }

    #[test]
    fn model_alignment_and_logged_edit_on_other_paragraphs_both_survive() {
        let mut document = open();
        change_model(&mut document, "0000000C", center);
        document
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        assert!(document.session_save_plan().unwrap().is_none());
        let saved = reopened(&document);
        let changed = saved.paragraph("0000000C").unwrap();
        assert_eq!(get_paragraph_text(changed), "Delta");
        assert_eq!(alignment(changed), Some("center"));
        let edited = saved.paragraph("0000000B").unwrap();
        assert_eq!(get_paragraph_text(edited), "Charlie edited");
    }

    #[test]
    fn logged_edit_then_model_alignment_on_one_paragraph_both_survive() {
        let mut document = open();
        document
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        change_model(&mut document, "0000000B", center);
        assert!(document.session_save_plan().unwrap().is_none());
        let saved = reopened(&document);
        let edited = saved.paragraph("0000000B").unwrap();
        assert_eq!(get_paragraph_text(edited), "Charlie edited");
        assert_eq!(alignment(edited), Some("center"));
    }

    fn bold_then_edit(document: &mut Document) {
        change_model(document, "0000000B", bold_run);
        document
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
    }

    #[test]
    fn model_run_property_then_logged_edit_saves_as_the_full_write() {
        let mut document = open();
        bold_then_edit(&mut document);
        assert!(document.session_save_plan().unwrap().is_none());
        let mut expected = open();
        bold_then_edit(&mut expected);
        assert_eq!(main_part(&document), full_write(expected));
        let saved = reopened(&document);
        let edited = saved.paragraph("0000000B").unwrap();
        assert_eq!(get_paragraph_text(edited), "Charlie edited");
        assert_eq!(run_bold(edited), Some(true));
    }

    #[test]
    fn model_tab_stop_then_logged_edit_on_one_paragraph_both_survive() {
        let mut document = open();
        change_model(&mut document, "0000000B", tab_stop);
        document
            .replace_paragraph_text("0000000B", "Charlie edited")
            .unwrap();
        assert!(document.session_save_plan().unwrap().is_none());
        let saved = reopened(&document);
        let edited = saved.paragraph("0000000B").unwrap();
        assert_eq!(get_paragraph_text(edited), "Charlie edited");
        let tabs = edited
            .formatting
            .as_ref()
            .and_then(|formatting| formatting.tabs.as_deref())
            .unwrap_or_default();
        assert!(tabs.iter().any(|tab| tab.alignment == "center"), "{tabs:?}");
    }

    #[test]
    fn empty_insertion_is_reused_until_its_written_paragraph_changes() {
        use std::sync::Arc;

        let body = concat!(
            r#"<w:p w14:paraId="0000000A"><w:pPr><w:rPr><w:lang w:val="fr-FR"/></w:rPr></w:pPr></w:p>"#,
            r#"<w:p w14:paraId="0000000B"><w:r><w:t>Other</w:t></w:r></w:p>"#,
        );
        let source = package(&document_xml(body));
        let mut document = Document::open_collaborative(&source, 2).unwrap();
        document.replace_paragraph_text("0000000A", "A").unwrap();
        let first = Arc::clone(&document.empty_insertions[&0].paragraph);
        document.replace_paragraph_text("0000000B", "B").unwrap();
        assert!(Arc::ptr_eq(
            &first,
            &document.empty_insertions[&0].paragraph
        ));
        document.replace_paragraph_text("0000000A", "C").unwrap();
        let refreshed = &document.empty_insertions[&0].paragraph;
        assert_eq!(get_paragraph_text(refreshed), "C");
        document.model_mut();
        assert!(document.empty_insertions.is_empty());
        assert!(document.session_write_body.is_none());
    }

    #[test]
    fn known_limit_edited_empty_paragraph_with_mark_formatting_takes_the_full_write() {
        let empty = r#"<w:p w14:paraId="0000000E" w14:textId="77777777"><w:pPr><w:rPr><w:b/></w:rPr></w:pPr></w:p>"#;
        let source = document_xml(
            &[
                first_paragraph(),
                empty.to_owned(),
                paragraph("0000000C", &run("Delta")),
            ]
            .concat(),
        );
        let mut document = open_with(&source);
        document.replace_paragraph_text("0000000E", "X").unwrap();
        assert!(document.session_save_plan().unwrap().is_none());
        let saved = main_part(&document);
        assert!(!saved.contains("w:proofErr"), "{saved}");
        let mut expected = open_with(&source);
        expected.replace_paragraph_text("0000000E", "X").unwrap();
        assert_eq!(saved, full_write(expected));
        let saved = reopened(&document);
        assert_eq!(
            get_paragraph_text(saved.paragraph("0000000E").unwrap()),
            "X"
        );
    }

    const W14_ID: &str = "1A2B3C4D";
    const MARK_ID: &str = "0E000001";
    const WORD_NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14 w15""#;
    const XML_DECLARATION: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

    const AUTHORED_IDS: [(&str, &[&str]); 2] = [
        (
            "word/document.xml",
            &[W14_ID, W14_ID, W14_ID, "0B000002", W14_ID, "0B000003"],
        ),
        ("word/header1.xml", &["0C000001"]),
    ];

    fn word_paragraph(id: &str, text: &str) -> String {
        format!(
            r#"<w:p w14:paraId="{id}" w14:textId="77777777"><w:r><w:t>{text}</w:t></w:r></w:p>"#
        )
    }

    fn word_docx(edit: impl FnOnce(&mut Vec<(String, String)>)) -> Vec<u8> {
        const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let cell = |content: String| {
            format!(
                r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{content}</w:tc></w:tr></w:tbl>"#
            )
        };
        let body = [
            word_paragraph(W14_ID, "first"),
            word_paragraph(W14_ID, "second"),
            cell(cell(word_paragraph(W14_ID, "nested")) + &word_paragraph("0B000002", "")),
            format!(
                r#"<w:sdt><w:sdtPr><w:alias w:val="Clause"/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>"#,
                word_paragraph(W14_ID, "control")
            ),
            word_paragraph("0B00000&#x33;", "third"),
        ]
        .concat();
        let mut parts = vec![
            (
                "[Content_Types].xml".to_owned(),
                format!(
                    r#"{XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>"#
                ),
            ),
            (
                "_rels/.rels".to_owned(),
                format!(
                    r#"{XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
                ),
            ),
            (
                "word/_rels/document.xml.rels".to_owned(),
                format!(
                    r#"{XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="{REL}/header" Target="header1.xml"/></Relationships>"#
                ),
            ),
            (
                "word/document.xml".to_owned(),
                format!(
                    r#"{XML_DECLARATION}<w:document {WORD_NAMESPACES}><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#
                ),
            ),
            (
                "word/header1.xml".to_owned(),
                format!(
                    "{XML_DECLARATION}<w:hdr {WORD_NAMESPACES}>{}</w:hdr>",
                    word_paragraph("0C000001", "header")
                ),
            ),
            (
                "customXml/item1.xml".to_owned(),
                format!("{XML_DECLARATION}<data xmlns=\"urn:custom\">kept</data>"),
            ),
        ];
        edit(&mut parts);
        let parts: Vec<(String, Vec<u8>)> = parts
            .into_iter()
            .map(|(name, xml)| (name, xml.into_bytes()))
            .collect();
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    fn marked_docx(edit: impl FnOnce(&mut Vec<(String, String)>)) -> Vec<u8> {
        word_docx(|parts| {
            edit(parts);
            let mark = format!(
                r#"<w:p w14:paraId="{MARK_ID}" w14:textId="77777777"><w:pPr><w:rPr><w:b/></w:rPr></w:pPr></w:p><w:sectPr>"#
            );
            replace_in(parts, "word/document.xml", "<w:sectPr>", &mark);
        })
    }

    fn marked_authored_ids() -> Vec<(&'static str, Vec<&'static str>)> {
        AUTHORED_IDS
            .iter()
            .map(|(part, ids)| {
                let mut ids = ids.to_vec();
                if *part == "word/document.xml" {
                    ids.push(MARK_ID);
                }
                (*part, ids)
            })
            .collect()
    }

    fn written_ids(xml: &str) -> Vec<String> {
        xml.match_indices("<w:p")
            .filter(|(at, _)| matches!(xml.as_bytes()[at + 4], b' ' | b'>' | b'/'))
            .map(|(at, _)| {
                let tag = &xml[at..at + xml[at..].find('>').unwrap()];
                tag.split(r#"w14:paraId=""#)
                    .nth(1)
                    .and_then(|rest| rest.split('"').next())
                    .unwrap_or_default()
                    .to_owned()
            })
            .collect()
    }

    fn package_part(package: &[u8], path: &str) -> String {
        let parts = ooxml_opc::unzip_parts(package).unwrap();
        let (_, bytes) = parts.into_iter().find(|(name, _)| name == path).unwrap();
        String::from_utf8_lossy(&bytes).into_owned()
    }

    fn identified_texts(document: &Document) -> Vec<(String, String)> {
        document
            .paragraphs()
            .into_iter()
            .map(|paragraph| {
                (
                    paragraph.para_id.clone().unwrap_or_default(),
                    get_paragraph_text(paragraph),
                )
            })
            .collect()
    }

    fn paragraph_ids(document: &Document) -> Vec<String> {
        identified_texts(document)
            .into_iter()
            .map(|(id, _)| id)
            .collect()
    }

    fn escaped(id: &str) -> String {
        let (head, last) = id.split_at(7);
        format!("{head}&#x{:X};", last.as_bytes()[0])
    }

    type PartsEdit<'a> = Box<dyn Fn(&mut Vec<(String, String)>) + 'a>;

    fn replace_in(parts: &mut [(String, String)], name: &str, from: &str, to: &str) {
        let (_, xml) = parts.iter_mut().find(|(part, _)| part == name).unwrap();
        assert!(xml.contains(from), "{name} lacks {from}");
        *xml = xml.replacen(from, to, 1);
    }

    fn escaped_id_variants(reference: &str) -> [(&'static str, PartsEdit<'_>); 3] {
        [
            (
                "a later body paragraph",
                Box::new(move |parts| {
                    replace_in(parts, "word/document.xml", "0B00000&#x33;", reference)
                }),
            ),
            (
                "a header paragraph",
                Box::new(move |parts| replace_in(parts, "word/header1.xml", "0C000001", reference)),
            ),
            (
                "a comment companion reference",
                Box::new(move |parts| {
                    parts.push((
                        "word/comments.xml".to_owned(),
                        format!(
                            r#"{XML_DECLARATION}<w:comments {WORD_NAMESPACES}><w:comment w:id="0" w:author="Ada">{}</w:comment></w:comments>"#,
                            word_paragraph("0D000001", "note")
                        ),
                    ));
                    parts.push((
                        "word/commentsExtended.xml".to_owned(),
                        format!(
                            r#"{XML_DECLARATION}<w15:commentsEx {WORD_NAMESPACES}><w15:commentEx w15:paraId="0D000001" w15:paraIdParent="{reference}" w15:done="0"/></w15:commentsEx>"#
                        ),
                    ));
                }),
            ),
        ]
    }

    #[test]
    fn a_full_write_keeps_every_other_part_and_every_authored_paragraph_id() {
        let input = marked_docx(|_| {});
        let mut document = Document::open(&input).unwrap();
        let ids = paragraph_ids(&document);
        for id in &ids {
            assert_eq!(document.paragraph(id).unwrap().para_id.as_ref(), Some(id));
        }

        document.replace_paragraph_text(MARK_ID, "X").unwrap();
        assert!(document.session_save_plan().unwrap().is_none());
        let saved = document.save().unwrap();
        let (before, after) = (
            ooxml_opc::unzip_parts(&input).unwrap(),
            ooxml_opc::unzip_parts(&saved).unwrap(),
        );
        assert_eq!(
            before.iter().map(|(name, _)| name).collect::<Vec<_>>(),
            after.iter().map(|(name, _)| name).collect::<Vec<_>>()
        );
        let authored_ids = marked_authored_ids();
        for ((name, source), (_, written)) in before.iter().zip(&after) {
            match authored_ids.iter().find(|(part, _)| part == name) {
                Some((_, authored)) => assert_eq!(
                    written_ids(&String::from_utf8_lossy(written)),
                    *authored,
                    "{name}"
                ),
                None => assert_eq!(written, source, "{name}"),
            }
        }
        assert!(!ids[1..].contains(&W14_ID.to_owned()));
    }

    #[test]
    fn a_full_write_gives_fresh_ids_that_avoid_escaped_ids_in_every_part() {
        let marked = Document::open(&marked_docx(|_| {})).unwrap();
        let taken = paragraph_ids(&marked)[1].clone();
        let reference = escaped(&taken);
        let variants = escaped_id_variants(&reference);
        let authored_ids = marked_authored_ids();
        for (holder, edit) in &variants {
            let mut document = Document::open(&marked_docx(edit)).unwrap();
            document.replace_paragraph_text(MARK_ID, "X").unwrap();
            assert!(document.session_save_plan().unwrap().is_none());
            let ids = paragraph_ids(&document);
            assert!(!ids[1..5].contains(&taken), "{holder}: {ids:?}");
            assert_eq!(
                ids.iter().collect::<std::collections::BTreeSet<_>>().len(),
                authored_ids[0].1.len(),
                "{holder}"
            );
            if *holder == "a later body paragraph" {
                assert_eq!(ids[5], taken);
                let mut authored = authored_ids[0].1.to_vec();
                authored[5] = &taken;
                assert_eq!(
                    written_ids(&package_part(
                        &document.save().unwrap(),
                        "word/document.xml"
                    )),
                    authored
                );
            }
            document.replace_paragraph_text(&ids[1], "edited").unwrap();
            let reopened = Document::open(&document.save().unwrap()).unwrap();
            assert_eq!(paragraph_ids(&reopened), ids, "{holder}");
            assert_eq!(
                get_paragraph_text(reopened.paragraph(&ids[1]).unwrap()),
                "edited"
            );
        }
    }

    fn drop_the_baseline(document: &mut Document) {
        document.replace_paragraph_text(W14_ID, "first").unwrap();
        document.session_baseline = None;
        assert!(document.session_save_plan().unwrap().is_none());
    }

    #[test]
    fn a_full_write_keeps_repeated_ids_addressable_across_save_and_reopen_cycles() {
        let input = word_docx(|_| {});
        let ids = paragraph_ids(&Document::open(&input).unwrap());
        assert_eq!(
            ids.iter().collect::<std::collections::BTreeSet<_>>().len(),
            6
        );

        let mut opened = Document::open(&input).unwrap();
        drop_the_baseline(&mut opened);
        let first = opened.save().unwrap();
        assert_eq!(
            written_ids(&package_part(&first, "word/document.xml")),
            AUTHORED_IDS[0].1
        );
        let mut reopened = Document::open(&first).unwrap();
        assert_eq!(paragraph_ids(&reopened), ids);
        drop_the_baseline(&mut reopened);
        assert_eq!(reopened.save().unwrap(), first);

        let mut cycled = input;
        for (index, text) in [(2, "nested edit"), (4, "control edit"), (1, "second edit")] {
            let mut document = Document::open(&cycled).unwrap();
            assert_eq!(paragraph_ids(&document), ids);
            document.replace_paragraph_text(&ids[index], text).unwrap();
            drop_the_baseline(&mut document);
            cycled = document.save().unwrap();
        }
        let mut reopened = Document::open(&cycled).unwrap();
        drop_the_baseline(&mut reopened);
        assert_eq!(
            identified_texts(&reopened),
            [
                (W14_ID, "first"),
                (ids[1].as_str(), "second edit"),
                (ids[2].as_str(), "nested edit"),
                ("0B000002", ""),
                (ids[4].as_str(), "control edit"),
                ("0B000003", "third"),
            ]
            .map(|(id, text)| (id.to_owned(), text.to_owned()))
        );
        assert_eq!(reopened.save().unwrap(), cycled);
        assert_eq!(
            written_ids(&package_part(&cycled, "word/document.xml")),
            ids
        );
    }
}

#[cfg(all(test, feature = "fonts"))]
mod font_requirement_tests {
    use super::Document;
    use docx_layout::types::LayoutBlock;
    use serde_json::json;

    fn document(language: &str) -> Document {
        let styles = format!(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-US" w:eastAsia="{language}"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>"#
        );
        let parts = [
            ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>"#.to_owned()),
            ("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned()),
            ("word/_rels/document.xml.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#.to_owned()),
            ("word/styles.xml", styles),
            ("word/document.xml", r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>x</w:t></w:r></w:p></w:body></w:document>"#.to_owned()),
        ];
        let parts: Vec<_> = parts
            .into_iter()
            .map(|(name, value)| (name.to_owned(), value.into_bytes()))
            .collect();
        Document::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
    }

    #[test]
    fn layout_puts_the_documents_own_cjk_script_first() {
        let paragraph = |id: &str, language: &str| -> LayoutBlock {
            serde_json::from_value(json!({"kind": "paragraph", "id": id, "runs": [{
                "kind": "text", "text": "骨", "fontFamily": "Calibri",
                "language": {"eastAsia": language}
            }]}))
            .unwrap()
        };
        let blocks = [paragraph("zh", "zh-CN"), paragraph("ja", "ja-JP")];
        for (language, expected) in [
            ("ja-JP", ["cjk-jp", "cjk-sc"]),
            ("zh-CN", ["cjk-sc", "cjk-jp"]),
        ] {
            let requirements = document(language).font_requirements(&blocks);
            let calibri = requirements
                .iter()
                .find(|requirement| requirement.key == "calibri|0|0")
                .unwrap();
            assert_eq!(calibri.scripts, expected, "{language}");
        }
    }
}
