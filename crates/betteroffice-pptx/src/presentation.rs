use std::collections::BTreeMap;
#[cfg(feature = "fonts")]
use std::collections::HashSet;
use std::sync::{Mutex, MutexGuard, PoisonError};

#[cfg(feature = "fonts")]
use betteroffice_fonts::{FontManager, LastResortOffice};
use betteroffice_fonts::{FontPolicy, FontSubstitution, SubstitutionReason};

use pptx_edit::structured::{
    PptxExportOptions, PptxExportResult, PptxMarkdownContent, PptxMarkdownOptions,
    PptxStructuredContent,
};
use pptx_edit::{
    CaretAnchor, CommandReadResponse, CommentFlavor, CommentReceipt, CommentSnapshot, DeckSession,
    DeckSnapshot, DocumentVersion, EditCtx, EditError, EditOutcome, EditRefusal, EditRequest,
    FindOutcome, FindRequest, HistoryReceipt, LineDraft, PictureDraft, PresetShapeDraft,
    ReadOutcome, ReadRequest, ShapeAdjustReceipt, ShapeDraft, ShapeFill, ShapeFillReceipt,
    ShapeReceipt, ShapeRect, ShapeRotationReceipt, ShapeStroke, ShapeStrokeReceipt,
    ShapeZOrderReceipt, SlideBackgroundReceipt, SlideHiddenReceipt, SlideReceipt, SlideScope,
    SlideSize, SlideSizeReceipt, SlideTransition, SlideTransitionReceipt, StorySnapshot,
    TableColumnWidth, TableDraft, TableEdit, TableInsertPosition, TableReceipt, TextParagraphDraft,
    TextReceipt, TextSearchMatch, TextStyle, TextStylePatch, TransformReceipt, UndoCaptureMode,
    UngroupReceipt, UpdateEvent, UpdateSubscription, ValidationOutcome,
};
use pptx_parse::{
    MediaPart, ParseLimits, PptxPackage, Presentation as PresentationModel, Slide, SlideLayout,
    SlideMaster, ThemePart,
};
use pptx_render::{RenderError, RenderedSlide, SlideRenderer};

#[cfg(feature = "fonts")]
use crate::OpenOptions;
use crate::{Error, Result};

const STANDALONE_CLIENT_ID: u64 = 1;
#[cfg(feature = "fonts")]
type FontRequestKey = (String, bool, bool, Vec<String>);

#[cfg(feature = "fonts")]
struct RegisteredFont {
    family: String,
    bold: bool,
    italic: bool,
    id: u32,
    embedded: bool,
    fallback: bool,
}

fn slide_scope(session: &DeckSession, slide_index: usize) -> Result<SlideScope> {
    session
        .slide_scope(slide_index)
        .map_err(|error| match error {
            EditError::OutOfBounds { .. } => RenderError::SlideNotFound(slide_index).into(),
            error => error.into(),
        })
}

pub struct Presentation {
    pub(super) session: DeckSession,
    renderer: Mutex<SlideRenderer>,
    #[cfg(feature = "fonts")]
    font_manager: FontManager,
    #[cfg(feature = "fonts")]
    embedded_fonts: HashSet<(String, bool, bool)>,
    #[cfg(feature = "fonts")]
    primary_font_families: HashSet<String>,
    #[cfg(feature = "fonts")]
    registered_fonts: Vec<RegisteredFont>,
    #[cfg(feature = "fonts")]
    application_fallbacks: usize,
    #[cfg(feature = "fonts")]
    resolved_fonts: Mutex<HashSet<FontRequestKey>>,
    #[cfg(feature = "raster")]
    caches: crate::render::RenderCaches,
}

impl Presentation {
    pub fn propose(&self, request: crate::ProposalRequest) -> Result<crate::Proposal> {
        Ok(self.session.propose(request)?)
    }

    pub fn proposals(&self) -> Result<Vec<crate::Proposal>> {
        Ok(self.session.proposals()?)
    }

    pub fn list_proposals(&self) -> Result<Vec<crate::Proposal>> {
        self.proposals()
    }

    pub fn preview_proposal(&self, id: &str) -> Result<crate::ProposalPreview> {
        Ok(self.session.preview_proposal(id)?)
    }

    pub fn render_proposal(&self, id: &str, slide_index: usize) -> Result<RenderedSlide> {
        self.render_proposal_with_fonts(id, slide_index, FontPolicy::Fallback)
    }

    /// [`Self::render_proposal`] under `policy`.
    pub fn render_proposal_with_fonts(
        &self,
        id: &str,
        slide_index: usize,
        policy: FontPolicy,
    ) -> Result<RenderedSlide> {
        let preview = self.session.proposal_preview_session(id)?;
        Ok(self.render_session_slide(&preview, slide_index, policy)?.0)
    }

    pub fn layout_proposal_diff_slide(
        &self,
        id: &str,
        slide_index: usize,
    ) -> Result<crate::ProposalDiffSlide> {
        let preview = self
            .session
            .preview_proposal_diff_slide(id, slide_index)
            .map_err(|error| match error {
                crate::ProposalError::Edit(EditError::OutOfBounds { .. }) => {
                    crate::Error::from(RenderError::SlideNotFound(slide_index))
                }
                error => error.into(),
            })?;
        #[cfg(feature = "fonts")]
        self.prepare_fonts(self.session.package(), std::slice::from_ref(&preview.scope))?;
        let rendered = self
            .renderer()
            .layout_scoped_slide(self.session.package(), &preview.scope)?;
        Ok(crate::ProposalDiffSlide {
            proposal: preview.proposal,
            snapshot: preview.snapshot,
            text_changes: preview.text_changes,
            shape_changes: preview.shape_changes,
            frame: rendered.display_list,
        })
    }

    pub fn proposal_slide_strip(&self, id: &str) -> Result<Vec<crate::ProposalStripEntry>> {
        Ok(self.session.proposal_slide_strip(id)?)
    }

    pub fn layout_proposal_diff_slide_by_id(
        &self,
        id: &str,
        slide_id: &str,
    ) -> Result<crate::ProposalDiffSlide> {
        let preview = self
            .session
            .preview_proposal_diff_slide_by_id(id, slide_id)?;
        #[cfg(feature = "fonts")]
        self.prepare_fonts(self.session.package(), std::slice::from_ref(&preview.scope))?;
        let rendered = self
            .renderer()
            .layout_scoped_slide(self.session.package(), &preview.scope)?;
        Ok(crate::ProposalDiffSlide {
            proposal: preview.proposal,
            snapshot: preview.snapshot,
            text_changes: preview.text_changes,
            shape_changes: preview.shape_changes,
            frame: rendered.display_list,
        })
    }

    pub fn accept_proposal(&self, id: &str, force: bool) -> Result<crate::ProposalAcceptance> {
        Ok(self.session.accept_proposal(id, force)?)
    }

    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn accept_proposal_commented(
        &self,
        id: &str,
        comments: impl FnOnce(&[crate::ProposalChange], &DeckSnapshot) -> Vec<CommentSnapshot>,
    ) -> Result<crate::ProposalAcceptance> {
        Ok(self.session.accept_proposal_commented(id, comments)?)
    }

    pub fn reject_proposal(&self, id: &str) -> bool {
        self.session.reject_proposal(id)
    }

    pub fn open(bytes: &[u8]) -> Result<Self> {
        Self::open_with_limits_internal(bytes, &ParseLimits::default(), STANDALONE_CLIENT_ID)
    }

    #[cfg(feature = "fonts")]
    pub fn open_with_options(bytes: &[u8], options: &OpenOptions) -> Result<Self> {
        let mut presentation = Self::open(bytes)?;
        presentation.font_manager = FontManager::new(&options.font_source, options.font_loading)?;
        for font in &options.fonts {
            presentation.register_font(&font.family, font.bold, font.italic, &font.data)?;
        }
        if options.font_loading == betteroffice_fonts::FontLoading::Preload {
            let scopes = (0..presentation.slides().len())
                .map(|index| slide_scope(&presentation.session, index))
                .collect::<Result<Vec<_>>>()?;
            presentation.prepare_fonts(presentation.session.package(), &scopes)?;
        }
        Ok(presentation)
    }

    pub fn open_with_limits(bytes: &[u8], limits: &ParseLimits) -> Result<Self> {
        Self::open_with_limits_internal(bytes, limits, STANDALONE_CLIENT_ID)
    }

    pub fn open_collaborative(bytes: &[u8], client_id: u64) -> Result<Self> {
        Self::open_collaborative_with_limits(bytes, client_id, &ParseLimits::default())
    }

    pub fn open_from_update(update: &[u8], client_id: u64, source: Option<&[u8]>) -> Result<Self> {
        let session = DeckSession::open_from_update(update, client_id)?;
        let session = match source {
            Some(source) => session.attach_source_if_matching(source)?,
            None => session,
        };
        session.set_collaborative()?;
        let presentation = Self {
            session,
            renderer: Mutex::new(SlideRenderer::new()),
            #[cfg(feature = "fonts")]
            font_manager: FontManager::new(
                &OpenOptions::default().font_source,
                OpenOptions::default().font_loading,
            )?,
            #[cfg(feature = "fonts")]
            embedded_fonts: HashSet::new(),
            #[cfg(feature = "fonts")]
            primary_font_families: HashSet::new(),
            #[cfg(feature = "fonts")]
            registered_fonts: Vec::new(),
            #[cfg(feature = "fonts")]
            application_fallbacks: 0,
            #[cfg(feature = "fonts")]
            resolved_fonts: Mutex::new(HashSet::new()),
            #[cfg(feature = "raster")]
            caches: crate::render::RenderCaches::default(),
        };
        #[cfg(feature = "fonts")]
        let mut presentation = presentation;
        #[cfg(feature = "fonts")]
        presentation.load_embedded_fonts()?;
        Ok(presentation)
    }

    pub fn open_collaborative_with_limits(
        bytes: &[u8],
        client_id: u64,
        limits: &ParseLimits,
    ) -> Result<Self> {
        let presentation = Self::open_with_limits_internal(bytes, limits, client_id)?;
        presentation.session.set_collaborative()?;
        Ok(presentation)
    }

    fn open_with_limits_internal(
        bytes: &[u8],
        limits: &ParseLimits,
        client_id: u64,
    ) -> Result<Self> {
        let package = pptx_parse::parse_pptx_with_limits(bytes, limits)?;
        let session = DeckSession::from_package_with_source(package, bytes, client_id)?;
        let presentation = Self {
            session,
            renderer: Mutex::new(SlideRenderer::new()),
            #[cfg(feature = "fonts")]
            font_manager: FontManager::new(
                &OpenOptions::default().font_source,
                OpenOptions::default().font_loading,
            )?,
            #[cfg(feature = "fonts")]
            embedded_fonts: HashSet::new(),
            #[cfg(feature = "fonts")]
            primary_font_families: HashSet::new(),
            #[cfg(feature = "fonts")]
            registered_fonts: Vec::new(),
            #[cfg(feature = "fonts")]
            application_fallbacks: 0,
            #[cfg(feature = "fonts")]
            resolved_fonts: Mutex::new(HashSet::new()),
            #[cfg(feature = "raster")]
            caches: crate::render::RenderCaches::default(),
        };
        #[cfg(feature = "fonts")]
        let mut presentation = presentation;
        #[cfg(feature = "fonts")]
        presentation.load_embedded_fonts()?;
        Ok(presentation)
    }

    #[cfg(feature = "fonts")]
    fn load_embedded_fonts(&mut self) -> Result<()> {
        let package = self.session.package();
        let owner = &package.presentation.part_path;
        let (directory, name) = owner.rsplit_once('/').unwrap_or(("", owner));
        let relationships = format!("{directory}/_rels/{name}.rels");
        let fonts = betteroffice_fonts::embedded_font_definitions(
            owner,
            package.part_bytes(owner).unwrap_or_default(),
            package.part_bytes(&relationships).unwrap_or_default(),
            |path| package.part_bytes(path),
        );
        for font in fonts {
            let id = match self.renderer().register_font(
                &font.family,
                font.bold,
                font.italic,
                &font.data,
            ) {
                Ok(id) => id,
                Err(RenderError::Font(_)) => continue,
                Err(error) => return Err(error.into()),
            };
            self.embedded_fonts
                .insert((font.family.trim().to_lowercase(), font.bold, font.italic));
            self.primary_font_families
                .insert(font.family.trim().to_lowercase());
            self.registered_fonts.push(RegisteredFont {
                family: font.family.trim().to_lowercase(),
                bold: font.bold,
                italic: font.italic,
                id,
                embedded: true,
                fallback: false,
            });
        }
        Ok(())
    }

    #[cfg(feature = "fonts")]
    fn prepare_fonts(&self, package: &PptxPackage, scopes: &[SlideScope]) -> Result<()> {
        let mut renderer = self.renderer();
        let requests = renderer.requested_font_faces_with_scripts(package, scopes)?;
        let mut resolved = self
            .resolved_fonts
            .lock()
            .unwrap_or_else(PoisonError::into_inner);
        for request in requests {
            let key = (
                request.family.trim().to_lowercase(),
                request.bold,
                request.italic,
                request.scripts.clone(),
            );
            if resolved.contains(&key) {
                continue;
            }
            let mut owned: Vec<_> = self
                .registered_fonts
                .iter()
                .filter(|font| font.family == key.0)
                .collect();
            owned.sort_by_key(|font| {
                (
                    !font.embedded,
                    2 * u8::from(font.bold != request.bold)
                        + u8::from(font.italic != request.italic),
                )
            });
            let mut seen = HashSet::new();
            for (index, font) in owned
                .into_iter()
                .filter(|font| seen.insert(font.id))
                .enumerate()
            {
                renderer.register_priority_fallback_face(
                    &font.family,
                    request.bold,
                    request.italic,
                    font.id,
                    index,
                )?;
            }
            let has_primary = self
                .primary_font_families
                .contains(&request.family.trim().to_lowercase())
                || renderer.has_font_face(&request.family, request.bold, request.italic);
            let faces = self.font_manager.resolve(
                &request.family,
                request.bold,
                request.italic,
                &request.scripts,
                LastResortOffice::PowerPoint,
            );
            for (index, face) in faces.into_iter().enumerate() {
                let bytes = face.load()?;
                if index == 0 && !has_primary {
                    renderer.register_font(
                        &request.family,
                        request.bold,
                        request.italic,
                        &bytes,
                    )?;
                    if !face.family.eq_ignore_ascii_case(request.family.trim()) {
                        renderer.register_stand_in(
                            &request.family,
                            &face.family,
                            request.bold,
                            request.italic,
                        );
                    }
                } else if !renderer.has_fallback_font(&face.family, face.bold, face.italic) {
                    renderer.register_fallback_font(
                        &face.family,
                        face.bold,
                        face.italic,
                        &bytes,
                    )?;
                }
            }
            resolved.insert(key);
        }
        Ok(())
    }

    pub fn client_id(&self) -> u64 {
        self.session.client_id()
    }

    pub fn set_collaborative(&self) -> Result<()> {
        Ok(self.session.set_collaborative()?)
    }

    pub fn is_collaborative(&self) -> bool {
        self.session.is_collaborative()
    }

    pub fn package(&self) -> &PptxPackage {
        self.session.package()
    }

    pub fn model(&self) -> &PresentationModel {
        &self.package().presentation
    }

    pub fn slides(&self) -> &[Slide] {
        &self.package().slides
    }

    pub fn layouts(&self) -> &[SlideLayout] {
        &self.package().layouts
    }

    pub fn masters(&self) -> &[SlideMaster] {
        &self.package().masters
    }

    pub fn themes(&self) -> &[ThemePart] {
        &self.package().themes
    }

    pub fn media(&self) -> &[MediaPart] {
        &self.package().media
    }

    /// Resolves a display-list image asset, including unsaved pictures.
    pub fn media_bytes(&self, asset_id: &str) -> Result<Vec<u8>> {
        Ok(self.session.media_bytes(asset_id)?)
    }

    pub fn search_text(
        &self,
        query: &str,
        case_sensitive: bool,
        limit: Option<usize>,
    ) -> Result<Vec<TextSearchMatch>> {
        Ok(self.session.search_text(query, case_sensitive, limit)?)
    }

    pub fn snapshot(&self) -> Result<DeckSnapshot> {
        Ok(self.session.snapshot()?)
    }

    /// The session-scoped version token of the committed deck state; see
    /// [`DeckSession::version`].
    pub fn version(&self) -> DocumentVersion {
        self.session.version()
    }

    /// Slides and their stories' text with the version it was read at. Policy refusals are the
    /// inner `Err`.
    pub fn read_content(&self, request: &ReadRequest) -> Result<ReadOutcome> {
        Ok(self.session.read_content(request)?)
    }

    /// Reads content with source text fields. Policy refusals are the inner `Err`.
    pub fn read_command_content(
        &self,
        request: &ReadRequest,
    ) -> Result<std::result::Result<CommandReadResponse, EditRefusal>> {
        Ok(self.session.read_command_content(request)?)
    }

    /// Exact, case-sensitive, paragraph-local search with the version it ran at.
    pub fn find_text(&self, request: &FindRequest) -> Result<FindOutcome> {
        Ok(self.session.find_text(request)?)
    }

    /// Structured slide content with the version it was read at; anchors are scoped to that
    /// version. Nothing changes. Option refusals are the inner `Err`.
    pub fn export_structured(
        &self,
        options: &PptxExportOptions,
    ) -> Result<PptxExportResult<PptxStructuredContent>> {
        Ok(self.session.export_structured(options)?)
    }

    /// Exports the committed deck as Markdown with versioned anchors.
    pub fn export_markdown(
        &self,
        options: &PptxExportOptions,
    ) -> Result<PptxExportResult<PptxMarkdownContent>> {
        Ok(self.session.export_markdown(options)?)
    }

    /// Exports Markdown using the smaller supplied byte limit.
    pub fn export_markdown_with_options(
        &self,
        options: &PptxExportOptions,
        markdown_options: &PptxMarkdownOptions,
    ) -> Result<PptxExportResult<PptxMarkdownContent>> {
        Ok(self
            .session
            .export_markdown_with_options(options, markdown_options)?)
    }

    /// Runs every check of [`Presentation::apply_edits`] without changing anything.
    pub fn validate_edits(&self, request: &EditRequest) -> Result<ValidationOutcome> {
        Ok(self.session.validate_edits(request)?)
    }

    /// Applies every step or none against `expect_version`, as one transaction.
    pub fn apply_edits(&self, request: &EditRequest) -> Result<EditOutcome> {
        Ok(self.session.apply_edits(request)?)
    }

    /// A private copy of the editing session at the current state, with its own version.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn fork_session(&self) -> Result<DeckSession> {
        Ok(self.session.fork()?)
    }

    /// Puts a copy of `earlier`, a fork of this deck's session, in place of the current session.
    /// Fonts stay; observers of updates stay with the session that is left.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn replace_session(&mut self, earlier: &DeckSession) -> Result<()> {
        let next = earlier.fork()?;
        next.reserve_ids(&self.session);
        self.session = next;
        Ok(())
    }

    /// Slide ids in deck order, without serializing a full [`DeckSnapshot`].
    pub fn slide_ids(&self) -> Result<Vec<String>> {
        Ok(self.session.slide_ids()?)
    }

    pub fn story(&self, story_id: &str) -> Result<StorySnapshot> {
        Ok(self.session.story(story_id)?)
    }

    pub fn anchor_caret(&self, story_id: &str, index: u32) -> Result<CaretAnchor> {
        Ok(self.session.anchor_caret(story_id, index)?)
    }

    pub fn resolve_caret_anchor(&self, anchor: &CaretAnchor) -> Option<u32> {
        self.session.resolve_caret_anchor(anchor)
    }

    pub fn insert_slide(
        &self,
        context: &EditCtx,
        index: u32,
        layout_part_path: Option<&str>,
    ) -> Result<SlideReceipt> {
        Ok(self
            .session
            .insert_slide(context, index, layout_part_path)?)
    }

    /// Inserts a slide and instantiates its layout's editable text placeholders.
    pub fn insert_slide_with_placeholders(
        &self,
        context: &EditCtx,
        index: u32,
        layout_part_path: Option<&str>,
    ) -> Result<SlideReceipt> {
        Ok(self
            .session
            .insert_slide_with_placeholders(context, index, layout_part_path)?)
    }

    pub fn delete_slide(&self, context: &EditCtx, slide_id: &str) -> Result<SlideReceipt> {
        Ok(self.session.delete_slide(context, slide_id)?)
    }

    /// Duplicates a slide at the requested deck index.
    pub fn duplicate_slide(
        &self,
        context: &EditCtx,
        slide_id: &str,
        to_index: u32,
    ) -> Result<SlideReceipt> {
        Ok(self.session.duplicate_slide(context, slide_id, to_index)?)
    }

    pub fn move_slide(
        &self,
        context: &EditCtx,
        slide_id: &str,
        to_index: u32,
    ) -> Result<SlideReceipt> {
        Ok(self.session.move_slide(context, slide_id, to_index)?)
    }

    /// Changes layout and maps existing placeholders.
    pub fn set_slide_layout(
        &self,
        context: &EditCtx,
        slide_id: &str,
        layout_part_path: &str,
        mapping: &[(String, u32)],
    ) -> Result<()> {
        Ok(self
            .session
            .set_slide_layout(context, slide_id, layout_part_path, mapping)?)
    }

    /// Sets a slide's speaker notes; empty text clears them.
    pub fn set_slide_notes(&self, context: &EditCtx, slide_id: &str, text: &str) -> Result<()> {
        Ok(self.session.set_slide_notes(context, slide_id, text)?)
    }

    /// The width and height of every slide, in EMU.
    pub fn slide_size(&self) -> Result<SlideSize> {
        Ok(self.session.slide_size()?)
    }

    /// Changes the size of every slide; shapes keep their position and size.
    pub fn set_slide_size(&self, context: &EditCtx, size: SlideSize) -> Result<SlideSizeReceipt> {
        Ok(self.session.set_slide_size(context, size)?)
    }

    /// Leaves a slide out of the slide show, or puts it back in.
    pub fn set_slide_hidden(
        &self,
        context: &EditCtx,
        slide_id: &str,
        hidden: bool,
    ) -> Result<SlideHiddenReceipt> {
        Ok(self.session.set_slide_hidden(context, slide_id, hidden)?)
    }

    /// Replaces the slide's background; `None` clears the declaration so the
    /// layout or master background shows.
    pub fn set_slide_background(
        &self,
        context: &EditCtx,
        slide_id: &str,
        background: Option<&ShapeFill>,
    ) -> Result<SlideBackgroundReceipt> {
        Ok(self
            .session
            .set_slide_background(context, slide_id, background)?)
    }

    /// Gives every listed slide the same transition, as one undo step; `None` removes it.
    pub fn set_slide_transition<S: AsRef<str>>(
        &self,
        context: &EditCtx,
        slide_ids: &[S],
        transition: Option<&SlideTransition>,
    ) -> Result<SlideTransitionReceipt> {
        Ok(self
            .session
            .set_slide_transition(context, slide_ids, transition)?)
    }

    pub fn add_text_box(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &ShapeDraft,
    ) -> Result<ShapeReceipt> {
        Ok(self.session.add_text_box(context, slide_id, draft)?)
    }

    pub fn add_shape(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &PresetShapeDraft,
    ) -> Result<ShapeReceipt> {
        Ok(self.session.add_shape(context, slide_id, draft)?)
    }

    /// Adds a straight, bent, or curved connector line between two slide coordinates in EMU.
    pub fn add_line(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &LineDraft,
    ) -> Result<ShapeReceipt> {
        Ok(self.session.add_line(context, slide_id, draft)?)
    }

    /// Adds a picture from image bytes.
    pub fn add_picture(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &PictureDraft,
    ) -> Result<ShapeReceipt> {
        Ok(self.session.add_picture(context, slide_id, draft)?)
    }

    /// Adds a table with even columns and rows, a header row and the deck's default table style.
    pub fn add_table(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &TableDraft,
    ) -> Result<ShapeReceipt> {
        Ok(self.session.add_table(context, slide_id, draft)?)
    }

    pub fn set_shape_fill(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        color: Option<&str>,
    ) -> Result<ShapeFillReceipt> {
        Ok(self
            .session
            .set_shape_fill(context, slide_id, shape_id, color)?)
    }

    pub fn set_shape_stroke(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        stroke: &ShapeStroke,
    ) -> Result<ShapeStrokeReceipt> {
        Ok(self
            .session
            .set_shape_stroke(context, slide_id, shape_id, stroke)?)
    }

    pub fn set_shape_adjust(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        adjustments: &BTreeMap<String, f64>,
    ) -> Result<ShapeAdjustReceipt> {
        Ok(self
            .session
            .set_shape_adjust(context, slide_id, shape_id, adjustments)?)
    }

    /// Groups two or more shapes of a slide, on the layer of the topmost one.
    pub fn group_shapes(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_ids: &[String],
    ) -> Result<ShapeReceipt> {
        Ok(self.session.group_shapes(context, slide_id, shape_ids)?)
    }

    /// Puts the shapes of a group back on the slide, where the group drew them.
    pub fn ungroup_shapes(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> Result<UngroupReceipt> {
        Ok(self.session.ungroup_shapes(context, slide_id, shape_id)?)
    }

    /// Turns a shape around its center to `degrees` clockwise.
    pub fn set_shape_rotation(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        degrees: f64,
    ) -> Result<ShapeRotationReceipt> {
        Ok(self
            .session
            .set_shape_rotation(context, slide_id, shape_id, degrees)?)
    }

    pub fn remove_shape(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> Result<ShapeReceipt> {
        Ok(self.session.remove_shape(context, slide_id, shape_id)?)
    }

    pub fn move_shape(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        x: i64,
        y: i64,
    ) -> Result<TransformReceipt> {
        Ok(self.session.move_shape(context, slide_id, shape_id, x, y)?)
    }

    /// Moves a shape to the end of its slide's paint order.
    pub fn bring_shape_to_front(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> Result<ShapeZOrderReceipt> {
        Ok(self.session.bring_to_front(context, slide_id, shape_id)?)
    }

    /// Moves a shape to the start of its slide's paint order.
    pub fn send_shape_to_back(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> Result<ShapeZOrderReceipt> {
        Ok(self.session.send_to_back(context, slide_id, shape_id)?)
    }

    /// Moves a shape one step later in its slide's paint order.
    pub fn bring_shape_forward(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> Result<ShapeZOrderReceipt> {
        Ok(self.session.bring_forward(context, slide_id, shape_id)?)
    }

    /// Moves a shape one step earlier in its slide's paint order.
    pub fn send_shape_backward(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> Result<ShapeZOrderReceipt> {
        Ok(self.session.send_backward(context, slide_id, shape_id)?)
    }

    pub fn resize_shape(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        width: i64,
        height: i64,
    ) -> Result<TransformReceipt> {
        Ok(self
            .session
            .resize_shape(context, slide_id, shape_id, width, height)?)
    }

    pub fn set_shape_rect(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        rect: ShapeRect,
    ) -> Result<TransformReceipt> {
        Ok(self
            .session
            .set_shape_rect(context, slide_id, shape_id, rect)?)
    }

    pub fn insert_text(
        &self,
        context: &EditCtx,
        story_id: &str,
        index: u32,
        text: &str,
        style: &TextStyle,
    ) -> Result<TextReceipt> {
        Ok(self
            .session
            .insert_text(context, story_id, index, text, style)?)
    }

    /// Replaces a story's paragraphs and runs.
    pub fn set_story_paragraphs(
        &self,
        context: &EditCtx,
        story_id: &str,
        paragraphs: &[TextParagraphDraft],
    ) -> Result<StorySnapshot> {
        Ok(self
            .session
            .set_story_paragraphs(context, story_id, paragraphs)?)
    }

    pub fn delete_text(
        &self,
        context: &EditCtx,
        story_id: &str,
        start: u32,
        end: u32,
    ) -> Result<TextReceipt> {
        Ok(self.session.delete_text(context, story_id, start, end)?)
    }

    pub fn format_text(
        &self,
        context: &EditCtx,
        story_id: &str,
        start: u32,
        end: u32,
        patch: &TextStylePatch,
    ) -> Result<TextReceipt> {
        Ok(self
            .session
            .format_text(context, story_id, start, end, patch)?)
    }

    pub fn set_paragraph_alignment(
        &self,
        context: &EditCtx,
        story_id: &str,
        start: u32,
        end: u32,
        alignment: Option<&str>,
    ) -> Result<TextReceipt> {
        Ok(self
            .session
            .set_paragraph_alignment(context, story_id, start, end, alignment)?)
    }

    /// Gives every paragraph the range touches a numbered or character bullet, or none.
    /// `None` restores the inherited bullet.
    pub fn set_paragraph_bullet(
        &self,
        context: &EditCtx,
        story_id: &str,
        start: u32,
        end: u32,
        bullet: Option<&pptx_parse::Bullet>,
    ) -> Result<TextReceipt> {
        Ok(self
            .session
            .set_paragraph_bullet(context, story_id, start, end, bullet)?)
    }

    /// Inserts a row before or after an existing table row.
    #[allow(clippy::too_many_arguments)]
    pub fn insert_table_row(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
    ) -> Result<TableReceipt> {
        Ok(self
            .session
            .insert_table_row(context, slide_id, shape_id, index, position, cells)?)
    }

    /// Deletes a table row.
    pub fn delete_table_row(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
    ) -> Result<TableReceipt> {
        Ok(self
            .session
            .delete_table_row(context, slide_id, shape_id, index)?)
    }

    /// Inserts a table column by splitting the selected column's width.
    #[allow(clippy::too_many_arguments)]
    pub fn insert_table_column(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
    ) -> Result<TableReceipt> {
        Ok(self
            .session
            .insert_table_column(context, slide_id, shape_id, index, position, cells)?)
    }

    /// Inserts a table column with the requested width policy.
    #[allow(clippy::too_many_arguments)]
    pub fn insert_table_column_with_width(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
        width: TableColumnWidth,
    ) -> Result<TableReceipt> {
        Ok(self.session.insert_table_column_with_width(
            context, slide_id, shape_id, index, position, cells, width,
        )?)
    }

    /// Deletes a table column.
    pub fn delete_table_column(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
    ) -> Result<TableReceipt> {
        Ok(self
            .session
            .delete_table_column(context, slide_id, shape_id, index)?)
    }

    /// Checks a table structure edit without changing the deck.
    pub fn check_table_edit(
        &self,
        edit: TableEdit,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
    ) -> Result<()> {
        Ok(self
            .session
            .check_table_edit(edit, slide_id, shape_id, index, position, cells)?)
    }

    /// Checks a table structure edit with the requested width policy.
    #[allow(clippy::too_many_arguments)]
    pub fn check_table_edit_with_width(
        &self,
        edit: TableEdit,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
        width: TableColumnWidth,
    ) -> Result<()> {
        Ok(self
            .session
            .check_table_edit_with_width(edit, slide_id, shape_id, index, position, cells, width)?)
    }

    #[allow(clippy::too_many_arguments)]
    pub fn add_comment(
        &self,
        context: &EditCtx,
        slide_id: &str,
        author: &str,
        initials: &str,
        text: &str,
        created: &str,
        x_emu: i64,
        y_emu: i64,
    ) -> Result<CommentReceipt> {
        Ok(self.session.add_comment(
            context, slide_id, author, initials, text, created, x_emu, y_emu,
        )?)
    }

    pub fn reply_to_comment(
        &self,
        context: &EditCtx,
        comment_id: &str,
        author: &str,
        initials: &str,
        text: &str,
        created: &str,
    ) -> Result<CommentReceipt> {
        Ok(self
            .session
            .reply_to_comment(context, comment_id, author, initials, text, created)?)
    }

    pub fn set_comment_status(
        &self,
        context: &EditCtx,
        comment_id: &str,
        resolved: bool,
    ) -> Result<CommentReceipt> {
        Ok(self
            .session
            .set_comment_status(context, comment_id, resolved)?)
    }

    /// Sets a root comment's position in EMU.
    pub fn set_comment_position(
        &self,
        context: &EditCtx,
        comment_id: &str,
        x_emu: i64,
        y_emu: i64,
    ) -> Result<CommentReceipt> {
        Ok(self
            .session
            .set_comment_position(context, comment_id, x_emu, y_emu)?)
    }

    pub fn remove_comment(&self, context: &EditCtx, comment_id: &str) -> Result<CommentReceipt> {
        Ok(self.session.remove_comment(context, comment_id)?)
    }

    pub fn set_comment_flavor(
        &self,
        context: &EditCtx,
        flavor: CommentFlavor,
    ) -> Result<CommentFlavor> {
        Ok(self.session.set_comment_flavor(context, flavor)?)
    }

    /// The comment that each copied one was made from, by their IDs. For betteroffice-agents, no
    /// promise.
    #[doc(hidden)]
    pub fn comment_origins(&self) -> Result<std::collections::HashMap<String, String>> {
        Ok(self.session.comment_origins()?)
    }

    pub fn comments(&self) -> Result<Vec<CommentSnapshot>> {
        Ok(self.session.comments()?)
    }

    pub fn comment_flavor(&self) -> Result<CommentFlavor> {
        Ok(self.session.comment_flavor()?)
    }

    pub fn insert_paragraph_break(
        &self,
        context: &EditCtx,
        story_id: &str,
        index: u32,
    ) -> Result<TextReceipt> {
        Ok(self
            .session
            .insert_paragraph_break(context, story_id, index)?)
    }

    pub fn delete_paragraph_break(
        &self,
        context: &EditCtx,
        story_id: &str,
        index: u32,
    ) -> Result<TextReceipt> {
        Ok(self
            .session
            .delete_paragraph_break(context, story_id, index)?)
    }

    pub fn register_font(
        &mut self,
        family: &str,
        bold: bool,
        italic: bool,
        bytes: &[u8],
    ) -> Result<u32> {
        #[cfg(feature = "fonts")]
        if self
            .embedded_fonts
            .iter()
            .any(|(name, _, _)| *name == family.trim().to_lowercase())
        {
            return self.register_fallback_font(family, bold, italic, bytes);
        }
        let id = self.renderer().register_font(family, bold, italic, bytes)?;
        #[cfg(feature = "fonts")]
        {
            let family = family.trim().to_lowercase();
            let replaced: Vec<_> = self
                .registered_fonts
                .iter()
                .filter(|font| {
                    !font.embedded
                        && !font.fallback
                        && font.id != id
                        && (font.family.as_str(), font.bold, font.italic)
                            == (family.as_str(), bold, italic)
                })
                .map(|font| font.id)
                .collect();
            self.registered_fonts.retain(|font| {
                font.embedded
                    || font.fallback
                    || (font.family.as_str(), font.bold, font.italic)
                        != (family.as_str(), bold, italic)
            });
            self.registered_fonts.push(RegisteredFont {
                family: family.clone(),
                bold,
                italic,
                id,
                embedded: false,
                fallback: false,
            });
            if self.primary_font_families.insert(family.clone()) {
                self.renderer().retain_font_style(&family, bold, italic);
            }
            for id in replaced {
                if !self.registered_fonts.iter().any(|font| font.id == id) {
                    self.renderer().remove_fallback_face(id);
                    self.resolved_fonts
                        .get_mut()
                        .unwrap_or_else(PoisonError::into_inner)
                        .clear();
                }
            }
            self.resolved_fonts
                .lock()
                .unwrap_or_else(PoisonError::into_inner)
                .retain(|(name, _, _, _)| name != &family);
        }
        Ok(id)
    }

    pub fn register_fallback_font(
        &mut self,
        family: &str,
        bold: bool,
        italic: bool,
        bytes: &[u8],
    ) -> Result<u32> {
        #[cfg(feature = "fonts")]
        {
            let id = self.renderer().register_priority_fallback_font(
                family,
                bold,
                italic,
                bytes,
                self.application_fallbacks,
            )?;
            self.application_fallbacks += 1;
            self.registered_fonts.push(RegisteredFont {
                family: family.trim().to_lowercase(),
                bold,
                italic,
                id,
                embedded: false,
                fallback: true,
            });
            self.resolved_fonts
                .get_mut()
                .unwrap_or_else(PoisonError::into_inner)
                .clear();
            Ok(id)
        }
        #[cfg(not(feature = "fonts"))]
        {
            Ok(self
                .renderer()
                .register_fallback_font(family, bold, italic, bytes)?)
        }
    }

    /// Tests a slide point in display-list pixels, measured from the top left.
    pub fn hit_test(
        &self,
        slide_index: usize,
        x: f32,
        y: f32,
    ) -> Result<Option<crate::HitTestResult>> {
        let scope = slide_scope(&self.session, slide_index)?;
        #[cfg(feature = "fonts")]
        self.prepare_fonts(self.session.package(), std::slice::from_ref(&scope))?;
        Ok(self
            .renderer()
            .layout_scoped_slide_with_links(
                self.session.package(),
                &scope,
                &self.session.slide_links(&scope.slide)?,
            )?
            .hit_test(x, y))
    }

    pub(crate) fn renderer(&self) -> MutexGuard<'_, SlideRenderer> {
        self.renderer.lock().unwrap_or_else(PoisonError::into_inner)
    }

    #[cfg(feature = "raster")]
    pub(crate) fn caches(&self) -> &crate::render::RenderCaches {
        &self.caches
    }

    /// Lays out one slide; with no registered font it draws the built-in
    /// face where one is available. See [`Self::render_slide_with_fonts`].
    pub fn render_slide(&self, slide_index: usize) -> Result<RenderedSlide> {
        self.render_slide_with_fonts(slide_index, FontPolicy::Fallback)
    }

    /// [`Self::render_slide`] under `policy`; `Strict` fails with `NoFont`
    /// instead of drawing the built-in face.
    pub fn render_slide_with_fonts(
        &self,
        slide_index: usize,
        policy: FontPolicy,
    ) -> Result<RenderedSlide> {
        let (rendered, _) = self.render_slide_with_renderer(slide_index, policy)?;
        Ok(rendered)
    }

    /// Every family the deck's text asks for, with the scripts it uses, so a
    /// host can register faces before rendering.
    pub fn fonts_used(&self) -> Result<Vec<betteroffice_fonts::FontNeed>> {
        let scopes = (0..self.slide_ids()?.len())
            .map(|index| slide_scope(&self.session, index))
            .collect::<Result<Vec<_>>>()?;
        let requests = self
            .renderer()
            .requested_font_faces_with_scripts(self.session.package(), &scopes)?;
        Ok(betteroffice_fonts::FontNeed::merge(
            requests
                .into_iter()
                .map(|request| (request.family, request.scripts)),
        ))
    }

    pub(super) fn render_slide_with_renderer(
        &self,
        slide_index: usize,
        policy: FontPolicy,
    ) -> Result<(RenderedSlide, Option<SlideRenderer>)> {
        self.render_session_slide(&self.session, slide_index, policy)
    }

    pub(super) fn render_session_slide(
        &self,
        session: &DeckSession,
        slide_index: usize,
        policy: FontPolicy,
    ) -> Result<(RenderedSlide, Option<SlideRenderer>)> {
        let scope = slide_scope(session, slide_index)?;
        self.render_scoped_slide_with_fonts(session, &scope, policy)
    }

    fn render_scoped_slide_with_fonts(
        &self,
        session: &DeckSession,
        scope: &SlideScope,
        policy: FontPolicy,
    ) -> Result<(RenderedSlide, Option<SlideRenderer>)> {
        let package = session.package();
        let marks = session.slide_links(&scope.slide)?;
        #[cfg(feature = "fonts")]
        self.prepare_fonts(package, std::slice::from_ref(scope))?;
        let rendered = {
            let renderer = self.renderer();
            renderer
                .layout_scoped_slide_with_links(package, scope, &marks)
                .map_err(Error::from)
                .and_then(|rendered| Self::with_fonts(&renderer, rendered))
        };
        match rendered {
            Err(error @ Error::Render(RenderError::NoFont)) if policy == FontPolicy::Fallback => {
                #[cfg(feature = "raster")]
                if let Some(fallback) = crate::render::backstop_renderer()? {
                    let rendered =
                        fallback.layout_scoped_slide_with_links(package, scope, &marks)?;
                    return Ok((rendered, Some(fallback)));
                }
                Err(error)
            }
            rendered => Ok((rendered?, None)),
        }
    }

    /// Native hosts draw text from the registered faces' outlines, so a slide
    /// with text needs one; the layout's fontless fallback is for browser hosts.
    fn with_fonts(renderer: &SlideRenderer, rendered: RenderedSlide) -> Result<RenderedSlide> {
        if rendered.display_list.has_glyphs() && renderer.fonts().font_count() == 0 {
            return Err(RenderError::NoFont.into());
        }
        Ok(rendered)
    }

    /// Serializes the deck with all edits applied. Untouched slides keep their
    /// exact source part bytes; edited slides are patched at the XML level.
    /// The container is rebuilt, so the output is not byte-identical to the
    /// source even without edits.
    pub fn save(&self) -> Result<Vec<u8>> {
        self.save_session(&self.session)
    }

    /// The bytes [`Self::save`] would write after accepting a pending proposal.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn save_proposal(&self, id: &str) -> Result<Vec<u8>> {
        self.save_session(&self.session.proposal_preview_session(id)?)
    }

    /// The bytes [`Self::save`] would write for `session`, a fork of this deck's.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn save_session(&self, session: &DeckSession) -> Result<Vec<u8>> {
        #[cfg(feature = "fonts")]
        {
            let scopes = (0..session.slide_ids()?.len())
                .map(|index| slide_scope(session, index))
                .collect::<Result<Vec<_>>>()?;
            self.prepare_fonts(session.package(), &scopes)?;
        }
        Ok(self.renderer().save(session)?)
    }

    pub fn encode_state_vector_v1(&self) -> Vec<u8> {
        self.session.encode_state_vector_v1()
    }

    pub fn encode_state_vector(&self) -> Vec<u8> {
        self.encode_state_vector_v1()
    }

    pub fn encode_state_as_update_v1(&self) -> Vec<u8> {
        self.session.encode_state_as_update_v1()
    }

    pub fn encode_state_as_update(&self, remote_state_vector: Option<&[u8]>) -> Result<Vec<u8>> {
        match remote_state_vector {
            Some(state_vector) => self.encode_diff_v1(state_vector),
            None => Ok(self.encode_state_as_update_v1()),
        }
    }

    pub fn encode_diff_v1(&self, remote_state_vector: &[u8]) -> Result<Vec<u8>> {
        Ok(self.session.encode_diff_v1(remote_state_vector)?)
    }

    pub fn encode_diff(&self, remote_state_vector: &[u8]) -> Result<Vec<u8>> {
        self.encode_diff_v1(remote_state_vector)
    }

    pub fn apply_update_v1(&self, update: &[u8]) -> Result<DeckSnapshot> {
        Ok(self.session.apply_update_v1(update)?)
    }

    pub fn apply_update(&self, update: &[u8]) -> Result<DeckSnapshot> {
        self.apply_update_v1(update)
    }

    pub fn observe_update_v1<F>(&self, callback: F) -> Result<UpdateSubscription>
    where
        F: Fn(UpdateEvent) + 'static,
    {
        Ok(self.session.observe_update_v1(callback)?)
    }

    pub fn undo(&self) -> bool {
        self.session.undo()
    }

    /// Steps through history, returning changed slides; `redo` selects the direction.
    pub fn history_step(&self, redo: bool) -> Result<HistoryReceipt> {
        Ok(self.session.history_step(redo)?)
    }

    pub fn redo(&self) -> bool {
        self.session.redo()
    }

    pub fn can_undo(&self) -> bool {
        self.session.can_undo()
    }

    pub fn can_redo(&self) -> bool {
        self.session.can_redo()
    }

    pub fn add_undo_barrier(&self) {
        self.session.add_undo_barrier();
    }

    pub fn add_undo_boundary(&self) {
        self.add_undo_barrier();
    }

    pub fn undo_capture_mode(&self) -> UndoCaptureMode {
        self.session.undo_capture_mode()
    }

    pub fn set_undo_capture_mode(&self, mode: UndoCaptureMode) {
        self.session.set_undo_capture_mode(mode);
    }
}

/// Exports PPTX bytes as structured content; anchors address the returned snapshot only.
pub fn export_pptx_structured(
    bytes: &[u8],
    options: &PptxExportOptions,
) -> Result<PptxStructuredContent> {
    Ok(pptx_edit::structured::export_pptx_structured(
        bytes, options,
    )?)
}

/// Exports PPTX bytes as Markdown with snapshot anchors.
pub fn export_pptx_markdown(
    bytes: &[u8],
    options: &PptxExportOptions,
) -> Result<PptxMarkdownContent> {
    Ok(pptx_edit::structured::export_pptx_markdown(bytes, options)?)
}

/// Exports PPTX bytes as Markdown using the smaller supplied byte limit.
pub fn export_pptx_markdown_with_options(
    bytes: &[u8],
    options: &PptxExportOptions,
    markdown_options: &PptxMarkdownOptions,
) -> Result<PptxMarkdownContent> {
    Ok(pptx_edit::structured::export_pptx_markdown_with_options(
        bytes,
        options,
        markdown_options,
    )?)
}

/// Renders structured content as Markdown.
pub fn render_pptx_markdown(
    content: &PptxStructuredContent,
    options: &PptxMarkdownOptions,
) -> Result<PptxMarkdownContent> {
    Ok(pptx_edit::structured::render_pptx_markdown(
        content, options,
    )?)
}

/// The stand-in faces a rendered slide drew, with bundled metric-compatible
/// faces reported as such.
pub fn font_substitutions(rendered: &RenderedSlide) -> Vec<FontSubstitution> {
    rendered
        .font_substitutions
        .iter()
        .map(|entry| {
            #[cfg(feature = "fonts")]
            let metric = betteroffice_fonts::resolve_metric_compat_family(&entry.requested_family)
                .is_some_and(|family| family.eq_ignore_ascii_case(&entry.selected_family));
            #[cfg(not(feature = "fonts"))]
            let metric = false;
            FontSubstitution {
                requested: entry.requested_family.clone(),
                used: entry.selected_family.clone(),
                reason: if metric {
                    SubstitutionReason::MetricCompatible
                } else {
                    SubstitutionReason::Fallback
                },
                runs: entry.runs,
            }
        })
        .collect()
}
