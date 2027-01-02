use pptx_edit::links::SlideLinks;
use serde::Serialize;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::rc::Rc;

use crate::float_bits::float_bits;
use crate::{EngineError, engine_error};

/// stage latencies of one slide layout, in milliseconds. the clock comes from
/// the caller, so the ordinary layout path pays no timer calls.
#[cfg_attr(
    feature = "messages",
    derive(hyperfly_core::typed::Encode),
    serde(rename_all = "camelCase")
)]
pub(crate) struct LayoutProfile {
    layout_ms: f64,
    scope_ms: f64,
    serialize_ms: f64,
}

pub struct Renderer {
    renderer: pptx_render::SlideRenderer,
    rendered: HashMap<String, CachedSlide>,
    last_slide: Option<String>,
    active_slide: Option<String>,
    clock: u64,
    font_epoch: u64,
    package_identity: Option<(yrs::Doc, usize)>,
    generation: u64,
    next_token: u64,
    layout_keys: HashMap<String, LayoutKeyRecord>,
    #[cfg(feature = "fonts")]
    embedded_fonts_loaded: bool,
    #[cfg(feature = "fonts")]
    owned_font_families: HashSet<String>,
    #[cfg(feature = "fonts")]
    default_font_requests: HashSet<(String, bool, bool, Vec<String>)>,
    #[cfg(test)]
    layout_count: usize,
    #[cfg(test)]
    key_count: usize,
}

const LAYOUT_CACHE_CAPACITY: usize = 8;

struct CachedSlide {
    key: String,
    rendered: pptx_render::RenderedSlide,
    used: u64,
    validated_at: (Rc<pptx_edit::DocumentVersion>, u64),
}

struct LayoutKeyRecord {
    marks: SlideLinks,
    scope: pptx_edit::SlideScope,
    font_epoch: u64,
    generation: u64,
    validated_version: Rc<pptx_edit::DocumentVersion>,
    token: u64,
}

impl Renderer {
    pub fn new() -> Renderer {
        Self {
            renderer: pptx_render::SlideRenderer::new(),
            rendered: HashMap::new(),
            last_slide: None,
            active_slide: None,
            clock: 0,
            font_epoch: 0,
            package_identity: None,
            generation: 0,
            next_token: 0,
            layout_keys: HashMap::new(),
            #[cfg(feature = "fonts")]
            embedded_fonts_loaded: false,
            #[cfg(feature = "fonts")]
            owned_font_families: HashSet::new(),
            #[cfg(feature = "fonts")]
            default_font_requests: HashSet::new(),
            #[cfg(test)]
            layout_count: 0,
            #[cfg(test)]
            key_count: 0,
        }
    }

    pub fn register_font<'a>(
        &mut self,
        family: &str,
        bold: bool,
        italic: bool,
        bytes: impl Into<std::borrow::Cow<'a, [u8]>>,
    ) -> Result<u32, EngineError> {
        let id = self.install_font(family, bold, italic, bytes)?;
        #[cfg(feature = "fonts")]
        self.owned_font_families
            .insert(family.trim().to_lowercase());
        Ok(id)
    }

    fn install_font<'a>(
        &mut self,
        family: &str,
        bold: bool,
        italic: bool,
        bytes: impl Into<std::borrow::Cow<'a, [u8]>>,
    ) -> Result<u32, EngineError> {
        let id = self
            .renderer
            .register_font(family, bold, italic, bytes)
            .map_err(font_error)?;
        self.font_epoch += 1;
        self.layout_keys.clear();
        self.rendered.clear();
        self.last_slide = None;
        Ok(id)
    }

    pub fn register_fallback_font<'a>(
        &mut self,
        family: &str,
        bold: bool,
        italic: bool,
        bytes: impl Into<std::borrow::Cow<'a, [u8]>>,
    ) -> Result<u32, EngineError> {
        let id = self
            .renderer
            .register_fallback_font(family, bold, italic, bytes)
            .map_err(font_error)?;
        self.font_epoch += 1;
        self.layout_keys.clear();
        self.rendered.clear();
        self.last_slide = None;
        Ok(id)
    }

    /// Registers the deck's embedded faces and the faces `manager` resolves
    /// for what one slide asks for. A family the caller or the deck supplies
    /// keeps its faces first, whatever style the slide asks for.
    #[cfg(feature = "fonts")]
    pub fn register_default_fonts(
        &mut self,
        session: &pptx_edit::DeckSession,
        slide_index: u32,
        manager: &betteroffice_fonts::FontManager,
    ) -> Result<(), EngineError> {
        self.register_embedded_fonts(session);
        let scope = slide_scope(session, slide_index)?;
        let requests = self
            .renderer
            .requested_font_faces_with_scripts(session.package(), std::slice::from_ref(&scope))
            .map_err(engine_error)?;
        for request in requests {
            let key = (
                request.family.trim().to_lowercase(),
                request.bold,
                request.italic,
                request.scripts.clone(),
            );
            if self.default_font_requests.contains(&key) {
                continue;
            }
            let has_primary = self.owned_font_families.contains(&key.0)
                || self
                    .renderer
                    .has_font_face(&request.family, request.bold, request.italic);
            let faces = manager.resolve(
                &request.family,
                request.bold,
                request.italic,
                &request.scripts,
                betteroffice_fonts::LastResortOffice::PowerPoint,
            );
            for (index, face) in faces.into_iter().enumerate() {
                if index == 0 && !has_primary {
                    let bytes = face
                        .load()
                        .map_err(|error| font_unavailable(&face.family, &request.family, error))?;
                    self.install_font(&request.family, request.bold, request.italic, bytes)?;
                } else if !self
                    .renderer
                    .has_fallback_font(&face.family, face.bold, face.italic)
                {
                    let bytes = face
                        .load()
                        .map_err(|error| font_unavailable(&face.family, &request.family, error))?;
                    self.register_fallback_font(&face.family, face.bold, face.italic, bytes)?;
                }
            }
            self.default_font_requests.insert(key);
        }
        Ok(())
    }

    #[cfg(feature = "fonts")]
    fn register_embedded_fonts(&mut self, session: &pptx_edit::DeckSession) {
        if std::mem::replace(&mut self.embedded_fonts_loaded, true) {
            return;
        }
        let package = session.package();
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
            let _ = self.register_font(&font.family, font.bold, font.italic, font.data);
        }
    }

    pub fn save_bytes(&self, session: &pptx_edit::DeckSession) -> Result<Vec<u8>, EngineError> {
        self.renderer.save(session).map_err(engine_error)
    }

    pub fn layout_slide_json(
        &mut self,
        session: &pptx_edit::DeckSession,
        slide_index: u32,
    ) -> Result<String, EngineError> {
        Ok(self
            .layout_slide_timed(session, slide_index, &mut || 0.0, slide_json)?
            .0)
    }

    /// `layout_slide_json` for an export: hit testing keeps the slide it had.
    pub fn export_slide_json(
        &mut self,
        session: &pptx_edit::DeckSession,
        slide_index: u32,
    ) -> Result<String, EngineError> {
        self.keeping_last_slide(|renderer| renderer.layout_slide_json(session, slide_index))
    }

    pub(crate) fn keeping_last_slide<T>(&mut self, run: impl FnOnce(&mut Self) -> T) -> T {
        let last_slide = self.last_slide.clone();
        let result = run(self);
        self.last_slide = last_slide;
        result
    }

    #[cfg(feature = "raster")]
    pub fn layout_for_export(
        &mut self,
        session: &pptx_edit::DeckSession,
        slide_index: u32,
    ) -> Result<(&pptx_render::RenderedSlide, &pptx_render::SlideRenderer), EngineError> {
        let id = self.keeping_last_slide(|renderer| {
            let id = renderer.check_slide(session, slide_index)?;
            renderer.cache_slide(session, &id)?;
            Ok(id)
        })?;
        Ok((&self.rendered[&id].rendered, &self.renderer))
    }

    /// Rasterizes one slide with the faces layout measured with and the deck's
    /// media, leaving hit testing on the slide it had.
    #[cfg(feature = "raster")]
    pub fn render_png(
        &mut self,
        session: &pptx_edit::DeckSession,
        slide_index: u32,
        options: &pptx_raster::RenderOptions,
    ) -> Result<pptx_raster::RenderedSlide, EngineError> {
        let (rendered, renderer) = self.layout_for_export(session, slide_index)?;
        let display_list = &rendered.display_list;
        let mut assets = Vec::new();
        collect_assets(&display_list.primitives, &mut assets);
        let media: Vec<(String, Vec<u8>)> = assets
            .into_iter()
            .filter_map(|asset| session.media_bytes(&asset).ok().map(|bytes| (asset, bytes)))
            .collect();
        let images: pptx_raster::AssetMap<'_> = media
            .iter()
            .map(|(asset, bytes)| (asset.as_str(), bytes.as_slice()))
            .collect();
        let resources = pptx_raster::RenderResources::new(renderer.fonts(), &images)
            .with_label_font(renderer.fallback_font());
        pptx_raster::render_slide(display_list, &resources, options).map_err(engine_error)
    }

    /// Enables browser metrics for uncovered characters. Off by default.
    pub fn set_browser_coverage_fallback(&mut self, enabled: bool) {
        if self.renderer.set_browser_coverage_fallback(enabled) {
            self.font_epoch += 1;
            self.layout_keys.clear();
            self.rendered.clear();
            self.last_slide = None;
        }
    }

    /// A superset of layout's requested faces, including faces skipped by shape or operation
    /// budgets or chart labels with no room.
    pub(crate) fn requested_font_faces(
        &self,
        session: &pptx_edit::DeckSession,
        slide_id: Option<&str>,
    ) -> Result<Vec<pptx_render::RequestedFontFace>, EngineError> {
        let ids = session.slide_ids().map_err(engine_error)?;
        let indices = match slide_id {
            Some(id) => vec![
                ids.iter()
                    .position(|candidate| candidate == id)
                    .ok_or_else(|| {
                        engine_error(pptx_edit::EditError::SlideNotFound(id.to_owned()))
                    })?,
            ],
            None => (0..ids.len()).collect(),
        };
        let scopes = indices
            .into_iter()
            .map(|index| slide_scope(session, index as u32))
            .collect::<Result<Vec<_>, _>>()?;
        self.renderer
            .requested_font_faces_with_scripts(session.package(), &scopes)
            .map_err(engine_error)
    }

    pub fn requested_font_faces_json(
        &self,
        session: &pptx_edit::DeckSession,
        slide_id: Option<&str>,
    ) -> Result<String, EngineError> {
        #[derive(Serialize)]
        struct RequestedFaces {
            faces: Vec<pptx_render::RequestedFontFace>,
        }
        let faces = self.requested_font_faces(session, slide_id)?;
        serde_json::to_string(&RequestedFaces { faces }).map_err(engine_error)
    }

    /// `layoutSlideJson` with its stages timed, returned as
    /// `{"layout": ..., "profile": {"scopeMs", "layoutMs", "serializeMs"}}`.
    pub fn layout_slide_profiled_json(
        &mut self,
        session: &pptx_edit::DeckSession,
        slide_index: u32,
        now: &mut impl FnMut() -> f64,
    ) -> Result<String, EngineError> {
        let (json, profile) = self.layout_slide_timed(session, slide_index, now, slide_json)?;
        let profile = serde_json::json!({
            "scopeMs": profile.scope_ms,
            "layoutMs": profile.layout_ms,
            "serializeMs": profile.serialize_ms,
        });
        Ok(format!("{{\"layout\":{json},\"profile\":{profile}}}"))
    }

    pub(crate) fn hit_test(&self, x: f32, y: f32) -> Option<pptx_render::HitTestResult> {
        self.last_slide
            .as_ref()
            .and_then(|id| self.rendered.get(id))
            .and_then(|cached| cached.rendered.hit_test(x, y))
    }

    /// The pictures on the slide laid out last.
    pub fn shown_pictures(&self) -> Vec<String> {
        self.last_slide
            .as_ref()
            .and_then(|id| self.rendered.get(id))
            .map(|cached| cached.rendered.display_list.asset_ids())
            .unwrap_or_default()
            .into_iter()
            .map(str::to_owned)
            .collect()
    }

    pub fn hit_test_json(&self, x: f32, y: f32) -> Result<String, EngineError> {
        serde_json::to_string(&self.hit_test(x, y)).map_err(engine_error)
    }

    pub fn set_active_slide(
        &mut self,
        session: &pptx_edit::DeckSession,
        id: &str,
        key: &str,
    ) -> bool {
        self.sync_package(session);
        let version = session.version();
        self.active_slide = Some(id.to_owned());
        let current = self.layout_keys.get(id).is_some_and(|record| {
            record.generation == self.generation
                && record.font_epoch == self.font_epoch
                && record.validated_version.as_ref() == &version
                && record.token.to_string() == key
        }) && self
            .rendered
            .get(id)
            .is_some_and(|cached| cached.key == key);
        self.last_slide = current.then(|| id.to_owned());
        current
    }

    /// The deck, and the key of each slide's layout by the slide's id.
    pub(crate) fn snapshot_with_layout_keys(
        &mut self,
        session: &pptx_edit::DeckSession,
    ) -> Result<(pptx_edit::DeckSnapshot, BTreeMap<String, String>), EngineError> {
        let version = Rc::new(session.version());
        let snapshot = session.snapshot().map_err(engine_error)?;
        self.sync_package(session);
        let mut keys = BTreeMap::new();
        let slide_part_paths = snapshot.link_part_paths(session.package());
        for (index, slide) in snapshot.slides.iter().enumerate() {
            let marks = session.slide_links(slide).map_err(engine_error)?;
            let key = self.slide_key(
                &version,
                slide,
                index,
                snapshot.width_emu,
                snapshot.height_emu,
                if pptx_edit::paragraph::slide_link_dependencies(session.package(), slide, &marks) {
                    &slide_part_paths
                } else {
                    &[]
                },
                &marks,
            );
            keys.insert(slide.id.clone(), key);
        }
        self.rendered.retain(|id, _| keys.contains_key(id));
        self.layout_keys.retain(|id, _| keys.contains_key(id));
        Ok((snapshot, keys))
    }

    pub fn snapshot_with_layout_keys_json(
        &mut self,
        session: &pptx_edit::DeckSession,
    ) -> Result<String, EngineError> {
        let (snapshot, keys) = self.snapshot_with_layout_keys(session)?;
        #[derive(serde::Serialize)]
        struct LayoutSnapshot {
            snapshot: pptx_edit::DeckSnapshot,
            keys: BTreeMap<String, String>,
        }
        serde_json::to_string(&LayoutSnapshot { snapshot, keys }).map_err(engine_error)
    }

    pub fn slide_layout_key(
        &mut self,
        session: &pptx_edit::DeckSession,
        slide_index: u32,
    ) -> Result<String, EngineError> {
        let id = self.check_slide(session, slide_index)?;
        Ok(self.layout_keys[&id].token.to_string())
    }

    pub(crate) fn hit_test_slide(
        &mut self,
        session: &pptx_edit::DeckSession,
        id: &str,
        x: f32,
        y: f32,
    ) -> Result<Option<pptx_render::HitTestResult>, EngineError> {
        let version = session.version();
        self.sync_package(session);
        let current = self.rendered.get(id).is_some_and(|cached| {
            *cached.validated_at.0 == version && cached.validated_at.1 == self.font_epoch
        });
        if !current {
            let index = session
                .slide_ids()
                .map_err(engine_error)?
                .iter()
                .position(|slide| slide == id);
            let Some(index) = index else {
                return Ok(None);
            };
            if self.check_slide(session, index as u32)? != id {
                return Ok(None);
            }
            self.cache_slide(session, id)?;
        }
        self.clock += 1;
        self.last_slide = Some(id.to_owned());
        let cached = self.rendered.get_mut(id).expect("layout cached the slide");
        cached.used = self.clock;
        Ok(cached.rendered.hit_test(x, y))
    }

    pub fn hit_test_slide_json(
        &mut self,
        session: &pptx_edit::DeckSession,
        id: &str,
        x: f32,
        y: f32,
    ) -> Result<String, EngineError> {
        serde_json::to_string(&self.hit_test_slide(session, id, x, y)?).map_err(engine_error)
    }

    pub(crate) fn proposal_slide(
        &self,
        session: &pptx_edit::DeckSession,
        id: &str,
        slide_index: u32,
    ) -> Result<pptx_render::SurfaceDisplayList, EngineError> {
        let preview = session.proposal_preview_session(id).map_err(engine_error)?;
        let scope = slide_scope(&preview, slide_index)?;
        let rendered = self
            .renderer
            .layout_scoped_slide_with_links(
                preview.package(),
                &scope,
                &preview.slide_links(&scope.slide).map_err(engine_error)?,
            )
            .map_err(engine_error)?;
        Ok(rendered.display_list)
    }

    pub fn layout_proposal_slide_json(
        &self,
        session: &pptx_edit::DeckSession,
        id: &str,
        slide_index: u32,
    ) -> Result<String, EngineError> {
        slide_json(&self.proposal_slide(session, id, slide_index)?)
    }

    pub fn layout_proposal_diff_slide_by_id_json(
        &self,
        session: &pptx_edit::DeckSession,
        id: &str,
        slide_id: &str,
    ) -> Result<String, EngineError> {
        let preview = session
            .preview_proposal_diff_slide_by_id(id, slide_id)
            .map_err(engine_error)?;
        let rendered = self
            .renderer
            .layout_scoped_slide(session.package(), &preview.scope)
            .map_err(engine_error)?;
        serde_json::to_string(&pptx_render::ProposalDiffSlide {
            proposal: preview.proposal,
            snapshot: preview.snapshot,
            text_changes: preview.text_changes,
            shape_changes: preview.shape_changes,
            frame: rendered.display_list,
        })
        .map_err(engine_error)
    }

    pub fn layout_proposal_diff_slide_json(
        &self,
        session: &pptx_edit::DeckSession,
        id: &str,
        slide_index: u32,
    ) -> Result<String, EngineError> {
        let preview = session
            .preview_proposal_diff_slide(id, slide_index as usize)
            .map_err(|error| match error {
                pptx_edit::ProposalError::Edit(pptx_edit::EditError::OutOfBounds { .. }) => {
                    engine_error(pptx_render::RenderError::SlideNotFound(
                        slide_index as usize,
                    ))
                }
                error => engine_error(error),
            })?;
        let rendered = self
            .renderer
            .layout_scoped_slide(session.package(), &preview.scope)
            .map_err(engine_error)?;
        serde_json::to_string(&pptx_render::ProposalDiffSlide {
            proposal: preview.proposal,
            snapshot: preview.snapshot,
            text_changes: preview.text_changes,
            shape_changes: preview.shape_changes,
            frame: rendered.display_list,
        })
        .map_err(engine_error)
    }

    pub(crate) fn shape_rect_preview(
        &self,
        session: &pptx_edit::DeckSession,
        slide_id: &str,
        shape_id: &str,
        rect: pptx_edit::ShapeRect,
    ) -> Result<pptx_render::SurfaceDisplayList, EngineError> {
        const MAX_GEOMETRY: i64 = 1_000_000_000_000_000;
        if rect.width <= 0
            || rect.height <= 0
            || [rect.x, rect.y, rect.width, rect.height]
                .into_iter()
                .any(|value| value.unsigned_abs() > MAX_GEOMETRY as u64)
        {
            return Err(EngineError::message("invalid shape rectangle"));
        }
        let slide_index = session
            .slide_ids()
            .map_err(engine_error)?
            .iter()
            .position(|id| id == slide_id)
            .ok_or_else(|| EngineError::message("shape preview slide is unavailable"))?;
        let mut scope = session.slide_scope(slide_index).map_err(engine_error)?;
        let shape = scope
            .slide
            .shapes
            .iter_mut()
            .find(|shape| shape.id == shape_id)
            .ok_or_else(|| EngineError::message("shape preview target is unavailable"))?;
        shape.x = rect.x;
        shape.y = rect.y;
        shape.width = rect.width;
        shape.height = rect.height;
        let rendered = self
            .renderer
            .layout_scoped_slide_with_links(
                session.package(),
                &scope,
                &session.slide_links(&scope.slide).map_err(engine_error)?,
            )
            .map_err(engine_error)?;
        Ok(rendered.display_list)
    }

    pub fn preview_shape_rect_json(
        &self,
        session: &pptx_edit::DeckSession,
        slide_id: &str,
        shape_id: &str,
        rect: pptx_edit::ShapeRect,
    ) -> Result<String, EngineError> {
        slide_json(&self.shape_rect_preview(session, slide_id, shape_id, rect)?)
    }
}

impl Renderer {
    /// Forgets slides the deck no longer has, but never the slide `checked`.
    fn prune_layout_keys(
        &mut self,
        session: &pptx_edit::DeckSession,
        checked: &str,
    ) -> Result<(), EngineError> {
        if self.layout_keys.len() > 256 {
            let ids = session.slide_ids().map_err(engine_error)?;
            if self.layout_keys.len() > 256.max(ids.len().saturating_mul(2)) {
                let live: HashSet<_> = ids.into_iter().collect();
                self.layout_keys
                    .retain(|id, _| live.contains(id) || id == checked);
            }
        }
        Ok(())
    }

    /// Whether what is cached belongs to this deck.
    fn is_of(&self, session: &pptx_edit::DeckSession) -> bool {
        self.package_identity
            .as_ref()
            .is_some_and(|(doc, package)| {
                yrs::Doc::ptr_eq(doc, session.yrs_doc()) && *package == address(session)
            })
    }

    fn sync_package(&mut self, session: &pptx_edit::DeckSession) {
        if !self.is_of(session) {
            self.package_identity = Some((session.yrs_doc().clone(), address(session)));
            self.generation = self
                .generation
                .checked_add(1)
                .expect("generation exhausted");
            self.layout_keys.clear();
            self.rendered.clear();
            self.last_slide = None;
        }
    }

    #[allow(clippy::too_many_arguments)]
    fn slide_key(
        &mut self,
        version: &Rc<pptx_edit::DocumentVersion>,
        slide: &pptx_edit::SlideSnapshot,
        index: usize,
        width: i64,
        height: i64,
        slide_part_paths: &[Option<String>],
        marks: &SlideLinks,
    ) -> String {
        if let Some(record) = self.layout_keys.get_mut(&slide.id)
            && record.generation == self.generation
            && record.font_epoch == self.font_epoch
            && (record.validated_version == *version
                || (record.marks == *marks
                    && record.scope.slide == *slide
                    && record.scope.index == index
                    && record.scope.width_emu == width
                    && record.scope.height_emu == height
                    && record.scope.slide_part_paths == slide_part_paths
                    && float_bits(&record.scope.slide) == float_bits(slide)))
        {
            if record.validated_version != *version {
                record.validated_version = Rc::clone(version);
            }
            let key = record.token.to_string();
            if let Some(cached) = self.rendered.get_mut(&slide.id)
                && cached.key == key
            {
                cached.validated_at = (Rc::clone(version), self.font_epoch);
            }
            return key;
        }
        self.next_token = self
            .next_token
            .checked_add(1)
            .expect("layout token exhausted");
        #[cfg(test)]
        {
            self.key_count += 1;
        }
        self.layout_keys.insert(
            slide.id.clone(),
            LayoutKeyRecord {
                marks: marks.clone(),
                scope: pptx_edit::SlideScope {
                    slide: slide.clone(),
                    index,
                    width_emu: width,
                    height_emu: height,
                    slide_part_paths: slide_part_paths.to_vec(),
                },
                font_epoch: self.font_epoch,
                generation: self.generation,
                validated_version: Rc::clone(version),
                token: self.next_token,
            },
        );
        self.next_token.to_string()
    }

    /// Brings the record of the slide at `slide_index` up to date and returns the slide's id.
    ///
    /// Every committed change makes a new version, so a slide checked at this one is not read
    /// again.
    fn check_slide(
        &mut self,
        session: &pptx_edit::DeckSession,
        slide_index: u32,
    ) -> Result<String, EngineError> {
        let version = Rc::new(session.version());
        let checked = self.layout_keys.iter().find(|(_, record)| {
            record.scope.index == slide_index as usize
                && record.font_epoch == self.font_epoch
                && record.generation == self.generation
                && record.validated_version == version
        });
        if let Some((id, _)) = checked
            && self.is_of(session)
        {
            return Ok(id.clone());
        }
        let scope = slide_scope(session, slide_index)?;
        let marks = session.slide_links(&scope.slide).map_err(engine_error)?;
        self.sync_package(session);
        self.slide_key(
            &version,
            &scope.slide,
            scope.index,
            scope.width_emu,
            scope.height_emu,
            &scope.slide_part_paths,
            &marks,
        );
        self.prune_layout_keys(session, &scope.slide.id)?;
        Ok(scope.slide.id)
    }

    /// Lays out the slide that [`Renderer::check_slide`] returned, unless its layout is cached.
    fn cache_slide(
        &mut self,
        session: &pptx_edit::DeckSession,
        id: &str,
    ) -> Result<(), EngineError> {
        let record = &self.layout_keys[id];
        let key = record.token.to_string();
        let version = Rc::clone(&record.validated_version);
        self.clock += 1;
        if self.rendered.get(id).is_none_or(|cached| cached.key != key) {
            let rendered = self
                .renderer
                .layout_scoped_slide_with_links(session.package(), &record.scope, &record.marks)
                .map_err(engine_error)?;
            #[cfg(test)]
            {
                self.layout_count += 1;
            }
            self.rendered.insert(
                id.to_owned(),
                CachedSlide {
                    key,
                    rendered,
                    used: self.clock,
                    validated_at: (Rc::clone(&version), self.font_epoch),
                },
            );
        }
        let cached = self.rendered.get_mut(id).unwrap();
        cached.used = self.clock;
        cached.validated_at = (version, self.font_epoch);
        let previous = self.last_slide.replace(id.to_owned());
        while self.rendered.len() > LAYOUT_CACHE_CAPACITY {
            let oldest = self
                .rendered
                .iter()
                .filter(|(candidate, _)| {
                    Some(*candidate) != self.active_slide.as_ref()
                        && Some(*candidate) != previous.as_ref()
                        && candidate.as_str() != id
                })
                .min_by_key(|(_, cached)| cached.used)
                .map(|(id, _)| id.clone())
                .unwrap();
            self.rendered.remove(&oldest);
        }
        Ok(())
    }

    /// Lays the slide out and gives it in the form `write` makes.
    pub(crate) fn layout_slide_timed<T>(
        &mut self,
        session: &pptx_edit::DeckSession,
        slide_index: u32,
        now: &mut impl FnMut() -> f64,
        write: impl FnOnce(&pptx_render::SurfaceDisplayList) -> Result<T, EngineError>,
    ) -> Result<(T, LayoutProfile), EngineError> {
        let started = now();
        let id = self.check_slide(session, slide_index)?;
        let scoped = now();
        self.cache_slide(session, &id)?;
        let laid_out = now();
        let written = write(&self.rendered[&id].rendered.display_list)?;
        let serialized = now();
        Ok((
            written,
            LayoutProfile {
                scope_ms: scoped - started,
                layout_ms: laid_out - scoped,
                serialize_ms: serialized - laid_out,
            },
        ))
    }
}

fn address(session: &pptx_edit::DeckSession) -> usize {
    session.package() as *const pptx_parse::PptxPackage as usize
}

fn slide_json(slide: &pptx_render::SurfaceDisplayList) -> Result<String, EngineError> {
    serde_json::to_string(slide).map_err(engine_error)
}

#[cfg(feature = "raster")]
fn collect_assets(primitives: &[pptx_render::Primitive], assets: &mut Vec<String>) {
    for primitive in primitives {
        match primitive {
            pptx_render::Primitive::Image {
                asset_id: Some(asset),
                ..
            } if !assets.contains(asset) => assets.push(asset.clone()),
            pptx_render::Primitive::Chart { primitives, .. }
            | pptx_render::Primitive::Table { primitives, .. } => {
                collect_assets(primitives, assets)
            }
            _ => {}
        }
    }
}

impl Default for Renderer {
    fn default() -> Self {
        Self::new()
    }
}

/// A bundled face the slide needs that could not load, named as the PNG export reports it.
#[cfg(feature = "fonts")]
fn font_unavailable(face: &str, family: &str, error: impl std::fmt::Display) -> EngineError {
    EngineError::message(format!(
        "png-font-unavailable: {face} for {family} could not load: {error}"
    ))
}

fn font_error(error: pptx_render::RenderError) -> EngineError {
    match error {
        pptx_render::RenderError::ResourceLimit(_) => {
            EngineError::resource_limit(error.to_string())
        }
        error => engine_error(error),
    }
}

fn slide_scope(
    session: &pptx_edit::DeckSession,
    slide_index: u32,
) -> Result<pptx_edit::SlideScope, EngineError> {
    session
        .slide_scope(slide_index as usize)
        .map_err(|error| match error {
            pptx_edit::EditError::OutOfBounds { .. } => engine_error(
                pptx_render::RenderError::SlideNotFound(slide_index as usize),
            ),
            error => engine_error(error),
        })
}

#[cfg(test)]
mod requested_fonts_tests;

#[cfg(test)]
mod tests {
    use super::*;
    use pptx_edit::test_counters::take_slides_read;
    use pptx_edit::{EditCtx, SlideScope, TextStyle};
    use yrs::{Map, ReadTxn, Transact};

    const DECK: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
    const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

    #[allow(dead_code)]
    mod link_fixture {
        include!("../../pptx-parse/tests/support/header_footer.rs");
    }

    #[test]
    fn shape_rect_preview_reflows_text_without_changing_session_state() {
        let session = pptx_edit::DeckSession::open(DECK, 934).unwrap();
        let slide_id = session.slide_ids().unwrap()[0].clone();
        let shape = session
            .add_text_box(
                &EditCtx::local("test"),
                &slide_id,
                &pptx_edit::ShapeDraft {
                    name: "Preview text".to_owned(),
                    rect: pptx_edit::ShapeRect {
                        x: 100_000,
                        y: 100_000,
                        width: 5_000_000,
                        height: 3_000_000,
                    },
                    text: "one two three four five six seven eight nine ten".to_owned(),
                    style: TextStyle {
                        font_family: Some("Liberation Sans".to_owned()),
                        font_size_pt: Some(24.0),
                        ..TextStyle::default()
                    },
                    text_anchor: None,
                    autofit: None,
                    text_insets: None,
                },
            )
            .unwrap();
        let version = session.version();
        let state_vector = session.encode_state_vector_v1();
        let snapshot = session.snapshot().unwrap();
        let can_undo = session.can_undo();
        let mut renderer = Renderer::new();
        renderer
            .register_font("Liberation Sans", false, false, FONT)
            .unwrap();
        let preview = |x, y, width| {
            let json = renderer
                .preview_shape_rect_json(
                    &session,
                    &slide_id,
                    &shape.shape_id,
                    pptx_edit::ShapeRect {
                        x,
                        y,
                        width,
                        height: 3_000_000,
                    },
                )
                .unwrap();
            let list: pptx_render::SurfaceDisplayList = serde_json::from_str(&json).unwrap();
            list.primitives
                .iter()
                .filter_map(|primitive| match primitive {
                    pptx_render::Primitive::TextBox {
                        shape_id: Some(id),
                        x,
                        y,
                        lines,
                        ..
                    } if id == &shape.shape_id => Some((lines.len(), (*x, *y))),
                    _ => None,
                })
                .next()
                .unwrap()
        };
        let narrow = preview(600_000, 700_000, 1_200_000);
        let wide = preview(100_000, 100_000, 5_000_000);
        assert!(narrow.0 > wide.0);
        assert_ne!(narrow.1, wide.1);
        assert_eq!(session.version(), version);
        assert_eq!(session.encode_state_vector_v1(), state_vector);
        assert_eq!(session.snapshot().unwrap(), snapshot);
        assert_eq!(session.can_undo(), can_undo);
    }

    #[test]
    fn shape_rect_preview_refuses_grouped_children() {
        let child = link_fixture::placeholder(2, "body", "<a:p/>", false);
        let group = link_fixture::group(&child);
        let source = link_fixture::deck(&[(&group, false)], "", "", "", None);
        let session = pptx_edit::DeckSession::open(&source, 934).unwrap();
        let slide = session.slide_scope(0).unwrap().slide;
        let child_id = &slide.shapes[0].children[0].id;
        let rect = pptx_edit::ShapeRect {
            width: 100_000,
            height: 100_000,
            ..Default::default()
        };
        let preview = Renderer::new().preview_shape_rect_json(&session, &slide.id, child_id, rect);
        assert!(preview.is_err());
    }

    #[test]
    fn changing_only_the_link_invalidates_layout() {
        let shape = link_fixture::placeholder(
            2,
            "body",
            r#"<a:p><a:r><a:rPr><a:hlinkClick action="ppaction://hlinkshowjump?jump=nextslide"/></a:rPr><a:t>Go</a:t></a:r></a:p>"#,
            false,
        )
        .replace(
            "<p:spPr/>",
            r#"<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="8000000" cy="4000000"/></a:xfrm></p:spPr>"#,
        );
        let source = link_fixture::deck(&[(&shape, false)], "", "", "", None);
        let session = pptx_edit::DeckSession::open(&source, 935).unwrap();
        let mut renderer = Renderer::new();
        renderer.register_font("Arial", false, false, FONT).unwrap();
        let before = session.snapshot().unwrap();
        let id = &before.slides[0].shapes[0].text_stories[0].id;
        let linked = renderer.layout_slide_json(&session, 0).unwrap();
        assert!(linked.contains(r#""jump":"next""#));
        let key = renderer.slide_layout_key(&session, 0).unwrap();
        let ctx = EditCtx::local("test");
        session.delete_text(&ctx, id, 0, 2).unwrap();
        session
            .insert_text(&ctx, id, 0, "Go", &TextStyle::default())
            .unwrap();
        assert_eq!(session.snapshot().unwrap(), before);
        assert_ne!(renderer.slide_layout_key(&session, 0).unwrap(), key);
        let plain = renderer.layout_slide_json(&session, 0).unwrap();
        assert!(!plain.contains(r#""jump":"next""#));
    }

    fn deck_with_internal_link() -> pptx_edit::DeckSession {
        let shape = |paragraphs: &str| {
            link_fixture::placeholder(2, "body", paragraphs, false).replace(
                "<p:spPr/>",
                r#"<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="8000000" cy="4000000"/></a:xfrm></p:spPr>"#,
            )
        };
        let plain = shape(&link_fixture::text("Plain slide"));
        let linked = shape(
            r#"<a:p><a:r><a:rPr><a:hlinkClick r:id="jump" action="ppaction://hlinksldjump"/></a:rPr><a:t>Third slide</a:t></a:r></a:p>"#,
        );
        let source = link_fixture::deck(
            &[(&plain, false), (&linked, false), ("", false)],
            "",
            "",
            "",
            None,
        );
        let mut parts = ooxml_opc::unzip_parts(&source).unwrap();
        let (_, xml) = parts
            .iter_mut()
            .find(|(path, _)| path == "ppt/slides/_rels/slide2.xml.rels")
            .unwrap();
        *xml = String::from_utf8(xml.clone()).unwrap().replace(
            "</Relationships>",
            r#"<Relationship Id="jump" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide3.xml"/></Relationships>"#,
        ).into_bytes();
        pptx_edit::DeckSession::open(&ooxml_opc::rezip_parts(&parts).unwrap(), 924).unwrap()
    }

    fn linked_slide_target(
        renderer: &mut Renderer,
        session: &pptx_edit::DeckSession,
    ) -> serde_json::Value {
        let list: serde_json::Value =
            serde_json::from_str(&renderer.layout_slide_json(session, 1).unwrap()).unwrap();
        let paragraph = list["primitives"]
            .as_array()
            .unwrap()
            .iter()
            .find_map(|primitive| primitive.get("paragraphs")?.as_array()?.first())
            .unwrap();
        paragraph["links"][0]["target"].clone()
    }

    #[test]
    fn only_internal_slide_links_depend_on_deck_order() {
        let session = deck_with_internal_link();
        let context = EditCtx::local("test");
        let ids = session.slide_ids().unwrap();
        let mut renderer = Renderer::new();
        renderer.register_font("Arial", false, false, FONT).unwrap();
        renderer.layout_slide_json(&session, 0).unwrap();
        renderer.layout_slide_json(&session, 1).unwrap();
        let plain_key = renderer.slide_layout_key(&session, 0).unwrap();
        assert!(session.slide_scope(0).unwrap().slide_part_paths.is_empty());
        assert_eq!(session.slide_scope(1).unwrap().slide_part_paths.len(), 3);

        session.insert_slide(&context, 3, None).unwrap();
        let layouts = renderer.layout_count;
        assert_eq!(renderer.slide_layout_key(&session, 0).unwrap(), plain_key);
        renderer.layout_slide_json(&session, 0).unwrap();
        assert_eq!(renderer.layout_count, layouts);
        let linked_key = renderer.slide_layout_key(&session, 1).unwrap();
        let snapshot: serde_json::Value =
            serde_json::from_str(&renderer.snapshot_with_layout_keys_json(&session).unwrap())
                .unwrap();
        assert_eq!(snapshot["keys"][&ids[0]], plain_key);
        assert_eq!(snapshot["keys"][&ids[1]], linked_key);

        session.move_slide(&context, &ids[2], 3).unwrap();
        assert_eq!(renderer.slide_layout_key(&session, 0).unwrap(), plain_key);
        assert_ne!(renderer.slide_layout_key(&session, 1).unwrap(), linked_key);
        assert_eq!(
            linked_slide_target(&mut renderer, &session),
            serde_json::json!({ "kind": "slide", "index": 3 })
        );
        let snapshot: serde_json::Value =
            serde_json::from_str(&renderer.snapshot_with_layout_keys_json(&session).unwrap())
                .unwrap();
        assert_eq!(snapshot["keys"][&ids[0]], plain_key);
        assert_ne!(snapshot["keys"][&ids[1]], linked_key);
    }

    #[test]
    fn linked_slide_redraws_after_copy_swap_delete_and_undo() {
        let session = deck_with_internal_link();
        let ids = session.slide_ids().unwrap();
        let context = EditCtx::local("test");
        let mut renderer = Renderer::new();
        renderer.register_font("Arial", false, false, FONT).unwrap();
        let mut check = |index: u64, saves_alike: bool| {
            let layouts = renderer.layout_count;
            let snapshot: serde_json::Value =
                serde_json::from_str(&renderer.snapshot_with_layout_keys_json(&session).unwrap())
                    .unwrap();
            let key = renderer.slide_layout_key(&session, 1).unwrap();
            assert_eq!(snapshot["keys"][&ids[1]], key);
            let target = linked_slide_target(&mut renderer, &session);
            assert_eq!(renderer.layout_count, layouts + 1);
            assert_eq!(target["index"], index);
            if !saves_alike {
                return;
            }
            let saved = pptx_edit::DeckSession::open(&session.save().unwrap(), 925).unwrap();
            let mut fresh = Renderer::new();
            fresh.register_font("Arial", false, false, FONT).unwrap();
            assert_eq!(target, linked_slide_target(&mut fresh, &saved));
        };
        check(2, true);
        let copy = session.duplicate_slide(&context, &ids[2], 3).unwrap();
        check(2, true);
        session.move_slide(&context, &copy.slide_id, 2).unwrap();
        check(3, true);
        session.add_undo_barrier();
        session.delete_slide(&context, &ids[2]).unwrap();
        check(2, false);
        assert!(session.undo());
        check(3, true);
    }

    fn key(
        renderer: &mut Renderer,
        session: &pptx_edit::DeckSession,
        scope: &SlideScope,
    ) -> String {
        renderer.sync_package(session);
        renderer.slide_key(
            &Rc::new(session.version()),
            &scope.slide,
            scope.index,
            scope.width_emu,
            scope.height_emu,
            &scope.slide_part_paths,
            &session.slide_links(&scope.slide).unwrap(),
        )
    }

    fn layout_input_oracle(scope: &SlideScope, generation: u64, font_epoch: u64) -> String {
        serde_json::to_string(&(scope, generation, font_epoch)).unwrap()
    }

    fn assert_key_oracles(
        renderer: &mut Renderer,
        document: &pptx_edit::DeckSession,
        seen: &mut HashMap<(u64, String), String>,
        previous: &mut HashMap<String, (String, String)>,
    ) {
        let session = &document;
        for index in 0..session.slide_ids().unwrap().len() {
            let scope = session.slide_scope(index).unwrap();
            let token = renderer.slide_layout_key(document, index as u32).unwrap();
            let oracle = layout_input_oracle(&scope, renderer.generation, renderer.font_epoch);
            if let Some(known) = seen.insert((renderer.generation, token.clone()), oracle.clone()) {
                assert_eq!(known, oracle, "{}", scope.slide.id);
            }
            if let Some((previous_token, previous_oracle)) =
                previous.insert(scope.slide.id.clone(), (token.clone(), oracle.clone()))
            {
                assert_eq!(
                    previous_token == token,
                    previous_oracle == oracle,
                    "{}",
                    scope.slide.id
                );
            }
        }
    }

    #[cfg(feature = "raster")]
    #[test]
    fn native_png_renders_the_export_slide_and_keeps_the_hit_test_slide() {
        let document = pptx_edit::DeckSession::open(DECK, 915).unwrap();
        let mut renderer = Renderer::new();
        renderer.register_font("Test", false, false, FONT).unwrap();
        renderer.layout_slide_json(&document, 0).unwrap();
        let shown = renderer.last_slide.clone();
        let options = pptx_raster::RenderOptions {
            scale: 2.0,
            ..Default::default()
        };
        let rendered = renderer.render_png(&document, 1, &options).unwrap();
        assert_eq!(renderer.last_slide, shown);
        assert_eq!(&rendered.bytes[..8], b"\x89PNG\r\n\x1a\n");
        let list: serde_json::Value =
            serde_json::from_str(&renderer.export_slide_json(&document, 1).unwrap()).unwrap();
        let width = u32::from_be_bytes(rendered.bytes[16..20].try_into().unwrap());
        assert_eq!(
            width,
            (list["width"].as_f64().unwrap() as f32 * 2.0).ceil() as u32
        );
    }

    #[test]
    fn export_layout_keeps_the_hit_test_slide() {
        let document = pptx_edit::DeckSession::open(DECK, 914).unwrap();
        let mut renderer = Renderer::new();
        renderer.register_font("Test", false, false, FONT).unwrap();
        assert!(document.slide_ids().unwrap().len() > 1);
        renderer.layout_slide_json(&document, 0).unwrap();
        let shown = renderer.last_slide.clone();
        let exported = renderer.export_slide_json(&document, 1).unwrap();
        assert_eq!(renderer.last_slide, shown);
        assert_eq!(exported, renderer.layout_slide_json(&document, 1).unwrap());
        assert_ne!(renderer.last_slide, shown);
    }

    #[cfg(feature = "fonts")]
    #[test]
    fn default_fonts_name_the_face_that_cannot_load() {
        let empty =
            std::env::temp_dir().join(format!("pptx-engine-no-packs-{}", std::process::id()));
        std::fs::create_dir_all(&empty).unwrap();
        let manager = betteroffice_fonts::FontManager::new(
            &betteroffice_fonts::FontSource::Bundled(betteroffice_fonts::BundledFontOptions {
                packs: vec![betteroffice_fonts::FontPack::Latin],
                base_url: Some(empty.clone()),
            }),
            betteroffice_fonts::FontLoading::OnDemand,
        )
        .unwrap();
        let document = pptx_edit::DeckSession::open(DECK, 917).unwrap();
        let mut renderer = Renderer::new();
        let error = renderer
            .register_default_fonts(&document, 0, &manager)
            .unwrap_err();
        let _ = std::fs::remove_dir_all(&empty);
        assert!(
            error.message.starts_with("png-font-unavailable: ")
                && error.message.contains(" could not load: "),
            "{}",
            error.message
        );
    }

    #[test]
    fn exports_keep_the_hit_test_slide_laid_out() {
        let document = pptx_edit::DeckSession::open(DECK, 916).unwrap();
        let context = EditCtx::local("test");
        let mut renderer = Renderer::new();
        renderer.register_font("Test", false, false, FONT).unwrap();
        while document.slide_ids().unwrap().len() <= LAYOUT_CACHE_CAPACITY + 1 {
            let count = document.slide_ids().unwrap().len() as u32;
            document.insert_slide(&context, count, None).unwrap();
        }
        let shown = serde_json::from_str::<serde_json::Value>(
            &renderer.layout_slide_json(&document, 0).unwrap(),
        )
        .unwrap();
        let hit = renderer
            .hit_test_json(
                shown["width"].as_f64().unwrap() as f32 / 2.0,
                shown["height"].as_f64().unwrap() as f32 / 2.0,
            )
            .unwrap();
        let count = document.slide_ids().unwrap().len() as u32;
        for slide in 1..count {
            renderer.export_slide_json(&document, slide).unwrap();
        }
        assert!(renderer.rendered.len() <= LAYOUT_CACHE_CAPACITY);
        assert!(
            renderer
                .rendered
                .contains_key(renderer.last_slide.as_ref().unwrap())
        );
        assert_eq!(
            renderer
                .hit_test_json(
                    shown["width"].as_f64().unwrap() as f32 / 2.0,
                    shown["height"].as_f64().unwrap() as f32 / 2.0
                )
                .unwrap(),
            hit
        );
    }

    #[test]
    fn public_layout_prunes_keys_during_slide_churn() {
        let document = pptx_edit::DeckSession::open(DECK, 913).unwrap();
        let session = &document;
        let context = EditCtx::local("test");
        let mut renderer = Renderer::new();
        renderer
            .register_fallback_font("Fallback", false, false, FONT)
            .unwrap();
        renderer.register_font("Test", false, false, FONT).unwrap();
        let live = session.slide_ids().unwrap().len();
        let bound = 256.max(2 * (live + 1));
        renderer.layout_slide_json(&document, 0).unwrap();
        let original = renderer.slide_layout_key(&document, 0).unwrap();
        for n in 0..1_000 {
            let receipt = session.insert_slide(&context, live as u32, None).unwrap();
            renderer.layout_slide_json(&document, live as u32).unwrap();
            assert!(renderer.layout_keys.len() <= bound);
            assert!(renderer.rendered.len() <= LAYOUT_CACHE_CAPACITY);
            let record = &renderer.layout_keys[&receipt.slide_id];
            assert_eq!(record.validated_version.as_ref(), &session.version());
            assert_eq!(record.font_epoch, renderer.font_epoch);
            assert_eq!(record.generation, renderer.generation);
            session.delete_slide(&context, &receipt.slide_id).unwrap();
            renderer.layout_slide_json(&document, 0).unwrap();
            assert!(renderer.layout_keys.len() <= bound);
            assert!(renderer.rendered.len() <= LAYOUT_CACHE_CAPACITY);
            assert_eq!(renderer.slide_layout_key(&document, 0).unwrap(), original);
            if n % 300 == 0 {
                let json = renderer.snapshot_with_layout_keys_json(&document).unwrap();
                let snapshot: serde_json::Value = serde_json::from_str(&json).unwrap();
                assert_eq!(
                    snapshot["snapshot"]["slides"].as_array().unwrap().len(),
                    live
                );
                assert_eq!(snapshot["keys"].as_object().unwrap().len(), live);
                assert!(!renderer.layout_keys.contains_key(&receipt.slide_id));
                assert!(!renderer.rendered.contains_key(&receipt.slide_id));
                assert_eq!(renderer.layout_keys.len(), live);
                assert!(renderer.layout_keys.values().all(|record| {
                    record.validated_version.as_ref() == &session.version()
                        && record.font_epoch == renderer.font_epoch
                        && record.generation == renderer.generation
                }));
            }
        }
        renderer.snapshot_with_layout_keys_json(&document).unwrap();
        assert_eq!(renderer.layout_keys.len(), live);
        let ids = session.slide_ids().unwrap();
        assert_eq!(ids.len(), live);
        assert!(renderer.layout_keys.keys().all(|id| ids.contains(id)));
        assert!(renderer.rendered.keys().all(|id| ids.contains(id)));
    }

    #[test]
    fn public_key_lookup_caps_entries_and_prunes_old_font_epochs() {
        let document = pptx_edit::DeckSession::open(DECK, 914).unwrap();
        let session = &document;
        let context = EditCtx::local("test");
        let mut renderer = Renderer::new();
        let live = session.slide_ids().unwrap().len();
        let count = 258;
        for index in live..count {
            session.insert_slide(&context, index as u32, None).unwrap();
        }
        let mut keys = Vec::new();
        for index in 0..count {
            keys.push(renderer.slide_layout_key(&document, index as u32).unwrap());
            assert!(renderer.layout_keys.len() <= 2 * count);
        }
        assert_eq!(renderer.layout_keys.len(), count);
        for _ in 0..600 {
            let receipt = session.insert_slide(&context, count as u32, None).unwrap();
            renderer.slide_layout_key(&document, count as u32).unwrap();
            assert!(renderer.layout_keys.len() <= 2 * (count + 1));
            session.delete_slide(&context, &receipt.slide_id).unwrap();
            assert_eq!(renderer.slide_layout_key(&document, 0).unwrap(), keys[0]);
            assert!(renderer.layout_keys.len() <= 2 * count);
        }
        for (index, expected) in keys.iter().enumerate() {
            assert_eq!(
                &renderer.slide_layout_key(&document, index as u32).unwrap(),
                expected
            );
        }
        let index = (count - 1) as u32;
        let previous = renderer.slide_layout_key(&document, index).unwrap();
        let computed = renderer.key_count;
        assert_eq!(
            renderer.slide_layout_key(&document, index).unwrap(),
            previous
        );
        assert_eq!(renderer.key_count, computed);
        renderer
            .register_fallback_font("Fallback", false, false, FONT)
            .unwrap();
        assert_ne!(
            renderer.slide_layout_key(&document, index).unwrap(),
            previous
        );
        assert_eq!(renderer.layout_keys.len(), 1);
        assert_eq!(renderer.key_count, computed + 1);
        assert!(renderer.layout_keys.values().all(|record| {
            record.validated_version.as_ref() == &session.version()
                && record.font_epoch == renderer.font_epoch
                && record.generation == renderer.generation
        }));
    }

    #[test]
    fn large_deck_snapshot_keys_survive_every_layout() {
        let document = pptx_edit::DeckSession::open(DECK, 919).unwrap();
        let session = &document;
        let context = EditCtx::local("test");
        for index in session.slide_ids().unwrap().len()..260 {
            session.insert_slide(&context, index as u32, None).unwrap();
        }
        let mut renderer = Renderer::new();
        renderer.register_font("Test", false, false, FONT).unwrap();
        let first: serde_json::Value =
            serde_json::from_str(&renderer.snapshot_with_layout_keys_json(&document).unwrap())
                .unwrap();
        let second: serde_json::Value =
            serde_json::from_str(&renderer.snapshot_with_layout_keys_json(&document).unwrap())
                .unwrap();
        assert_eq!(first["keys"], second["keys"]);
        assert_eq!(renderer.layout_keys.len(), 260);
        let computed = renderer.key_count;
        for (index, id) in session.slide_ids().unwrap().iter().enumerate() {
            renderer.layout_slide_json(&document, index as u32).unwrap();
            let expected = first["keys"][id].as_str().unwrap();
            assert_eq!(renderer.rendered[id].key, expected);
            assert_eq!(
                renderer.slide_layout_key(&document, index as u32).unwrap(),
                expected
            );
        }
        assert_eq!(renderer.key_count, computed);
        assert_eq!(renderer.layout_keys.len(), 260);
    }

    #[test]
    fn new_document_resets_pruning_after_large_deck_snapshot() {
        let large = pptx_edit::DeckSession::open(DECK, 922).unwrap();
        let context = EditCtx::local("test");
        for index in large.slide_ids().unwrap().len()..260 {
            large.insert_slide(&context, index as u32, None).unwrap();
        }
        let mut renderer = Renderer::new();
        renderer.snapshot_with_layout_keys_json(&large).unwrap();
        assert_eq!(renderer.layout_keys.len(), 260);

        let document = pptx_edit::DeckSession::open(DECK, 923).unwrap();
        let session = &document;
        let live = session.slide_ids().unwrap().len();
        let original = renderer.slide_layout_key(&document, 0).unwrap();
        assert_eq!(renderer.layout_keys.len(), 1);
        for _ in 0..520 {
            let receipt = session.insert_slide(&context, live as u32, None).unwrap();
            renderer.slide_layout_key(&document, live as u32).unwrap();
            assert!(renderer.layout_keys.len() <= 256.max(2 * (live + 1)));
            session.delete_slide(&context, &receipt.slide_id).unwrap();
            assert_eq!(renderer.slide_layout_key(&document, 0).unwrap(), original);
            assert!(renderer.layout_keys.len() <= 256.max(2 * live));
        }
    }

    #[test]
    fn signed_zero_changes_tokens_and_cached_layouts() {
        let document = pptx_edit::DeckSession::open(DECK, 920).unwrap();
        let session = &document;
        let context = EditCtx::local("test");
        let slide_id = session.slide_ids().unwrap()[0].clone();
        let shape = session
            .add_shape(
                &context,
                &slide_id,
                &pptx_edit::PresetShapeDraft {
                    name: "Callout".to_owned(),
                    geometry: "wedgeEllipseCallout".to_owned(),
                    rect: pptx_edit::ShapeRect {
                        x: 0,
                        y: 0,
                        width: 1_000_000,
                        height: 1_000_000,
                    },
                    fill: Some("#123456".to_owned()),
                    text: None,
                    style: None,
                    text_anchor: None,
                },
            )
            .unwrap();
        let mut adjustments = BTreeMap::from([("adj1".to_owned(), 0.0), ("adj2".to_owned(), 0.0)]);
        session
            .set_shape_adjust(&context, &slide_id, &shape.shape_id, &adjustments)
            .unwrap();
        let positive = session.slide_scope(0).unwrap();
        let mut renderer = Renderer::new();
        renderer.register_font("Test", false, false, FONT).unwrap();
        let original_frame = renderer.layout_slide_json(&document, 0).unwrap();
        let original = renderer.slide_layout_key(&document, 0).unwrap();
        adjustments.insert("adj1".to_owned(), -0.0);
        session
            .set_shape_adjust(&context, &slide_id, &shape.shape_id, &adjustments)
            .unwrap();
        let negative = session.slide_scope(0).unwrap();
        assert_eq!(positive, negative);
        assert_ne!(
            layout_input_oracle(&positive, renderer.generation, renderer.font_epoch),
            layout_input_oracle(&negative, renderer.generation, renderer.font_epoch)
        );
        let adjustment = negative.slide.shapes.last().unwrap().adjust_values["adj1"];
        assert_eq!(adjustment.to_bits(), (-0.0_f64).to_bits());
        assert_ne!(renderer.slide_layout_key(&document, 0).unwrap(), original);
        let frame = renderer.layout_slide_json(&document, 0).unwrap();
        assert_ne!(frame, original_frame);
        assert_eq!(renderer.layout_count, 2);
        let fresh = renderer
            .renderer
            .layout_scoped_slide(session.package(), &negative)
            .unwrap();
        assert_eq!(frame, serde_json::to_string(&fresh.display_list).unwrap());
    }

    #[test]
    fn browser_coverage_changes_invalidate_layouts_once() {
        let document = pptx_edit::DeckSession::open(DECK, 925).unwrap();
        let slide_id = document.slide_ids().unwrap().remove(0);
        let mut renderer = Renderer::new();
        renderer.register_font("Test", false, false, FONT).unwrap();
        for (enabled, changed) in [(false, false), (true, true), (false, true)] {
            let frame = renderer.layout_slide_json(&document, 0).unwrap();
            let old = renderer.slide_layout_key(&document, 0).unwrap();
            assert!(renderer.set_active_slide(&document, &slide_id, &old));
            let epoch = renderer.font_epoch;
            let layouts = renderer.layout_count;
            renderer.set_browser_coverage_fallback(enabled);
            if changed {
                assert_eq!(renderer.font_epoch, epoch + 1);
                assert!(renderer.layout_keys.is_empty());
                assert!(renderer.rendered.is_empty());
                assert!(renderer.last_slide.is_none());
                assert!(!renderer.set_active_slide(&document, &slide_id, &old));
                assert_ne!(renderer.slide_layout_key(&document, 0).unwrap(), old);
                renderer.layout_slide_json(&document, 0).unwrap();
                assert_eq!(renderer.layout_count, layouts + 1);
            } else {
                assert_eq!(renderer.font_epoch, epoch);
                assert_eq!(renderer.slide_layout_key(&document, 0).unwrap(), old);
                assert_eq!(renderer.layout_slide_json(&document, 0).unwrap(), frame);
                assert_eq!(renderer.layout_count, layouts);
            }
            let current = renderer.slide_layout_key(&document, 0).unwrap();
            let layouts = renderer.layout_count;
            renderer.set_browser_coverage_fallback(enabled);
            assert_eq!(renderer.slide_layout_key(&document, 0).unwrap(), current);
            renderer.layout_slide_json(&document, 0).unwrap();
            assert_eq!(renderer.layout_count, layouts);
        }
    }

    #[test]
    fn snapshot_float_fields_revalidate_keys_across_versions() {
        let session = pptx_edit::DeckSession::open(DECK, 932).unwrap();
        let mut scope = session.slide_scope(0).unwrap();
        let shape = &mut scope.slide.shapes[0];
        shape.inherited = Some(pptx_edit::InheritedGeometry::default());
        shape.outline = Some(ooxml_drawingml::ShapeOutline::default());
        shape.text_stories = vec![pptx_edit::StorySnapshot {
            id: "story".to_owned(),
            length: 4,
            paragraphs: vec![pptx_edit::ParagraphSnapshot {
                runs: vec![pptx_edit::TextRunSnapshot {
                    text: "Text".to_owned(),
                    style: TextStyle::default(),
                }],
                ..Default::default()
            }],
        }];
        type SetFloat = fn(&mut pptx_edit::ShapeSnapshot, f64);
        let fields: [(&str, SetFloat); 8] = [
            ("rotation", |shape, value| shape.rotation_deg = value),
            ("inherited rotation", |shape, value| {
                shape.inherited.as_mut().unwrap().rotation_deg = value;
            }),
            ("adjustment", |shape, value| {
                shape.adjust_values.insert("adj".to_owned(), value);
            }),
            ("font size", |shape, value| {
                shape.text_stories[0].paragraphs[0].runs[0]
                    .style
                    .font_size_pt = Some(value);
            }),
            ("spacing", |shape, value| {
                shape.text_stories[0].paragraphs[0].runs[0].style.spacing_pt = Some(value);
            }),
            ("baseline", |shape, value| {
                shape.text_stories[0].paragraphs[0].runs[0]
                    .style
                    .baseline_pct = Some(value);
            }),
            ("kerning", |shape, value| {
                shape.text_stories[0].paragraphs[0].runs[0].style.kern_pt = Some(value);
            }),
            ("stroke width", |shape, value| {
                shape.outline.as_mut().unwrap().width = Some(value);
            }),
        ];
        let key = |renderer: &mut Renderer, scope: &SlideScope, version: &str| {
            renderer.slide_key(
                &Rc::new(pptx_edit::DocumentVersion::from(version)),
                &scope.slide,
                scope.index,
                scope.width_emu,
                scope.height_emu,
                &scope.slide_part_paths,
                &SlideLinks::default(),
            )
        };
        for (name, set) in fields {
            let mut positive = scope.clone();
            set(&mut positive.slide.shapes[0], 0.0);
            let mut negative = positive.clone();
            set(&mut negative.slide.shapes[0], -0.0);
            assert_eq!(positive, negative, "{name}");
            let mut renderer = Renderer::new();
            let original = key(&mut renderer, &positive, "positive");
            assert_eq!(
                key(&mut renderer, &positive, "unchanged"),
                original,
                "{name}"
            );
            let changed = key(&mut renderer, &negative, "negative");
            assert_ne!(changed, original, "{name}");
            assert_eq!(
                key(&mut renderer, &negative, "unchanged negative"),
                changed,
                "{name}"
            );
            let mut ordinary = positive.clone();
            set(&mut ordinary.slide.shapes[0], 12.5);
            let changed = key(&mut renderer, &ordinary, "ordinary");
            assert_ne!(changed, original, "{name}");
            assert_eq!(
                key(&mut renderer, &ordinary, "unchanged ordinary"),
                changed,
                "{name}"
            );
            let mut nan = positive.clone();
            set(
                &mut nan.slide.shapes[0],
                f64::from_bits(0x7ff8_0000_0000_0001),
            );
            let first_nan = key(&mut renderer, &nan, "nan");
            assert_ne!(first_nan, changed, "{name}");
            assert_ne!(
                key(&mut renderer, &nan, "unchanged nan"),
                first_nan,
                "{name}"
            );
            set(
                &mut nan.slide.shapes[0],
                f64::from_bits(0x7ff8_0000_0000_0002),
            );
            assert_ne!(key(&mut renderer, &nan, "other nan"), first_nan, "{name}");
        }

        let mut first = scope.clone();
        let style = &mut first.slide.shapes[0].text_stories[0].paragraphs[0].runs[0].style;
        style.font_size_pt = Some(-0.0);
        let mut second = first.clone();
        let style = &mut second.slide.shapes[0].text_stories[0].paragraphs[0].runs[0].style;
        style.font_size_pt = None;
        style.spacing_pt = Some(-0.0);
        assert_eq!(float_bits(&first.slide), float_bits(&second.slide));
        let mut renderer = Renderer::new();
        assert_ne!(
            key(&mut renderer, &first, "font size"),
            key(&mut renderer, &second, "spacing"),
        );
    }

    #[test]
    fn invalidated_frames_cannot_be_activated() {
        let document = pptx_edit::DeckSession::open(DECK, 921).unwrap();
        let session = &document;
        let scope = session.slide_scope(0).unwrap();
        let mut renderer = Renderer::new();
        renderer.register_font("Test", false, false, FONT).unwrap();
        for fallback in [false, true] {
            renderer.layout_slide_json(&document, 0).unwrap();
            let old = renderer.slide_layout_key(&document, 0).unwrap();
            assert!(renderer.set_active_slide(&document, &scope.slide.id, &old));
            let frame = &renderer.rendered[&scope.slide.id].rendered;
            let point = (0..frame.display_list.height as usize)
                .step_by(32)
                .flat_map(|y| {
                    (0..frame.display_list.width as usize)
                        .step_by(32)
                        .map(move |x| (x as f32, y as f32))
                })
                .find(|(x, y)| frame.hit_test(*x, *y).is_some())
                .unwrap();
            assert_ne!(renderer.hit_test_json(point.0, point.1).unwrap(), "null");
            if fallback {
                renderer
                    .register_fallback_font("Fallback", false, false, FONT)
                    .unwrap();
            } else {
                renderer.register_font("Test", false, false, FONT).unwrap();
            }
            assert!(renderer.rendered.is_empty());
            assert!(renderer.last_slide.is_none());
            assert!(!renderer.set_active_slide(&document, &scope.slide.id, &old));
            assert_eq!(renderer.hit_test_json(point.0, point.1).unwrap(), "null");
            let layouts = renderer.layout_count;
            renderer
                .hit_test_slide_json(&document, &scope.slide.id, point.0, point.1)
                .unwrap();
            assert_eq!(renderer.layout_count, layouts + 1);
        }
        let old = renderer.slide_layout_key(&document, 0).unwrap();
        assert!(renderer.set_active_slide(&document, &scope.slide.id, &old));
        let frame = &renderer.rendered[&scope.slide.id].rendered;
        let point = (0..frame.display_list.height as usize)
            .step_by(32)
            .flat_map(|y| {
                (0..frame.display_list.width as usize)
                    .step_by(32)
                    .map(move |x| (x as f32, y as f32))
            })
            .find(|(x, y)| frame.hit_test(*x, *y).is_some())
            .unwrap();
        assert_ne!(renderer.hit_test_json(point.0, point.1).unwrap(), "null");
        let story = scope
            .slide
            .shapes
            .iter()
            .flat_map(|shape| &shape.text_stories)
            .next()
            .unwrap();
        session
            .insert_text(
                &EditCtx::local("test"),
                &story.id,
                0,
                "X",
                &TextStyle::default(),
            )
            .unwrap();
        assert!(!renderer.set_active_slide(&document, &scope.slide.id, &old));
        assert_eq!(renderer.hit_test_json(point.0, point.1).unwrap(), "null");
        let current = renderer.slide_layout_key(&document, 0).unwrap();
        assert_ne!(old, current);
        assert!(!renderer.set_active_slide(&document, &scope.slide.id, &old));
        assert!(!renderer.set_active_slide(&document, &scope.slide.id, &current));
        renderer.layout_slide_json(&document, 0).unwrap();
        assert!(renderer.set_active_slide(&document, &scope.slide.id, &current));
        let layouts = renderer.layout_count;
        let index = session.slide_ids().unwrap().len() as u32;
        session
            .insert_slide(&EditCtx::local("test"), index, None)
            .unwrap();
        assert_eq!(renderer.slide_layout_key(&document, 0).unwrap(), current);
        assert!(renderer.set_active_slide(&document, &scope.slide.id, &current));
        assert_eq!(renderer.layout_count, layouts);
    }

    #[test]
    fn tokens_match_serialized_inputs_across_edit_history() {
        let document = pptx_edit::DeckSession::open(DECK, 924).unwrap();
        let session = &document;
        let context = EditCtx::local("test");
        let mut renderer = Renderer::new();
        renderer.register_font("Test", false, false, FONT).unwrap();
        let mut seen = HashMap::new();
        let mut previous = HashMap::new();
        assert_key_oracles(&mut renderer, &document, &mut seen, &mut previous);
        let stories: Vec<_> = (0..2)
            .map(|index| {
                session
                    .slide_scope(index)
                    .unwrap()
                    .slide
                    .shapes
                    .iter()
                    .flat_map(|shape| &shape.text_stories)
                    .next()
                    .unwrap()
                    .id
                    .clone()
            })
            .collect();
        session
            .insert_text(&context, &stories[0], 0, "Edited ", &TextStyle::default())
            .unwrap();
        assert_key_oracles(&mut renderer, &document, &mut seen, &mut previous);

        for index in [1, 0] {
            let scope = session.slide_scope(index).unwrap();
            renderer.layout_slide_json(&document, index as u32).unwrap();
            let token = renderer.slide_layout_key(&document, index as u32).unwrap();
            assert!(renderer.set_active_slide(&document, &scope.slide.id, &token));
            assert_key_oracles(&mut renderer, &document, &mut seen, &mut previous);
        }
        assert!(session.undo());
        assert_key_oracles(&mut renderer, &document, &mut seen, &mut previous);
        assert!(session.redo());
        assert_key_oracles(&mut renderer, &document, &mut seen, &mut previous);
        session
            .insert_text(&context, &stories[1], 0, "Other ", &TextStyle::default())
            .unwrap();
        assert_key_oracles(&mut renderer, &document, &mut seen, &mut previous);
        renderer.register_font("Test", false, false, FONT).unwrap();
        assert_key_oracles(&mut renderer, &document, &mut seen, &mut previous);
        renderer
            .register_fallback_font("Fallback", false, false, FONT)
            .unwrap();
        assert_key_oracles(&mut renderer, &document, &mut seen, &mut previous);
    }

    #[test]
    fn memoized_keys_match_unmemoized_keys_before_and_after_edit() {
        let document = pptx_edit::DeckSession::open(DECK, 912).unwrap();
        let session = &document;
        let mut renderer = Renderer::new();
        let mut fresh = Renderer::new();
        for item in [&mut renderer, &mut fresh] {
            item.register_font("Liberation Sans", false, false, FONT)
                .unwrap();
        }
        let original = session.package().clone();
        let mut before = Vec::new();
        for index in 0..session.slide_ids().unwrap().len() {
            let scope = session.slide_scope(index).unwrap();
            let memoized = renderer.slide_layout_key(&document, index as u32).unwrap();
            let uncached = key(&mut fresh, session, &scope);
            assert_eq!(
                renderer.slide_layout_key(&document, index as u32).unwrap(),
                memoized
            );
            assert_eq!(key(&mut fresh, session, &scope), uncached);
            before.push((memoized, uncached));
        }
        let scope = session.slide_scope(0).unwrap();
        renderer.set_active_slide(&document, &scope.slide.id, &before[0].0);
        let story = scope
            .slide
            .shapes
            .iter()
            .flat_map(|shape| &shape.text_stories)
            .next()
            .unwrap();
        session
            .insert_text(
                &EditCtx::local("test"),
                &story.id,
                0,
                "X",
                &TextStyle::default(),
            )
            .unwrap();
        let keys = renderer.key_count;
        let changed = renderer.slide_layout_key(&document, 0).unwrap();
        renderer.layout_slide_json(&document, 0).unwrap();
        assert_eq!(renderer.key_count, keys + 1);
        assert_eq!(renderer.layout_count, 1);
        assert_ne!(before[0].0, changed);
        for (index, (previous, fresh_previous)) in before.iter().enumerate() {
            let scope = session.slide_scope(index).unwrap();
            let memoized = renderer.slide_layout_key(&document, index as u32).unwrap();
            let uncached = key(&mut fresh, session, &scope);
            assert_eq!(key(&mut fresh, session, &scope), uncached);
            if index == 0 {
                assert_ne!(&memoized, previous);
                assert_ne!(&uncached, fresh_previous);
            } else {
                assert_eq!(&memoized, previous);
                assert_eq!(&uncached, fresh_previous);
            }
            let expected = fresh
                .renderer
                .layout_scoped_slide(session.package(), &scope)
                .unwrap();
            let json = renderer.layout_slide_json(&document, index as u32).unwrap();
            assert_eq!(json, serde_json::to_string(&expected.display_list).unwrap());
            let layouts = renderer.layout_count;
            assert_eq!(
                renderer.layout_slide_json(&document, index as u32).unwrap(),
                json
            );
            assert_eq!(renderer.layout_count, layouts);
        }
        assert_eq!(renderer.key_count, keys + 1);
        assert_eq!(session.package(), &original);
    }

    #[test]
    fn keys_track_local_text_and_every_inherited_input() {
        let document = pptx_edit::DeckSession::open(DECK, 910).unwrap();
        let session = &document;
        let scope = session.slide_scope(0).unwrap();
        let package = session.package();
        let mut renderer = Renderer::new();
        let original = key(&mut renderer, session, &scope);
        assert_eq!(key(&mut renderer, session, &scope), original);
        let other = session.slide_scope(1).unwrap();
        let other_key = key(&mut renderer, session, &other);
        let story = &scope
            .slide
            .shapes
            .iter()
            .flat_map(|shape| &shape.text_stories)
            .next()
            .unwrap()
            .id;
        session
            .insert_text(
                &EditCtx::local("test"),
                story,
                0,
                "Edited ",
                &TextStyle::default(),
            )
            .unwrap();
        let edited = renderer.slide_layout_key(&document, 0).unwrap();
        assert_ne!(original, edited);
        assert_eq!(renderer.slide_layout_key(&document, 1).unwrap(), other_key);
        session
            .move_slide(&EditCtx::local("test"), &scope.slide.id, 1)
            .unwrap();
        let moved = renderer.slide_layout_key(&document, 1).unwrap();
        assert_ne!(edited, moved);
        let mut previous = moved;
        for field in ["widthEmu", "heightEmu"] {
            let snapshot = session.snapshot().unwrap();
            let value = if field == "widthEmu" {
                snapshot.width_emu
            } else {
                snapshot.height_emu
            };
            {
                let mut txn = session.yrs_doc().transact_mut();
                txn.get_map("pptx:meta")
                    .unwrap()
                    .insert(&mut txn, field, (value + 1) as f64);
            }
            let resized = renderer.slide_layout_key(&document, 1).unwrap();
            assert_ne!(previous, resized);
            previous = resized;
        }
        renderer
            .register_font("Liberation Sans", false, false, FONT)
            .unwrap();
        let regular = renderer.slide_layout_key(&document, 1).unwrap();
        assert_ne!(previous, regular);
        renderer
            .register_fallback_font("Fallback", false, false, FONT)
            .unwrap();
        assert_ne!(regular, renderer.slide_layout_key(&document, 1).unwrap());

        let parents = pptx_edit::paragraph::SlideParents::resolve(
            package,
            scope.slide.source_part_path.as_deref(),
            scope.slide.layout_part_path.as_deref(),
        );
        let mut packages = Vec::new();
        let mut changed = package.clone();
        let source = parents.slide.unwrap();
        changed
            .slides
            .iter_mut()
            .find(|item| item.part_path == source.part_path)
            .unwrap()
            .show_master_shapes ^= true;
        packages.push(changed);
        let mut changed = package.clone();
        let layout = parents.layout.unwrap();
        changed
            .layouts
            .iter_mut()
            .find(|item| item.part_path == layout.part_path)
            .unwrap()
            .show_master_shapes ^= true;
        packages.push(changed);
        let mut changed = package.clone();
        let master = parents.master.unwrap();
        changed
            .masters
            .iter_mut()
            .find(|item| item.part_path == master.part_path)
            .unwrap()
            .color_map
            .set("bg1", "accent1");
        packages.push(changed);
        let mut changed = package.clone();
        let theme = master.theme_part_path.as_deref().unwrap();
        changed
            .themes
            .iter_mut()
            .find(|item| item.part_path == theme)
            .unwrap()
            .theme
            .color_scheme
            .accent1 = "123456".to_owned();
        packages.push(changed);
        let mut changed = package.clone();
        changed.presentation.first_slide_num += 1;
        packages.push(changed);
        let mut changed = package.clone();
        changed
            .presentation
            .default_text_style
            .push(Default::default());
        packages.push(changed);
        let mut changed = package.clone();
        let paragraph = changed
            .presentation
            .default_text_paragraph
            .get_or_insert_with(Default::default);
        paragraph.margin_left = Some(paragraph.margin_left.unwrap_or(0) + 1);
        packages.push(changed);
        let mut changed = package.clone();
        changed.media[0].bytes.push(0);
        packages.push(changed);
        let mut changed = package.clone();
        changed.charts.push(pptx_parse::ChartPart {
            part_path: "ppt/charts/extra.xml".to_owned(),
            theme_part_path: None,
            chart: Default::default(),
        });
        packages.push(changed);
        let mut changed = package.clone();
        changed.diagram_drawings.push(pptx_parse::DiagramDrawing {
            part_path: "ppt/diagrams/extra.xml".to_owned(),
            synthesis_extent: None,
            shapes: Vec::new(),
        });
        packages.push(changed);
        let mut changed = package.clone();
        changed.table_styles.default_style_id = Some("test-style".to_owned());
        packages.push(changed);
        let baseline_session =
            pptx_edit::DeckSession::from_package_with_source(package.clone(), DECK, 918).unwrap();
        let baseline_scope = baseline_session.slide_scope(0).unwrap();
        for changed in packages {
            assert_ne!(&changed, package);
            let baseline = key(&mut renderer, &baseline_session, &baseline_scope);
            let generation = renderer.generation;
            let fresh =
                pptx_edit::DeckSession::from_package_with_source(changed, DECK, 916).unwrap();
            let input = fresh.slide_scope(0).unwrap();
            let inherited = key(&mut renderer, &fresh, &input);
            assert_ne!(baseline, inherited);
            assert!(inherited.parse::<u64>().unwrap() > baseline.parse::<u64>().unwrap());
            assert_eq!(renderer.generation, generation + 1);
            assert_eq!(renderer.layout_keys.len(), 1);
            assert_eq!(key(&mut renderer, &fresh, &input), inherited);
        }
    }

    #[test]
    fn tokens_are_not_reused_after_edit_and_undo() {
        let document = pptx_edit::DeckSession::open(DECK, 917).unwrap();
        let session = &document;
        let mut renderer = Renderer::new();
        renderer
            .register_font("Liberation Sans", false, false, FONT)
            .unwrap();
        let scope = session.slide_scope(0).unwrap();
        let original = renderer.slide_layout_key(&document, 0).unwrap();
        let original_frame = renderer.layout_slide_json(&document, 0).unwrap();
        assert!(renderer.set_active_slide(&document, &scope.slide.id, &original));
        let story = scope
            .slide
            .shapes
            .iter()
            .flat_map(|shape| &shape.text_stories)
            .next()
            .unwrap();
        session
            .insert_text(
                &EditCtx::local("test"),
                &story.id,
                0,
                "Edited ",
                &TextStyle::default(),
            )
            .unwrap();
        let edited = renderer.slide_layout_key(&document, 0).unwrap();
        assert_ne!(original, edited);
        let edited_frame = renderer.layout_slide_json(&document, 0).unwrap();
        assert_ne!(original_frame, edited_frame);
        assert!(!renderer.set_active_slide(&document, &scope.slide.id, &original));
        assert!(session.undo());
        assert_eq!(session.slide_scope(0).unwrap(), scope);
        let restored = renderer.slide_layout_key(&document, 0).unwrap();
        assert_ne!(restored, edited);
        assert!(restored.parse::<u64>().unwrap() > edited.parse::<u64>().unwrap());
        assert!(!renderer.set_active_slide(&document, &scope.slide.id, &edited));
        let expected = renderer
            .renderer
            .layout_scoped_slide(session.package(), &scope)
            .unwrap();
        let restored_frame = renderer.layout_slide_json(&document, 0).unwrap();
        assert_eq!(restored_frame, original_frame);
        assert_eq!(
            restored_frame,
            serde_json::to_string(&expected.display_list).unwrap()
        );
        assert!(renderer.set_active_slide(&document, &scope.slide.id, &restored));
        assert_eq!(renderer.key_count, 3);
        assert_eq!(renderer.layout_count, 3);
        assert!(session.redo());
        let redone = renderer.slide_layout_key(&document, 0).unwrap();
        assert!(redone.parse::<u64>().unwrap() > restored.parse::<u64>().unwrap());
        let updated = session.slide_scope(0).unwrap();
        let expected = renderer
            .renderer
            .layout_scoped_slide(session.package(), &updated)
            .unwrap();
        assert_eq!(
            renderer.layout_slide_json(&document, 0).unwrap(),
            serde_json::to_string(&expected.display_list).unwrap()
        );
        assert_eq!(renderer.key_count, 4);
        assert_eq!(renderer.layout_count, 4);
    }

    #[test]
    fn a_slide_that_is_not_there_leaves_the_last_one_clickable() {
        let session = pptx_edit::DeckSession::open(DECK, 928).unwrap();
        let other = pptx_edit::DeckSession::open(DECK, 929).unwrap();
        let id = session.slide_ids().unwrap().remove(0);
        let mut renderer = Renderer::new();
        renderer.layout_slide_json(&session, 0).unwrap();
        let key = renderer.slide_layout_key(&session, 0).unwrap();
        assert!(renderer.set_active_slide(&session, &id, &key));
        let points = || (0..960).step_by(16).map(|at| (at as f32, at as f32 / 2.0));
        let hits = |renderer: &Renderer| points().map(|(x, y)| renderer.hit_test(x, y)).collect();
        let before: Vec<_> = hits(&renderer);
        assert!(before.iter().any(Option::is_some));
        assert!(renderer.export_slide_json(&other, 99).is_err());
        assert!(renderer.slide_layout_key(&other, 99).is_err());
        assert!(renderer.layout_slide_json(&other, 99).is_err());
        assert!(before == hits(&renderer));
        assert!(renderer.set_active_slide(&session, &id, &key));
        assert_eq!(renderer.slide_layout_key(&session, 0).unwrap(), key);
    }

    #[test]
    fn a_slide_read_with_the_whole_deck_is_drawn_as_one_read_alone() {
        let numbered = include_bytes!("../../pptx-parse/tests/fixtures/slide-number-fields.pptx");
        let numbered = pptx_edit::DeckSession::open(numbered, 931).unwrap();
        for session in [numbered, deck_with_internal_link()] {
            let mut renderer = Renderer::new();
            renderer.snapshot_with_layout_keys_json(&session).unwrap();
            for index in 0..session.slide_ids().unwrap().len() as u32 {
                take_slides_read();
                let drawn = renderer.layout_slide_json(&session, index).unwrap();
                assert_eq!(take_slides_read(), 0);
                let alone = Renderer::new().layout_slide_json(&session, index);
                assert_eq!(drawn, alone.unwrap());
            }
        }
    }

    #[test]
    fn pruning_keeps_the_slide_just_checked() {
        let session = pptx_edit::DeckSession::open(DECK, 930).unwrap();
        let context = EditCtx::local("test");
        for index in session.slide_ids().unwrap().len()..257 {
            session.insert_slide(&context, index as u32, None).unwrap();
        }
        let mut renderer = Renderer::new();
        renderer.snapshot_with_layout_keys_json(&session).unwrap();
        let ids = session.slide_ids().unwrap();
        for id in &ids[100..] {
            session.delete_slide(&context, id).unwrap();
        }
        renderer.prune_layout_keys(&session, &ids[256]).unwrap();
        assert_eq!(renderer.layout_keys.len(), 101);
        assert!(renderer.layout_keys.contains_key(&ids[256]));
    }

    #[test]
    fn a_slide_is_read_once_after_every_change() {
        let session = pptx_edit::DeckSession::open(DECK, 926).unwrap();
        let colleague = pptx_edit::DeckSession::open(DECK, 927).unwrap();
        let context = EditCtx::local("test");
        let ids = session.slide_ids().unwrap();
        let write = |session: &pptx_edit::DeckSession, index: usize, text: &str| {
            let slide = session.slide_scope(index).unwrap().slide;
            let mut stories = slide.shapes.iter().flat_map(|shape| &shape.text_stories);
            let story = &stories.next().unwrap().id;
            let style = TextStyle::default();
            session
                .insert_text(&context, story, 0, text, &style)
                .unwrap();
        };
        let with_fonts = |weights: &[bool]| {
            let mut renderer = Renderer::new();
            for bold in weights {
                renderer
                    .register_font("Liberation Sans", *bold, false, FONT)
                    .unwrap();
            }
            renderer
        };
        let look = |renderer: &mut Renderer, weights: &[bool]| {
            [0, 1].map(|index| {
                take_slides_read();
                let key = renderer.slide_layout_key(&session, index).unwrap();
                let frame = renderer.layout_slide_json(&session, index).unwrap();
                assert_eq!(renderer.layout_slide_json(&session, index).unwrap(), frame);
                assert_eq!(renderer.slide_layout_key(&session, index).unwrap(), key);
                assert_eq!(take_slides_read(), 1);
                let fresh = with_fonts(weights).layout_slide_json(&session, index);
                assert_eq!(frame, fresh.unwrap());
                frame
            })
        };
        let mut renderer = with_fonts(&[false]);
        let opened = look(&mut renderer, &[false]);

        write(&session, 0, "Edited ");
        let edited = look(&mut renderer, &[false]);
        assert!(edited[0] != opened[0] && edited[1] == opened[1]);

        assert!(session.undo());
        assert_eq!(look(&mut renderer, &[false]), opened);

        write(&colleague, 1, "From elsewhere ");
        session
            .apply_update_v1(&colleague.encode_state_as_update_v1())
            .unwrap();
        let shared = look(&mut renderer, &[false]);
        assert!(shared[0] == opened[0] && shared[1] != opened[1]);

        session.move_slide(&context, &ids[1], 0).unwrap();
        let moved = look(&mut renderer, &[false]);
        assert!(moved[0] != shared[0] && moved[1] != shared[1]);

        renderer
            .register_font("Liberation Sans", true, false, FONT)
            .unwrap();
        look(&mut renderer, &[false, true]);
    }

    #[test]
    fn cached_hits_and_display_lists_match_fresh_layouts_and_remain_bounded() {
        let document = pptx_edit::DeckSession::open(DECK, 911).unwrap();
        let session = &document;
        let mut renderer = Renderer::new();
        renderer
            .register_font("Liberation Sans", false, false, FONT)
            .unwrap();
        let scope = session.slide_scope(0).unwrap();
        renderer.set_active_slide(&document, &scope.slide.id, "");
        let json = renderer.layout_slide_json(&document, 0).unwrap();
        let fresh = renderer
            .renderer
            .layout_scoped_slide(session.package(), &scope)
            .unwrap();
        assert_eq!(json, serde_json::to_string(&fresh.display_list).unwrap());
        assert_eq!(renderer.layout_slide_json(&document, 0).unwrap(), json);
        assert_eq!(renderer.layout_count, 1);
        for _ in 0..16 {
            let index = session.slide_ids().unwrap().len() as u32;
            session
                .insert_slide(&EditCtx::local("test"), index, None)
                .unwrap();
            renderer.layout_slide_json(&document, index).unwrap();
            assert!(renderer.rendered.len() <= LAYOUT_CACHE_CAPACITY);
        }
        let layouts = renderer.layout_count;
        let mut hits = 0;
        for y in (0..fresh.display_list.height as usize).step_by(32) {
            for x in (0..fresh.display_list.width as usize).step_by(32) {
                let expected = fresh.hit_test(x as f32, y as f32);
                hits += usize::from(expected.is_some());
                assert_eq!(
                    renderer
                        .hit_test_slide_json(&document, &scope.slide.id, x as f32, y as f32)
                        .unwrap(),
                    serde_json::to_string(&expected).unwrap(),
                );
            }
        }
        assert!(hits > 0);
        assert_eq!(renderer.layout_count, layouts);
        let story = &scope
            .slide
            .shapes
            .iter()
            .flat_map(|shape| &shape.text_stories)
            .next()
            .unwrap()
            .id;
        session
            .insert_text(
                &EditCtx::local("test"),
                story,
                0,
                "New text ",
                &TextStyle::default(),
            )
            .unwrap();
        renderer
            .hit_test_slide_json(&document, &scope.slide.id, 10.0, 10.0)
            .unwrap();
        assert_eq!(renderer.layout_count, layouts + 1);
        let updated = session.slide_scope(0).unwrap();
        let fresh = renderer
            .renderer
            .layout_scoped_slide(session.package(), &updated)
            .unwrap();
        assert_eq!(
            renderer.layout_slide_json(&document, 0).unwrap(),
            serde_json::to_string(&fresh.display_list).unwrap()
        );
        assert_eq!(renderer.layout_count, layouts + 1);
        renderer
            .register_fallback_font("Fallback", false, false, FONT)
            .unwrap();
        renderer
            .hit_test_slide_json(&document, &scope.slide.id, 10.0, 10.0)
            .unwrap();
        assert_eq!(renderer.layout_count, layouts + 2);
        let fresh = renderer
            .renderer
            .layout_scoped_slide(session.package(), &updated)
            .unwrap();
        assert_eq!(
            renderer.hit_test_json(10.0, 10.0).unwrap(),
            serde_json::to_string(&fresh.hit_test(10.0, 10.0)).unwrap()
        );
    }
}
