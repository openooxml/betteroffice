use std::borrow::Cow;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::sync::Arc;
use std::sync::atomic::{AtomicBool, Ordering};

use base64::Engine as _;
use ooxml_drawingml::{
    ColorMap, ColorValue, LineEnd, ShapeFill, ShapeOutline, ShapeStyle, TableStyleList, Theme,
    preset_geometry_default_adjustments, preset_geometry_to_path, resolve_color_value_to_hex,
    resolve_color_value_to_hex_with_theme,
};
use pptx_parse::{
    ChartAxis, ChartSpace, GraphicFrameData, Placeholder, PptxPackage, ShapeBase, ShapeNode,
    ShapeTransform, Slide, SlideLayout, TextAutofit,
};
#[cfg(any(feature = "engine", test))]
use serde::Serialize;
use serde::de::DeserializeOwned;
use yrs::types::AsPrelim;
use yrs::types::text::YChange;
use yrs::updates::decoder::Decode;
use yrs::{
    Any, Array, ArrayPrelim, ArrayRef, ClientID, Doc, IdSet, In, Map, MapPrelim, MapRef,
    Observable, Out, ReadTxn, StateVector, Subscription, Text, TextRef, Transact, TransactionMut,
    Update, WriteTxn,
};

use crate::comments::{
    baseline_comments, flavor_key, seed_comments, snapshot_comments, snapshot_flavor,
};
use crate::inherit::{
    SlideContext, inherited_transform, layout_geometry, layout_transform, record_inherited,
};
use crate::paragraph::slide_hidden;
use crate::story::{baseline_story, seed_plain_story, seed_story, snapshot_story, validate_story};
use crate::{
    ConnectorSide, DeckSession, DeckSnapshot, EditCtx, EditError, EditResult, LineDraft, META,
    MIGRATE_ORIGIN, PendingMedia, PictureDraft, PresetShapeDraft, SHAPES, SLIDE_ORDER, SLIDES,
    STORIES, ShapeAdjustReceipt, ShapeDraft, ShapeFillReceipt, ShapeKind, ShapePoint, ShapeReceipt,
    ShapeRect, ShapeRotationReceipt, ShapeSnapshot, ShapeStroke, ShapeStrokeReceipt,
    ShapeZOrderReceipt, SlideBackgroundReceipt, SlideHiddenReceipt, SlideReceipt, SlideScope,
    SlideSize, SlideSizeReceipt, SlideSnapshot, SlideTransition, SlideTransitionReceipt,
    TextAutofitMode, TextInsets, TextStyle, TextVerticalAnchor, TransformReceipt, TransitionEffect,
    TransitionSpeed,
};

const SCHEMA_VERSION: f64 = 2.5;
/// Of a deck in which shapes were grouped or ungrouped, a slide was hidden or shown, a table was
/// added, a paragraph was numbered or bulleted or the slide size or a transition was changed, so
/// that releases which would save that incompletely do not open it.
const NEWER_SCHEMA_VERSION: f64 = 2.6;
/// Versions [`migrate_doc`] can carry forward. Anything else is unreadable.
const MIGRATABLE_SCHEMA_VERSIONS: [f64; 8] = [
    1.0,
    2.0,
    2.1,
    2.2,
    2.3,
    2.4,
    SCHEMA_VERSION,
    NEWER_SCHEMA_VERSION,
];
const MAX_GEOMETRY: i64 = 1_000_000_000_000_000;
const MAX_SHAPE_DEPTH: usize = 128;
const EMU_PER_POINT: f64 = 12_700.0;
const MAX_ADJUSTMENTS: usize = 32;
const MAX_ADJUSTMENT_INDEX: usize = 32;
/// Stays well under the 16 MiB collaboration frame cap once base64-encoded.
const MAX_PENDING_PICTURE_BYTES: usize = 8 * 1024 * 1024;

#[cfg(any(feature = "engine", test))]
#[derive(Debug, PartialEq, Serialize, hyperfly_core::typed::Encode)]
#[serde(rename_all = "camelCase")]
pub(crate) struct SlideMetadata {
    id: String,
    index: usize,
    name: Option<String>,
    layout_part_path: Option<String>,
    /// Left out of the slide show; only written when it is.
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    hidden: bool,
}

#[cfg(any(feature = "engine", test))]
#[derive(Debug, PartialEq, Serialize, hyperfly_core::typed::Encode)]
#[serde(rename_all = "camelCase")]
pub(crate) struct LayoutMetadata {
    part_path: String,
    name: Option<String>,
    layout_type: Option<String>,
    master_part_path: Option<String>,
}

#[cfg(any(feature = "engine", test))]
#[derive(Debug, PartialEq, Serialize, hyperfly_core::typed::Encode)]
pub(crate) struct DeckMetadata {
    slides: Vec<SlideMetadata>,
    layouts: Vec<LayoutMetadata>,
    size: SlideSize,
}

pub(crate) fn seed_doc(doc: &Doc, package: &PptxPackage, fingerprint: &str) -> EditResult<()> {
    seed_with_links(doc, package, fingerprint, true)
}

pub(crate) fn seed_with_links(
    doc: &Doc,
    package: &PptxPackage,
    fingerprint: &str,
    links: bool,
) -> EditResult<()> {
    let package = package_for_seed(package);
    let package_json =
        serde_json::to_vec(package.as_ref()).map_err(|error| EditError::Json(error.to_string()))?;
    let mut txn = doc.transact_mut_with("pptx:bootstrap");
    let meta = txn.get_or_insert_map(META);
    meta.insert(&mut txn, "schemaVersion", SCHEMA_VERSION);
    meta.insert(&mut txn, "fingerprint", fingerprint);
    meta.insert(&mut txn, "widthEmu", package.presentation.width_emu as f64);
    meta.insert(
        &mut txn,
        "heightEmu",
        package.presentation.height_emu as f64,
    );
    meta.insert(
        &mut txn,
        "packageJson",
        Any::Buffer(Arc::from(package_json)),
    );
    meta.insert(
        &mut txn,
        "commentFlavor",
        flavor_key(package.comment_flavor.unwrap_or_default()),
    );
    let order = txn.get_or_insert_array(SLIDE_ORDER);
    let slides = txn.get_or_insert_map(SLIDES);
    let shapes = txn.get_or_insert_map(SHAPES);
    let stories = txn.get_or_insert_map(STORIES);
    let mut slide_id_by_part: HashMap<String, String> = HashMap::new();

    for (slide_index, slide) in package.slides.iter().enumerate() {
        let theme = pptx_parse::slide_theme(&package, Some(&slide.part_path), None);
        let slide_id = seeded_slide_id(slide_index, package.presentation.slides[slide_index].id);
        order.push_back(&mut txn, slide_id.as_str());
        let slide_map = slides.insert(&mut txn, slide_id.as_str(), MapPrelim::default());
        slide_map.insert(&mut txn, "id", slide_id.as_str());
        slide_map.insert(&mut txn, "sourcePartPath", slide.part_path.as_str());
        if let Some(layout) = &slide.layout_part_path {
            slide_map.insert(&mut txn, "layoutPartPath", layout.as_str());
        }
        if let Some(name) = &slide.name {
            slide_map.insert(&mut txn, "name", name.as_str());
        }
        if !slide.notes.is_empty() {
            slide_map.insert(&mut txn, "notes", slide.notes.as_str());
        }
        let shape_order = slide_map.insert(&mut txn, "shapes", ArrayPrelim::default());
        for (shape_index, shape) in slide.shapes.iter().enumerate() {
            let shape_id = seed_shape(
                &shapes,
                &stories,
                &mut txn,
                &slide_id,
                &shape_index.to_string(),
                shape,
                Some(&theme),
                links,
            )?;
            shape_order.push_back(&mut txn, shape_id.as_str());
        }
        slide_id_by_part.insert(slide.part_path.clone(), slide_id);
    }
    seed_comments(&mut txn, &package, &|part| {
        slide_id_by_part.get(part).cloned()
    })?;
    Ok(())
}

fn is_pattern(fill: &Option<ShapeFill>) -> bool {
    fill.as_ref().is_some_and(|fill| fill.pattern.is_some())
}

fn source_fill(fill: &Option<ShapeFill>) -> Option<&ShapeFill> {
    fill.as_ref().filter(|fill| fill.pattern.is_none())
}

fn has_shape_pattern(shapes: &[ShapeNode]) -> bool {
    shapes.iter().any(|node| match node {
        ShapeNode::Shape(shape) => is_pattern(&shape.fill),
        ShapeNode::Group(group) => has_shape_pattern(&group.children),
        _ => false,
    })
}

fn omit_shape_patterns(shapes: &mut [ShapeNode]) {
    for node in shapes {
        match node {
            ShapeNode::Shape(shape) if is_pattern(&shape.fill) => {
                shape.fill = None;
                shape
                    .style
                    .get_or_insert_with(Default::default)
                    .fill_disabled = true;
            }
            ShapeNode::Group(group) => omit_shape_patterns(&mut group.children),
            _ => {}
        }
    }
}

/// Whether both lists are stored alike: the background of a style is read from the file instead.
fn stored_alike(one: &TableStyleList, other: &TableStyleList) -> bool {
    let stored = |styles: &TableStyleList| {
        let mut styles = styles.clone();
        styles
            .styles
            .iter_mut()
            .for_each(|style| style.table_bg = None);
        styles
    };
    stored(one) == stored(other)
}

fn package_for_seed(package: &PptxPackage) -> Cow<'_, PptxPackage> {
    let mut parts = package
        .slides
        .iter()
        .map(|part| (&part.background, &part.shapes))
        .chain(
            package
                .layouts
                .iter()
                .map(|part| (&part.background, &part.shapes)),
        )
        .chain(
            package
                .masters
                .iter()
                .map(|part| (&part.background, &part.shapes)),
        );
    if !parts.any(|(fill, shapes)| is_pattern(fill) || has_shape_pattern(shapes))
        && !package
            .diagram_drawings
            .iter()
            .any(|drawing| has_shape_pattern(&drawing.shapes))
    {
        return Cow::Borrowed(package);
    }
    let mut package = package.clone();
    let parts = package
        .slides
        .iter_mut()
        .map(|part| (&mut part.background, &mut part.shapes))
        .chain(
            package
                .layouts
                .iter_mut()
                .map(|part| (&mut part.background, &mut part.shapes)),
        )
        .chain(
            package
                .masters
                .iter_mut()
                .map(|part| (&mut part.background, &mut part.shapes)),
        );
    for (fill, shapes) in parts {
        if is_pattern(fill) {
            *fill = None;
        }
        omit_shape_patterns(shapes);
    }
    for drawing in &mut package.diagram_drawings {
        omit_shape_patterns(&mut drawing.shapes);
    }
    Cow::Owned(package)
}

fn seeded_width(shape: &ShapeNode) -> i64 {
    match shape {
        ShapeNode::GraphicFrame(frame) => frame.laid_out_width(),
        _ => shape_base(shape).transform.width,
    }
}

#[allow(clippy::too_many_arguments)]
fn seed_shape(
    shapes: &MapRef,
    stories: &MapRef,
    txn: &mut TransactionMut<'_>,
    slide_id: &str,
    path: &str,
    shape: &ShapeNode,
    theme: Option<&Theme>,
    links: bool,
) -> EditResult<String> {
    let shape_id = seeded_shape_id(slide_id, path);
    let shape_map = shapes.insert(txn, shape_id.as_str(), MapPrelim::default());
    let base = shape_base(shape);
    shape_map.insert(txn, "id", shape_id.as_str());
    shape_map.insert(txn, "sourceId", base.id as f64);
    shape_map.insert(txn, "name", base.name.as_str());
    if let Some(title) = alt_text(&base.title) {
        shape_map.insert(txn, "title", title);
    }
    if let Some(description) = alt_text(&base.description) {
        shape_map.insert(txn, "description", description);
    }
    if base.decorative {
        shape_map.insert(txn, "decorative", true);
    }
    shape_map.insert(txn, "x", base.transform.x as f64);
    shape_map.insert(txn, "y", base.transform.y as f64);
    shape_map.insert(txn, "width", seeded_width(shape) as f64);
    shape_map.insert(txn, "height", base.transform.height as f64);
    shape_map.insert(txn, "rotationDeg", base.transform.rotation_deg);
    shape_map.insert(txn, "flipH", base.transform.flip_h);
    shape_map.insert(txn, "flipV", base.transform.flip_v);
    if base.hidden {
        shape_map.insert(txn, "hidden", true);
    }
    insert_json(
        &shape_map,
        txn,
        "placeholderJson",
        base.placeholder.as_ref(),
    )?;

    let mut text_story_ids = Vec::new();
    let mut child_ids = Vec::new();
    match shape {
        ShapeNode::Shape(shape) => {
            shape_map.insert(txn, "kind", "shape");
            shape_map.insert(txn, "geometry", shape.geometry.as_str());
            if !shape.has_preset_geometry {
                shape_map.insert(txn, "hasPresetGeometry", false);
            }
            let mut adjust_values = preset_geometry_default_adjustments(&shape.geometry)
                .into_iter()
                .collect::<BTreeMap<_, _>>();
            adjust_values.extend(shape.adjust_values.clone());
            insert_json(&shape_map, txn, "adjustValuesJson", Some(&adjust_values))?;
            insert_json(&shape_map, txn, "fillJson", shape.fill.as_ref())?;
            insert_json(&shape_map, txn, "outlineJson", shape.outline.as_ref())?;
            if let Some(body) = &shape.text {
                let story_id = format!("story:{shape_id}:0");
                seed_story(stories, txn, &story_id, body, theme, links)?;
                text_story_ids.push(story_id);
            }
        }
        ShapeNode::Picture(picture) => {
            shape_map.insert(txn, "kind", "picture");
            if picture.aspect_ratio_locked {
                shape_map.insert(txn, "aspectRatioLocked", true);
            }
            shape_map.insert(txn, "geometry", "rect");
            insert_json(&shape_map, txn, "fillJson", picture.fill.as_ref())?;
            insert_json(&shape_map, txn, "outlineJson", picture.outline.as_ref())?;
            if !picture.effects.is_empty() {
                insert_json(&shape_map, txn, "blipEffectsJson", Some(&picture.effects))?;
            }
            if let Some(media) = &picture.media_part_path {
                shape_map.insert(txn, "mediaPartPath", media.as_str());
            }
        }
        ShapeNode::GraphicFrame(frame) => {
            shape_map.insert(txn, "kind", "graphicFrame");
            shape_map.insert(txn, "geometry", "rect");
            insert_json(&shape_map, txn, "graphicJson", Some(&frame.data))?;
            if let pptx_parse::GraphicFrameData::Table(table) = &frame.data {
                for (row_index, row) in table.rows.iter().enumerate() {
                    for (cell_index, cell) in row.cells.iter().enumerate() {
                        let story_id = format!("story:{shape_id}:table:{row_index}:{cell_index}");
                        seed_story(stories, txn, &story_id, &cell.text, theme, links)?;
                        text_story_ids.push(story_id);
                    }
                }
            }
        }
        ShapeNode::Group(group) => {
            shape_map.insert(txn, "kind", "group");
            shape_map.insert(txn, "geometry", "group");
            for (child_index, child) in group.children.iter().enumerate() {
                child_ids.push(seed_shape(
                    shapes,
                    stories,
                    txn,
                    slide_id,
                    &seeded_child_path(path, child_index),
                    child,
                    theme,
                    links,
                )?);
            }
        }
    }
    shape_map.insert(txn, "textStories", string_array(&text_story_ids));
    shape_map.insert(txn, "children", string_array(&child_ids));
    Ok(shape_id)
}

fn seeded_slide_id(slide_index: usize, reference_id: u32) -> String {
    format!("slide:{slide_index}:{reference_id}")
}

fn seeded_shape_id(slide_id: &str, path: &str) -> String {
    format!("{slide_id}:shape:{path}")
}

fn seeded_child_path(path: &str, child_index: usize) -> String {
    format!("{path}.{child_index}")
}

fn alt_text(value: &Option<String>) -> Option<&str> {
    value.as_deref().filter(|text| !text.is_empty())
}

pub(crate) fn shape_base(shape: &ShapeNode) -> &ShapeBase {
    match shape {
        ShapeNode::Shape(shape) => &shape.base,
        ShapeNode::Picture(shape) => &shape.base,
        ShapeNode::GraphicFrame(shape) => &shape.base,
        ShapeNode::Group(shape) => &shape.base,
    }
}

pub(crate) fn insert_json<T: serde::Serialize>(
    map: &MapRef,
    txn: &mut TransactionMut<'_>,
    key: &str,
    value: Option<&T>,
) -> EditResult<()> {
    if let Some(value) = value {
        let json =
            serde_json::to_string(value).map_err(|error| EditError::Json(error.to_string()))?;
        map.insert(txn, key, json);
    }
    Ok(())
}

#[cfg(any(feature = "engine", test))]
fn change_json(value: &impl Serialize) -> EditResult<String> {
    serde_json::to_string(value).map_err(|error| EditError::Json(error.to_string()))
}

/// Unsaved picture texts by shape, each with the id that stands for it in a published slide.
#[cfg(any(feature = "engine", test))]
type SlidePictures = BTreeMap<String, (u64, Arc<str>)>;

/// The deck the reader of the published changes holds.
#[cfg(any(feature = "engine", test))]
#[derive(Default)]
pub(crate) struct PublishedDeck {
    state: u64,
    slides: BTreeMap<String, SlidePictures>,
    last_picture: u64,
}

/// Which state a published change makes out of which.
#[cfg(any(feature = "engine", test))]
#[derive(Serialize, hyperfly_core::typed::Encode)]
#[serde(rename_all = "camelCase")]
pub(crate) struct ChangeHead {
    state: u64,
    #[serde(skip_serializing_if = "Option::is_none")]
    base: Option<u64>,
    slide_ids: Vec<String>,
    changed: Vec<String>,
    pictures: Vec<u64>,
    /// Picture texts the reader does not hold, each as `[id, text]`.
    added: Vec<[AddedPicture; 2]>,
}

#[cfg(any(feature = "engine", test))]
#[derive(Serialize, hyperfly_core::typed::Encode)]
#[serde(untagged)]
enum AddedPicture {
    Id(u64),
    Text(String),
}

#[cfg(any(feature = "engine", test))]
pub(crate) enum ChangePart<'a> {
    Deck(&'a DeckSnapshot),
    Slide(Box<SlideSnapshot>),
}

impl DeckSession {
    pub fn snapshot(&self) -> EditResult<DeckSnapshot> {
        snapshot_doc(&self.doc, &self.package)
    }

    /// The deck with only this slide, without unsaved picture texts; with none when it does not
    /// show such a slide.
    #[cfg(any(feature = "engine", test))]
    pub(crate) fn slide_snapshot(&self, slide_id: &str) -> EditResult<DeckSnapshot> {
        let mut ids = live_slide_ids(&self.doc.transact())?;
        ids.retain(|id| id == slide_id);
        snapshot_selected_slides(
            &self.doc,
            &self.package,
            &ids,
            &mut ShapeWalk {
                media: Some(&mut |_: &str, _: Arc<str>| String::new()),
                ..Default::default()
            },
        )
    }

    /// The deck as a change to `published`, one JSON value per line: its head, the deck without
    /// its slides, then each slide the reader does not hold as it is now.
    #[cfg(any(feature = "engine", test))]
    pub(crate) fn publish_change_json(&self, published: &mut PublishedDeck) -> EditResult<String> {
        let (head, parts) = self.publish_change(published, |part| match part {
            ChangePart::Deck(deck) => change_json(deck),
            ChangePart::Slide(slide) => change_json(&slide),
        })?;
        Ok(format!("{}\n{}", change_json(&head)?, parts.join("\n")))
    }

    /// The deck as a change to `published`, and its parts as `write` makes them: the deck without
    /// its slides, then each slide the reader does not hold as it is now.
    #[cfg(any(feature = "engine", test))]
    pub(crate) fn publish_change<T>(
        &self,
        published: &mut PublishedDeck,
        write: impl Fn(ChangePart<'_>) -> EditResult<T>,
    ) -> EditResult<(ChangeHead, Vec<T>)> {
        let unpublished = self.unpublished_slides()?;
        let txn = self.doc.transact();
        let slides = required_map(&txn, SLIDES)?;
        let shapes = required_map(&txn, SHAPES)?;
        let stories = required_map(&txn, STORIES)?;
        let slide_ids = live_slide_ids(&txn)?;
        let mut last_picture = published.last_picture;
        let mut changed = Vec::new();
        let deck = snapshot_with_slides(&txn, &self.package, Vec::new())?;
        let mut parts = vec![write(ChangePart::Deck(&deck))?];
        for id in &slide_ids {
            let held = published.slides.get(id);
            if held.is_some() && unpublished.as_ref().is_some_and(|ids| !ids.contains(id)) {
                continue;
            }
            let mut pictures = SlidePictures::new();
            let mut reference = |shape_id: &str, text: Arc<str>| {
                let (id, _) = pictures.entry(shape_id.to_owned()).or_insert_with(|| {
                    let id = match held.and_then(|pictures| pictures.get(shape_id)) {
                        Some((id, previous)) if Arc::ptr_eq(previous, &text) => *id,
                        _ => {
                            last_picture += 1;
                            last_picture
                        }
                    };
                    (id, text)
                });
                id.to_string()
            };
            let slide = snapshot_slide(
                &slides,
                &shapes,
                &stories,
                &self.package,
                &txn,
                id,
                &mut ShapeWalk {
                    media: Some(&mut reference),
                    ..Default::default()
                },
            )?;
            parts.push(write(ChangePart::Slide(Box::new(slide)))?);
            changed.push((id, pictures));
        }
        let base = (published.state > 0).then_some(published.state);
        let sent_pictures = std::mem::replace(&mut published.last_picture, last_picture);
        published.state += 1;
        let live: HashSet<_> = slide_ids.iter().collect();
        published.slides.retain(|id, _| live.contains(id));
        let changed = changed
            .into_iter()
            .map(|(id, pictures)| {
                published.slides.insert(id.clone(), pictures);
                id.clone()
            })
            .collect();
        self.mark_published();
        let pictures = || published.slides.values().flat_map(BTreeMap::values);
        let head = ChangeHead {
            state: published.state,
            base,
            changed,
            pictures: pictures().map(|(id, _)| *id).collect(),
            added: pictures()
                .filter(|(id, _)| *id > sent_pictures)
                .map(|(id, text)| [AddedPicture::Id(*id), AddedPicture::Text(text.to_string())])
                .collect(),
            slide_ids,
        };
        Ok((head, parts))
    }

    #[cfg(any(feature = "engine", test))]
    pub(crate) fn session_metadata(&self) -> EditResult<DeckMetadata> {
        let txn = self.doc.transact();
        let slides = required_map(&txn, SLIDES)?;
        let declared = self.package.slides.iter();
        let hidden_parts: HashSet<&str> = declared
            .filter(|slide| slide.hidden == Some(true))
            .map(|slide| slide.part_path.as_str())
            .collect();
        let mut summaries = Vec::new();
        for slide_id in live_slide_ids(&txn)? {
            let slide = slides
                .get(&txn, &slide_id)
                .and_then(|value| value.cast::<MapRef>().ok())
                .ok_or_else(|| EditError::InvalidState(format!("missing slide {slide_id}")))?;
            let source = map_string(&slide, &txn, "sourcePartPath");
            let hidden = map_bool(&slide, &txn, "hidden").unwrap_or_else(|| {
                source.is_some_and(|source| hidden_parts.contains(source.as_str()))
            });
            summaries.push(SlideMetadata {
                id: slide_id,
                index: summaries.len(),
                name: map_string(&slide, &txn, "name"),
                layout_part_path: map_string(&slide, &txn, "layoutPartPath"),
                hidden,
            });
        }
        let layouts = self
            .package
            .layouts
            .iter()
            .map(|layout| LayoutMetadata {
                part_path: layout.part_path.clone(),
                name: layout.name.clone(),
                layout_type: layout.layout_type.clone(),
                master_part_path: layout_master_path(&self.package, layout).map(str::to_owned),
            })
            .collect();
        Ok(DeckMetadata {
            slides: summaries,
            layouts,
            size: slide_size(&txn, &self.package)?,
        })
    }

    /// Slide ids in deck order, matching `snapshot().slides` without walking shapes.
    pub fn slide_ids(&self) -> EditResult<Vec<String>> {
        live_slide_ids(&self.doc.transact())
    }

    #[doc(hidden)]
    pub fn slide_hidden_flags(&self) -> EditResult<Vec<Option<bool>>> {
        let txn = self.doc.transact();
        live_slide_ids(&txn)?
            .into_iter()
            .map(|id| {
                let slide = slide_ref(&txn, &id)?;
                let path = map_string(&slide, &txn, "sourcePartPath");
                let edit = map_bool(&slide, &txn, "hidden");
                Ok(slide_hidden(&self.package, path.as_deref(), edit))
            })
            .collect()
    }

    #[doc(hidden)]
    pub fn link_part_paths(&self) -> EditResult<Vec<Option<String>>> {
        let txn = self.doc.transact();
        let slides = required_map(&txn, SLIDES)?;
        live_link_part_paths(&txn, &self.package, &slides, &live_slide_ids(&txn)?)
    }

    /// Snapshot one slide without materializing the rest of the deck.
    pub fn slide_scope(&self, slide_index: usize) -> EditResult<SlideScope> {
        slide_scope(&self.doc, &self.package, slide_index)
    }

    pub fn insert_slide(
        &self,
        context: &EditCtx,
        index: u32,
        layout_part_path: Option<&str>,
    ) -> EditResult<SlideReceipt> {
        self.insert_slide_impl(context, index, layout_part_path, false)
    }

    /// Inserts a slide and instantiates its layout's editable text placeholders.
    pub fn insert_slide_with_placeholders(
        &self,
        context: &EditCtx,
        index: u32,
        layout_part_path: Option<&str>,
    ) -> EditResult<SlideReceipt> {
        self.insert_slide_impl(context, index, layout_part_path, true)
    }

    fn insert_slide_impl(
        &self,
        context: &EditCtx,
        index: u32,
        layout_part_path: Option<&str>,
        instantiate_placeholders: bool,
    ) -> EditResult<SlideReceipt> {
        let layout = match layout_part_path {
            Some(path) => Some(
                self.package
                    .layouts
                    .iter()
                    .find(|layout| layout.part_path == path)
                    .ok_or_else(|| {
                        EditError::InvalidState(format!("unknown slide layout {path:?}"))
                    })?,
            ),
            None => None,
        };
        let placeholders = if instantiate_placeholders {
            let size = self.slide_size()?;
            layout_placeholder_specs(&self.package, layout, size)?
        } else {
            Vec::new()
        };
        let (order, slides, shapes, stories, position, length) = {
            let txn = self.doc.transact();
            let order = required_order(&txn)?;
            let (position, length) = slide_insert_position(&order, &txn, index)?;
            (
                order,
                required_map(&txn, SLIDES)?,
                required_map(&txn, SHAPES)?,
                required_map(&txn, STORIES)?,
                position,
                length,
            )
        };
        let placeholder_ids: Vec<_> = placeholders
            .iter()
            .map(|_| {
                let shape_id = self.next_free_id("shape", &shapes, &self.doc.transact());
                let story_id = format!("story:{shape_id}:0");
                let paragraph_id = self.next_id("para");
                (shape_id, story_id, paragraph_id)
            })
            .collect();
        let mut txn = self.transact_for(context);
        let slide_id = self.next_free_id("slide", &slides, &txn);
        let slide = slides.insert(&mut txn, slide_id.as_str(), MapPrelim::default());
        slide.insert(&mut txn, "id", slide_id.as_str());
        slide.insert(&mut txn, "name", format!("Slide {}", length + 1));
        if let Some(layout_part_path) = layout_part_path {
            slide.insert(&mut txn, "layoutPartPath", layout_part_path);
        }
        let shape_order = slide.insert(&mut txn, "shapes", ArrayPrelim::default());
        for (spec, (shape_id, story_id, paragraph_id)) in placeholders.iter().zip(placeholder_ids) {
            seed_plain_story(
                &stories,
                &mut txn,
                &story_id,
                &paragraph_id,
                "",
                &crate::TextStyle::default(),
            );
            let shape = shapes.insert(&mut txn, shape_id.as_str(), MapPrelim::default());
            shape.insert(&mut txn, "id", shape_id.as_str());
            shape.insert(&mut txn, "sourceId", 0_f64);
            shape.insert(&mut txn, "kind", "shape");
            shape.insert(&mut txn, "textBox", false);
            shape.insert(&mut txn, "name", spec.name.as_str());
            shape.insert(&mut txn, "x", spec.transform.x as f64);
            shape.insert(&mut txn, "y", spec.transform.y as f64);
            shape.insert(&mut txn, "width", spec.transform.width as f64);
            shape.insert(&mut txn, "height", spec.transform.height as f64);
            shape.insert(&mut txn, "rotationDeg", spec.transform.rotation_deg);
            shape.insert(&mut txn, "flipH", spec.transform.flip_h);
            shape.insert(&mut txn, "flipV", spec.transform.flip_v);
            shape.insert(&mut txn, "geometry", spec.geometry.as_str());
            if let Some(adjust_values_json) = &spec.adjust_values_json {
                shape.insert(&mut txn, "adjustValuesJson", adjust_values_json.as_str());
            }
            shape.insert(&mut txn, "placeholderJson", spec.placeholder_json.as_str());
            shape.insert(
                &mut txn,
                "textStories",
                string_array(std::slice::from_ref(&story_id)),
            );
            shape.insert(&mut txn, "children", string_array(&[]));
            shape_order.push_back(&mut txn, shape_id.as_str());
        }
        order.insert(&mut txn, position, slide_id.as_str());
        Ok(SlideReceipt {
            slide_id,
            from_index: None,
            to_index: Some(index),
        })
    }

    pub fn set_slide_layout(
        &self,
        context: &EditCtx,
        slide_id: &str,
        layout_part_path: &str,
        mapping: &[(String, u32)],
    ) -> EditResult<()> {
        let target = self
            .package
            .layouts
            .iter()
            .find(|layout| layout.part_path == layout_part_path)
            .ok_or_else(|| {
                EditError::InvalidState(format!("unknown slide layout {layout_part_path:?}"))
            })?;
        let txn = self.doc.transact();
        let slide = slide_ref(&txn, slide_id)?;
        let current_path = map_string(&slide, &txn, "layoutPartPath");
        if current_path.as_deref() == Some(layout_part_path) && mapping.is_empty() {
            return Ok(());
        }
        let current = self
            .package
            .layouts
            .iter()
            .find(|layout| Some(layout.part_path.as_str()) == current_path.as_deref())
            .ok_or_else(|| EditError::InvalidState("slide has no known layout".into()))?;
        let master = layout_master_path(&self.package, current);
        if master.is_none() || master != layout_master_path(&self.package, target) {
            return Err(EditError::InvalidState(
                "layout belongs to another master".into(),
            ));
        }
        let mut source_shapes = ShapeEntries::default();
        if !mapping.is_empty() {
            for id in live_shape_order(&slide_shape_order(&slide, &txn)?, &txn)? {
                collect_shape_entries(&txn, &id, &mut HashSet::new(), &mut source_shapes)?;
            }
        }
        let mut used_targets = HashSet::new();
        let mut used_shapes = HashSet::new();
        let mut changes = Vec::new();
        for (shape_id, target_id) in mapping {
            if !source_shapes.seen_shape_ids.contains(shape_id) {
                return Err(EditError::ShapeNotFound(shape_id.to_owned()));
            }
            let shape = shape_ref(&txn, shape_id)?;
            let placeholder: Option<Placeholder> = optional_json(&shape, &txn, "placeholderJson")?;
            if placeholder.is_none() {
                return Err(EditError::InvalidState(
                    "mapped shape is not a placeholder".into(),
                ));
            }
            if !used_targets.insert(target_id) || !used_shapes.insert(shape_id) {
                return Err(EditError::InvalidState(
                    "placeholder mapping must be one-to-one".into(),
                ));
            }
            let target_placeholder =
                layout_placeholder(&target.shapes, *target_id).ok_or_else(|| {
                    EditError::InvalidState(format!("unknown layout placeholder {target_id}"))
                })?;
            let json = serde_json::to_string(target_placeholder)
                .map_err(|error| EditError::Json(error.to_string()))?;
            if placeholder.as_ref() != Some(target_placeholder) {
                changes.push((shape, json));
            }
        }
        let layout_changed = current_path.as_deref() != Some(layout_part_path);
        drop(txn);
        if !layout_changed && changes.is_empty() {
            return Ok(());
        }
        let mut txn = self.transact_for(context);
        if layout_changed {
            slide.insert(&mut txn, "layoutPartPath", layout_part_path);
        }
        for (shape, json) in changes {
            shape.insert(&mut txn, "placeholderJson", json);
        }
        Ok(())
    }

    pub fn duplicate_slide(
        &self,
        context: &EditCtx,
        slide_id: &str,
        index: u32,
    ) -> EditResult<SlideReceipt> {
        let mut new_tables = Vec::new();
        let (new_id, order, position, slides, shapes, stories, mut slide, copies) = {
            let txn = self.doc.transact();
            let order = required_order(&txn)?;
            let (position, _) = slide_insert_position(&order, &txn, index)?;
            let source = slide_ref(&txn, slide_id)?;
            let slides = required_map(&txn, SLIDES)?;
            let shapes = required_map(&txn, SHAPES)?;
            let stories = required_map(&txn, STORIES)?;
            let mut slide = source.as_prelim(&txn);
            slide.insert(
                "notes".into(),
                slide_notes(&source, &txn, &self.package).into(),
            );
            let roots = live_shape_order(&slide_shape_order(&source, &txn)?, &txn)?;
            let mut entries = ShapeEntries::default();
            for id in &roots {
                collect_shape_entries(&txn, id, &mut HashSet::new(), &mut entries)?;
            }
            let new_id = self.next_free_id("slide", &slides, &txn);
            let rename = |id: &str| -> String {
                if let Some(tail) = id.strip_prefix(slide_id) {
                    format!("{new_id}{tail}")
                } else {
                    format!("{new_id}:copy:{id}")
                }
            };
            let mut copies = Vec::new();
            for id in entries.shape_ids {
                let source_shape = shape_ref(&txn, &id)?;
                let mut shape = source_shape.as_prelim(&txn);
                let new_shape_id = rename(&id);
                if crate::table::is_new(&source_shape, &txn) {
                    if self.collaborative.get() {
                        return Err(EditError::CollaborativeStructureOperation);
                    }
                    new_tables.push(new_shape_id.clone());
                }
                shape.insert("id".into(), new_shape_id.clone().into());
                if let Some(group) =
                    map_string(&source_shape, &txn, GROUP_ID).filter(|group| !group.is_empty())
                {
                    shape.insert(GROUP_ID.into(), rename(&group).into());
                }
                let children = live_children(&txn, &id)?;
                shape.insert(
                    "children".into(),
                    string_array(&children.iter().map(|id| rename(id)).collect::<Vec<_>>()).into(),
                );
                let texts = map_string_array(&source_shape, &txn, "textStories")?;
                let mut new_texts = Vec::new();
                for text_id in texts {
                    let new_text_id = text_id.replacen(&id, &new_shape_id, 1);
                    let key = crate::table::storage_key(&txn, &text_id)?;
                    let text = stories
                        .get(&txn, &key)
                        .ok_or_else(|| EditError::StoryNotFound(text_id.clone()))?
                        .cast::<TextRef>()
                        .map_err(|_| EditError::StoryNotFound(text_id.clone()))?;
                    copies.push((
                        Some((text_id, key)),
                        new_text_id.clone(),
                        In::Text(text.as_prelim(&txn)),
                    ));
                    new_texts.push(new_text_id);
                }
                let mut structure: Option<pptx_parse::TableStructure> =
                    optional_json(&source_shape, &txn, "tableStructureJson")?;
                if let Some(structure) = &mut structure {
                    structure.story_keys.clone_from(&new_texts);
                    shape.insert("tableStoryKeys".into(), string_array(&new_texts).into());
                    shape.insert(
                        "tableStructureJson".into(),
                        serde_json::to_string(structure)
                            .map_err(|error| EditError::Json(error.to_string()))?
                            .into(),
                    );
                }
                shape.insert("textStories".into(), string_array(&new_texts).into());
                copies.push((None, new_shape_id, shape.into()));
            }
            slide.insert(
                "shapes".into(),
                ArrayPrelim::from(roots.iter().map(|id| rename(id)).collect::<Vec<_>>()).into(),
            );
            (
                new_id, order, position, slides, shapes, stories, slide, copies,
            )
        };
        let (comments, comment_copies) = {
            let txn = self.doc.transact();
            (
                required_map(&txn, crate::COMMENTS)?,
                crate::comments::duplicate_comments(&txn, slide_id, &new_id)?,
            )
        };
        slide.insert("id".into(), new_id.clone().into());
        let start = self.written();
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        for (story, id, value) in copies {
            if let Some((source_id, source_key)) = story {
                let text = stories
                    .insert(&mut txn, id.as_str(), value)
                    .cast::<TextRef>()
                    .map_err(|_| EditError::StoryNotFound(id.clone()))?;
                crate::story::materialize_paragraph_joins(&text, &mut txn, &source_id)?;
                let prefix = format!("para:{source_key}:");
                for diff in text.diff(&txn, YChange::identity) {
                    if let Out::YMap(marker) = diff.insert {
                        let copied_id = map_string(&marker, &txn, crate::PARA_ID)
                            .and_then(|old| {
                                old.strip_prefix(&prefix)
                                    .filter(|index| index.parse::<usize>().is_ok())
                                    .map(|index| format!("para:{id}:{index}"))
                            })
                            .unwrap_or_else(|| self.next_id("para"));
                        marker.insert(&mut txn, crate::PARA_ID, copied_id);
                    }
                }
            } else {
                shapes.insert(&mut txn, id, value);
            }
        }
        for (id, comment) in comment_copies {
            comments.insert(&mut txn, id, comment);
        }
        slides.insert(&mut txn, new_id.as_str(), slide);
        order.insert(&mut txn, position, new_id.as_str());
        drop(txn);
        self.automatic_undo_barrier();
        for shape_id in &new_tables {
            self.track_table_since(shape_id, start);
            self.drop_history_when_shared();
        }
        Ok(SlideReceipt {
            slide_id: new_id,
            from_index: None,
            to_index: Some(index),
        })
    }

    pub fn slide_size(&self) -> EditResult<SlideSize> {
        slide_size(&self.doc.transact(), &self.package)
    }

    /// Changes the size of every slide; shapes keep their position and size.
    pub fn set_slide_size(
        &self,
        context: &EditCtx,
        size: SlideSize,
    ) -> EditResult<SlideSizeReceipt> {
        // Peers on the previous release save a deck in the size of its file.
        if self.collaborative.get() {
            return Err(EditError::CollaborativeStructureOperation);
        }
        if !size.is_valid() {
            return Err(EditError::InvalidSlideSize {
                width: size.width,
                height: size.height,
            });
        }
        let before = self.slide_size()?;
        if before != size {
            let meta = required_map(&self.doc.transact(), META)?;
            self.automatic_undo_barrier();
            self.raise_version()?;
            let mut txn = self.transact_for(context);
            meta.insert(&mut txn, "widthEmu", size.width as f64);
            meta.insert(&mut txn, "heightEmu", size.height as f64);
            drop(txn);
            self.automatic_undo_barrier();
            self.drop_history_when_shared();
        }
        Ok(SlideSizeReceipt {
            before,
            after: size,
        })
    }

    pub fn set_slide_notes(&self, context: &EditCtx, slide_id: &str, text: &str) -> EditResult<()> {
        crate::model::validate_xml_text(text)?;
        let slide = slide_ref(&self.doc.transact(), slide_id)?;
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        slide.insert(&mut txn, "notes", text);
        drop(txn);
        self.automatic_undo_barrier();
        Ok(())
    }

    /// Replaces a slide's background; `None` removes the declaration so the
    /// layout or master background shows.
    pub fn set_slide_background(
        &self,
        context: &EditCtx,
        slide_id: &str,
        background: Option<&ShapeFill>,
    ) -> EditResult<SlideBackgroundReceipt> {
        if let Some(background) = background {
            validate_background(background)?;
        }
        let background = background.map(normalized_background);
        let read = self.doc.transact();
        let slide = slide_ref(&read, slide_id)?;
        let (before, _) = slide_background(&slide, &read, &self.package);
        drop(read);
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        match &background {
            Some(background) => {
                insert_json(&slide, &mut txn, "backgroundJson", Some(background))?;
            }
            None => {
                slide.remove(&mut txn, "backgroundJson");
                slide.insert(&mut txn, "backgroundCleared", true);
            }
        }
        drop(txn);
        self.automatic_undo_barrier();
        Ok(SlideBackgroundReceipt {
            slide_id: slide_id.to_owned(),
            before,
            after: background,
        })
    }

    /// Leaves a slide out of the slide show, or puts it back in.
    pub fn set_slide_hidden(
        &self,
        context: &EditCtx,
        slide_id: &str,
        hidden: bool,
    ) -> EditResult<SlideHiddenReceipt> {
        // peers on the previous release would save the slide as the file shows it
        if self.is_collaborative() {
            return Err(EditError::CollaborativeStructureOperation);
        }
        let read = self.doc.transact();
        let slide = slide_ref(&read, slide_id)?;
        let source = map_string(&slide, &read, "sourcePartPath");
        let declared = slide_hidden(&self.package, source.as_deref(), None);
        let before = map_bool(&slide, &read, "hidden").or(declared);
        drop(read);
        if before != Some(hidden) {
            self.automatic_undo_barrier();
            self.raise_version()?;
            let mut txn = self.transact_for(context);
            if declared == Some(hidden) {
                slide.remove(&mut txn, "hidden");
            } else {
                slide.insert(&mut txn, "hidden", hidden);
            }
            let changes = txn.insert_set().merge(txn.delete_set());
            drop(txn);
            self.undo.borrow_mut().track_structure(slide_id, changes);
            self.automatic_undo_barrier();
        }
        Ok(SlideHiddenReceipt {
            slide_id: slide_id.to_owned(),
            before,
            after: hidden,
        })
    }

    /// Gives every listed slide the same transition, as one undo step; `None` removes it.
    pub fn set_slide_transition<S: AsRef<str>>(
        &self,
        context: &EditCtx,
        slide_ids: &[S],
        transition: Option<&SlideTransition>,
    ) -> EditResult<SlideTransitionReceipt> {
        // Peers on the previous release save a slide with the transition of its file.
        if self.collaborative.get() {
            return Err(EditError::CollaborativeStructureOperation);
        }
        let after = transition.map(normalized_transition);
        let same = |other: Option<&SlideTransition>| other == transition || other == after.as_ref();
        let mut changes = Vec::new();
        let mut changed_slides = Vec::new();
        {
            let read = self.doc.transact();
            let mut seen = HashSet::new();
            for id in slide_ids.iter().map(AsRef::as_ref) {
                let slide = slide_ref(&read, id)?;
                let restores = same(declared_transition(&slide, &read, &self.package));
                if !restores {
                    validate_transition(transition)?;
                }
                if !seen.insert(id)
                    || same(slide_transition(&slide, &read, &self.package).as_deref())
                {
                    continue;
                }
                changes.push((slide, restores));
                changed_slides.push(id.to_owned());
            }
        }
        if !changes.is_empty() {
            let json = serde_json::to_string(&after)
                .map_err(|error| EditError::Json(error.to_string()))?;
            self.automatic_undo_barrier();
            self.raise_version()?;
            let mut txn = self.transact_for(context);
            for (slide, restores) in changes {
                if restores {
                    slide.remove(&mut txn, "transitionJson");
                } else {
                    slide.insert(&mut txn, "transitionJson", json.as_str());
                }
            }
            drop(txn);
            self.automatic_undo_barrier();
            self.drop_history_when_shared();
        }
        Ok(SlideTransitionReceipt {
            changed_slides,
            after,
        })
    }

    pub fn delete_slide(&self, context: &EditCtx, slide_id: &str) -> EditResult<SlideReceipt> {
        let mut txn = self.transact_for(context);
        let order = required_order(&txn)?;
        let index = live_slide_index(&txn, slide_id)?;
        let slide = slide_ref(&txn, slide_id)?;
        let shape_order = slide_shape_order(&slide, &txn)?;
        let shape_ids = live_shape_order(&shape_order, &txn)?;
        tombstone_shapes(&mut txn, &shape_ids)?;
        remove_slide_entries(&order, &mut txn, slide_id);
        slide.remove(&mut txn, "id");
        Ok(SlideReceipt {
            slide_id: slide_id.to_owned(),
            from_index: Some(index),
            to_index: None,
        })
    }

    pub fn move_slide(
        &self,
        context: &EditCtx,
        slide_id: &str,
        to_index: u32,
    ) -> EditResult<SlideReceipt> {
        let mut txn = self.transact_for(context);
        let order = required_order(&txn)?;
        let length = live_slide_order(&txn)?.len() as u32;
        if to_index >= length {
            return Err(EditError::OutOfBounds {
                index: to_index,
                length,
            });
        }
        let from_index = live_slide_index(&txn, slide_id)?;
        if from_index != to_index {
            remove_slide_entries(&order, &mut txn, slide_id);
            let (position, _) = slide_insert_position(&order, &txn, to_index)?;
            order.insert(&mut txn, position, slide_id);
        }
        Ok(SlideReceipt {
            slide_id: slide_id.to_owned(),
            from_index: Some(from_index),
            to_index: Some(to_index),
        })
    }

    pub fn add_text_box(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &ShapeDraft,
    ) -> EditResult<ShapeReceipt> {
        validate_rect(draft.rect)?;
        crate::model::validate_xml_text(&draft.name)?;
        crate::model::validate_xml_text(&draft.text)?;
        validate_text_insets(draft.text_insets.as_ref()).map_err(EditError::InvalidGeometry)?;
        crate::story::validate_style_values(
            draft.style.font_family.as_deref(),
            draft.style.underline.as_deref(),
            draft.style.strike.as_deref(),
            draft.style.color.as_deref(),
            draft.style.font_size_pt,
            draft.style.spacing_pt,
            draft.style.baseline_pct,
            draft.style.kern_pt,
        )?;
        let text_insets_json = draft
            .text_insets
            .filter(|insets| !insets.is_empty())
            .map(|insets| {
                serde_json::to_string(&insets).map_err(|error| EditError::Json(error.to_string()))
            })
            .transpose()?;
        let fill_json = serde_json::to_string(&ShapeFill::named("none"))
            .map_err(|error| EditError::Json(error.to_string()))?;
        let (order, index, shapes, stories) = {
            let txn = self.doc.transact();
            let slide = slide_ref(&txn, slide_id)?;
            let order = slide_shape_order(&slide, &txn)?;
            let index = order.len(&txn);
            (
                order,
                index,
                required_map(&txn, SHAPES)?,
                required_map(&txn, STORIES)?,
            )
        };
        let shape_id = self.next_free_id("shape", &shapes, &self.doc.transact());
        let story_id = format!("story:{shape_id}:0");
        let paragraph_id = self.next_id("para");
        let mut txn = self.transact_for(context);
        seed_plain_story(
            &stories,
            &mut txn,
            &story_id,
            &paragraph_id,
            &draft.text,
            &draft.style,
        );
        let shape = shapes.insert(&mut txn, shape_id.as_str(), MapPrelim::default());
        shape.insert(&mut txn, "id", shape_id.as_str());
        shape.insert(&mut txn, "sourceId", 0_f64);
        shape.insert(&mut txn, "kind", "shape");
        shape.insert(&mut txn, "textBox", true);
        if let Some(anchor) = draft.text_anchor {
            shape.insert(&mut txn, "textAnchor", anchor.as_str());
        }
        if let Some(autofit) = draft.autofit {
            shape.insert(&mut txn, "autofit", autofit.as_str());
        }
        if let Some(insets_json) = text_insets_json {
            shape.insert(&mut txn, "textInsetsJson", insets_json);
        }
        shape.insert(&mut txn, "name", draft.name.as_str());
        shape.insert(&mut txn, "x", draft.rect.x as f64);
        shape.insert(&mut txn, "y", draft.rect.y as f64);
        shape.insert(&mut txn, "width", draft.rect.width as f64);
        shape.insert(&mut txn, "height", draft.rect.height as f64);
        shape.insert(&mut txn, "rotationDeg", 0_f64);
        shape.insert(&mut txn, "flipH", false);
        shape.insert(&mut txn, "flipV", false);
        shape.insert(&mut txn, "geometry", "rect");
        shape.insert(&mut txn, "fillJson", fill_json);
        shape.insert(
            &mut txn,
            "textStories",
            string_array(std::slice::from_ref(&story_id)),
        );
        shape.insert(&mut txn, "children", string_array(&[]));
        order.push_back(&mut txn, shape_id.as_str());
        Ok(ShapeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id,
            index,
        })
    }

    pub fn add_shape(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &PresetShapeDraft,
    ) -> EditResult<ShapeReceipt> {
        validate_rect(draft.rect)?;
        crate::model::validate_xml_text(&draft.name)?;
        if draft.text.is_none() && (draft.style.is_some() || draft.text_anchor.is_some()) {
            return Err(EditError::InvalidText(
                "shape style and textAnchor require text".to_owned(),
            ));
        }
        if let Some(text) = &draft.text {
            crate::model::validate_xml_text(text)?;
            if let Some(style) = &draft.style {
                crate::story::validate_style_values(
                    style.font_family.as_deref(),
                    style.underline.as_deref(),
                    style.strike.as_deref(),
                    style.color.as_deref(),
                    style.font_size_pt,
                    style.spacing_pt,
                    style.baseline_pct,
                    style.kern_pt,
                )?;
            }
        }
        let aspect_ratio = draft.rect.width as f64 / draft.rect.height as f64;
        if preset_geometry_to_path(&draft.geometry, &Default::default(), aspect_ratio).is_none()
            && ooxml_drawingml::preset_geometry_layers(
                &draft.geometry,
                &Default::default(),
                aspect_ratio,
            )
            .is_none()
        {
            return Err(EditError::InvalidGeometry(format!(
                "unsupported preset geometry {}",
                draft.geometry
            )));
        }
        let fill = shape_fill(draft.fill.as_deref())?;
        let adjust_values = preset_geometry_default_adjustments(&draft.geometry)
            .into_iter()
            .collect::<BTreeMap<_, _>>();
        let adjust_values_json = serde_json::to_string(&adjust_values)
            .map_err(|error| EditError::Json(error.to_string()))?;
        let fill_json =
            serde_json::to_string(&fill).map_err(|error| EditError::Json(error.to_string()))?;
        let (order, index, shapes, stories) = {
            let txn = self.doc.transact();
            let slide = slide_ref(&txn, slide_id)?;
            let order = slide_shape_order(&slide, &txn)?;
            let index = order.len(&txn);
            (
                order,
                index,
                required_map(&txn, SHAPES)?,
                required_map(&txn, STORIES)?,
            )
        };
        let shape_id = self.next_free_id("shape", &shapes, &self.doc.transact());
        let text_story = draft.text.as_ref().map(|text| {
            let story_id = format!("story:{shape_id}:0");
            let paragraph_id = self.next_id("para");
            (story_id, paragraph_id, text.as_str())
        });
        let mut txn = self.transact_for(context);
        let default_style = TextStyle::default();
        let mut story_ids = Vec::new();
        if let Some((story_id, paragraph_id, text)) = text_story {
            seed_plain_story(
                &stories,
                &mut txn,
                &story_id,
                &paragraph_id,
                text,
                draft.style.as_ref().unwrap_or(&default_style),
            );
            story_ids.push(story_id);
        }
        let shape = shapes.insert(&mut txn, shape_id.as_str(), MapPrelim::default());
        shape.insert(&mut txn, "id", shape_id.as_str());
        shape.insert(&mut txn, "sourceId", 0_f64);
        shape.insert(&mut txn, "kind", "shape");
        shape.insert(&mut txn, "name", draft.name.as_str());
        shape.insert(&mut txn, "x", draft.rect.x as f64);
        shape.insert(&mut txn, "y", draft.rect.y as f64);
        shape.insert(&mut txn, "width", draft.rect.width as f64);
        shape.insert(&mut txn, "height", draft.rect.height as f64);
        shape.insert(&mut txn, "rotationDeg", 0_f64);
        shape.insert(&mut txn, "flipH", false);
        shape.insert(&mut txn, "flipV", false);
        shape.insert(&mut txn, "geometry", draft.geometry.as_str());
        shape.insert(&mut txn, "adjustValuesJson", adjust_values_json);
        shape.insert(&mut txn, "fillJson", fill_json);
        if let Some(anchor) = draft.text_anchor {
            shape.insert(&mut txn, "textAnchor", anchor.as_str());
        }
        shape.insert(&mut txn, "textStories", string_array(&story_ids));
        shape.insert(&mut txn, "children", string_array(&[]));
        order.push_back(&mut txn, shape_id.as_str());
        Ok(ShapeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id,
            index,
        })
    }

    /// Adds a straight, bent, or curved connector line between two slide coordinates in EMU.
    pub fn add_line(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &LineDraft,
    ) -> EditResult<ShapeReceipt> {
        crate::model::validate_xml_text(&draft.name)?;
        let geometry = draft.geometry.as_deref().unwrap_or("line");
        if !is_connector_geometry(geometry) {
            return Err(EditError::InvalidGeometry(format!(
                "unsupported connector geometry {geometry}"
            )));
        }
        validate_coordinate(draft.from.x)?;
        validate_coordinate(draft.from.y)?;
        validate_coordinate(draft.to.x)?;
        validate_coordinate(draft.to.y)?;
        if draft.from == draft.to {
            return Err(EditError::InvalidGeometry(
                "line endpoints must differ".to_owned(),
            ));
        }
        let width_u = draft.from.x.abs_diff(draft.to.x);
        let height_u = draft.from.y.abs_diff(draft.to.y);
        if width_u > MAX_GEOMETRY as u64 || height_u > MAX_GEOMETRY as u64 {
            return Err(EditError::InvalidGeometry(
                "line span exceeds the safe range".to_owned(),
            ));
        }
        let placement = match (draft.from_side, draft.to_side) {
            (Some(from_side), Some(to_side)) => {
                if draft.geometry.is_some() && !geometry.starts_with("bentConnector") {
                    return Err(EditError::InvalidGeometry(format!(
                        "{geometry} does not support fromSide and toSide"
                    )));
                }
                let detour = draft.detour.unwrap_or(DEFAULT_CONNECTOR_DETOUR);
                if !(MIN_CONNECTOR_DETOUR..=MAX_CONNECTOR_DETOUR).contains(&detour) {
                    return Err(EditError::InvalidGeometry(format!(
                        "detour must be between {MIN_CONNECTOR_DETOUR} and {MAX_CONNECTOR_DETOUR} EMU"
                    )));
                }
                route_connector(draft.from, draft.to, from_side, to_side, detour)
            }
            (None, None) if draft.detour.is_none() => LinePlacement {
                geometry,
                rect: ShapeRect {
                    x: draft.from.x.min(draft.to.x),
                    y: draft.from.y.min(draft.to.y),
                    width: width_u as i64,
                    height: height_u as i64,
                },
                rotation_deg: 0.0,
                flip_h: draft.to.x < draft.from.x,
                flip_v: draft.to.y < draft.from.y,
                adjustments: Vec::new(),
            },
            _ => {
                return Err(EditError::InvalidGeometry(
                    "a routed connector needs both fromSide and toSide".to_owned(),
                ));
            }
        };
        validate_shape_rect(placement.rect, true)?;
        let default_stroke = ShapeStroke {
            color: Some("#000000".to_owned()),
            width_pt: Some(1.0),
            ..ShapeStroke::default()
        };
        let stroke = match &draft.stroke {
            Some(stroke) if !is_empty_stroke(stroke) => stroke,
            _ => &default_stroke,
        };
        let outline = stroked_outline(None, stroke)?;
        let outline_json =
            serde_json::to_string(&outline).map_err(|error| EditError::Json(error.to_string()))?;
        let mut adjust_values = preset_geometry_default_adjustments(placement.geometry)
            .into_iter()
            .collect::<BTreeMap<_, _>>();
        for (index, value) in placement.adjustments.iter().enumerate() {
            adjust_values.insert(format!("adj{}", index + 1), *value);
        }
        if let Some(custom) = &draft.adjust_values {
            validate_connector_adjustments(placement.geometry, custom)?;
            adjust_values.extend(custom.clone());
        }
        let adjust_values_json = serde_json::to_string(&adjust_values)
            .map_err(|error| EditError::Json(error.to_string()))?;
        let (order, index, shapes) = {
            let txn = self.doc.transact();
            let slide = slide_ref(&txn, slide_id)?;
            let order = slide_shape_order(&slide, &txn)?;
            let index = order.len(&txn);
            (order, index, required_map(&txn, SHAPES)?)
        };
        let shape_id = self.next_free_id("shape", &shapes, &self.doc.transact());
        let mut txn = self.transact_for(context);
        let shape = shapes.insert(&mut txn, shape_id.as_str(), MapPrelim::default());
        shape.insert(&mut txn, "id", shape_id.as_str());
        shape.insert(&mut txn, "sourceId", 0_f64);
        shape.insert(&mut txn, "kind", "shape");
        shape.insert(&mut txn, "name", draft.name.as_str());
        shape.insert(&mut txn, "x", placement.rect.x as f64);
        shape.insert(&mut txn, "y", placement.rect.y as f64);
        shape.insert(&mut txn, "width", placement.rect.width as f64);
        shape.insert(&mut txn, "height", placement.rect.height as f64);
        shape.insert(&mut txn, "rotationDeg", placement.rotation_deg);
        shape.insert(&mut txn, "flipH", placement.flip_h);
        shape.insert(&mut txn, "flipV", placement.flip_v);
        shape.insert(&mut txn, "geometry", placement.geometry);
        shape.insert(&mut txn, "adjustValuesJson", adjust_values_json);
        shape.insert(&mut txn, "outlineJson", outline_json);
        shape.insert(&mut txn, "textStories", string_array(&[]));
        shape.insert(&mut txn, "children", string_array(&[]));
        order.push_back(&mut txn, shape_id.as_str());
        Ok(ShapeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id,
            index,
        })
    }

    /// Resolves a display-list image from the source package or shared edits.
    pub fn media_bytes(&self, asset_id: &str) -> EditResult<Vec<u8>> {
        if let Some(shape_id) = asset_id.strip_prefix("pending-media:") {
            let txn = self.doc.transact();
            let shape = shape_ref(&txn, shape_id)?;
            let encoded = map_string(&shape, &txn, "pendingMediaBase64")
                .ok_or_else(|| EditError::InvalidState("pending media was not found".to_owned()))?;
            return base64::engine::general_purpose::STANDARD
                .decode(encoded)
                .map_err(|error| {
                    EditError::InvalidState(format!("invalid pending image data: {error}"))
                });
        }
        self.package()
            .media
            .iter()
            .find(|media| media.part_path == asset_id)
            .map(|media| media.bytes.clone())
            .ok_or_else(|| EditError::InvalidState("media part was not found".to_owned()))
    }

    /// `save` mints the media part, content-type default and relationship.
    pub fn add_picture(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &PictureDraft,
    ) -> EditResult<ShapeReceipt> {
        validate_rect(draft.rect)?;
        crate::model::validate_xml_text(&draft.name)?;
        if draft.media_bytes.is_empty() {
            return Err(EditError::InvalidState(
                "a picture needs image data".to_owned(),
            ));
        }
        if draft.media_bytes.len() > MAX_PENDING_PICTURE_BYTES {
            return Err(EditError::InvalidState(format!(
                "image is {} bytes, exceeds the {MAX_PENDING_PICTURE_BYTES}-byte limit",
                draft.media_bytes.len()
            )));
        }
        if !pptx_parse::is_supported_image_content_type(&draft.content_type) {
            return Err(EditError::InvalidState(format!(
                "unsupported image type {:?}",
                draft.content_type
            )));
        }
        let (order, index, shapes) = {
            let txn = self.doc.transact();
            let slide = slide_ref(&txn, slide_id)?;
            let order = slide_shape_order(&slide, &txn)?;
            let index = order.len(&txn);
            (order, index, required_map(&txn, SHAPES)?)
        };
        let shape_id = self.next_free_id("shape", &shapes, &self.doc.transact());
        let mut txn = self.transact_for(context);
        let shape = shapes.insert(&mut txn, shape_id.as_str(), MapPrelim::default());
        shape.insert(&mut txn, "id", shape_id.as_str());
        shape.insert(&mut txn, "sourceId", 0_f64);
        shape.insert(&mut txn, "kind", "picture");
        shape.insert(&mut txn, "aspectRatioLocked", true);
        shape.insert(&mut txn, "name", draft.name.as_str());
        shape.insert(&mut txn, "x", draft.rect.x as f64);
        shape.insert(&mut txn, "y", draft.rect.y as f64);
        shape.insert(&mut txn, "width", draft.rect.width as f64);
        shape.insert(&mut txn, "height", draft.rect.height as f64);
        shape.insert(&mut txn, "rotationDeg", 0_f64);
        shape.insert(&mut txn, "flipH", false);
        shape.insert(&mut txn, "flipV", false);
        shape.insert(&mut txn, "geometry", "rect");
        shape.insert(
            &mut txn,
            "pendingMediaBase64",
            base64::engine::general_purpose::STANDARD.encode(&draft.media_bytes),
        );
        shape.insert(
            &mut txn,
            "pendingMediaContentType",
            draft.content_type.as_str(),
        );
        shape.insert(&mut txn, "textStories", string_array(&[]));
        shape.insert(&mut txn, "children", string_array(&[]));
        order.push_back(&mut txn, shape_id.as_str());
        Ok(ShapeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id,
            index,
        })
    }

    pub fn set_shape_fill(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        color: Option<&str>,
    ) -> EditResult<ShapeFillReceipt> {
        let fill = shape_fill(color)?;
        let mut txn = self.transact_for(context);
        require_shape_membership(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        require_shape_kind(&shape, &txn)?;
        let before = optional_json::<ShapeFill, _>(&shape, &txn, "fillJson")?
            .as_ref()
            .and_then(fill_color);
        insert_json(&shape, &mut txn, "fillJson", Some(&fill))?;
        Ok(ShapeFillReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            before,
            after: fill_color(&fill),
        })
    }

    pub fn set_shape_stroke(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        stroke: &ShapeStroke,
    ) -> EditResult<ShapeStrokeReceipt> {
        stroked_outline(None, stroke)?;
        let mut txn = self.transact_for(context);
        require_shape_membership(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        require_shape_kind(&shape, &txn)?;
        let existing = optional_json::<ShapeOutline, _>(&shape, &txn, "outlineJson")?;
        let before = existing.as_ref().and_then(outline_stroke);
        let outline = stroked_outline(existing, stroke)?;
        insert_json(&shape, &mut txn, "outlineJson", Some(&outline))?;
        Ok(ShapeStrokeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            before,
            after: outline_stroke(&outline),
        })
    }

    pub fn set_shape_adjust(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        adjustments: &BTreeMap<String, f64>,
    ) -> EditResult<ShapeAdjustReceipt> {
        validate_adjustments(adjustments)?;
        let mut txn = self.transact_for(context);
        require_shape_membership(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        require_shape_kind(&shape, &txn)?;
        let geometry = required_string(&shape, &txn, "geometry")?;
        if geometry == "custom" {
            return Err(EditError::InvalidGeometry(
                "custom geometry does not support shape adjustments".to_owned(),
            ));
        }
        if !map_bool(&shape, &txn, "hasPresetGeometry").unwrap_or(true) {
            return Err(EditError::InvalidGeometry(
                "shape without preset geometry does not support shape adjustments".to_owned(),
            ));
        }
        let before = optional_json(&shape, &txn, "adjustValuesJson")?.unwrap_or_else(BTreeMap::new);
        let mut after = BTreeMap::new();
        for (name, value) in adjustments {
            after.insert(name.clone(), clamp_adjustment(&geometry, name, *value));
        }
        insert_json(&shape, &mut txn, "adjustValuesJson", Some(&after))?;
        Ok(ShapeAdjustReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            before,
            after,
        })
    }

    /// Turns a shape around its center to `degrees` clockwise. Tables and other
    /// graphic frames have no rotation.
    pub fn set_shape_rotation(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        degrees: f64,
    ) -> EditResult<ShapeRotationReceipt> {
        let after = normalize_rotation(degrees)?;
        let mut txn = self.transact_for(context);
        require_shape_membership(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        if required_string(&shape, &txn, "kind")? == "graphicFrame" {
            return Err(EditError::InvalidGeometry(
                "graphic frames cannot be rotated".to_owned(),
            ));
        }
        let source = self.layout_source(&txn, slide_id, &shape)?;
        let rect = shape_rect(&shape, &txn)?;
        if source.is_none() && rect.width <= 0 && rect.height <= 0 {
            return Err(EditError::InvalidGeometry(
                "a shape without a size cannot be rotated".to_owned(),
            ));
        }
        let before = normalize_rotation(match source {
            Some((transform, true)) => transform.rotation_deg,
            _ => map_number(&shape, &txn, "rotationDeg").unwrap_or_default(),
        })?;
        if before != after {
            self.materialize_inherited(&mut txn, slide_id, &shape)?;
            if let Some((transform, _)) = source {
                shape.insert(&mut txn, "x", transform.x as f64);
                shape.insert(&mut txn, "y", transform.y as f64);
            }
            shape.insert(&mut txn, "rotationDeg", after);
        }
        Ok(ShapeRotationReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            before,
            after,
        })
    }

    pub fn remove_shape(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> EditResult<ShapeReceipt> {
        let mut txn = self.transact_for(context);
        let slide = slide_ref(&txn, slide_id)?;
        let order = slide_shape_order(&slide, &txn)?;
        let ids = live_shape_order(&order, &txn)?;
        let index =
            ids.iter()
                .position(|id| id == shape_id)
                .ok_or_else(|| EditError::ShapeNotFound(shape_id.to_owned()))? as u32;
        tombstone_shapes(&mut txn, &[shape_id.to_owned()])?;
        for (index, id) in string_array_ref(&order, &txn).iter().enumerate().rev() {
            if id == shape_id {
                order.remove(&mut txn, index as u32);
            }
        }
        Ok(ShapeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            index,
        })
    }

    pub fn move_shape(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        x: i64,
        y: i64,
    ) -> EditResult<TransformReceipt> {
        validate_coordinate(x)?;
        validate_coordinate(y)?;
        let mut txn = self.transact_for(context);
        require_shape_membership(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        self.materialize_inherited(&mut txn, slide_id, &shape)?;
        let before = shape_rect(&shape, &txn)?;
        shape.insert(&mut txn, "x", x as f64);
        shape.insert(&mut txn, "y", y as f64);
        Ok(TransformReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            before,
            after: ShapeRect { x, y, ..before },
        })
    }

    /// Moves a shape to the top of its slide's paint order (drawn last).
    pub fn bring_to_front(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> EditResult<ShapeZOrderReceipt> {
        self.reorder_shape(context, slide_id, shape_id, |length, _from| length - 1)
    }

    /// Moves a shape to the bottom of its slide's paint order (drawn first).
    pub fn send_to_back(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> EditResult<ShapeZOrderReceipt> {
        self.reorder_shape(context, slide_id, shape_id, |_length, _from| 0)
    }

    /// Swaps a shape one step later in its slide's paint order.
    pub fn bring_forward(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> EditResult<ShapeZOrderReceipt> {
        self.reorder_shape(context, slide_id, shape_id, |length, from| {
            (from + 1).min(length - 1)
        })
    }

    /// Swaps a shape one step earlier in its slide's paint order.
    pub fn send_backward(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> EditResult<ShapeZOrderReceipt> {
        self.reorder_shape(context, slide_id, shape_id, |_length, from| {
            from.saturating_sub(1)
        })
    }

    fn reorder_shape(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        to_index: impl FnOnce(u32, u32) -> u32,
    ) -> EditResult<ShapeZOrderReceipt> {
        let mut txn = self.transact_for(context);
        let slide = slide_ref(&txn, slide_id)?;
        let order = slide_shape_order(&slide, &txn)?;
        let ids = clean_shape_order(&order, &mut txn)?;
        let length = ids.len() as u32;
        let from_index =
            ids.iter()
                .position(|id| id == shape_id)
                .ok_or_else(|| EditError::ShapeNotFound(shape_id.to_owned()))? as u32;
        let target = to_index(length, from_index).min(length - 1);
        if target != from_index {
            order.remove(&mut txn, from_index);
            order.insert(&mut txn, target, shape_id);
        }
        Ok(ShapeZOrderReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            from_index,
            to_index: target,
        })
    }

    pub fn resize_shape(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        width: i64,
        height: i64,
    ) -> EditResult<TransformReceipt> {
        let rect = ShapeRect {
            width,
            height,
            ..ShapeRect::default()
        };
        validate_shape_rect(rect, true)?;
        {
            let txn = self.doc.transact();
            require_shape_membership(&txn, slide_id, shape_id)?;
            let shape = shape_ref(&txn, shape_id)?;
            let geometry = required_string(&shape, &txn, "geometry")?;
            validate_shape_rect(rect, is_connector_geometry(&geometry))?;
        }
        let mut txn = self.transact_for(context);
        require_shape_membership(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        self.materialize_inherited(&mut txn, slide_id, &shape)?;
        let before = shape_rect(&shape, &txn)?;
        shape.insert(&mut txn, "width", width as f64);
        shape.insert(&mut txn, "height", height as f64);
        Ok(TransformReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            before,
            after: ShapeRect {
                width,
                height,
                ..before
            },
        })
    }

    pub fn set_shape_rect(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        rect: ShapeRect,
    ) -> EditResult<TransformReceipt> {
        validate_shape_rect(rect, true)?;
        {
            let txn = self.doc.transact();
            require_shape_membership(&txn, slide_id, shape_id)?;
            let shape = shape_ref(&txn, shape_id)?;
            let geometry = required_string(&shape, &txn, "geometry")?;
            validate_shape_rect(rect, is_connector_geometry(&geometry))?;
        }
        let mut txn = self.transact_for(context);
        require_shape_membership(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        self.materialize_inherited(&mut txn, slide_id, &shape)?;
        let before = shape_rect(&shape, &txn)?;
        shape.insert(&mut txn, "x", rect.x as f64);
        shape.insert(&mut txn, "y", rect.y as f64);
        shape.insert(&mut txn, "width", rect.width as f64);
        shape.insert(&mut txn, "height", rect.height as f64);
        Ok(TransformReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            before,
            after: rect,
        })
    }

    /// Gives a placeholder without an extent the whole inherited transform, or,
    /// beside a partial transform of its own, just the layout's extent, so a
    /// geometry edit never leaves a zero extent behind.
    fn materialize_inherited(
        &self,
        txn: &mut TransactionMut<'_>,
        slide_id: &str,
        shape: &MapRef,
    ) -> EditResult<()> {
        let Some((transform, whole)) = self.layout_source(txn, slide_id, shape)? else {
            return Ok(());
        };
        if whole {
            shape.insert(txn, "x", transform.x as f64);
            shape.insert(txn, "y", transform.y as f64);
            shape.insert(txn, "rotationDeg", transform.rotation_deg);
            shape.insert(txn, "flipH", transform.flip_h);
            shape.insert(txn, "flipV", transform.flip_v);
        }
        shape.insert(txn, "width", transform.width as f64);
        shape.insert(txn, "height", transform.height as f64);
        Ok(())
    }

    /// The layout transform a shape without an extent is drawn at, and whether
    /// it inherits all of it rather than only the rectangle.
    fn layout_source<T: ReadTxn>(
        &self,
        txn: &T,
        slide_id: &str,
        shape: &MapRef,
    ) -> EditResult<Option<(&ShapeTransform, bool)>> {
        let rect = shape_rect(shape, txn)?;
        if rect.width > 0 && rect.height > 0 {
            return Ok(None);
        }
        let placeholder: Option<Placeholder> = optional_json(shape, txn, "placeholderJson")?;
        let source_id = required_u32(shape, txn, "sourceId")?;
        let slide = slide_ref(txn, slide_id)?;
        let source_part_path = map_string(&slide, txn, "sourcePartPath");
        let layout_part_path = map_string(&slide, txn, "layoutPartPath");
        let context = SlideContext::new(
            &self.package,
            source_part_path.as_deref(),
            layout_part_path.as_deref(),
        );
        let whole = inherited_transform(&context, source_id, placeholder.as_ref()).is_some();
        Ok(placeholder
            .and_then(|placeholder| layout_transform(&context, &placeholder))
            .map(|transform| (transform, whole)))
    }
}

fn layout_master_path<'a>(package: &'a PptxPackage, layout: &'a SlideLayout) -> Option<&'a str> {
    layout.master_part_path.as_deref().or_else(|| {
        package
            .masters
            .iter()
            .find(|master| master.layout_part_paths.contains(&layout.part_path))
            .map(|master| master.part_path.as_str())
    })
}

struct PlaceholderSpec {
    name: String,
    geometry: String,
    adjust_values_json: Option<String>,
    placeholder_json: String,
    transform: pptx_parse::ShapeTransform,
}

/// The size of the deck's slides. A deck that lost it, to an undo in an editor that puts nothing
/// back, has that of its file.
fn slide_size<T: ReadTxn>(txn: &T, package: &PptxPackage) -> EditResult<SlideSize> {
    let meta = &required_map(txn, META)?;
    if !["widthEmu", "heightEmu"]
        .iter()
        .all(|key| meta.contains_key(txn, key))
    {
        return Ok(SlideSize {
            width: package.presentation.width_emu,
            height: package.presentation.height_emu,
        });
    }
    Ok(SlideSize {
        width: required_i64(meta, txn, "widthEmu")?,
        height: required_i64(meta, txn, "heightEmu")?,
    })
}

fn layout_placeholder_specs(
    package: &PptxPackage,
    layout: Option<&SlideLayout>,
    size: SlideSize,
) -> EditResult<Vec<PlaceholderSpec>> {
    let Some(layout) = layout else {
        return Ok(Vec::new());
    };
    let context = SlideContext::new(package, None, Some(layout.part_path.as_str()));
    let mut specs = Vec::new();
    for node in &layout.shapes {
        let ShapeNode::Shape(shape) = node else {
            continue;
        };
        let Some(placeholder) = &shape.base.placeholder else {
            continue;
        };
        let raw_type = placeholder.placeholder_type.as_deref();
        let normalized = crate::paragraph::normalize_placeholder_type(raw_type);
        if !matches!(normalized, "title" | "subTitle" | "body") {
            continue;
        }
        let transform = if shape.base.transform.width > 0 && shape.base.transform.height > 0 {
            shape.base.transform.clone()
        } else if let Some(inherited) = layout_transform(&context, placeholder)
            .filter(|value| value.width > 0 && value.height > 0)
        {
            inherited.clone()
        } else {
            default_placeholder_transform(raw_type.unwrap_or(normalized), size.width, size.height)
        };
        let geometry_source = if shape.has_preset_geometry || shape.geometry == "custom" {
            shape
        } else {
            layout_geometry(&context, placeholder).unwrap_or(shape)
        };
        let geometry = if matches!(geometry_source.geometry.as_str(), "" | "custom" | "group") {
            "rect".to_owned()
        } else {
            geometry_source.geometry.clone()
        };
        let adjust_values_json =
            if geometry == geometry_source.geometry && !geometry_source.adjust_values.is_empty() {
                Some(
                    serde_json::to_string(&geometry_source.adjust_values)
                        .map_err(|error| EditError::Json(error.to_string()))?,
                )
            } else {
                None
            };
        let placeholder_json = serde_json::to_string(placeholder)
            .map_err(|error| EditError::Json(error.to_string()))?;
        specs.push(PlaceholderSpec {
            name: shape.base.name.clone(),
            geometry,
            adjust_values_json,
            placeholder_json,
            transform,
        });
    }
    Ok(specs)
}

fn default_placeholder_transform(
    placeholder_type: &str,
    slide_width: i64,
    slide_height: i64,
) -> pptx_parse::ShapeTransform {
    let w = slide_width.max(1);
    let h = slide_height.max(1);
    let pct = |base: i64, ratio: f64| ((base as f64) * ratio).round().max(1.0) as i64;
    let (x, y, width, height) = match placeholder_type {
        "ctrTitle" => (pct(w, 0.10), pct(h, 0.24), pct(w, 0.80), pct(h, 0.26)),
        "title" => (
            pct(w, 0.067),
            pct(h, 0.067),
            (w - pct(w, 0.134)).max(1),
            pct(h, 0.16),
        ),
        "subTitle" => (pct(w, 0.15), pct(h, 0.56), pct(w, 0.70), pct(h, 0.24)),
        _ => (
            pct(w, 0.067),
            pct(h, 0.255),
            (w - pct(w, 0.134)).max(1),
            pct(h, 0.65),
        ),
    };
    pptx_parse::ShapeTransform {
        x,
        y,
        width,
        height,
        ..pptx_parse::ShapeTransform::default()
    }
}

fn layout_placeholder(shapes: &[ShapeNode], id: u32) -> Option<&Placeholder> {
    shapes.iter().find_map(|shape| {
        let base = match shape {
            ShapeNode::Shape(shape) => &shape.base,
            ShapeNode::Picture(shape) => &shape.base,
            ShapeNode::GraphicFrame(shape) => &shape.base,
            ShapeNode::Group(shape) => {
                if let Some(placeholder) = layout_placeholder(&shape.children, id) {
                    return Some(placeholder);
                }
                &shape.base
            }
        };
        (base.id == id)
            .then_some(base.placeholder.as_ref())
            .flatten()
    })
}

pub(crate) fn validate_doc(doc: &Doc) -> EditResult<(PptxPackage, DeckSnapshot)> {
    let (package, snapshot) = validate_doc_impl(doc, None)?;
    Ok((package.expect("package_from_meta decodes"), snapshot))
}

/// Validates the doc and returns the snapshot it computed internally.
/// Passing the session's parsed package skips decoding `meta.packageJson`.
pub(crate) fn validated_snapshot(doc: &Doc, package: &PptxPackage) -> EditResult<DeckSnapshot> {
    validate_doc_impl(doc, Some(package)).map(|(_, snapshot)| snapshot)
}

fn validate_doc_impl(
    doc: &Doc,
    package: Option<&PptxPackage>,
) -> EditResult<(Option<PptxPackage>, DeckSnapshot)> {
    let mut owned = None;
    let package = {
        let txn = doc.transact();
        let meta = required_map(&txn, META)?;
        validate_schema_version(&meta, &txn)?;
        if map_string(&meta, &txn, "fingerprint").is_none() {
            return Err(EditError::InvalidState("missing fingerprint".to_owned()));
        }
        match package {
            Some(package) => {
                if !matches!(
                    meta.get(&txn, "packageJson"),
                    Some(Out::Any(Any::Buffer(_)))
                ) {
                    return Err(EditError::InvalidState("missing package data".to_owned()));
                }
                package
            }
            None => {
                owned = Some(package_from_meta(&meta, &txn)?);
                owned.as_ref().unwrap()
            }
        }
    };
    let snapshot = snapshot_doc(doc, package)?;
    if snapshot.width_emu <= 0 || snapshot.height_emu <= 0 {
        return Err(EditError::InvalidState(
            "slide dimensions must be positive".to_owned(),
        ));
    }
    let size = SlideSize {
        width: snapshot.width_emu,
        height: snapshot.height_emu,
    };
    let source = &package.presentation;
    if (size.width, size.height) != (source.width_emu, source.height_emu) && !size.is_valid() {
        return Err(EditError::InvalidSlideSize {
            width: size.width,
            height: size.height,
        });
    }
    for slide in &snapshot.slides {
        if let Some(path) = &slide.layout_part_path
            && !package
                .layouts
                .iter()
                .any(|layout| &layout.part_path == path)
        {
            return Err(EditError::InvalidState(format!(
                "unknown slide layout {path:?}"
            )));
        }
    }
    let txn = doc.transact();
    let stories = required_map(&txn, STORIES)?;
    let mut shapes: Vec<_> = snapshot
        .slides
        .iter()
        .flat_map(|slide| &slide.shapes)
        .collect();
    while let Some(shape) = shapes.pop() {
        shapes.extend(&shape.children);
        crate::table::validate_structure(shape)?;
        crate::table::validate_history(&txn, shape)?;
        for story in &shape.text_stories {
            let key = crate::table::storage_key(&txn, &story.id)?;
            let text = stories
                .get(&txn, &key)
                .and_then(|value| value.cast::<TextRef>().ok())
                .ok_or_else(|| {
                    EditError::InvalidState(format!("story {} is not text", story.id))
                })?;
            validate_story(&text, &txn, &story.id)?;
        }
    }
    Ok((owned, snapshot))
}

/// Shared state for the pending-source import passes run by
/// [`DeckSession::open_from_update_with_source`]: one deserialization of the
/// doc's package plus the seeded source snapshot built at most once.
pub(crate) struct SourceImport<'a> {
    /// The source package the update was seeded from.
    pub(crate) source: &'a PptxPackage,
    /// The doc's package, mutated by each pass and synced back once.
    pub(crate) package: PptxPackage,
    source_snapshot: Option<DeckSnapshot>,
    source_json: Option<Arc<serde_json::Value>>,
    pub(crate) recovery: crate::source_run_properties::RecoveryCache,
}

impl<'a> SourceImport<'a> {
    pub(crate) fn new(package: PptxPackage, source: &'a PptxPackage) -> Self {
        Self {
            source,
            package,
            source_snapshot: None,
            source_json: None,
            recovery: Default::default(),
        }
    }

    /// A seeded snapshot of `source`, built once and reused across passes.
    pub(crate) fn source_snapshot(&mut self) -> EditResult<&DeckSnapshot> {
        if self.source_snapshot.is_none() {
            self.source_snapshot = Some(baseline_snapshot(self.source)?);
        }
        Ok(self.source_snapshot.as_ref().unwrap())
    }

    /// `source` as JSON, built once and reused across passes.
    pub(crate) fn source_json(&mut self) -> EditResult<Arc<serde_json::Value>> {
        if self.source_json.is_none() {
            let json = serde_json::to_value(self.source)
                .map_err(|error| EditError::Json(error.to_string()))?;
            self.source_json = Some(Arc::new(json));
        }
        Ok(self.source_json.clone().unwrap())
    }

    /// Stores the imported package if it differs from `baseline`, and returns what the document
    /// then reads, if it can.
    pub(crate) fn sync_package_json(
        self,
        doc: &Doc,
        baseline: &PptxPackage,
    ) -> EditResult<Option<PptxPackage>> {
        if &self.package == baseline {
            return Ok(None);
        }
        let package = package_for_seed(&self.package);
        let bytes = serde_json::to_vec(package.as_ref())
            .map_err(|error| EditError::Json(error.to_string()))?;
        let mut txn = doc.transact_mut_with(MIGRATE_ORIGIN);
        let meta = required_map(&txn, META)?;
        meta.insert(&mut txn, "packageJson", Any::Buffer(Arc::from(bytes)));
        Ok(package_from_meta(&meta, &txn).ok())
    }
}

#[cfg(test)]
pub(crate) fn package_from_doc(doc: &Doc) -> EditResult<PptxPackage> {
    let txn = doc.transact();
    let meta = required_map(&txn, META)?;
    validate_schema_version(&meta, &txn)?;
    package_from_meta(&meta, &txn)
}

pub(crate) fn import_source_render_data(
    doc: &Doc,
    import: &mut SourceImport<'_>,
) -> EditResult<()> {
    let source = import.source;
    let package = &mut import.package;
    let sources = source
        .slides
        .iter()
        .map(|part| (&part.part_path, (&part.shapes, &part.background_picture)))
        .chain(
            source
                .layouts
                .iter()
                .map(|part| (&part.part_path, (&part.shapes, &part.background_picture))),
        )
        .chain(
            source
                .masters
                .iter()
                .map(|part| (&part.part_path, (&part.shapes, &part.background_picture))),
        )
        .collect::<HashMap<_, _>>();
    let mut changed = false;
    for (path, (shapes, picture)) in package
        .slides
        .iter_mut()
        .map(|part| {
            (
                &part.part_path,
                (&mut part.shapes, &mut part.background_picture),
            )
        })
        .chain(package.layouts.iter_mut().map(|part| {
            (
                &part.part_path,
                (&mut part.shapes, &mut part.background_picture),
            )
        }))
        .chain(package.masters.iter_mut().map(|part| {
            (
                &part.part_path,
                (&mut part.shapes, &mut part.background_picture),
            )
        }))
    {
        if let Some((source_shapes, source_picture)) = sources.get(path) {
            changed |= merge_source_render_shapes(shapes, source_shapes);
            if picture != *source_picture {
                picture.clone_from(source_picture);
                changed = true;
            }
        }
    }
    for theme in &mut package.themes {
        if let Some(source) = source
            .themes
            .iter()
            .find(|source| source.part_path == theme.part_path)
        {
            if theme.background_pictures != source.background_pictures {
                theme
                    .background_pictures
                    .clone_from(&source.background_pictures);
                changed = true;
            }
            if theme.format_scheme.effects.is_empty() && !source.format_scheme.effects.is_empty() {
                theme
                    .format_scheme
                    .effects
                    .clone_from(&source.format_scheme.effects);
                changed = true;
            }
        }
    }
    for master in &mut package.masters {
        if let Some(source) = source
            .masters
            .iter()
            .find(|source| source.part_path == master.part_path)
        {
            let target = &mut master.text_styles;
            let source = &source.text_styles;
            for (target, source) in target
                .title
                .iter_mut()
                .zip(&source.title)
                .chain(target.body.iter_mut().zip(&source.body))
                .chain(target.other.iter_mut().zip(&source.other))
            {
                changed |= merge_source_paragraph_properties(target, source);
            }
        }
    }
    for chart in &mut package.charts {
        if let Some(source) = source
            .charts
            .iter()
            .find(|source| source.part_path == chart.part_path)
        {
            changed |= merge_source_chart_properties(&mut chart.chart, &source.chart);
        }
    }
    for slide in &mut package.slides {
        let Some(source) = source
            .slides
            .iter()
            .find(|source| source.part_path == slide.part_path)
        else {
            continue;
        };
        if slide.notes != source.notes {
            slide.notes.clone_from(&source.notes);
            changed = true;
        }
        let background = source_fill(&source.background);
        if slide.background.as_ref() != background {
            slide.background = background.cloned();
            changed = true;
        }
        if slide.declares_background != source.declares_background {
            slide.declares_background = source.declares_background;
            changed = true;
        }
    }
    if !stored_alike(&package.table_styles, &source.table_styles) {
        package.table_styles.clone_from(&source.table_styles);
        changed = true;
    }
    if !changed {
        return Ok(());
    }
    let mut txn = doc.transact_mut_with(MIGRATE_ORIGIN);
    backfill_blip_effects(&mut txn, package)?;
    backfill_tables(&mut txn, package)?;
    Ok(())
}

fn merge_source_render_shapes(target: &mut [ShapeNode], source: &[ShapeNode]) -> bool {
    let mut changed = false;
    for source in source {
        let Some(target) = target
            .iter_mut()
            .find(|target| shape_base(target).id == shape_base(source).id)
        else {
            continue;
        };
        match (target, source) {
            (ShapeNode::Shape(target), ShapeNode::Shape(source)) => {
                changed |= merge_source_effect_reference(&mut target.style, &source.style);
                changed |= target.picture_fill != source.picture_fill;
                target.picture_fill.clone_from(&source.picture_fill);
                if let (Some(target), Some(source)) = (&mut target.text, &source.text) {
                    changed |= merge_source_text_body(target, source);
                }
            }
            (ShapeNode::Picture(target), ShapeNode::Picture(source)) => {
                changed |= merge_source_effect_reference(&mut target.style, &source.style);
                if target.effects.is_empty() && !source.effects.is_empty() {
                    target.effects.clone_from(&source.effects);
                    changed = true;
                }
                if target.paths.is_empty() && !source.paths.is_empty() {
                    target.paths.clone_from(&source.paths);
                    changed = true;
                }
            }
            (ShapeNode::Group(target), ShapeNode::Group(source)) => {
                changed |= merge_source_render_shapes(&mut target.children, &source.children);
            }
            (ShapeNode::GraphicFrame(target), ShapeNode::GraphicFrame(source)) => {
                if matches!(
                    target.data,
                    pptx_parse::GraphicFrameData::Unknown { picture: None, .. }
                ) && matches!(
                    source.data,
                    pptx_parse::GraphicFrameData::Unknown {
                        picture: Some(_),
                        ..
                    }
                ) {
                    target.data.clone_from(&source.data);
                    changed = true;
                }
                if let (
                    pptx_parse::GraphicFrameData::Table(target),
                    pptx_parse::GraphicFrameData::Table(source),
                ) = (&mut target.data, &source.data)
                {
                    changed |= merge_source_table(target, source);
                }
            }
            _ => {}
        }
    }
    changed
}

fn merge_source_effect_reference(
    target: &mut Option<Box<ShapeStyle>>,
    source: &Option<Box<ShapeStyle>>,
) -> bool {
    let Some(effect) = source.as_ref().and_then(|style| style.effect.as_ref()) else {
        return false;
    };
    if target.as_ref().is_some_and(|style| style.effect.is_some()) {
        return false;
    }
    target.get_or_insert_with(Default::default).effect = Some(effect.clone());
    true
}

/// Copies the chart-space fill, axis lines, series lines and text properties a
/// source chart part declares.
fn merge_source_chart_properties(target: &mut ChartSpace, source: &ChartSpace) -> bool {
    let mut changed = target.fill != source.fill;
    target.fill.clone_from(&source.fill);
    changed |= target.text != source.text || target.title_text != source.title_text;
    target.text.clone_from(&source.text);
    target.title_text.clone_from(&source.title_text);
    if let (Some(target), Some(source)) = (&mut target.legend, &source.legend) {
        changed |= target.text != source.text;
        target.text.clone_from(&source.text);
    }
    for (target, source) in target.plot_groups.iter_mut().zip(&source.plot_groups) {
        for (target, source) in target.series.iter_mut().zip(&source.series) {
            changed |= target.line != source.line;
            target.line.clone_from(&source.line);
        }
    }
    let mut merge_axis = |target: Option<&mut ChartAxis>, source: Option<&ChartAxis>| {
        if let (Some(target), Some(source)) = (target, source) {
            changed |= target.line != source.line || target.text != source.text;
            target.line.clone_from(&source.line);
            target.text.clone_from(&source.text);
        }
    };
    if let (Some(target), Some(source)) = (&mut target.axes, &source.axes) {
        merge_axis(target.category.as_mut(), source.category.as_ref());
        merge_axis(target.value.as_mut(), source.value.as_ref());
    }
    if let (Some(target), Some(source)) = (&mut target.axis_list, &source.axis_list) {
        for (target, source) in target.iter_mut().zip(source) {
            merge_axis(Some(target), Some(source));
        }
    }
    changed
}

fn backfill_tables(txn: &mut TransactionMut<'_>, package: &PptxPackage) -> EditResult<()> {
    let shapes = required_map(txn, SHAPES)?;
    for (index, (slide, reference)) in package
        .slides
        .iter()
        .zip(&package.presentation.slides)
        .enumerate()
    {
        let slide_id = seeded_slide_id(index, reference.id);
        for (index, node) in slide.shapes.iter().enumerate() {
            backfill_table(txn, &shapes, &slide_id, &index.to_string(), node)?;
        }
    }
    Ok(())
}

fn backfill_table(
    txn: &mut TransactionMut<'_>,
    shapes: &MapRef,
    slide_id: &str,
    path: &str,
    node: &ShapeNode,
) -> EditResult<()> {
    if let ShapeNode::GraphicFrame(frame) = node
        && let pptx_parse::GraphicFrameData::Table(table) = &frame.data
        && !table.grid.is_empty()
        && let Some(shape) = shapes
            .get(txn, &seeded_shape_id(slide_id, path))
            .and_then(|value| value.cast::<MapRef>().ok())
        && let Some(pptx_parse::GraphicFrameData::Table(mut stored)) =
            optional_json(&shape, txn, "graphicJson")?
    {
        let changed = if map_string(&shape, txn, "tableStructureJson").is_some() {
            false
        } else if stored.grid.is_empty() {
            stored = table.clone();
            true
        } else {
            merge_source_cell_pictures(&mut stored, table)
        };
        if changed {
            insert_json(
                &shape,
                txn,
                "graphicJson",
                Some(&pptx_parse::GraphicFrameData::Table(stored)),
            )?;
        }
    }
    if let ShapeNode::Group(group) = node {
        for (index, child) in group.children.iter().enumerate() {
            backfill_table(
                txn,
                shapes,
                slide_id,
                &seeded_child_path(path, index),
                child,
            )?;
        }
    }
    Ok(())
}

/// Restores the grid, spans and cell formatting a stored package dropped.
fn merge_source_table(target: &mut pptx_parse::Table, source: &pptx_parse::Table) -> bool {
    let mut changed = target.grid != source.grid || target.properties != source.properties;
    changed |= merge_source_cell_pictures(target, source);
    target.grid.clone_from(&source.grid);
    target.properties.clone_from(&source.properties);
    for (target, source) in target.rows.iter_mut().zip(&source.rows) {
        changed |= target.height != source.height;
        target.height = source.height;
        for (target, source) in target.cells.iter_mut().zip(&source.cells) {
            changed |= target.grid_span != source.grid_span
                || target.row_span != source.row_span
                || target.merged != source.merged
                || target.fill != source.fill
                || target.borders != source.borders;
            target.grid_span = source.grid_span;
            target.row_span = source.row_span;
            target.merged = source.merged;
            target.fill.clone_from(&source.fill);
            target.borders.clone_from(&source.borders);
            changed |= merge_source_text_body(&mut target.text, &source.text);
        }
    }
    changed
}

fn merge_source_cell_pictures(target: &mut pptx_parse::Table, source: &pptx_parse::Table) -> bool {
    let mut changed = false;
    for (target, source) in target.rows.iter_mut().zip(&source.rows) {
        for (target, source) in target.cells.iter_mut().zip(&source.cells) {
            changed |= target.picture_fill != source.picture_fill;
            target.picture_fill.clone_from(&source.picture_fill);
        }
    }
    changed
}

fn merge_source_text_body(
    target: &mut pptx_parse::TextBody,
    source: &pptx_parse::TextBody,
) -> bool {
    let mut changed = target.list_style != source.list_style
        || target.default_list_style != source.default_list_style
        || target.compat_line_spacing != source.compat_line_spacing
        || target.num_col != source.num_col
        || target.spc_col != source.spc_col
        || target.rtl_col != source.rtl_col
        || target.vertical_overflow != source.vertical_overflow
        || target.horizontal_overflow != source.horizontal_overflow;
    target.vertical_overflow = source.vertical_overflow;
    target.horizontal_overflow = source.horizontal_overflow;
    target.compat_line_spacing = source.compat_line_spacing;
    target.num_col = source.num_col;
    target.spc_col = source.spc_col;
    target.rtl_col = source.rtl_col;
    target.list_style.clone_from(&source.list_style);
    target
        .default_list_style
        .clone_from(&source.default_list_style);
    for (target, source) in target.paragraphs.iter_mut().zip(&source.paragraphs) {
        changed |= merge_source_paragraph_properties(&mut target.properties, &source.properties);
    }
    changed
}

fn merge_source_paragraph_properties(
    target: &mut pptx_parse::ParagraphProperties,
    source: &pptx_parse::ParagraphProperties,
) -> bool {
    let mut changed = target.bullet_font != source.bullet_font
        || target.bullet_color != source.bullet_color
        || target.bullet_size != source.bullet_size
        || target.line_spacing != source.line_spacing
        || target.margin_right != source.margin_right
        || target.space_before != source.space_before
        || target.space_after != source.space_after
        || target.default_tab_size != source.default_tab_size
        || target.tab_stops != source.tab_stops;
    target.line_spacing = source.line_spacing;
    target.margin_right = source.margin_right;
    target.space_before = source.space_before;
    target.space_after = source.space_after;
    target.default_tab_size = source.default_tab_size;
    target.tab_stops.clone_from(&source.tab_stops);
    if let (
        Some(pptx_parse::Bullet::AutoNumber {
            restart: target, ..
        }),
        Some(pptx_parse::Bullet::AutoNumber {
            restart: source, ..
        }),
    ) = (&mut target.bullet, &source.bullet)
    {
        changed |= *target != *source;
        *target = *source;
    }
    target.bullet_font.clone_from(&source.bullet_font);
    target.bullet_color.clone_from(&source.bullet_color);
    target.bullet_size.clone_from(&source.bullet_size);
    changed
}

pub(crate) fn fingerprint_from_doc(doc: &Doc) -> EditResult<String> {
    let txn = doc.transact();
    let meta = required_map(&txn, META)?;
    map_string(&meta, &txn, "fingerprint")
        .ok_or_else(|| EditError::InvalidState("missing fingerprint".to_owned()))
}

/// Carries a released document forward to the current schema.
pub(crate) fn migrate_doc(doc: &Doc) -> EditResult<()> {
    let version = {
        let txn = doc.transact();
        let meta = required_map(&txn, META)?;
        schema_version(&meta, &txn)?
    };
    let package = if version < 2.1 {
        migrate_doc_to_v2_1(doc)?
    } else if version < 2.2 {
        migrate_doc_to_v2_2(doc)?
    } else if version < 2.3 {
        return migrate_doc_to_v2_3(doc);
    } else if version < SCHEMA_VERSION {
        let mut txn = doc.transact_mut_with(MIGRATE_ORIGIN);
        let meta = required_map(&txn, META)?;
        if version < 2.4 {
            meta.insert(&mut txn, "strikePendingSource", true);
        }
        meta.insert(&mut txn, "schemaVersion", SCHEMA_VERSION);
        return Ok(());
    } else {
        return Ok(());
    };
    restore_preset_defaults(doc, &package)
}

/// Defers the run kern thresholds a 2.2 story and package lack to the source.
fn migrate_doc_to_v2_3(doc: &Doc) -> EditResult<()> {
    let mut txn = doc.transact_mut_with(MIGRATE_ORIGIN);
    let meta = required_map(&txn, META)?;
    meta.insert(&mut txn, "kernPendingSource", true);
    meta.insert(&mut txn, "strikePendingSource", true);
    meta.insert(&mut txn, "schemaVersion", SCHEMA_VERSION);
    Ok(())
}

/// Rewrites the stored package so media bytes ride as base64 strings rather
/// than the integer arrays 2.1 wrote, and defers the 2.1 seed's runs.
fn migrate_doc_to_v2_2(doc: &Doc) -> EditResult<PptxPackage> {
    let mut txn = doc.transact_mut_with(MIGRATE_ORIGIN);
    let meta = required_map(&txn, META)?;
    let package = package_from_meta(&meta, &txn)?;
    let package_json =
        serde_json::to_vec(&package).map_err(|error| EditError::Json(error.to_string()))?;
    meta.insert(
        &mut txn,
        "packageJson",
        Any::Buffer(Arc::from(package_json)),
    );
    meta.insert(&mut txn, "kernPendingSource", true);
    meta.insert(&mut txn, "strikePendingSource", true);
    defer_legacy_runs(&mut txn, &meta);
    meta.insert(&mut txn, "schemaVersion", SCHEMA_VERSION);
    Ok(package)
}

/// Defers to the source the run caps a pre-2.2 seed lacked and the run colours
/// it resolved without the slide colour map.
fn defer_legacy_runs(txn: &mut TransactionMut<'_>, meta: &MapRef) {
    meta.insert(txn, "capsPendingSource", true);
    meta.insert(txn, "colorsPendingSource", true);
}

/// Moves the preset adjust defaults a pre-2.2 seed stored onto the current
/// ones. Runs after the schema change commits, so the rewritten package the
/// seed view below would otherwise copy has been collected.
fn restore_preset_defaults(doc: &Doc, package: &PptxPackage) -> EditResult<()> {
    let seeded = seeded_adjustments(doc)?;
    let mut txn = doc.transact_mut_with(MIGRATE_ORIGIN);
    let shapes = required_map(&txn, SHAPES)?;
    for (index, (slide, reference)) in package
        .slides
        .iter()
        .zip(&package.presentation.slides)
        .enumerate()
    {
        let slide_id = seeded_slide_id(index, reference.id);
        for (index, node) in slide.shapes.iter().enumerate() {
            restore_shape_defaults(
                &mut txn,
                &shapes,
                &seeded,
                &slide_id,
                &index.to_string(),
                node,
            )?;
        }
    }
    Ok(())
}

/// The shapes whose `adjustValuesJson` is still the value the seed wrote: the
/// seed's own items, with every later deletion or overwrite applied.
fn seeded_adjustments(doc: &Doc) -> EditResult<HashSet<String>> {
    let bootstrap = ClientID::new(crate::BOOTSTRAP_CLIENT_ID);
    let update = {
        let txn = doc.transact();
        let mut others = StateVector::default();
        for (client, clock) in txn.state_vector().iter() {
            if *client != bootstrap {
                others.set_max(*client, *clock);
            }
        }
        txn.encode_state_as_update_v1(&others)
    };
    let view = Doc::new();
    let mut txn = view.transact_mut();
    txn.apply_update(
        Update::decode_v1(&update).map_err(|error| EditError::InvalidUpdate(error.to_string()))?,
    )
    .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
    let Some(shapes) = txn.get_map(SHAPES) else {
        return Ok(HashSet::new());
    };
    Ok(shapes
        .iter(&txn)
        .filter(|(_, shape)| {
            shape
                .clone()
                .cast::<MapRef>()
                .is_ok_and(|shape| shape.contains_key(&txn, "adjustValuesJson"))
        })
        .map(|(id, _)| id.to_owned())
        .collect())
}

/// Replaces each adjust value the seed stored that is still a pre-2.2 default
/// the source never authored with the current default.
fn restore_shape_defaults(
    txn: &mut TransactionMut<'_>,
    shapes: &MapRef,
    seeded: &HashSet<String>,
    slide_id: &str,
    path: &str,
    node: &ShapeNode,
) -> EditResult<()> {
    match node {
        ShapeNode::Shape(source) => {
            let id = seeded_shape_id(slide_id, path);
            let Some(shape) = seeded
                .contains(&id)
                .then(|| shapes.get(txn, &id))
                .flatten()
                .and_then(|value| value.cast::<MapRef>().ok())
            else {
                return Ok(());
            };
            let legacy: BTreeMap<_, _> = legacy_preset_defaults(&source.geometry)
                .iter()
                .copied()
                .collect();
            let current = preset_geometry_default_adjustments(&source.geometry);
            let mut values: BTreeMap<String, f64> =
                optional_json(&shape, txn, "adjustValuesJson")?.unwrap_or_default();
            let mut changed = false;
            for name in legacy
                .keys()
                .copied()
                .chain(current.keys().map(String::as_str))
            {
                let (before, after) = (legacy.get(name).copied(), current.get(name).copied());
                if before == after
                    || source.adjust_values.contains_key(name)
                    || values.get(name).copied() != before
                {
                    continue;
                }
                match after {
                    Some(value) => values.insert(name.to_owned(), value),
                    None => values.remove(name),
                };
                changed = true;
            }
            if changed {
                insert_json(&shape, txn, "adjustValuesJson", Some(&values))?;
            }
        }
        ShapeNode::Group(group) => {
            for (index, child) in group.children.iter().enumerate() {
                restore_shape_defaults(
                    txn,
                    shapes,
                    seeded,
                    slide_id,
                    &seeded_child_path(path, index),
                    child,
                )?;
            }
        }
        _ => {}
    }
    Ok(())
}

/// The preset adjust defaults seeds before schema 2.2 stored.
fn legacy_preset_defaults(geometry: &str) -> &'static [(&'static str, f64)] {
    match geometry {
        "roundRect" => &[("adj", 0.166_67)],
        "plus" | "parallelogram" | "hexagon" => &[("adj", 0.25)],
        "triangle" | "isosTriangle" | "chevron" | "homePlate" => &[("adj", 0.5)],
        "trapezoid" => &[("adj", 0.2)],
        "octagon" => &[("adj", 0.292_89)],
        "rightArrow" | "leftArrow" | "upArrow" | "downArrow" => &[("adj1", 0.5), ("adj2", 0.5)],
        "star4" | "star5" | "star6" | "star7" | "star8" | "star10" | "star12" | "star16"
        | "star24" | "star32" => &[("adj", 0.45)],
        _ => &[],
    }
}

/// Applies every schema change made since 2.0 in one transaction: the package is
/// rewritten through the current model, hidden flags and bitmap effects are
/// backfilled, the comment flavour is recorded, and everything a stored package
/// cannot carry -- baselines, outline gradients, character spacing, caps,
/// colour-mapped run colours, OLE picture previews, chart and paragraph
/// properties, table geometry -- is deferred to [`import_source_render_data`]
/// until the source is reattached.
fn migrate_doc_to_v2_1(doc: &Doc) -> EditResult<PptxPackage> {
    let mut txn = doc.transact_mut_with(MIGRATE_ORIGIN);
    let meta = required_map(&txn, META)?;
    let package = package_from_meta(&meta, &txn)?;
    let package_json =
        serde_json::to_vec(&package).map_err(|error| EditError::Json(error.to_string()))?;
    meta.insert(
        &mut txn,
        "packageJson",
        Any::Buffer(Arc::from(package_json)),
    );
    backfill_hidden(&mut txn, &package)?;
    record_comment_flavor(&mut txn, &meta, &package);
    meta.insert(&mut txn, "baselinesPendingSource", true);
    meta.insert(&mut txn, "outlineGradientsPendingSource", true);
    backfill_blip_effects(&mut txn, &package)?;
    backfill_tables(&mut txn, &package)?;
    meta.insert(&mut txn, "spacingPendingSource", true);
    meta.insert(&mut txn, "kernPendingSource", true);
    meta.insert(&mut txn, "strikePendingSource", true);
    if package_needs_ole_source(&package) {
        meta.insert(&mut txn, "olePicturesPendingSource", true);
    }
    defer_legacy_runs(&mut txn, &meta);
    meta.insert(&mut txn, "schemaVersion", SCHEMA_VERSION);
    Ok(package)
}

fn record_comment_flavor(txn: &mut TransactionMut<'_>, meta: &MapRef, package: &PptxPackage) {
    if meta.contains_key(txn, "commentFlavor") {
        return;
    }
    if !package.comments.is_empty()
        || package
            .relationships
            .values()
            .flatten()
            .any(|relationship| {
                relationship.is_type(pptx_parse::relationship_types::COMMENTS)
                    || relationship.is_type(pptx_parse::relationship_types::MODERN_COMMENTS)
            })
    {
        meta.insert(txn, "commentsPendingSource", true);
    }
    meta.insert(
        txn,
        "commentFlavor",
        flavor_key(package.comment_flavor.unwrap_or_default()),
    );
}

fn backfill_blip_effects(txn: &mut TransactionMut<'_>, package: &PptxPackage) -> EditResult<()> {
    let shapes = required_map(txn, SHAPES)?;
    for (index, (slide, reference)) in package
        .slides
        .iter()
        .zip(&package.presentation.slides)
        .enumerate()
    {
        let slide_id = seeded_slide_id(index, reference.id);
        for (index, node) in slide.shapes.iter().enumerate() {
            backfill_picture_effects(txn, &shapes, &slide_id, &index.to_string(), node)?;
        }
    }
    Ok(())
}

fn backfill_picture_effects(
    txn: &mut TransactionMut<'_>,
    shapes: &MapRef,
    slide_id: &str,
    path: &str,
    node: &ShapeNode,
) -> EditResult<()> {
    match node {
        ShapeNode::Picture(picture) if !picture.effects.is_empty() => {
            let id = seeded_shape_id(slide_id, path);
            if let Some(shape) = shapes
                .get(txn, &id)
                .and_then(|shape| shape.cast::<MapRef>().ok())
                && !shape.contains_key(txn, "blipEffectsJson")
            {
                insert_json(&shape, txn, "blipEffectsJson", Some(&picture.effects))?;
            }
        }
        ShapeNode::Group(group) => {
            for (index, child) in group.children.iter().enumerate() {
                backfill_picture_effects(
                    txn,
                    shapes,
                    slide_id,
                    &seeded_child_path(path, index),
                    child,
                )?;
            }
        }
        _ => {}
    }
    Ok(())
}

fn package_needs_ole_source(package: &PptxPackage) -> bool {
    package
        .slides
        .iter()
        .any(|part| needs_ole_source(&part.shapes))
        || package
            .layouts
            .iter()
            .any(|part| needs_ole_source(&part.shapes))
        || package
            .masters
            .iter()
            .any(|part| needs_ole_source(&part.shapes))
}

fn needs_ole_source(nodes: &[ShapeNode]) -> bool {
    nodes.iter().any(|node| match node {
        ShapeNode::GraphicFrame(frame) => matches!(&frame.data,
            pptx_parse::GraphicFrameData::Unknown { uri: Some(uri), picture: None }
                if uri == "http://schemas.openxmlformats.org/presentationml/2006/ole"),
        ShapeNode::Group(group) => needs_ole_source(&group.children),
        _ => false,
    })
}

pub(crate) fn import_source_ole_pictures(doc: &Doc, source: &PptxPackage) -> EditResult<()> {
    let mut txn = doc.transact_mut_with(MIGRATE_ORIGIN);
    let meta = required_map(&txn, META)?;
    if map_bool(&meta, &txn, "olePicturesPendingSource") != Some(true) {
        return Ok(());
    }
    let shapes = required_map(&txn, SHAPES)?;
    for (index, (slide, reference)) in source
        .slides
        .iter()
        .zip(&source.presentation.slides)
        .enumerate()
    {
        let slide_id = seeded_slide_id(index, reference.id);
        for (index, node) in slide.shapes.iter().enumerate() {
            backfill_ole_picture(&mut txn, &shapes, &slide_id, &index.to_string(), node)?;
        }
    }
    meta.remove(&mut txn, "olePicturesPendingSource");
    Ok(())
}

fn backfill_ole_picture(
    txn: &mut TransactionMut<'_>,
    shapes: &MapRef,
    slide_id: &str,
    path: &str,
    node: &ShapeNode,
) -> EditResult<()> {
    if let ShapeNode::GraphicFrame(frame) = node
        && matches!(
            frame.data,
            pptx_parse::GraphicFrameData::Unknown {
                picture: Some(_),
                ..
            }
        )
        && let Some(shape) = shapes
            .get(txn, &seeded_shape_id(slide_id, path))
            .and_then(|value| value.cast::<MapRef>().ok())
        && matches!(
            optional_json::<pptx_parse::GraphicFrameData, _>(&shape, txn, "graphicJson")?,
            Some(pptx_parse::GraphicFrameData::Unknown { picture: None, .. })
        )
    {
        insert_json(&shape, txn, "graphicJson", Some(&frame.data))?;
    }
    if let ShapeNode::Group(group) = node {
        for (index, child) in group.children.iter().enumerate() {
            backfill_ole_picture(
                txn,
                shapes,
                slide_id,
                &seeded_child_path(path, index),
                child,
            )?;
        }
    }
    Ok(())
}

fn backfill_hidden(txn: &mut TransactionMut<'_>, package: &PptxPackage) -> EditResult<()> {
    let shapes = required_map(txn, SHAPES)?;
    for shape_id in seeded_hidden_shape_ids(package) {
        if let Some(shape) = shapes
            .get(txn, &shape_id)
            .and_then(|value| value.cast::<MapRef>().ok())
        {
            shape.insert(txn, "hidden", true);
        }
    }
    Ok(())
}

fn seeded_hidden_shape_ids(package: &PptxPackage) -> Vec<String> {
    let mut ids = Vec::new();
    for (slide_index, (slide, reference)) in package
        .slides
        .iter()
        .zip(&package.presentation.slides)
        .enumerate()
    {
        let slide_id = seeded_slide_id(slide_index, reference.id);
        for (shape_index, shape) in slide.shapes.iter().enumerate() {
            collect_hidden_shape_ids(&slide_id, &shape_index.to_string(), shape, &mut ids);
        }
    }
    ids
}

fn collect_hidden_shape_ids(slide_id: &str, path: &str, shape: &ShapeNode, ids: &mut Vec<String>) {
    if shape_base(shape).hidden {
        ids.push(seeded_shape_id(slide_id, path));
    }
    if let ShapeNode::Group(group) = shape {
        for (child_index, child) in group.children.iter().enumerate() {
            collect_hidden_shape_ids(slide_id, &seeded_child_path(path, child_index), child, ids);
        }
    }
}

/// Raises the stored version where it is lower, and tells what that wrote. No step of the undo
/// history may hold it, which would take it back: a copy of a regrouped shape or hidden slide, or
/// another replica, outlives the undo.
pub(crate) fn raise_schema_version(txn: &mut TransactionMut<'_>) -> EditResult<IdSet> {
    let earlier = txn.insert_set().merge(txn.delete_set());
    let meta = required_map(&*txn, META)?;
    if schema_version(&meta, &*txn)? < NEWER_SCHEMA_VERSION {
        meta.insert(txn, "schemaVersion", NEWER_SCHEMA_VERSION);
    }
    Ok(txn.insert_set().merge(txn.delete_set()).diff(&earlier))
}

fn schema_version<T: ReadTxn>(meta: &MapRef, txn: &T) -> EditResult<f64> {
    map_number(meta, txn, "schemaVersion")
        .filter(|version| MIGRATABLE_SCHEMA_VERSIONS.contains(version))
        .ok_or_else(|| EditError::InvalidState("unsupported deck schema version".to_owned()))
}

fn validate_schema_version<T: ReadTxn>(meta: &MapRef, txn: &T) -> EditResult<()> {
    schema_version(meta, txn).map(|_| ())
}

/// Reads a package that was changed as JSON. It takes the reader that opens stored packages: one
/// for `Value` would be a second copy of everything a package holds.
pub(crate) fn reread_package(package: serde_json::Value) -> EditResult<PptxPackage> {
    let bytes = serde_json::to_vec(&package);
    drop(package);
    bytes
        .and_then(|bytes| serde_json::from_slice(&bytes))
        .map_err(|error| EditError::Json(crate::model::message_without_place(&error)))
}

/// The package a document stores, read, for as long as no transaction writes or removes it.
pub(crate) struct StoredPackage {
    package: Arc<PptxPackage>,
    current: Arc<AtomicBool>,
    _subscription: Subscription,
}

impl StoredPackage {
    /// Watches `doc`, which stores `package` now.
    pub(crate) fn new(doc: &Doc, package: Arc<PptxPackage>) -> Self {
        let current = Arc::new(AtomicBool::new(true));
        let state = Arc::clone(&current);
        let subscription = doc.get_or_insert_map(META).observe(move |txn, event| {
            if event.keys(txn).contains_key("packageJson") {
                state.store(false, Ordering::Relaxed);
            }
        });
        Self {
            package,
            current,
            _subscription: subscription,
        }
    }

    /// `None` once the document stores something else.
    pub(crate) fn get(&self) -> Option<&Arc<PptxPackage>> {
        self.current
            .load(Ordering::Relaxed)
            .then_some(&self.package)
    }

    /// Takes over from `other`, whose document this one's is a copy of.
    pub(crate) fn copy(&mut self, other: &Self) {
        self.package = Arc::clone(&other.package);
        let current = other.get().is_some();
        self.current.store(current, Ordering::Relaxed);
    }

    /// The document was given `package` to store.
    pub(crate) fn set(&mut self, package: Arc<PptxPackage>) {
        self.package = package;
        self.current.store(true, Ordering::Relaxed);
    }

    /// Lets go of the media, which no check of a document reads, where nobody else holds them.
    pub(crate) fn drop_media(&mut self) {
        if let Some(package) = Arc::get_mut(&mut self.package) {
            package.media = Vec::new();
        }
    }

    #[cfg(test)]
    pub(crate) fn forget(&self) {
        self.current.store(false, Ordering::Relaxed);
    }
}

fn package_from_meta<T: ReadTxn>(meta: &MapRef, txn: &T) -> EditResult<PptxPackage> {
    #[cfg(feature = "test-counters")]
    crate::test_counters::note_package_read();
    let Some(Out::Any(Any::Buffer(bytes))) = meta.get(txn, "packageJson") else {
        return Err(EditError::InvalidState("missing package data".to_owned()));
    };
    serde_json::from_slice(&bytes).map_err(|error| EditError::InvalidState(error.to_string()))
}

pub(crate) fn live_shape_order<T: ReadTxn>(order: &ArrayRef, txn: &T) -> EditResult<Vec<String>> {
    let shapes = required_map(txn, SHAPES)?;
    let mut seen = HashSet::new();
    Ok(string_array_ref(order, txn)
        .into_iter()
        .filter(|id| {
            shapes.contains_key(txn, id)
                && is_listed(&shapes, txn, id, "", 0)
                && seen.insert(id.clone())
        })
        .collect())
}

/// The group a shape was put in, or empty once it is back on the slide. When peers group
/// the same shape at once, this one value settles which of their groups holds it.
pub(crate) const GROUP_ID: &str = "groupId";
/// The rectangle a group made here places its shapes in.
pub(crate) const CHILD_FRAME: &str = "childFrameJson";

fn is_listed<T: ReadTxn>(shapes: &MapRef, txn: &T, id: &str, parent: &str, depth: usize) -> bool {
    if entry_is_deleted(shapes, txn, id) {
        return false;
    }
    let Some(shape) = live_entry(shapes, txn, id) else {
        // A group made here can outlive a new shape in it, whose addition was undone.
        let group = live_entry(shapes, txn, parent);
        return !group.is_some_and(|group| group.contains_key(txn, CHILD_FRAME));
    };
    let placed = match map_string(&shape, txn, GROUP_ID) {
        Some(group) if group != parent => {
            parent.is_empty() && live_entry(shapes, txn, &group).is_none()
        }
        _ => true,
    };
    placed && !is_vacated(shapes, txn, id, &shape, depth)
}

/// Whether every shape of a group made here ended up elsewhere.
fn is_vacated<T: ReadTxn>(
    shapes: &MapRef,
    txn: &T,
    id: &str,
    shape: &MapRef,
    depth: usize,
) -> bool {
    depth < MAX_SHAPE_DEPTH
        && shape.contains_key(txn, CHILD_FRAME)
        && !map_string_array(shape, txn, "children")
            .unwrap_or_default()
            .iter()
            .any(|child| is_listed(shapes, txn, child, id, depth + 1))
}

/// A group's shapes, without those that were deleted or are in another group by now.
pub(crate) fn live_children<T: ReadTxn>(txn: &T, shape_id: &str) -> EditResult<Vec<String>> {
    let shapes = required_map(txn, SHAPES)?;
    let Some(shape) = shapes
        .get(txn, shape_id)
        .and_then(|value| value.cast::<MapRef>().ok())
    else {
        return Err(EditError::ShapeNotFound(shape_id.to_owned()));
    };
    let mut children = map_string_array(&shape, txn, "children")?;
    children.retain(|id| is_listed(&shapes, txn, id, shape_id, 0));
    Ok(children)
}

/// Drops stale and repeated entries, so positions in `order` count live shapes.
pub(crate) fn clean_shape_order(
    order: &ArrayRef,
    txn: &mut TransactionMut<'_>,
) -> EditResult<Vec<String>> {
    let ids = live_shape_order(order, txn)?;
    let mut seen = HashSet::new();
    let live: HashSet<&str> = ids.iter().map(String::as_str).collect();
    let stale: Vec<u32> = string_array_ref(order, txn)
        .iter()
        .enumerate()
        .filter_map(|(index, id)| {
            (!live.contains(id.as_str()) || !seen.insert(id.clone())).then_some(index as u32)
        })
        .collect();
    for index in stale.into_iter().rev() {
        order.remove(txn, index);
    }
    Ok(ids)
}

pub(crate) fn slide_snapshot<T: ReadTxn>(
    txn: &T,
    package: &PptxPackage,
    slide_id: &str,
) -> EditResult<SlideSnapshot> {
    slide_ref(txn, slide_id)?;
    snapshot_slide(
        &required_map(txn, SLIDES)?,
        &required_map(txn, SHAPES)?,
        &required_map(txn, STORIES)?,
        package,
        txn,
        slide_id,
        &mut ShapeWalk::default(),
    )
}

fn snapshot_slide<T: ReadTxn>(
    slides: &MapRef,
    shapes: &MapRef,
    stories: &MapRef,
    package: &PptxPackage,
    txn: &T,
    slide_id: &str,
    walk: &mut ShapeWalk<'_>,
) -> EditResult<SlideSnapshot> {
    #[cfg(feature = "test-counters")]
    crate::test_counters::note_slide_read();
    let SlideParts {
        mut snapshot,
        shape_ids,
        theme,
    } = slide_parts(slides, package, txn, slide_id)?;
    let slide = slide_ref(txn, slide_id)?;
    snapshot.notes = slide_notes(&slide, txn, package);
    (snapshot.background, snapshot.background_edited) = slide_background(&slide, txn, package);
    snapshot.transition = slide_transition(&slide, txn, package);
    let context = SlideContext::new(
        package,
        snapshot.source_part_path.as_deref(),
        snapshot.layout_part_path.as_deref(),
    );
    snapshot.hidden = snapshot
        .hidden_edit
        .unwrap_or(context.hidden)
        .then_some(true);
    let source_nodes = context.source_nodes_by_id();
    for shape_id in shape_ids {
        snapshot.shapes.push(snapshot_shape(
            shapes,
            stories,
            txn,
            &shape_id,
            walk,
            Some(&theme),
            &source_nodes,
        )?);
    }
    record_inherited(&mut snapshot.shapes, &context);
    Ok(snapshot)
}

/// A slide's own fields, without its notes, shapes and visibility, and the ids of its live
/// top-level shapes.
pub(crate) struct SlideParts {
    pub snapshot: SlideSnapshot,
    pub shape_ids: Vec<String>,
    pub theme: Theme,
}

pub(crate) fn slide_parts<T: ReadTxn>(
    slides: &MapRef,
    package: &PptxPackage,
    txn: &T,
    slide_id: &str,
) -> EditResult<SlideParts> {
    let slide = live_entry(slides, txn, slide_id)
        .ok_or_else(|| EditError::InvalidState(format!("missing slide {slide_id}")))?;
    let source_part_path = map_string(&slide, txn, "sourcePartPath");
    let layout_part_path = map_string(&slide, txn, "layoutPartPath");
    let theme = pptx_parse::slide_theme(
        package,
        source_part_path.as_deref(),
        layout_part_path.as_deref(),
    );
    let shape_order = slide_shape_order(&slide, txn)?;
    let hidden_edit = map_bool(&slide, txn, "hidden");
    Ok(SlideParts {
        shape_ids: live_shape_order(&shape_order, txn)?,
        snapshot: SlideSnapshot {
            header_footer: None,
            title: None,
            hidden: None,
            hidden_edit,
            layout: None,
            id: slide_id.to_owned(),
            source_part_path,
            layout_part_path,
            name: map_string(&slide, txn, "name"),
            notes: String::new(),
            background: None,
            background_edited: false,
            transition: None,
            shapes: Vec::new(),
        },
        theme,
    })
}

impl DeckSnapshot {
    #[doc(hidden)]
    pub fn link_part_paths(&self, package: &PptxPackage) -> Vec<Option<String>> {
        let slides: Vec<_> = self
            .slides
            .iter()
            .map(|slide| (slide.id.as_str(), slide.source_part_path.as_deref()))
            .collect();
        SlideScope::link_part_paths(package, &slides)
    }
}

impl SlideScope {
    /// The part each live slide answers to when a link names it. A copy shares its original's
    /// part, so it answers only once the original is gone.
    #[doc(hidden)]
    pub fn link_part_paths(
        package: &PptxPackage,
        slides: &[(&str, Option<&str>)],
    ) -> Vec<Option<String>> {
        let live: HashSet<&str> = slides.iter().map(|(id, _)| *id).collect();
        let originals: HashMap<&str, String> = package
            .presentation
            .slides
            .iter()
            .enumerate()
            .map(|(index, slide)| (slide.part_path.as_str(), seeded_slide_id(index, slide.id)))
            .filter(|(_, id)| live.contains(id.as_str()))
            .collect();
        slides
            .iter()
            .map(|(id, path)| {
                path.filter(|path| originals.get(path).is_none_or(|original| original == id))
                    .map(str::to_owned)
            })
            .collect()
    }
}

fn live_link_part_paths(
    txn: &impl ReadTxn,
    package: &PptxPackage,
    slides: &MapRef,
    ids: &[String],
) -> EditResult<Vec<Option<String>>> {
    let paths = ids
        .iter()
        .map(|id| {
            let slide =
                live_entry(slides, txn, id).ok_or_else(|| EditError::SlideNotFound(id.clone()))?;
            Ok(map_string(&slide, txn, "sourcePartPath"))
        })
        .collect::<EditResult<Vec<_>>>()?;
    let slides: Vec<_> = ids
        .iter()
        .zip(&paths)
        .map(|(id, path)| (id.as_str(), path.as_deref()))
        .collect();
    Ok(SlideScope::link_part_paths(package, &slides))
}

pub(crate) fn slide_scope(
    doc: &Doc,
    package: &PptxPackage,
    slide_index: usize,
) -> EditResult<SlideScope> {
    let txn = doc.transact();
    let slides = required_map(&txn, SLIDES)?;
    let shapes = required_map(&txn, SHAPES)?;
    let stories = required_map(&txn, STORIES)?;
    let ids = live_slide_ids(&txn)?;
    if slide_index >= ids.len() {
        return Err(EditError::OutOfBounds {
            index: slide_index.min(u32::MAX as usize) as u32,
            length: ids.len() as u32,
        });
    }
    let slide = snapshot_slide(
        &slides,
        &shapes,
        &stories,
        package,
        &txn,
        &ids[slide_index],
        &mut ShapeWalk::default(),
    )?;
    let marks = crate::links::SlideLinks::collect(&txn, &slide)?;
    let slide_part_paths = if crate::paragraph::slide_link_dependencies(package, &slide, &marks) {
        live_link_part_paths(&txn, package, &slides, &ids)?
    } else {
        Vec::new()
    };
    let size = slide_size(&txn, package)?;
    Ok(SlideScope {
        index: slide_index,
        slide_part_paths,
        slide,
        width_emu: size.width,
        height_emu: size.height,
    })
}

pub(crate) fn snapshot_doc(doc: &Doc, package: &PptxPackage) -> EditResult<DeckSnapshot> {
    snapshot_with_media(doc, package, &mut ShapeWalk::default())
}

fn snapshot_with_media(
    doc: &Doc,
    package: &PptxPackage,
    walk: &mut ShapeWalk<'_>,
) -> EditResult<DeckSnapshot> {
    #[cfg(feature = "test-counters")]
    crate::test_counters::bump(|work| work.live_snapshots += 1);
    let txn = doc.transact();
    let slides = required_map(&txn, SLIDES)?;
    let shapes = required_map(&txn, SHAPES)?;
    let stories = required_map(&txn, STORIES)?;
    let mut slide_snapshots = Vec::new();
    for slide_id in live_slide_ids(&txn)? {
        slide_snapshots.push(snapshot_slide(
            &slides, &shapes, &stories, package, &txn, &slide_id, walk,
        )?);
    }
    snapshot_with_slides(&txn, package, slide_snapshots)
}

fn snapshot_with_slides<T: ReadTxn>(
    txn: &T,
    package: &PptxPackage,
    slides: Vec<SlideSnapshot>,
) -> EditResult<DeckSnapshot> {
    let size = slide_size(txn, package)?;
    Ok(DeckSnapshot {
        width_emu: size.width,
        height_emu: size.height,
        slides,
        comment_flavor: snapshot_flavor(txn)?,
        comments: snapshot_comments(txn)?,
    })
}

pub(crate) fn snapshot_selected_slides(
    doc: &Doc,
    package: &PptxPackage,
    ids: &[String],
    walk: &mut ShapeWalk<'_>,
) -> EditResult<DeckSnapshot> {
    let txn = doc.transact();
    let slides = required_map(&txn, SLIDES)?;
    let shapes = required_map(&txn, SHAPES)?;
    let stories = required_map(&txn, STORIES)?;
    let mut seen = HashSet::new();
    let mut selected = Vec::new();
    for id in ids {
        if seen.insert(id) {
            selected.push(snapshot_slide(
                &slides, &shapes, &stories, package, &txn, id, walk,
            )?);
        }
    }
    let size = slide_size(&txn, package)?;
    Ok(DeckSnapshot {
        width_emu: size.width,
        height_emu: size.height,
        slides: selected,
        comment_flavor: snapshot_flavor(&txn)?,
        comments: Vec::new(),
    })
}

pub(crate) fn slide_notes<T: ReadTxn>(slide: &MapRef, txn: &T, package: &PptxPackage) -> String {
    if let Some(notes) = map_string(slide, txn, "notes") {
        return notes;
    }
    let source_part_path = map_string(slide, txn, "sourcePartPath");
    package
        .slides
        .iter()
        .find(|source| Some(&source.part_path) == source_part_path.as_ref())
        .map(|source| source.notes.clone())
        .unwrap_or_default()
}

/// The slide's effective background: a stored override, an explicit clear, or
/// the declaration on the source part, and whether an edit changed it from that
/// declaration. A stored fill the writer cannot read or serialize, as a peer may
/// send, is ignored.
pub(crate) fn slide_background<T: ReadTxn>(
    slide: &MapRef,
    txn: &T,
    package: &PptxPackage,
) -> (Option<ShapeFill>, bool) {
    let source_part_path = map_string(slide, txn, "sourcePartPath");
    let source = source_slide(package, source_part_path.as_deref());
    let declared = source.and_then(|source| source_fill(&source.background).cloned());
    let stored = map_string(slide, txn, "backgroundJson")
        .and_then(|json| serde_json::from_str::<ShapeFill>(&json).ok())
        .filter(|fill| validate_background(fill).is_ok())
        .map(|fill| normalized_background(&fill));
    if let Some(background) = stored {
        if declared.as_ref().map(normalized_background).as_ref() == Some(&background) {
            return (declared, false);
        }
        return (Some(background), true);
    }
    if map_bool(slide, txn, "backgroundCleared") == Some(true) {
        let declares =
            declared.is_some() || source.is_some_and(|source| source.declares_background);
        return (None, declares);
    }
    (declared, false)
}

fn declared_transition<'a, T: ReadTxn>(
    slide: &MapRef,
    txn: &T,
    package: &'a PptxPackage,
) -> Option<&'a SlideTransition> {
    let source = map_string(slide, txn, "sourcePartPath");
    source_slide(package, source.as_deref())?
        .transition
        .as_deref()
}

fn slide_transition<T: ReadTxn>(
    slide: &MapRef,
    txn: &T,
    package: &PptxPackage,
) -> Option<Box<SlideTransition>> {
    map_string(slide, txn, "transitionJson")
        .and_then(|json| serde_json::from_str::<Option<Box<SlideTransition>>>(&json).ok())
        .filter(|stored| validate_transition(stored.as_deref()).is_ok())
        .unwrap_or_else(|| {
            declared_transition(slide, txn, package)
                .cloned()
                .map(Box::new)
        })
}

pub(crate) fn validate_transition(transition: Option<&SlideTransition>) -> EditResult<()> {
    match transition.map(|transition| &transition.effect) {
        Some(TransitionEffect::Other { name }) => Err(EditError::InvalidTransition(format!(
            "the {name:?} effect can only be kept, not written"
        ))),
        _ => Ok(()),
    }
}

/// `transition` with the speed older versions show for its duration.
pub(crate) fn normalized_transition(transition: &SlideTransition) -> SlideTransition {
    let mut transition = transition.clone();
    if transition.speed.is_none() {
        transition.speed = transition.duration_ms.map(|duration| match duration {
            0..=500 => TransitionSpeed::Fast,
            501..=750 => TransitionSpeed::Medium,
            _ => TransitionSpeed::Slow,
        });
    }
    transition
}

pub(crate) fn source_slide<'a>(
    package: &'a PptxPackage,
    part_path: Option<&str>,
) -> Option<&'a pptx_parse::Slide> {
    package
        .slides
        .iter()
        .find(|source| Some(source.part_path.as_str()) == part_path)
}

/// `fill` with scheme aliases spelled the way the parser reads them and hex
/// digits in upper case, so equal fills compare equal.
pub(crate) fn normalized_background(fill: &ShapeFill) -> ShapeFill {
    let mut fill = fill.clone();
    let stops = fill
        .gradient
        .iter_mut()
        .flat_map(|gradient| gradient.stops.iter_mut().map(|stop| &mut stop.color));
    let pattern_colors = fill
        .pattern
        .iter_mut()
        .flat_map(|pattern| [&mut pattern.fg, &mut pattern.bg]);
    for color in fill.color.iter_mut().chain(stops).chain(pattern_colors) {
        if let Some(rgb) = &mut color.rgb {
            rgb.make_ascii_uppercase();
        }
        let canonical = match color.theme_color.as_deref() {
            Some("bg1") => "background1",
            Some("tx1") => "text1",
            Some("bg2") => "background2",
            Some("tx2") => "text2",
            _ => continue,
        };
        color.theme_color = Some(canonical.to_owned());
    }
    fill
}

/// Rejects backgrounds the writer cannot serialize; `theme` fills only come
/// from parsed sources and are not settable.
pub(crate) fn validate_background(fill: &ShapeFill) -> EditResult<()> {
    if let Some(pattern) = &fill.pattern {
        if fill.fill_type != "pattern" || fill.color.is_some() || fill.gradient.is_some() {
            return Err(EditError::InvalidFill(
                "the background pattern must be the only fill".to_owned(),
            ));
        }
        if !PRESET_PATTERN_VALUES.contains(&pattern.preset.as_str()) {
            return Err(EditError::InvalidFill(format!(
                "unsupported pattern preset {:?}",
                pattern.preset
            )));
        }
        validate_background_color(&pattern.fg)?;
        return validate_background_color(&pattern.bg);
    }
    match fill.fill_type.as_str() {
        "none" => Ok(()),
        "solid" => {
            let color = fill.color.as_ref().ok_or_else(|| {
                EditError::InvalidFill("the background fill is missing its colour".to_owned())
            })?;
            validate_background_color(color)
        }
        "gradient" => {
            let gradient = fill.gradient.as_ref().ok_or_else(|| {
                EditError::InvalidFill(
                    "the background fill is missing its gradient stops".to_owned(),
                )
            })?;
            if gradient.stops.len() < 2 {
                return Err(EditError::InvalidFill(
                    "a gradient background needs at least two stops".to_owned(),
                ));
            }
            if let Some(angle) = gradient.angle
                && !(angle >= 0.0 && (angle * 60_000.0).round() < 21_600_000.0)
            {
                return Err(EditError::InvalidFill(format!(
                    "gradient angle {angle} is outside 0..360 degrees"
                )));
            }
            for stop in &gradient.stops {
                if !stop.position.is_finite() || !(0.0..=100_000.0).contains(&stop.position) {
                    return Err(EditError::InvalidFill(format!(
                        "gradient stop position {} is outside 0..=100000",
                        stop.position
                    )));
                }
                validate_background_color(&stop.color)?;
            }
            Ok(())
        }
        other => Err(EditError::InvalidFill(format!(
            "background fill type {other:?} is not supported"
        ))),
    }
}

const PRESET_PATTERN_VALUES: [&str; 54] = [
    "pct5",
    "pct10",
    "pct20",
    "pct25",
    "pct30",
    "pct40",
    "pct50",
    "pct60",
    "pct70",
    "pct75",
    "pct80",
    "pct90",
    "horz",
    "vert",
    "ltHorz",
    "ltVert",
    "dkHorz",
    "dkVert",
    "narHorz",
    "narVert",
    "dashHorz",
    "dashVert",
    "cross",
    "dnDiag",
    "upDiag",
    "ltDnDiag",
    "ltUpDiag",
    "dkDnDiag",
    "dkUpDiag",
    "wdDnDiag",
    "wdUpDiag",
    "dashDnDiag",
    "dashUpDiag",
    "diagCross",
    "smCheck",
    "lgCheck",
    "smGrid",
    "lgGrid",
    "dotGrid",
    "smConfetti",
    "lgConfetti",
    "horzBrick",
    "diagBrick",
    "solidDmnd",
    "openDmnd",
    "dotDmnd",
    "plaid",
    "sphere",
    "weave",
    "divot",
    "shingle",
    "wave",
    "trellis",
    "zigZag",
];

fn validate_background_color(color: &ColorValue) -> EditResult<()> {
    if let Some(rgb) = &color.rgb {
        if rgb.len() != 6 || !rgb.bytes().all(|byte| byte.is_ascii_hexdigit()) {
            return Err(EditError::InvalidFill(format!(
                "background colour {rgb:?} must be a six-digit hex value"
            )));
        }
    } else if !color.theme_color.as_deref().is_some_and(known_scheme_color) {
        return Err(EditError::InvalidFill(
            "the background colour needs an RGB or theme value".to_owned(),
        ));
    }
    for (name, value, minimum) in [
        ("alpha", color.alpha, 0.0),
        ("luminance modulation", color.luminance_modulation, 0.0),
        ("luminance offset", color.luminance_offset, -1.0),
        ("saturation modulation", color.saturation_modulation, 0.0),
    ] {
        if value.is_some_and(|value| !value.is_finite() || !(minimum..=1.0).contains(&value)) {
            return Err(EditError::InvalidFill(format!(
                "background colour {name} is outside {minimum}..=1"
            )));
        }
    }
    for (name, value) in [("tint", &color.theme_tint), ("shade", &color.theme_shade)] {
        if let Some(value) = value
            && (value.len() != 2 || !value.bytes().all(|byte| byte.is_ascii_hexdigit()))
        {
            return Err(EditError::InvalidFill(format!(
                "background colour {name} {value:?} must be two hex digits"
            )));
        }
    }
    for transform in &color.transforms {
        use ooxml_drawingml::ColorTransform::*;

        let valid = match *transform {
            Tint(value) | Shade(value) | LumMod(value) | SatMod(value) | Alpha(value) => {
                value.is_finite() && (0.0..=1.0).contains(&value)
            }
            LumOff(value) => value.is_finite() && (-1.0..=1.0).contains(&value),
            Hue(value) | HueMod(value) | HueOff(value) | Sat(value) | SatOff(value)
            | Lum(value) | Red(value) | RedMod(value) | RedOff(value) | Green(value)
            | GreenMod(value) | GreenOff(value) | Blue(value) | BlueMod(value) | BlueOff(value)
            | AlphaMod(value) | AlphaOff(value) => value.is_finite(),
            Comp | Inv | Gray | Gamma | InvGamma => true,
        };
        if !valid {
            return Err(EditError::InvalidFill(format!(
                "background colour transform {} has an invalid value",
                transform.xml_name()
            )));
        }
    }
    Ok(())
}

fn known_scheme_color(color: &str) -> bool {
    matches!(
        color,
        "background1"
            | "text1"
            | "background2"
            | "text2"
            | "bg1"
            | "tx1"
            | "bg2"
            | "tx2"
            | "dk1"
            | "lt1"
            | "dk2"
            | "lt2"
            | "accent1"
            | "accent2"
            | "accent3"
            | "accent4"
            | "accent5"
            | "accent6"
            | "hlink"
            | "folHlink"
    )
}

type MediaText<'a> = dyn FnMut(&str, Arc<str>) -> String + 'a;

#[derive(Default)]
pub(crate) struct ShapeWalk<'a> {
    visiting: HashSet<String>,
    media: Option<&'a mut MediaText<'a>>,
}

pub(crate) fn snapshot_shape<T: ReadTxn>(
    shapes: &MapRef,
    stories: &MapRef,
    txn: &T,
    shape_id: &str,
    walk: &mut ShapeWalk<'_>,
    theme: Option<&Theme>,
    source_nodes: &HashMap<u32, &ShapeNode>,
) -> EditResult<ShapeSnapshot> {
    if walk.visiting.len() >= MAX_SHAPE_DEPTH {
        return Err(EditError::InvalidState(format!(
            "shape nesting exceeds {MAX_SHAPE_DEPTH} levels"
        )));
    }
    if !walk.visiting.insert(shape_id.to_owned()) {
        return Err(EditError::InvalidState(format!(
            "shape cycle at {shape_id}"
        )));
    }
    let ShapeParts {
        mut snapshot,
        story_ids,
        child_ids,
    } = shape_parts(shapes, txn, shape_id, theme)?;
    let source_node = source_nodes.get(&snapshot.source_id).copied();
    let (text_anchor, autofit, text_insets) = shape_body_properties(source_node);
    snapshot.text_anchor = snapshot.text_anchor.or(text_anchor);
    snapshot.autofit = snapshot.autofit.or(autofit);
    snapshot.text_insets = snapshot.text_insets.or(text_insets);
    for story_id in story_ids {
        let key = crate::table::storage_key(txn, &story_id)?;
        let story = stories
            .get(txn, &key)
            .and_then(|value| value.cast::<TextRef>().ok())
            .ok_or_else(|| EditError::InvalidState(format!("missing story {story_id}")))?;
        snapshot
            .text_stories
            .push(snapshot_story(&story, txn, &story_id)?);
    }
    for child_id in child_ids {
        snapshot.children.push(snapshot_shape(
            shapes,
            stories,
            txn,
            &child_id,
            walk,
            theme,
            source_nodes,
        )?);
    }
    walk.visiting.remove(shape_id);
    let shape = shape_ref(txn, shape_id)?;
    snapshot.graphic = optional_json(&shape, txn, "graphicJson")?;
    snapshot.pending_media = match (
        shape.get(txn, "pendingMediaBase64"),
        map_string(&shape, txn, "pendingMediaContentType"),
    ) {
        (Some(Out::Any(Any::String(text))), Some(content_type)) => Some(PendingMedia {
            content_type,
            base64: match &mut walk.media {
                Some(reference) => reference(shape_id, text),
                None => text.to_string(),
            },
        }),
        _ => None,
    };
    Ok(snapshot)
}

fn shape_body_properties(
    node: Option<&ShapeNode>,
) -> (
    Option<TextVerticalAnchor>,
    Option<TextAutofitMode>,
    Option<TextInsets>,
) {
    let Some(body) = node.and_then(|node| match node {
        ShapeNode::Shape(shape) => shape.text.as_ref(),
        _ => None,
    }) else {
        return (None, None, None);
    };
    let text_anchor = body
        .anchor
        .as_deref()
        .and_then(|anchor| parse_text_anchor(anchor).ok());
    let autofit = match body.autofit {
        Some(TextAutofit::Normal { .. }) => Some(TextAutofitMode::Normal),
        Some(TextAutofit::None) => Some(TextAutofitMode::None),
        Some(TextAutofit::Shape) | None => None,
    };
    let insets = TextInsets {
        left: body.inset_left,
        top: body.inset_top,
        right: body.inset_right,
        bottom: body.inset_bottom,
    };
    (text_anchor, autofit, (!insets.is_empty()).then_some(insets))
}

/// A shape's own fields, without its stories, children, graphic payload or unsaved image data,
/// and the ids of its stories and children.
pub(crate) struct ShapeParts {
    pub snapshot: ShapeSnapshot,
    pub story_ids: Vec<String>,
    pub child_ids: Vec<String>,
}

pub(crate) fn shape_parts<T: ReadTxn>(
    shapes: &MapRef,
    txn: &T,
    shape_id: &str,
    theme: Option<&Theme>,
) -> EditResult<ShapeParts> {
    let shape = live_entry(shapes, txn, shape_id)
        .ok_or_else(|| EditError::InvalidState(format!("missing shape {shape_id}")))?;
    let story_ids = map_string_array(&shape, txn, "textStories")?;
    let child_ids = live_children(txn, shape_id)?;
    let fill: Option<ShapeFill> = optional_json::<ShapeFill, _>(&shape, txn, "fillJson")?
        .filter(|fill| fill.pattern.is_none());
    let outline: Option<ShapeOutline> = optional_json(&shape, txn, "outlineJson")?;
    let resolved_fill_color = fill
        .as_ref()
        .filter(|fill| fill.fill_type != "none")
        .and_then(|fill| resolve_color_value_to_hex_with_theme(fill.color.as_ref(), theme));
    let resolved_outline_color = outline
        .as_ref()
        .and_then(|outline| resolve_color_value_to_hex_with_theme(outline.color.as_ref(), theme));
    let text_anchor = map_string(&shape, txn, "textAnchor")
        .map(|value| parse_text_anchor(&value))
        .transpose()?;
    let autofit = map_string(&shape, txn, "autofit")
        .map(|value| parse_autofit_mode(&value))
        .transpose()?;
    let text_insets: Option<TextInsets> = optional_json(&shape, txn, "textInsetsJson")?
        .filter(|insets: &TextInsets| !insets.is_empty());
    validate_text_insets(text_insets.as_ref()).map_err(EditError::InvalidState)?;
    let snapshot = ShapeSnapshot {
        id: shape_id.to_owned(),
        source_id: required_u32(&shape, txn, "sourceId")?,
        kind: parse_shape_kind(&required_string(&shape, txn, "kind")?)?,
        name: required_string(&shape, txn, "name")?,
        title: map_string(&shape, txn, "title").filter(|text| !text.is_empty()),
        description: map_string(&shape, txn, "description").filter(|text| !text.is_empty()),
        decorative: map_bool(&shape, txn, "decorative").unwrap_or_default(),
        x: required_i64(&shape, txn, "x")?,
        y: required_i64(&shape, txn, "y")?,
        width: required_i64(&shape, txn, "width")?,
        height: required_i64(&shape, txn, "height")?,
        rotation_deg: map_number(&shape, txn, "rotationDeg").unwrap_or_default(),
        flip_h: map_bool(&shape, txn, "flipH").unwrap_or_default(),
        flip_v: map_bool(&shape, txn, "flipV").unwrap_or_default(),
        child_frame: optional_json(&shape, txn, CHILD_FRAME)?,
        inherited: None,
        hidden: map_bool(&shape, txn, "hidden").unwrap_or_default(),
        text_box: map_bool(&shape, txn, "textBox").unwrap_or_default(),
        text_anchor,
        autofit,
        text_insets,
        aspect_ratio_locked: map_bool(&shape, txn, "aspectRatioLocked").unwrap_or_default(),
        geometry: required_string(&shape, txn, "geometry")?,
        adjust_values: optional_json(&shape, txn, "adjustValuesJson")?.unwrap_or_default(),
        placeholder: optional_json(&shape, txn, "placeholderJson")?,
        fill,
        resolved_fill_color,
        outline,
        resolved_outline_color,
        media_part_path: map_string(&shape, txn, "mediaPartPath"),
        pending_media: None,
        blip_effects: optional_json(&shape, txn, "blipEffectsJson")?.unwrap_or_default(),
        table_structure: optional_json(&shape, txn, "tableStructureJson")?,
        graphic: None,
        text_stories: Vec::new(),
        children: Vec::new(),
    };
    Ok(ShapeParts {
        snapshot,
        story_ids,
        child_ids,
    })
}

/// The seed state `snapshot_doc` reads back for `package`, computed without
/// materializing a scratch document. `save` diffs the live doc against this.
pub fn baseline_snapshot(package: &PptxPackage) -> EditResult<DeckSnapshot> {
    seeded_snapshot(package, true, &HashSet::new())
}

/// The deck as it is and as its package has it. The slides of `unread` are the same in both and
/// have only their place and their parts.
pub(crate) fn snapshots_to_save<T: ReadTxn>(
    txn: &T,
    package: &PptxPackage,
    unread: &HashSet<String>,
) -> EditResult<(DeckSnapshot, DeckSnapshot)> {
    #[cfg(feature = "test-counters")]
    crate::test_counters::bump(|work| work.live_snapshots += 1);
    let before = seeded_snapshot(package, true, unread)?;
    let as_before: HashMap<&str, &SlideSnapshot> = before
        .slides
        .iter()
        .filter(|slide| unread.contains(&slide.id))
        .map(|slide| (slide.id.as_str(), slide))
        .collect();
    let slides = required_map(txn, SLIDES)?;
    let shapes = required_map(txn, SHAPES)?;
    let stories = required_map(txn, STORIES)?;
    let mut walk = ShapeWalk::default();
    let mut now = Vec::new();
    for id in live_slide_ids(txn)? {
        now.push(match as_before.get(id.as_str()) {
            Some(slide) => (*slide).clone(),
            None => snapshot_slide(&slides, &shapes, &stories, package, txn, &id, &mut walk)?,
        });
    }
    let now = snapshot_with_slides(txn, package, now)?;
    Ok((now, before))
}

fn unread_slide(slide: &Slide, id: String) -> SlideSnapshot {
    SlideSnapshot {
        header_footer: None,
        title: None,
        hidden: None,
        hidden_edit: None,
        layout: None,
        id,
        source_part_path: Some(slide.part_path.clone()),
        layout_part_path: slide.layout_part_path.clone(),
        name: None,
        notes: String::new(),
        background: None,
        background_edited: false,
        transition: None,
        shapes: Vec::new(),
    }
}

/// [`baseline_snapshot`] as seeds before schema 2.2 resolved run colours:
/// without the slide colour map.
pub(crate) fn legacy_baseline_snapshot(package: &PptxPackage) -> EditResult<DeckSnapshot> {
    seeded_snapshot(package, false, &HashSet::new())
}

fn seeded_snapshot(
    package: &PptxPackage,
    color_map: bool,
    unread: &HashSet<String>,
) -> EditResult<DeckSnapshot> {
    #[cfg(feature = "test-counters")]
    crate::test_counters::bump(|work| work.seeded_snapshots += 1);
    let mut slide_id_by_part = HashMap::new();
    let mut slides = Vec::with_capacity(package.slides.len());
    for (slide_index, slide) in package.slides.iter().enumerate() {
        let slide_id = seeded_slide_id(
            slide_index,
            package
                .presentation
                .slides
                .get(slide_index)
                .ok_or_else(|| {
                    EditError::InvalidState(format!(
                        "missing slide reference for slide {slide_index}"
                    ))
                })?
                .id,
        );
        slide_id_by_part.insert(slide.part_path.clone(), slide_id.clone());
        slides.push(if unread.contains(&slide_id) {
            unread_slide(slide, slide_id)
        } else {
            baseline_slide(package, slide, slide_id, color_map)?
        });
    }
    Ok(DeckSnapshot {
        width_emu: baseline_integer("widthEmu", package.presentation.width_emu)?,
        height_emu: baseline_integer("heightEmu", package.presentation.height_emu)?,
        slides,
        comment_flavor: package.comment_flavor.unwrap_or_default(),
        comments: baseline_comments(package, &|part| slide_id_by_part.get(part).cloned()),
    })
}

fn baseline_slide(
    package: &PptxPackage,
    slide: &Slide,
    slide_id: String,
    color_map: bool,
) -> EditResult<SlideSnapshot> {
    #[cfg(feature = "test-counters")]
    crate::test_counters::note_source_slide_read();
    let mut theme = pptx_parse::slide_theme(
        package,
        Some(&slide.part_path),
        slide.layout_part_path.as_deref(),
    );
    if !color_map {
        theme.color_map = ColorMap::default();
    }
    let context = SlideContext::new(
        package,
        Some(&slide.part_path),
        slide.layout_part_path.as_deref(),
    );
    let source_nodes = context.source_nodes_by_id();
    let mut shapes = Vec::with_capacity(slide.shapes.len());
    for (shape_index, shape) in slide.shapes.iter().enumerate() {
        shapes.push(baseline_shape(
            &slide_id,
            &shape_index.to_string(),
            shape,
            Some(&theme),
            &source_nodes,
        )?);
    }
    record_inherited(&mut shapes, &context);
    Ok(SlideSnapshot {
        header_footer: None,
        title: None,
        hidden: slide.hidden.filter(|hidden| *hidden),
        hidden_edit: None,
        layout: None,
        id: slide_id,
        source_part_path: Some(slide.part_path.clone()),
        layout_part_path: slide.layout_part_path.clone(),
        name: slide.name.clone(),
        notes: slide.notes.clone(),
        background: source_fill(&slide.background).cloned(),
        background_edited: false,
        transition: slide.transition.clone(),
        shapes,
    })
}

fn baseline_shape(
    slide_id: &str,
    path: &str,
    shape: &ShapeNode,
    theme: Option<&Theme>,
    source_nodes: &HashMap<u32, &ShapeNode>,
) -> EditResult<ShapeSnapshot> {
    let shape_id = seeded_shape_id(slide_id, path);
    let base = shape_base(shape);
    let (text_anchor, autofit, text_insets) =
        shape_body_properties(source_nodes.get(&base.id).copied());
    let transform = &base.transform;
    let kind;
    let geometry;
    let mut text_stories = Vec::new();
    let mut children = Vec::new();
    let mut adjust_values = BTreeMap::new();
    let mut fill = None;
    let mut outline = None;
    let mut media_part_path = None;
    let mut blip_effects = Vec::new();
    let mut graphic = None;
    match shape {
        ShapeNode::Shape(shape) => {
            kind = ShapeKind::Shape;
            geometry = shape.geometry.clone();
            let mut values = preset_geometry_default_adjustments(&shape.geometry)
                .into_iter()
                .collect::<BTreeMap<_, _>>();
            values.extend(shape.adjust_values.clone());
            adjust_values = baseline_json(&values)?;
            if let Some(body) = &shape.text {
                text_stories.push(baseline_story(&format!("story:{shape_id}:0"), body, theme)?);
            }
            if !is_pattern(&shape.fill) {
                fill = baseline_json_option(&shape.fill)?;
            }
            outline = baseline_json_option(&shape.outline)?;
        }
        ShapeNode::Picture(picture) => {
            kind = ShapeKind::Picture;
            geometry = "rect".to_owned();
            fill = baseline_json_option(&picture.fill)?;
            outline = baseline_json_option(&picture.outline)?;
            if !picture.effects.is_empty() {
                blip_effects = baseline_json(&picture.effects)?;
            }
            media_part_path = picture.media_part_path.clone();
        }
        ShapeNode::GraphicFrame(frame) => {
            kind = ShapeKind::GraphicFrame;
            geometry = "rect".to_owned();
            graphic = Some(baseline_json(&frame.data)?);
            if let GraphicFrameData::Table(table) = &frame.data {
                for (row_index, row) in table.rows.iter().enumerate() {
                    for (cell_index, cell) in row.cells.iter().enumerate() {
                        text_stories.push(baseline_story(
                            &format!("story:{shape_id}:table:{row_index}:{cell_index}"),
                            &cell.text,
                            theme,
                        )?);
                    }
                }
            }
        }
        ShapeNode::Group(group) => {
            kind = ShapeKind::Group;
            geometry = "group".to_owned();
            for (child_index, child) in group.children.iter().enumerate() {
                children.push(baseline_shape(
                    slide_id,
                    &seeded_child_path(path, child_index),
                    child,
                    theme,
                    source_nodes,
                )?);
            }
        }
    }
    let resolved_fill_color = fill
        .as_ref()
        .filter(|fill| fill.fill_type != "none")
        .and_then(|fill| resolve_color_value_to_hex_with_theme(fill.color.as_ref(), theme));
    let resolved_outline_color = outline
        .as_ref()
        .and_then(|outline| resolve_color_value_to_hex_with_theme(outline.color.as_ref(), theme));
    Ok(ShapeSnapshot {
        id: shape_id,
        source_id: base.id,
        kind,
        name: base.name.clone(),
        title: alt_text(&base.title).map(str::to_owned),
        description: alt_text(&base.description).map(str::to_owned),
        decorative: base.decorative,
        x: baseline_integer("x", transform.x)?,
        y: baseline_integer("y", transform.y)?,
        width: baseline_integer("width", seeded_width(shape))?,
        height: baseline_integer("height", transform.height)?,
        rotation_deg: if transform.rotation_deg.is_finite() {
            transform.rotation_deg
        } else {
            0.0
        },
        flip_h: transform.flip_h,
        flip_v: transform.flip_v,
        child_frame: None,
        inherited: None,
        hidden: base.hidden,
        text_box: false,
        text_anchor,
        autofit,
        text_insets,
        aspect_ratio_locked: matches!(shape, ShapeNode::Picture(picture) if picture.aspect_ratio_locked),
        geometry,
        adjust_values,
        placeholder: baseline_json_option(&base.placeholder)?,
        fill,
        resolved_fill_color,
        outline,
        resolved_outline_color,
        media_part_path,
        pending_media: None,
        blip_effects,
        table_structure: None,
        graphic,
        text_stories,
        children,
    })
}

/// `required_i64` semantics for a value seeded as `f64`.
fn baseline_integer(key: &str, value: i64) -> EditResult<i64> {
    let number = value as f64;
    if !number.is_finite() || number.fract() != 0.0 || number.abs() > MAX_GEOMETRY as f64 {
        return Err(EditError::InvalidState(format!("invalid integer {key}")));
    }
    Ok(number as i64)
}

/// `insert_json` + `optional_json` without the document: seeded fields arrive
/// in the baseline snapshot JSON-normalized.
fn baseline_json<T: serde::Serialize + DeserializeOwned>(value: &T) -> EditResult<T> {
    let json = serde_json::to_string(value).map_err(|error| EditError::Json(error.to_string()))?;
    serde_json::from_str(&json).map_err(|error| EditError::InvalidState(error.to_string()))
}

fn baseline_json_option<T: serde::Serialize + DeserializeOwned>(
    value: &Option<T>,
) -> EditResult<Option<T>> {
    value.as_ref().map(baseline_json).transpose()
}

fn parse_shape_kind(value: &str) -> EditResult<ShapeKind> {
    match value {
        "shape" => Ok(ShapeKind::Shape),
        "picture" => Ok(ShapeKind::Picture),
        "graphicFrame" => Ok(ShapeKind::GraphicFrame),
        "group" => Ok(ShapeKind::Group),
        _ => Err(EditError::InvalidState(format!(
            "unknown shape kind {value}"
        ))),
    }
}

fn parse_autofit_mode(value: &str) -> EditResult<TextAutofitMode> {
    match value {
        "normal" => Ok(TextAutofitMode::Normal),
        "none" => Ok(TextAutofitMode::None),
        other => Err(EditError::InvalidState(format!(
            "unknown autofit mode {other:?}"
        ))),
    }
}

fn parse_text_anchor(value: &str) -> EditResult<TextVerticalAnchor> {
    match value {
        "t" => Ok(TextVerticalAnchor::Top),
        "ctr" => Ok(TextVerticalAnchor::Center),
        "b" => Ok(TextVerticalAnchor::Bottom),
        other => Err(EditError::InvalidState(format!(
            "unsupported textAnchor {other:?}; expected t, ctr, or b"
        ))),
    }
}

fn validate_text_insets(insets: Option<&TextInsets>) -> Result<(), String> {
    let Some(insets) = insets else {
        return Ok(());
    };
    let max = i64::from(i32::MAX);
    for (side, value) in [
        ("left", insets.left),
        ("top", insets.top),
        ("right", insets.right),
        ("bottom", insets.bottom),
    ] {
        if let Some(emu) = value
            && !(0..=max).contains(&emu)
        {
            return Err(format!(
                "textInsets.{side} ({emu}) must be between 0 and {max}"
            ));
        }
    }
    Ok(())
}

pub(crate) fn required_order<T: ReadTxn>(txn: &T) -> EditResult<ArrayRef> {
    txn.get_array(SLIDE_ORDER)
        .ok_or_else(|| EditError::InvalidState("missing slide order".to_owned()))
}

/// The visible slide order as `(raw order index, id)`: the first entry of each id that has a slide.
pub(crate) fn live_slide_order<T: ReadTxn>(txn: &T) -> EditResult<Vec<(u32, String)>> {
    let order = required_order(txn)?;
    let slides = required_map(txn, SLIDES)?;
    let mut seen = HashSet::new();
    Ok(order
        .iter(txn)
        .enumerate()
        .filter_map(|(index, value)| {
            let id = out_string(&value)?;
            let live = slides.contains_key(txn, &id)
                && !entry_is_deleted(&slides, txn, &id)
                && seen.insert(id.clone());
            live.then_some((index as u32, id))
        })
        .collect())
}

pub(crate) fn live_slide_ids<T: ReadTxn>(txn: &T) -> EditResult<Vec<String>> {
    Ok(live_slide_order(txn)?
        .into_iter()
        .map(|(_, id)| id)
        .collect())
}

fn live_slide_index<T: ReadTxn>(txn: &T, slide_id: &str) -> EditResult<u32> {
    live_slide_order(txn)?
        .iter()
        .position(|(_, id)| id == slide_id)
        .map(|index| index as u32)
        .ok_or_else(|| EditError::SlideNotFound(slide_id.to_owned()))
}

/// The raw order index that places a new entry at visible `index`, and the visible length.
fn slide_insert_position<T: ReadTxn>(
    order: &ArrayRef,
    txn: &T,
    index: u32,
) -> EditResult<(u32, u32)> {
    let live = live_slide_order(txn)?;
    let length = live.len() as u32;
    match live.get(index as usize) {
        Some((position, _)) => Ok((*position, length)),
        None if index == length => Ok((order.len(txn), length)),
        None => Err(EditError::OutOfBounds { index, length }),
    }
}

fn remove_slide_entries(order: &ArrayRef, txn: &mut TransactionMut<'_>, slide_id: &str) {
    let indices: Vec<u32> = order
        .iter(&*txn)
        .enumerate()
        .filter(|(_, value)| out_string(value).as_deref() == Some(slide_id))
        .map(|(index, _)| index as u32)
        .collect();
    for index in indices.into_iter().rev() {
        order.remove(txn, index);
    }
}

pub(crate) fn required_map<T: ReadTxn>(txn: &T, name: &str) -> EditResult<MapRef> {
    txn.get_map(name)
        .ok_or_else(|| EditError::InvalidState(format!("missing {name}")))
}

pub(crate) fn slide_ref<T: ReadTxn>(txn: &T, slide_id: &str) -> EditResult<MapRef> {
    live_entry(&required_map(txn, SLIDES)?, txn, slide_id)
        .ok_or_else(|| EditError::SlideNotFound(slide_id.to_owned()))
}

pub(crate) fn shape_ref<T: ReadTxn>(txn: &T, shape_id: &str) -> EditResult<MapRef> {
    live_entry(&required_map(txn, SHAPES)?, txn, shape_id)
        .ok_or_else(|| EditError::ShapeNotFound(shape_id.to_owned()))
}

/// The identity is an undoable membership marker; deleting it keeps the map's content merging.
fn live_entry<T: ReadTxn>(entries: &MapRef, txn: &T, id: &str) -> Option<MapRef> {
    entries
        .get(txn, id)
        .and_then(|value| value.cast::<MapRef>().ok())
        .filter(|entry| entry.contains_key(txn, "id"))
}

fn entry_is_deleted<T: ReadTxn>(entries: &MapRef, txn: &T, id: &str) -> bool {
    entries
        .get(txn, id)
        .and_then(|value| value.cast::<MapRef>().ok())
        .is_some_and(|entry| !entry.contains_key(txn, "id"))
}

/// Whole 60000ths of a degree in 0..360, as the file stores them.
pub(crate) fn normalize_rotation(degrees: f64) -> EditResult<f64> {
    if !degrees.is_finite() {
        return Err(EditError::InvalidGeometry(
            "rotation must be finite".to_owned(),
        ));
    }
    Ok(((degrees % 360.0) * 60_000.0)
        .round()
        .rem_euclid(21_600_000.0)
        / 60_000.0)
}

fn require_shape_kind<T: ReadTxn>(shape: &MapRef, txn: &T) -> EditResult<()> {
    if required_string(shape, txn, "kind")? == "shape" {
        Ok(())
    } else {
        Err(EditError::InvalidGeometry(
            "only preset shapes support shape styling".to_owned(),
        ))
    }
}

pub(crate) fn slide_shape_order<T: ReadTxn>(slide: &MapRef, txn: &T) -> EditResult<ArrayRef> {
    slide
        .get(txn, "shapes")
        .and_then(|value| value.cast::<ArrayRef>().ok())
        .ok_or_else(|| EditError::InvalidState("slide has no shape order".to_owned()))
}

fn require_shape_membership<T: ReadTxn>(txn: &T, slide_id: &str, shape_id: &str) -> EditResult<()> {
    let slide = slide_ref(txn, slide_id)?;
    let order = slide_shape_order(&slide, txn)?;
    if array_index(&order, txn, shape_id).is_some()
        && is_listed(&required_map(txn, SHAPES)?, txn, shape_id, "", 0)
    {
        Ok(())
    } else {
        Err(EditError::ShapeNotFound(shape_id.to_owned()))
    }
}

fn tombstone_shapes(txn: &mut TransactionMut<'_>, root_shape_ids: &[String]) -> EditResult<()> {
    let mut entries = ShapeEntries::default();
    for shape_id in root_shape_ids {
        collect_shape_entries(txn, shape_id, &mut HashSet::new(), &mut entries)?;
    }
    for shape_id in entries.shape_ids {
        shape_ref(txn, &shape_id)?.remove(txn, "id");
    }
    Ok(())
}

#[derive(Default)]
struct ShapeEntries {
    shape_ids: Vec<String>,
    seen_shape_ids: HashSet<String>,
}

fn collect_shape_entries<T: ReadTxn>(
    txn: &T,
    shape_id: &str,
    visiting: &mut HashSet<String>,
    entries: &mut ShapeEntries,
) -> EditResult<()> {
    if visiting.len() >= MAX_SHAPE_DEPTH {
        return Err(EditError::InvalidState(format!(
            "shape nesting exceeds {MAX_SHAPE_DEPTH} levels"
        )));
    }
    if !visiting.insert(shape_id.to_owned()) {
        return Err(EditError::InvalidState(format!(
            "shape cycle at {shape_id}"
        )));
    }
    if entries.seen_shape_ids.contains(shape_id) {
        visiting.remove(shape_id);
        return Ok(());
    }
    for child_id in live_children(txn, shape_id)? {
        collect_shape_entries(txn, &child_id, visiting, entries)?;
    }
    visiting.remove(shape_id);
    entries.seen_shape_ids.insert(shape_id.to_owned());
    entries.shape_ids.push(shape_id.to_owned());
    Ok(())
}

fn array_index<T: ReadTxn>(array: &ArrayRef, txn: &T, value: &str) -> Option<u32> {
    array
        .iter(txn)
        .enumerate()
        .find(|(_, item)| out_string(item).as_deref() == Some(value))
        .map(|(index, _)| index as u32)
}

pub(crate) fn string_array_ref<T: ReadTxn>(array: &ArrayRef, txn: &T) -> Vec<String> {
    array
        .iter(txn)
        .filter_map(|value| out_string(&value))
        .collect()
}

pub(crate) fn map_string_array<T: ReadTxn>(
    map: &MapRef,
    txn: &T,
    key: &str,
) -> EditResult<Vec<String>> {
    match map.get(txn, key) {
        Some(Out::Any(Any::Array(values))) => Ok(values
            .iter()
            .filter_map(|value| match value {
                Any::String(value) => Some(value.to_string()),
                _ => None,
            })
            .collect()),
        None => Ok(Vec::new()),
        _ => Err(EditError::InvalidState(format!("{key} is not an array"))),
    }
}

pub(crate) fn string_array(values: &[String]) -> Any {
    Any::Array(Arc::from(
        values
            .iter()
            .map(|value| Any::from(value.as_str()))
            .collect::<Vec<_>>(),
    ))
}

fn shape_rect<T: ReadTxn>(shape: &MapRef, txn: &T) -> EditResult<ShapeRect> {
    Ok(ShapeRect {
        x: required_i64(shape, txn, "x")?,
        y: required_i64(shape, txn, "y")?,
        width: required_i64(shape, txn, "width")?,
        height: required_i64(shape, txn, "height")?,
    })
}

fn required_u32<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> EditResult<u32> {
    let value = required_i64(map, txn, key)?;
    u32::try_from(value).map_err(|_| {
        EditError::InvalidState(format!("{key} value {value} is outside the u32 range"))
    })
}

pub(crate) fn is_connector_geometry(geometry: &str) -> bool {
    matches!(
        geometry,
        "line"
            | "straightConnector1"
            | "bentConnector2"
            | "bentConnector3"
            | "bentConnector4"
            | "bentConnector5"
            | "curvedConnector2"
            | "curvedConnector3"
            | "curvedConnector4"
            | "curvedConnector5"
    )
}

const DEFAULT_CONNECTOR_DETOUR: i64 = 342_900;
/// A shorter detour can be lost to `MIN_ROUTED_EXTENT` or to rounding on save.
const MIN_CONNECTOR_DETOUR: i64 = 2_500;
const MAX_CONNECTOR_DETOUR: i64 = 50_000_000;
/// Smallest extent of an axis with a computed adjustment, which is a fraction of that extent.
const MIN_ROUTED_EXTENT: i64 = 2_500;
/// `a:gd` values are 32-bit integers of 1/100000.
const MAX_CONNECTOR_ADJUSTMENT: f64 = 21_474.0;

struct LinePlacement<'a> {
    geometry: &'a str,
    rect: ShapeRect,
    rotation_deg: f64,
    flip_h: bool,
    flip_v: bool,
    adjustments: Vec<f64>,
}

struct RouteAxis {
    start: i64,
    end: i64,
    extent: i64,
}

impl RouteAxis {
    fn new(start: i64, end: i64) -> Self {
        Self {
            start,
            end,
            extent: start.abs_diff(end) as i64,
        }
    }

    fn reversed(&self) -> bool {
        self.end < self.start
    }

    fn leads(&self, direction: i64) -> bool {
        (self.end - self.start) * direction > 0
    }

    /// The adjustment that puts a segment at `target`; ends that line up get a minimal extent.
    fn adjust_to(&mut self, target: i64) -> f64 {
        self.extent = self.extent.max(MIN_ROUTED_EXTENT);
        let offset = (2 * target - self.start - self.end) as f64 / (2 * self.extent) as f64;
        0.5 + if self.reversed() { -offset } else { offset }
    }
}

/// Whether a side faces along the x axis, and its outward direction on its own axis.
fn side_direction(side: ConnectorSide) -> (bool, i64) {
    match side {
        ConnectorSide::Left => (true, -1),
        ConnectorSide::Right => (true, 1),
        ConnectorSide::Top => (false, -1),
        ConnectorSide::Bottom => (false, 1),
    }
}

/// Places the bent connector that leaves `from_side` and arrives at `to_side` at right angles.
///
/// The presets leave their frame along its width, so a vertical exit is the same route with the
/// axes swapped and the frame turned by 90 degrees.
fn route_connector(
    from: ShapePoint,
    to: ShapePoint,
    from_side: ConnectorSide,
    to_side: ConnectorSide,
    detour: i64,
) -> LinePlacement<'static> {
    let (horizontal, exit) = side_direction(from_side);
    let (arrives_horizontal, outward) = side_direction(to_side);
    let arrival = -outward;
    let x = RouteAxis::new(from.x, to.x);
    let y = RouteAxis::new(from.y, to.y);
    let (mut along, mut across) = if horizontal { (x, y) } else { (y, x) };
    let (geometry, adjustments) = if horizontal != arrives_horizontal {
        let exits = along.leads(exit);
        let enters = across.leads(arrival);
        if exits && enters {
            ("bentConnector2", Vec::new())
        } else {
            let first = if exits {
                0.5
            } else {
                along.adjust_to(along.start + exit * detour)
            };
            let second = if enters {
                0.5
            } else {
                across.adjust_to(across.end - arrival * detour)
            };
            ("bentConnector4", vec![first, second])
        }
    } else if exit != arrival {
        let turn = if exit > 0 {
            along.start.max(along.end) + detour
        } else {
            along.start.min(along.end) - detour
        };
        ("bentConnector3", vec![along.adjust_to(turn)])
    } else if along.leads(exit) {
        ("bentConnector3", vec![0.5])
    } else {
        let first = along.adjust_to(along.start + exit * detour);
        let second = if across.extent >= MIN_ROUTED_EXTENT {
            0.5
        } else {
            across.adjust_to(across.start.max(across.end) + detour)
        };
        let third = along.adjust_to(along.end - exit * detour);
        ("bentConnector5", vec![first, second, third])
    };
    LinePlacement {
        geometry,
        rect: ShapeRect {
            x: (from.x + to.x - along.extent).div_euclid(2),
            y: (from.y + to.y - across.extent).div_euclid(2),
            width: along.extent,
            height: across.extent,
        },
        rotation_deg: if horizontal { 0.0 } else { 90.0 },
        flip_h: along.reversed(),
        flip_v: across.reversed() == horizontal,
        adjustments,
    }
}

fn validate_connector_adjustments(
    geometry: &str,
    adjustments: &BTreeMap<String, f64>,
) -> EditResult<()> {
    validate_adjustments(adjustments)?;
    let guides: &[&str] = match geometry {
        "bentConnector3" => &["adj1"],
        "bentConnector4" => &["adj1", "adj2"],
        "bentConnector5" => &["adj1", "adj2", "adj3"],
        _ => &[],
    };
    for (name, value) in adjustments {
        if !guides.contains(&name.as_str()) {
            return Err(EditError::InvalidAdjustment(format!(
                "{geometry} has no guide {name:?} to adjust"
            )));
        }
        if value.abs() > MAX_CONNECTOR_ADJUSTMENT {
            return Err(EditError::InvalidAdjustment(format!(
                "guide {name:?} must be between -{MAX_CONNECTOR_ADJUSTMENT} and {MAX_CONNECTOR_ADJUSTMENT}"
            )));
        }
    }
    Ok(())
}

pub(crate) fn validate_rect(rect: ShapeRect) -> EditResult<()> {
    validate_shape_rect(rect, false)
}

pub(crate) fn validate_shape_rect(rect: ShapeRect, allow_zero_axis: bool) -> EditResult<()> {
    validate_coordinate(rect.x)?;
    validate_coordinate(rect.y)?;
    if allow_zero_axis {
        if rect.width < 0 || rect.height < 0 || (rect.width == 0 && rect.height == 0) {
            return Err(EditError::InvalidGeometry(
                "connector width and height must be non-negative with at least one positive"
                    .to_owned(),
            ));
        }
    } else if rect.width <= 0 || rect.height <= 0 {
        return Err(EditError::InvalidGeometry(
            "shape width and height must be positive".to_owned(),
        ));
    }
    validate_coordinate(rect.width)?;
    validate_coordinate(rect.height)
}

fn validate_coordinate(value: i64) -> EditResult<()> {
    if value.unsigned_abs() > MAX_GEOMETRY as u64 {
        return Err(EditError::InvalidGeometry(format!(
            "coordinate {value} exceeds the safe range"
        )));
    }
    Ok(())
}

/// Guides are fractions of 100000. The arc angles are in 60000ths of a degree
/// instead, so just under a full turn is 215.99999. `hf` and `vf` reach 1.1547.
pub(crate) fn clamp_adjustment(geometry: &str, name: &str, value: f64) -> f64 {
    let maximum = match (geometry, name) {
        ("roundRect", "adj") => 0.5,
        ("arc" | "blockArc" | "chord" | "pie", "adj1" | "adj2") => 215.999_99,
        (_, "hf" | "vf") => 2.0,
        _ => 1.0,
    };
    value.clamp(0.0, maximum)
}

pub(crate) fn validate_adjustments(adjustments: &BTreeMap<String, f64>) -> EditResult<()> {
    if adjustments.len() > MAX_ADJUSTMENTS {
        return Err(EditError::InvalidAdjustment(format!(
            "at most {MAX_ADJUSTMENTS} values are allowed"
        )));
    }
    for (name, value) in adjustments {
        if !valid_adjustment_name(name) {
            return Err(EditError::InvalidAdjustment(format!(
                "unrecognized guide name {name:?}"
            )));
        }
        if !value.is_finite() {
            return Err(EditError::InvalidAdjustment(format!(
                "guide {name:?} must be finite"
            )));
        }
    }
    Ok(())
}

fn valid_adjustment_name(name: &str) -> bool {
    if matches!(name, "adj" | "hf" | "vf") {
        return true;
    }
    let Some(index) = name.strip_prefix("adj") else {
        return false;
    };
    index
        .parse::<usize>()
        .ok()
        .filter(|value| value.to_string() == index)
        .is_some_and(|value| (1..=MAX_ADJUSTMENT_INDEX).contains(&value))
}

pub(crate) fn shape_fill(color: Option<&str>) -> EditResult<ShapeFill> {
    Ok(match color {
        Some(color) => ShapeFill {
            fill_type: "solid".to_owned(),
            color: Some(color_value(color)?),
            gradient: None,
            pattern: None,
        },
        None => ShapeFill::named("none"),
    })
}

const PRESET_LINE_DASHES: [&str; 11] = [
    "solid",
    "dot",
    "dash",
    "lgDash",
    "dashDot",
    "lgDashDot",
    "lgDashDotDot",
    "sysDash",
    "sysDot",
    "sysDashDot",
    "sysDashDotDot",
];

const LINE_END_TYPES: [&str; 6] = ["none", "triangle", "stealth", "diamond", "oval", "arrow"];
const LINE_END_SIZES: [&str; 3] = ["sm", "med", "lg"];

fn is_empty_stroke(stroke: &ShapeStroke) -> bool {
    stroke.color.is_none()
        && stroke.width_pt.is_none()
        && stroke.dash.is_none()
        && stroke.head_end.is_none()
        && stroke.tail_end.is_none()
}

fn validate_line_dash(value: &str) -> EditResult<()> {
    if !PRESET_LINE_DASHES.contains(&value) {
        return Err(EditError::InvalidGeometry(format!(
            "unsupported line dash style {value:?}"
        )));
    }
    Ok(())
}

fn validate_line_end(end: &LineEnd) -> EditResult<LineEnd> {
    if !LINE_END_TYPES.contains(&end.end_type.as_str()) {
        return Err(EditError::InvalidGeometry(format!(
            "unsupported line end type {:?}",
            end.end_type
        )));
    }
    if let Some(width) = &end.width
        && !LINE_END_SIZES.contains(&width.as_str())
    {
        return Err(EditError::InvalidGeometry(format!(
            "unsupported line end width {width:?}"
        )));
    }
    if let Some(length) = &end.length
        && !LINE_END_SIZES.contains(&length.as_str())
    {
        return Err(EditError::InvalidGeometry(format!(
            "unsupported line end length {length:?}"
        )));
    }
    if end.end_type == "none" {
        return Ok(LineEnd {
            end_type: "none".to_owned(),
            width: None,
            length: None,
        });
    }
    Ok(LineEnd {
        end_type: end.end_type.clone(),
        width: end.width.clone(),
        length: end.length.clone(),
    })
}

/// The outline a stroke leaves on a shape outlined by `existing`, after checking the stroke.
pub(crate) fn stroked_outline(
    existing: Option<ShapeOutline>,
    stroke: &ShapeStroke,
) -> EditResult<ShapeOutline> {
    let color = stroke.color.as_deref().map(color_value).transpose()?;
    if let Some(width) = stroke.width_pt
        && (!width.is_finite() || !(0.0..=1_000.0).contains(&width))
    {
        return Err(EditError::InvalidGeometry(format!(
            "stroke width {width}pt is outside the safe range"
        )));
    }
    if let Some(dash) = &stroke.dash {
        validate_line_dash(dash)?;
    }
    let head_end = stroke
        .head_end
        .as_ref()
        .map(validate_line_end)
        .transpose()?;
    let tail_end = stroke
        .tail_end
        .as_ref()
        .map(validate_line_end)
        .transpose()?;
    if is_empty_stroke(stroke) {
        return Ok(ShapeOutline::default());
    }
    let mut outline = existing.unwrap_or_default();
    if let Some(color) = color {
        if outline.width.is_none() {
            outline.width = Some(EMU_PER_POINT);
        }
        outline.color = Some(color);
        outline.gradient = None;
    } else if outline.color.is_none() && outline.gradient.is_none() {
        outline.color = Some(color_value("#000000")?);
        if outline.width.is_none() {
            outline.width = Some(EMU_PER_POINT);
        }
    }
    if let Some(width) = stroke.width_pt {
        outline.width = Some(width * EMU_PER_POINT);
    }
    if let Some(dash) = &stroke.dash {
        outline.style = Some(dash.clone());
    }
    if let Some(head_end) = head_end {
        outline.head_end = Some(head_end);
    }
    if let Some(tail_end) = tail_end {
        outline.tail_end = Some(tail_end);
    }
    Ok(outline)
}

fn fill_color(fill: &ShapeFill) -> Option<String> {
    (fill.fill_type != "none")
        .then(|| resolve_color_value_to_hex(fill.color.as_ref()))
        .flatten()
}

fn outline_stroke(outline: &ShapeOutline) -> Option<ShapeStroke> {
    Some(ShapeStroke {
        color: Some(resolve_color_value_to_hex(outline.color.as_ref())?),
        width_pt: outline.width.map(|width| width / EMU_PER_POINT),
        dash: outline.style.clone(),
        head_end: outline
            .head_end
            .as_ref()
            .filter(|end| end.end_type != "none")
            .cloned(),
        tail_end: outline
            .tail_end
            .as_ref()
            .filter(|end| end.end_type != "none")
            .cloned(),
    })
}

fn color_value(color: &str) -> EditResult<ColorValue> {
    let rgb = color.strip_prefix('#').unwrap_or(color);
    if rgb.len() != 6 || !rgb.bytes().all(|byte| byte.is_ascii_hexdigit()) {
        return Err(EditError::InvalidGeometry(format!(
            "color {color:?} must be a six-digit hex value"
        )));
    }
    Ok(ColorValue {
        rgb: Some(rgb.to_ascii_uppercase()),
        ..ColorValue::default()
    })
}

fn required_string<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> EditResult<String> {
    map_string(map, txn, key)
        .ok_or_else(|| EditError::InvalidState(format!("missing string {key}")))
}

/// A shape's stored graphic payload as JSON text, shared rather than copied.
pub(crate) fn graphic_json<T: ReadTxn>(txn: &T, shape_id: &str) -> EditResult<Option<Arc<str>>> {
    Ok(match shape_ref(txn, shape_id)?.get(txn, "graphicJson") {
        Some(Out::Any(Any::String(json))) => Some(json),
        _ => None,
    })
}

pub(crate) fn map_string<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> Option<String> {
    map.get(txn, key).and_then(|value| out_string(&value))
}

fn out_string(value: &Out) -> Option<String> {
    match value {
        Out::Any(Any::String(value)) => Some(value.to_string()),
        _ => None,
    }
}

fn required_i64<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> EditResult<i64> {
    let number = map_number(map, txn, key)
        .ok_or_else(|| EditError::InvalidState(format!("missing number {key}")))?;
    if !number.is_finite() || number.fract() != 0.0 || number.abs() > MAX_GEOMETRY as f64 {
        return Err(EditError::InvalidState(format!("invalid integer {key}")));
    }
    Ok(number as i64)
}

pub(crate) fn map_number<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> Option<f64> {
    match map.get(txn, key) {
        Some(Out::Any(Any::Number(value))) if value.is_finite() => Some(value),
        Some(Out::Any(Any::BigInt(value))) => Some(value as f64),
        _ => None,
    }
}

pub(crate) fn map_bool<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> Option<bool> {
    match map.get(txn, key) {
        Some(Out::Any(Any::Bool(value))) => Some(value),
        _ => None,
    }
}

fn optional_json<T: DeserializeOwned, R: ReadTxn>(
    map: &MapRef,
    txn: &R,
    key: &str,
) -> EditResult<Option<T>> {
    map_string(map, txn, key)
        .map(|json| {
            serde_json::from_str(&json).map_err(|error| EditError::InvalidState(error.to_string()))
        })
        .transpose()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{
        CaretAnchor, CommentFlavor, ProposalEdit, ProposalRequest, TextStyle, TextStylePatch,
        UndoCaptureMode,
    };
    use std::sync::atomic::Ordering;
    use yrs::Text;
    use yrs::types::text::YChange;

    #[test]
    fn a_table_background_is_no_reason_to_copy_the_package() {
        let deck =
            include_bytes!("../../betteroffice-pptx/tests/fixtures/table-background-fill.pptx");
        let package = pptx_parse::parse_pptx(deck).unwrap();
        assert!(package.table_styles.styles[0].table_bg.is_some());
        assert!(matches!(package_for_seed(&package), Cow::Borrowed(_)));
    }

    fn deterministic_deck_bytes() -> Vec<u8> {
        let shapes = (2..=3)
            .map(|id| {
                format!(
                    r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Text {id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:buAutoNum type="arabicPeriod" startAt="1"/></a:pPr><a:r><a:rPr/><a:t>Alpha</a:t></a:r></a:p><a:p><a:pPr><a:buAutoNum type="arabicPeriod" startAt="7"/></a:pPr><a:r><a:rPr/><a:t>Beta</a:t></a:r></a:p></p:txBody></p:sp>"#
                )
            })
            .collect::<String>();
        let slide = format!(
            r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>"#
        );
        let parts = [
            (
                "[Content_Types].xml",
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>"#,
            ),
            (
                "_rels/.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#,
            ),
            (
                "ppt/presentation.xml",
                r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>"#,
            ),
            (
                "ppt/_rels/presentation.xml.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#,
            ),
            ("ppt/slides/slide1.xml", slide.as_str()),
        ]
        .into_iter()
        .map(|(path, xml)| (path.to_owned(), xml.as_bytes().to_vec()))
        .collect::<Vec<_>>();
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    fn image(color: &str) -> Vec<u8> {
        format!(
            r#"<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"><rect width="1" height="1" fill="{color}"/></svg>"#
        )
        .into_bytes()
    }

    fn insert_picture(session: &DeckSession, slide: &str, color: &str) -> String {
        session
            .add_picture(
                &EditCtx::local("test"),
                slide,
                &PictureDraft {
                    name: "Picture".into(),
                    rect: ShapeRect {
                        width: 900_000,
                        height: 600_000,
                        ..ShapeRect::default()
                    },
                    content_type: "image/svg+xml".into(),
                    media_bytes: image(color),
                },
            )
            .unwrap()
            .shape_id
    }

    fn saved_pictures(session: &DeckSession) -> Vec<(String, Vec<u8>)> {
        ooxml_opc::unzip_parts(&session.save().unwrap())
            .unwrap()
            .into_iter()
            .filter(|(name, _)| name.starts_with("ppt/media/"))
            .collect()
    }

    #[test]
    fn repeated_picture_saves_match_recovery_and_fresh_deflate() {
        let source = deterministic_deck_bytes();
        let session = DeckSession::open(&source, 11).unwrap();
        let slide = &session.snapshot().unwrap().slides[0];
        insert_picture(&session, &slide.id, "red");
        insert_picture(&session, &slide.id, "red");
        let update = session.encode_state_as_update_v1();
        let fresh = DeckSession::open_from_update_with_source(&update, &source, 12).unwrap();
        assert!(fresh.added_parts.borrow().is_empty());
        let expected = fresh.save().unwrap();
        let parts = ooxml_opc::unzip_parts(&expected).unwrap();
        assert_eq!(
            expected,
            ooxml_opc::rezip_parts_preserving(&parts, &source).unwrap()
        );
        assert_eq!(session.save().unwrap(), expected);
        let cached = ooxml_opc::unzip_parts(&session.added_parts.borrow()).unwrap();
        assert!(cached.contains(&("ppt/media/image1.svg".to_owned(), image("red"))));
        session.added_parts.borrow_mut().reserve(4096);
        let capacity = session.added_parts.borrow().capacity();
        for _ in 0..2 {
            assert_eq!(session.save().unwrap(), expected);
            assert_eq!(session.added_parts.borrow().capacity(), capacity);
            assert_eq!(*session.added_parts.borrow(), *fresh.added_parts.borrow());
        }
        assert_eq!(session.encode_state_as_update_v1(), update);
        let story = &slide.shapes[0].text_stories[0].id;
        session
            .insert_text(
                &EditCtx::local("test"),
                story,
                0,
                "x",
                &TextStyle::default(),
            )
            .unwrap();
        assert_eq!(
            saved_pictures(&session),
            [
                ("ppt/media/image1.svg".to_owned(), image("red")),
                ("ppt/media/image2.svg".to_owned(), image("red")),
            ]
        );
        assert_eq!(*session.added_parts.borrow(), *fresh.added_parts.borrow());
    }

    #[test]
    fn a_progress_hook_can_save_the_same_session_during_a_picture_save() {
        use std::cell::Cell;
        use std::rc::Rc;

        thread_local! {
            static TARGET: Cell<Option<Rc<DeckSession>>> = const { Cell::new(None) };
            static INNER: Cell<Option<EditResult<Vec<u8>>>> = const { Cell::new(None) };
        }

        fn reenter() {
            ooxml_opc::progress::set_hook(None);
            INNER.set(Some(TARGET.take().unwrap().save()));
        }

        struct ResetHook;

        impl Drop for ResetHook {
            fn drop(&mut self) {
                ooxml_opc::progress::set_hook(None);
                TARGET.set(None);
                INNER.set(None);
            }
        }

        let session = Rc::new(DeckSession::open(&deterministic_deck_bytes(), 11).unwrap());
        insert_picture(&session, &session.slide_ids().unwrap()[0], "red");
        let plain = session.save().unwrap();
        let _reset = ResetHook;
        TARGET.set(Some(Rc::clone(&session)));
        ooxml_opc::progress::set_hook(Some(reenter));
        let outer = session.save().unwrap();
        assert_eq!(outer, INNER.take().unwrap().unwrap());
        assert_eq!(outer, plain);
        assert!(!session.added_parts.borrow().is_empty());
        assert_eq!(session.save().unwrap(), plain);
    }

    #[test]
    fn a_failed_picture_write_keeps_the_last_successful_archive() {
        let mut parts = ooxml_opc::unzip_parts(&deterministic_deck_bytes()).unwrap();
        let (_, slide) = parts
            .iter_mut()
            .find(|(path, _)| path == "ppt/slides/slide1.xml")
            .unwrap();
        *slide = std::str::from_utf8(slide)
            .unwrap()
            .replace(r#"id="3""#, r#"id="4294967294""#)
            .into_bytes();
        let session = DeckSession::open(&ooxml_opc::rezip_parts(&parts).unwrap(), 11).unwrap();
        let slide = &session.slide_ids().unwrap()[0];
        insert_picture(&session, slide, "red");
        session.save().unwrap();
        let cached = session.added_parts.borrow().clone();
        assert!(!cached.is_empty());
        insert_picture(&session, slide, "tan");
        let error = session.save().unwrap_err();
        assert!(matches!(
            error,
            EditError::Write(message) if message.contains("shape id space is exhausted")
        ));
        assert_eq!(*session.added_parts.borrow(), cached);
    }

    #[test]
    fn picture_deletion_renumbers_parts_and_baseline_clears_the_archive() {
        let session = DeckSession::open(&deterministic_deck_bytes(), 11).unwrap();
        let slide = &session.slide_ids().unwrap()[0];
        let ctx = EditCtx::local("test");
        let first = insert_picture(&session, slide, "red");
        let second = insert_picture(&session, slide, "tan");
        let both = session.save().unwrap();
        session.add_undo_barrier();
        session.remove_shape(&ctx, slide, &first).unwrap();
        let remaining = [("ppt/media/image1.svg".to_owned(), image("tan"))];
        assert_eq!(saved_pictures(&session), remaining);
        assert!(session.undo());
        assert_eq!(session.save().unwrap(), both);
        assert!(session.redo());
        assert_eq!(saved_pictures(&session), remaining);
        assert!(!session.added_parts.borrow().is_empty());
        session.remove_shape(&ctx, slide, &second).unwrap();
        assert!(saved_pictures(&session).is_empty());
        assert!(session.added_parts.borrow().is_empty());
    }

    #[test]
    fn peer_replacing_media_under_the_same_shape_id_writes_new_bytes() {
        let source = deterministic_deck_bytes();
        let session = DeckSession::open(&source, 11).unwrap();
        let id = insert_picture(&session, &session.slide_ids().unwrap()[0], "red");
        let peer = DeckSession::open(&source, 12).unwrap();
        peer.apply_update_v1(&session.encode_state_as_update_v1())
            .unwrap();
        assert_eq!(saved_pictures(&session)[0].1, image("red"));
        let mut txn = peer.doc.transact_mut();
        shape_ref(&txn, &id).unwrap().insert(
            &mut txn,
            "pendingMediaBase64",
            base64::engine::general_purpose::STANDARD.encode(image("tan")),
        );
        drop(txn);
        session
            .apply_update_v1(&peer.encode_state_as_update_v1())
            .unwrap();
        assert_eq!(saved_pictures(&session)[0].1, image("tan"));
        assert_eq!(session.save().unwrap(), peer.save().unwrap());
    }

    /// Puts the deck together from the published changes alone, as the page does.
    #[derive(Default)]
    struct ChangeReader {
        published: PublishedDeck,
        state: u64,
        slides: HashMap<String, serde_json::Value>,
        pictures: HashMap<String, serde_json::Value>,
    }

    impl ChangeReader {
        fn read(&mut self, session: &DeckSession) -> serde_json::Value {
            fn restore(
                value: &mut serde_json::Value,
                pictures: &HashMap<String, serde_json::Value>,
            ) {
                if let Some(text) = value.pointer_mut("/pendingMedia/base64") {
                    *text = pictures[text.as_str().unwrap()].clone();
                }
                for key in ["shapes", "children"] {
                    let shapes = value.get_mut(key).and_then(|shapes| shapes.as_array_mut());
                    for shape in shapes.into_iter().flatten() {
                        restore(shape, pictures);
                    }
                }
            }
            let text = session.publish_change_json(&mut self.published).unwrap();
            let mut lines = text
                .lines()
                .map(|line| serde_json::from_str::<serde_json::Value>(line).unwrap());
            let head = lines.next().unwrap();
            let mut deck = lines.next().unwrap();
            assert_eq!(deck["slides"], serde_json::json!([]));
            assert_eq!(head["base"].as_u64().unwrap_or(0), self.state);
            self.state = head["state"].as_u64().unwrap();
            for added in head["added"].as_array().unwrap() {
                self.pictures.insert(added[0].to_string(), added[1].clone());
            }
            for id in head["changed"].as_array().unwrap() {
                let mut slide = lines.next().unwrap();
                assert_eq!(&slide["id"], id);
                restore(&mut slide, &self.pictures);
                self.slides.insert(id.as_str().unwrap().to_owned(), slide);
            }
            assert!(lines.next().is_none());
            deck["slides"] = head["slideIds"]
                .as_array()
                .unwrap()
                .iter()
                .map(|id| self.slides[id.as_str().unwrap()].clone())
                .collect();
            assert_eq!(deck, serde_json::json!(session.snapshot().unwrap()));
            head
        }

        fn picture(&self, receipt: &ShapeReceipt) -> Option<u64> {
            let pictures = self.published.slides.get(&receipt.slide_id)?;
            pictures.get(&receipt.shape_id).map(|(id, _)| *id)
        }
    }

    fn insert_png(session: &DeckSession, bytes: &[u8]) -> ShapeReceipt {
        session
            .add_picture(
                &EditCtx::local("test"),
                &session.slide_ids().unwrap()[0],
                &PictureDraft {
                    name: "Picture".into(),
                    rect: ShapeRect {
                        x: 0,
                        y: 0,
                        width: 1270000,
                        height: 1270000,
                    },
                    content_type: "image/png".into(),
                    media_bytes: bytes.to_vec(),
                },
            )
            .unwrap()
    }

    #[test]
    fn changes_send_each_picture_once_while_typing() {
        let session = DeckSession::open(&deterministic_deck_bytes(), 101).unwrap();
        let mut reader = ChangeReader::default();
        let first = reader.read(&session);
        assert!(first.get("base").is_none());
        assert_eq!(first["changed"], first["slideIds"]);
        let story = session.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
            .id
            .clone();
        let picture = insert_png(&session, b"abc");
        let selection = change_json(&session.slide_snapshot(&picture.slide_id).unwrap()).unwrap();
        assert!(!selection.contains("YWJj"));
        let inserted = reader.read(&session);
        let id = reader.picture(&picture).unwrap();
        assert_eq!(inserted["pictures"], serde_json::json!([id]));
        assert_eq!(inserted["added"], serde_json::json!([[id, "YWJj"]]));
        let context = EditCtx::local("test");
        for letter in ["x", "y", "z"] {
            session
                .insert_text(&context, &story, 0, letter, &TextStyle::default())
                .unwrap();
            let change = reader.read(&session);
            assert_eq!(change["changed"], serde_json::json!([picture.slide_id]));
            assert_eq!(change["pictures"], serde_json::json!([id]));
            assert_eq!(change["added"], serde_json::json!([]));
        }
        session
            .remove_shape(&context, &picture.slide_id, &picture.shape_id)
            .unwrap();
        let refused = session.publish_change(&mut reader.published, |part| match part {
            ChangePart::Deck(_) => Ok(()),
            ChangePart::Slide(_) => Err(EditError::Json("full".into())),
        });
        assert!(refused.is_err());
        let removed = reader.read(&session);
        assert_eq!(removed["changed"], serde_json::json!([picture.slide_id]));
        assert_eq!(removed["pictures"], serde_json::json!([]));
        assert_eq!(reader.picture(&picture), None);
        assert_eq!(reader.read(&session)["changed"], serde_json::json!([]));
    }

    #[test]
    fn changes_name_the_slides_the_reader_does_not_hold() {
        let session = DeckSession::open(&deterministic_deck_bytes(), 101).unwrap();
        let context = EditCtx::local("test");
        session.set_undo_capture_mode(crate::UndoCaptureMode::Manual);
        let mut reader = ChangeReader::default();
        reader.read(&session);
        let first = session.slide_ids().unwrap()[0].clone();
        let added = session.insert_slide(&context, 1, None).unwrap().slide_id;
        assert_eq!(reader.read(&session)["changed"], serde_json::json!([added]));
        session.add_undo_barrier();
        session.move_slide(&context, &first, 1).unwrap();
        assert_eq!(reader.read(&session)["changed"], serde_json::json!([]));
        session.add_undo_barrier();
        session.delete_slide(&context, &first).unwrap();
        assert_eq!(reader.read(&session)["changed"], serde_json::json!([]));
        assert!(session.undo());
        assert_eq!(reader.read(&session)["changed"], serde_json::json!([first]));
        let picture = insert_png(&session, b"abc");
        let copy = session
            .duplicate_slide(&context, &picture.slide_id, 1)
            .unwrap();
        session
            .set_slide_notes(&context, &added, "unread change")
            .unwrap();
        let change = reader.read(&session);
        for id in [&picture.slide_id, &copy.slide_id, &added] {
            assert!(
                change["changed"]
                    .as_array()
                    .unwrap()
                    .contains(&serde_json::json!(id))
            );
        }
        assert_eq!(change["added"].as_array().unwrap().len(), 2);
    }

    fn shape_on_two_slides(reader: &mut ChangeReader) -> (DeckSession, String, String) {
        let context = EditCtx::local("test");
        let session = DeckSession::open(&deterministic_deck_bytes(), 101).unwrap();
        let shape = insert_png(&session, b"abc");
        let second = session.insert_slide(&context, 1, None).unwrap().slide_id;
        reader.read(&session);
        {
            let mut txn = session.transact_for(&context);
            let slide = slide_ref(&txn, &second).unwrap();
            let order = slide_shape_order(&slide, &txn).unwrap();
            order.push_back(&mut txn, shape.shape_id.as_str());
        }
        reader.read(&session);
        assert_ne!(shape.slide_id, second);
        (session, second, shape.shape_id)
    }

    #[test]
    fn changes_to_a_shape_on_two_slides_reach_both() {
        let mut reader = ChangeReader::default();
        let (session, slide, shape) = shape_on_two_slides(&mut reader);
        session
            .move_shape(&EditCtx::local("test"), &slide, &shape, 9, 9)
            .unwrap();
        reader.read(&session);
    }

    #[test]
    fn changes_reach_both_slides_a_deleted_shape_returns_to() {
        let (session, slide, shape) = shape_on_two_slides(&mut ChangeReader::default());
        let removed = DeckSession::open_from_update(&session.encode_state_as_update_v1(), 102);
        let removed = removed.unwrap();
        removed
            .remove_shape(&EditCtx::local("test"), &slide, &shape)
            .unwrap();
        let mut reader = ChangeReader::default();
        reader.read(&removed);
        assert!(removed.undo());
        reader.read(&removed);
    }

    #[test]
    fn a_slide_for_a_selection_is_the_one_of_the_whole_deck() {
        fn without_pictures(value: &mut serde_json::Value) {
            match value {
                serde_json::Value::Object(fields) => {
                    if let Some(media) = fields.get_mut("pendingMedia") {
                        media["base64"] = "".into();
                    }
                    fields.values_mut().for_each(without_pictures);
                }
                serde_json::Value::Array(values) => values.iter_mut().for_each(without_pictures),
                _ => {}
            }
        }
        let read = |session: &DeckSession, id: &str| -> serde_json::Value {
            serde_json::to_value(session.slide_snapshot(id).unwrap()).unwrap()
        };
        let deck = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
        let session = DeckSession::open(deck, 101).unwrap();
        let picture = insert_png(&session, b"abc");
        let context = EditCtx::local("test");
        let last = session.slide_ids().unwrap().pop().unwrap();
        session.delete_slide(&context, &last).unwrap();
        let mut whole = serde_json::to_value(session.snapshot().unwrap()).unwrap();
        without_pictures(&mut whole);
        let slides = whole["slides"].as_array().unwrap();
        assert!(slides.len() > 1 && slides.iter().any(|slide| slide["id"] == picture.slide_id));
        for slide in slides {
            let alone = read(&session, slide["id"].as_str().unwrap());
            assert_eq!(alone["slides"], serde_json::json!([slide]));
            assert_eq!(alone["widthEmu"], whole["widthEmu"]);
            assert_eq!(alone["heightEmu"], whole["heightEmu"]);
        }
        for id in [last.as_str(), "nobody"] {
            assert_eq!(read(&session, id)["slides"], serde_json::json!([]));
        }
    }

    #[test]
    fn changes_reach_a_slide_that_returned_through_the_order_alone() {
        let context = EditCtx::local("test");
        let (session, slide, shape) = shape_on_two_slides(&mut ChangeReader::default());
        let first = session.slide_ids().unwrap()[0].clone();
        let order = |edit: &dyn Fn(&ArrayRef, &mut TransactionMut<'_>)| {
            let mut txn = session.transact_for(&context);
            let order = required_order(&txn).unwrap();
            edit(&order, &mut txn);
        };
        order(&|order, txn| remove_slide_entries(order, txn, &slide));
        let peer = DeckSession::open_from_update(&session.encode_state_as_update_v1(), 102);
        let peer = peer.unwrap();
        let mut reader = ChangeReader::default();
        reader.read(&peer);
        assert_eq!(peer.slide_ids().unwrap(), std::slice::from_ref(&first));
        order(&|order, txn| {
            order.push_back(txn, slide.as_str());
        });
        peer.apply_update_v1(&session.encode_state_as_update_v1())
            .unwrap();
        reader.read(&peer);
        assert_eq!(peer.slide_ids().unwrap(), [first.clone(), slide]);
        peer.move_shape(&context, &first, &shape, 9, 9).unwrap();
        reader.read(&peer);
    }

    #[test]
    fn a_letter_after_any_ordinary_edit_changes_one_slide() {
        let context = &EditCtx::local("test");
        let session = &crate::owner_lookup_tests::table_session(101);
        let first = &session.slide_ids().unwrap()[0];
        let table = || {
            let snapshot = session.snapshot().unwrap();
            let slide = snapshot.slides.into_iter().find(|it| it.id == *first);
            let shapes = slide.unwrap().shapes.into_iter();
            shapes.into_iter().find(|it| it.graphic.is_some()).unwrap()
        };
        let table_id = &table().id;
        let picture = &insert_png(session, b"abc");
        let other = &session.insert_slide(context, 1, None).unwrap().slide_id;
        let created = "2026-10-05T10:00:00Z";
        let comment = |slide: &str| {
            session
                .add_comment(context, slide, "Human", "H", "text", created, 0, 0)
                .unwrap()
                .comment_id
        };
        let thread = &comment(first);
        let after = crate::TableInsertPosition::After;
        let edits: [(&str, &dyn Fn()); 15] = [
            ("insert slide", &|| {
                session.insert_slide(context, 1, None).unwrap();
            }),
            ("duplicate slide", &|| {
                session.duplicate_slide(context, first, 1).unwrap();
            }),
            ("move slide", &|| {
                session.move_slide(context, first, 1).unwrap();
            }),
            ("delete slide", &|| {
                session.delete_slide(context, other).unwrap();
            }),
            ("add picture", &|| {
                insert_png(session, b"def");
            }),
            ("rotate shape", &|| {
                session
                    .set_shape_rotation(context, &picture.slide_id, &picture.shape_id, 30.0)
                    .unwrap();
            }),
            ("remove shape", &|| {
                session
                    .remove_shape(context, &picture.slide_id, &picture.shape_id)
                    .unwrap();
            }),
            ("insert row", &|| {
                session
                    .insert_table_row(context, first, table_id, 0, after, &[])
                    .unwrap();
            }),
            ("delete row", &|| {
                session
                    .delete_table_row(context, first, table_id, 1)
                    .unwrap();
            }),
            ("insert column", &|| {
                session
                    .insert_table_column(context, first, table_id, 0, after, &[])
                    .unwrap();
            }),
            ("delete column", &|| {
                session
                    .delete_table_column(context, first, table_id, 1)
                    .unwrap();
            }),
            ("add comment", &|| {
                comment(other);
            }),
            ("reply", &|| {
                session
                    .reply_to_comment(context, thread, "Human", "H", "reply", created)
                    .unwrap();
            }),
            ("move comment", &|| {
                session.set_comment_position(context, thread, 5, 5).unwrap();
            }),
            ("remove comment", &|| {
                session.remove_comment(context, thread).unwrap();
            }),
        ];
        let mut reader = ChangeReader::default();
        let mut letter = |label: &str| {
            reader.read(session);
            session.add_undo_barrier();
            let story = &table().text_stories[0].id;
            session
                .insert_text(context, story, 0, "a", &TextStyle::default())
                .unwrap();
            let change = reader.read(session);
            assert_eq!(change["changed"], serde_json::json!([first]), "{label}");
        };
        for (label, edit) in edits {
            session.add_undo_barrier();
            edit();
            letter(label);
            assert!(session.undo() && session.undo() && session.redo());
            letter(&format!("{label}, redone"));
            assert!(session.undo() && session.undo());
            letter(&format!("{label}, undone"));
        }
        let peer = DeckSession::open_from_update(&session.encode_state_as_update_v1(), 102);
        let peer = peer.unwrap();
        insert_png(&peer, b"ghi");
        peer.duplicate_slide(context, first, 1).unwrap();
        session
            .apply_update_v1(&peer.encode_state_as_update_v1())
            .unwrap();
        letter("a peer's edits");
    }

    #[test]
    fn a_comment_with_the_id_of_a_shape_leaves_its_slide_alone() {
        let context = EditCtx::local("test");
        let session = DeckSession::open(&deterministic_deck_bytes(), 101).unwrap();
        let shape = insert_png(&session, b"abc");
        let second = session.insert_slide(&context, 1, None).unwrap().slide_id;
        let mut reader = ChangeReader::default();
        reader.read(&session);
        {
            let mut txn = session.transact_for(&context);
            let comments = required_map(&txn, crate::COMMENTS).unwrap();
            let entry = comments.insert(&mut txn, shape.shape_id.as_str(), MapPrelim::default());
            for (key, value) in [
                ("id", shape.shape_id.as_str()),
                ("slideId", second.as_str()),
                ("author", "Human"),
                ("initials", "H"),
                ("text", "text"),
                ("created", "2026-10-05T10:00:00Z"),
            ] {
                entry.insert(&mut txn, key, value);
            }
            entry.insert(&mut txn, "x", 0_f64);
            entry.insert(&mut txn, "y", 0_f64);
            entry.insert(&mut txn, "resolved", false);
        }
        reader.read(&session);
        session
            .move_shape(&context, &shape.slide_id, &shape.shape_id, 9, 9)
            .unwrap();
        let change = reader.read(&session);
        assert_eq!(change["changed"], serde_json::json!([shape.slide_id]));
    }

    #[test]
    fn changes_to_a_table_cell_on_two_slides_reach_both() {
        let context = EditCtx::local("test");
        let session = crate::owner_lookup_tests::table_session(101);
        let first = session.slide_ids().unwrap()[0].clone();
        session.duplicate_slide(&context, &first, 1).unwrap();
        let mut reader = ChangeReader::default();
        reader.read(&session);
        let table = |index: usize| {
            let slide = session.snapshot().unwrap().slides.swap_remove(index);
            let table = slide.shapes.into_iter().find(|it| it.graphic.is_some());
            (slide.id, table.unwrap())
        };
        let generations = [0, 1].map(|index| {
            let (slide_id, before) = table(index);
            session
                .insert_table_row(
                    &context,
                    &slide_id,
                    &before.id,
                    0,
                    crate::TableInsertPosition::After,
                    &["new".to_owned()],
                )
                .unwrap();
            table(index).1.table_structure.unwrap().generation
        });
        reader.read(&session);
        {
            let shape = table(1).1;
            let mut structure = shape.table_structure.unwrap();
            for key in &mut structure.story_keys {
                *key = key.replace(&generations[1], &generations[0]);
            }
            let keys = structure.story_keys.iter().map(|key| key.as_str().into());
            let mut txn = session.transact_for(&context);
            let entry = shape_ref(&txn, &shape.id).unwrap();
            entry.insert(&mut txn, "tableStoryKeys", Any::Array(keys.collect()));
            insert_json(&entry, &mut txn, "tableStructureJson", Some(&structure)).unwrap();
        }
        reader.read(&session);
        let stories = table(1).1.text_stories;
        let cell = stories.iter().find(|it| it.plain_text().starts_with("new"));
        session
            .insert_text(&context, &cell.unwrap().id, 0, "a ", &TextStyle::default())
            .unwrap();
        let texts = |index| {
            let stories = table(index).1.text_stories;
            stories
                .iter()
                .any(|it| it.plain_text().starts_with("a new"))
        };
        assert!(texts(0) && texts(1));
        reader.read(&session);
    }

    #[test]
    fn changes_track_live_pictures_and_peer_replacements_by_identity() {
        let session = DeckSession::open(&deterministic_deck_bytes(), 101).unwrap();
        let mut reader = ChangeReader::default();
        let picture = insert_png(&session, b"abc");
        insert_png(&session, b"abc");
        let both = reader.read(&session);
        let added = both["added"].as_array().unwrap();
        assert_eq!(added.len(), 2);
        assert_ne!(added[0][0], added[1][0]);

        let seed = session.encode_state_as_update_v1();
        let peer = DeckSession::open_from_update(&seed, 102).unwrap();
        for base64 in ["ZGVm", "ZGVm"] {
            let previous = reader.picture(&picture).unwrap();
            {
                let mut txn = peer.doc.transact_mut();
                let shape = shape_ref(&txn, &picture.shape_id).unwrap();
                shape.insert(&mut txn, "pendingMediaBase64", base64);
            }
            session
                .apply_update_v1(&peer.encode_state_as_update_v1())
                .unwrap();
            let change = reader.read(&session);
            let id = reader.picture(&picture).unwrap();
            assert_ne!(id, previous);
            assert_eq!(change["added"], serde_json::json!([[id, base64]]));
        }
        session.add_undo_barrier();
        session
            .remove_shape(
                &EditCtx::local("test"),
                &picture.slide_id,
                &picture.shape_id,
            )
            .unwrap();
        let last = reader.picture(&picture).unwrap();
        reader.read(&session);
        assert_eq!(reader.picture(&picture), None);
        assert!(session.undo());
        let restored = reader.read(&session);
        assert!(reader.picture(&picture).unwrap() > last);
        assert_eq!(restored["added"][0][1], "ZGVm");
        assert!(session.redo());
        assert_eq!(
            reader.read(&session)["pictures"].as_array().unwrap().len(),
            1
        );
    }

    fn add_test_comment(
        session: &DeckSession,
        ctx: &EditCtx,
        slide_id: &str,
        text: &str,
    ) -> EditResult<crate::CommentReceipt> {
        session.add_comment(
            ctx,
            slide_id,
            "Human",
            "H",
            text,
            "2026-10-05T10:00:00Z",
            0,
            0,
        )
    }

    fn add_test_reply(
        session: &DeckSession,
        ctx: &EditCtx,
        parent: &str,
        text: &str,
    ) -> EditResult<crate::CommentReceipt> {
        session.reply_to_comment(ctx, parent, "Human", "H", text, "2026-10-05T10:00:00Z")
    }

    fn assert_equal_peers(left: &DeckSession, right: &DeckSession, label: &str) {
        let snapshot = left.snapshot().unwrap();
        assert_eq!(snapshot, right.snapshot().unwrap(), "{label}: snapshot");
        assert_eq!(left.save().unwrap(), right.save().unwrap(), "{label}: save");
        assert_eq!(
            left.proposals().unwrap(),
            right.proposals().unwrap(),
            "{label}: proposals"
        );
        assert_eq!(left.can_undo(), right.can_undo(), "{label}: can undo");
        assert_eq!(left.can_redo(), right.can_redo(), "{label}: can redo");
        assert_eq!(
            left.undo.borrow().stack_clock_counts(),
            right.undo.borrow().stack_clock_counts(),
            "{label}: history entries"
        );
        assert_eq!(
            left.id_counter.load(Ordering::Relaxed),
            right.id_counter.load(Ordering::Relaxed),
            "{label}: allocator"
        );
        for slide in &snapshot.slides {
            for shape in &slide.shapes {
                for story in &shape.text_stories {
                    assert_eq!(
                        left.story(&story.id).unwrap(),
                        right.story(&story.id).unwrap(),
                        "{label}: story"
                    );
                    for index in 0..story.length {
                        let left_anchor = left.anchor_caret(&story.id, index).unwrap();
                        let right_anchor = right.anchor_caret(&story.id, index).unwrap();
                        assert_eq!(
                            left.resolve_caret_anchor(&left_anchor),
                            Some(index),
                            "{label}: left anchor"
                        );
                        assert_eq!(
                            right.resolve_caret_anchor(&right_anchor),
                            Some(index),
                            "{label}: right anchor"
                        );
                    }
                }
            }
        }
    }

    fn assert_refused_without_changes<T: std::fmt::Debug>(
        session: &DeckSession,
        label: &str,
        reject: impl FnOnce() -> EditResult<T>,
    ) {
        let update = session.encode_state_as_update_v1();
        let version = session.version();
        let counter = session.id_counter.load(Ordering::Relaxed);
        let proposals = session.proposals().map_err(|error| error.to_string());
        let history = (session.can_undo(), session.can_redo());
        let history_entries = session.undo.borrow().stack_diagnostics();
        let outcome = reject();
        assert!(outcome.is_err(), "{label}: {outcome:?}");
        assert_eq!(
            session.encode_state_as_update_v1(),
            update,
            "{label}: update"
        );
        assert_eq!(session.version(), version, "{label}: version");
        assert_eq!(
            session.id_counter.load(Ordering::Relaxed),
            counter,
            "{label}: allocator"
        );
        assert_eq!(
            session.proposals().map_err(|error| error.to_string()),
            proposals,
            "{label}: proposals"
        );
        assert_eq!(
            (session.can_undo(), session.can_redo()),
            history,
            "{label}: history"
        );
        assert_eq!(
            session.undo.borrow().stack_diagnostics(),
            history_entries,
            "{label}: history entries"
        );
    }

    fn assert_history_paths_match(
        left: &DeckSession,
        right: &DeckSession,
        label: &str,
        anchors: &[CaretAnchor],
    ) -> usize {
        assert_eq!(
            left.undo.borrow().stack_diagnostics(),
            right.undo.borrow().stack_diagnostics(),
            "{label}: history ids before restoration"
        );
        let final_snapshot = left.snapshot().unwrap();
        let final_save = left.save().unwrap();
        let mut undos = 0;
        loop {
            let applied = left.undo();
            assert_eq!(applied, right.undo(), "{label}: undo {undos}");
            assert_equal_peers(left, right, &format!("{label}: undo {undos}"));
            for anchor in anchors {
                assert_eq!(
                    left.resolve_caret_anchor(anchor),
                    right.resolve_caret_anchor(anchor),
                    "{label}: retained undo anchor"
                );
            }
            if !applied {
                break;
            }
            undos += 1;
            assert!(undos < 64, "{label}: undo failed to terminate");
        }
        let mut redos = 0;
        loop {
            let applied = left.redo();
            assert_eq!(applied, right.redo(), "{label}: redo {redos}");
            assert_equal_peers(left, right, &format!("{label}: redo {redos}"));
            for anchor in anchors {
                assert_eq!(
                    left.resolve_caret_anchor(anchor),
                    right.resolve_caret_anchor(anchor),
                    "{label}: retained redo anchor"
                );
            }
            if !applied {
                break;
            }
            redos += 1;
            assert!(redos < 64, "{label}: redo failed to terminate");
        }
        assert_eq!(undos, redos, "{label}: history depth");
        assert_eq!(
            left.snapshot().unwrap(),
            final_snapshot,
            "{label}: redo snapshot"
        );
        assert_eq!(left.save().unwrap(), final_save, "{label}: redo save");
        undos
    }

    #[test]
    fn rejected_creators_preserve_allocator_and_history() {
        let bytes = deterministic_deck_bytes();
        let ctx = EditCtx::local("human");
        let rect = ShapeRect {
            x: 0,
            y: 0,
            width: 1270000,
            height: 1270000,
        };
        let text_box = ShapeDraft {
            name: "Text".into(),
            rect,
            text: "Created".into(),
            style: TextStyle::default(),
            text_anchor: None,
            autofit: None,
            text_insets: None,
        };
        let shape = PresetShapeDraft {
            name: "Shape".into(),
            geometry: "rect".into(),
            rect,
            fill: None,
            text: None,
            style: None,
            text_anchor: None,
        };
        let picture = PictureDraft {
            name: "Picture".into(),
            rect,
            content_type: "image/png".into(),
            media_bytes: base64::engine::general_purpose::STANDARD
                .decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=")
                .unwrap(),
        };
        for case in [
            "slide index",
            "slide layout",
            "text box target",
            "text box style",
            "shape target",
            "shape geometry",
            "picture target",
            "picture data",
            "picture type",
            "comment target",
            "comment text",
            "reply target",
            "reply nested",
            "reply empty",
            "paragraph target",
            "paragraph index",
        ] {
            let refused = DeckSession::open(&bytes, 710).unwrap();
            let fresh = DeckSession::open(&bytes, 710).unwrap();
            let slide_id = fresh.slide_ids().unwrap()[0].clone();
            let story_id = fresh.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
                .id
                .clone();
            let mut root = String::new();
            let mut reply = String::new();
            for session in [&refused, &fresh] {
                session.set_undo_capture_mode(UndoCaptureMode::Manual);
                if case != "reply empty" {
                    session
                        .set_comment_flavor(&ctx, CommentFlavor::Modern)
                        .unwrap();
                }
                root = add_test_comment(session, &ctx, &slide_id, "Root")
                    .unwrap()
                    .comment_id;
                if case != "reply empty" {
                    reply = add_test_reply(session, &ctx, &root, "Reply")
                        .unwrap()
                        .comment_id;
                }
                session
                    .propose(ProposalRequest {
                        agent_id: "agent".into(),
                        note: None,
                        edits: vec![ProposalEdit::SetSlideNotes {
                            slide_id: slide_id.clone(),
                            text: "Pending".into(),
                        }],
                    })
                    .unwrap();
                session.add_undo_barrier();
                session
                    .insert_text(&ctx, &story_id, 0, "redo", &TextStyle::default())
                    .unwrap();
                assert!(session.undo());
                assert!(session.can_redo());
            }
            assert_equal_peers(&refused, &fresh, case);
            assert_refused_without_changes(&refused, case, || match case {
                "slide index" => refused.insert_slide(&ctx, 2, None).map(|_| ()),
                "slide layout" => refused
                    .insert_slide(&ctx, 1, Some("missing-layout"))
                    .map(|_| ()),
                "text box target" => refused
                    .add_text_box(&ctx, "missing-slide", &text_box)
                    .map(|_| ()),
                "text box style" => refused
                    .add_text_box(
                        &ctx,
                        &slide_id,
                        &ShapeDraft {
                            style: TextStyle {
                                font_size_pt: Some(f64::NAN),
                                ..Default::default()
                            },
                            ..text_box.clone()
                        },
                    )
                    .map(|_| ()),
                "shape target" => refused.add_shape(&ctx, "missing-slide", &shape).map(|_| ()),
                "shape geometry" => refused
                    .add_shape(
                        &ctx,
                        &slide_id,
                        &PresetShapeDraft {
                            geometry: "missing-geometry".into(),
                            ..shape.clone()
                        },
                    )
                    .map(|_| ()),
                "picture target" => refused
                    .add_picture(&ctx, "missing-slide", &picture)
                    .map(|_| ()),
                "picture data" => refused
                    .add_picture(
                        &ctx,
                        &slide_id,
                        &PictureDraft {
                            media_bytes: vec![],
                            ..picture.clone()
                        },
                    )
                    .map(|_| ()),
                "picture type" => refused
                    .add_picture(
                        &ctx,
                        &slide_id,
                        &PictureDraft {
                            content_type: "image/unknown".into(),
                            ..picture.clone()
                        },
                    )
                    .map(|_| ()),
                "comment target" => {
                    add_test_comment(&refused, &ctx, "missing-slide", "Comment").map(|_| ())
                }
                "comment text" => add_test_comment(&refused, &ctx, &slide_id, "").map(|_| ()),
                "reply target" => {
                    add_test_reply(&refused, &ctx, "missing-comment", "Reply").map(|_| ())
                }
                "reply nested" => add_test_reply(&refused, &ctx, &reply, "Reply").map(|_| ()),
                "reply empty" => add_test_reply(&refused, &ctx, &root, "").map(|_| ()),
                "paragraph target" => refused
                    .insert_paragraph_break(&ctx, "missing-story", 0)
                    .map(|_| ()),
                "paragraph index" => refused
                    .insert_paragraph_break(&ctx, &story_id, u32::MAX)
                    .map(|_| ()),
                _ => unreachable!(),
            });
            assert_equal_peers(&refused, &fresh, case);
            for session in [&refused, &fresh] {
                match case {
                    "slide index" | "slide layout" => {
                        session.insert_slide(&ctx, 1, None).unwrap();
                    }
                    "text box target" | "text box style" => {
                        session.add_text_box(&ctx, &slide_id, &text_box).unwrap();
                    }
                    "shape target" | "shape geometry" => {
                        session.add_shape(&ctx, &slide_id, &shape).unwrap();
                    }
                    "picture target" | "picture data" | "picture type" => {
                        session.add_picture(&ctx, &slide_id, &picture).unwrap();
                    }
                    "comment target" | "comment text" => {
                        add_test_comment(session, &ctx, &slide_id, "Comment").unwrap();
                    }
                    "reply target" | "reply nested" => {
                        add_test_reply(session, &ctx, &root, "Reply").unwrap();
                    }
                    "reply empty" => {
                        session.remove_comment(&ctx, &root).unwrap();
                        session
                            .set_comment_flavor(&ctx, CommentFlavor::Modern)
                            .unwrap();
                        let parent = add_test_comment(session, &ctx, &slide_id, "Root").unwrap();
                        add_test_reply(session, &ctx, &parent.comment_id, "Reply").unwrap();
                    }
                    "paragraph target" | "paragraph index" => {
                        session.insert_paragraph_break(&ctx, &story_id, 2).unwrap();
                    }
                    _ => unreachable!(),
                }
                session
                    .propose(ProposalRequest {
                        agent_id: "agent".into(),
                        note: None,
                        edits: vec![ProposalEdit::SetSlideNotes {
                            slide_id: slide_id.clone(),
                            text: "Next".into(),
                        }],
                    })
                    .unwrap();
            }
            assert_equal_peers(&refused, &fresh, case);
            assert!(assert_history_paths_match(&refused, &fresh, case, &[]) > 0);
        }
    }

    #[test]
    fn formatting_and_map_writes_preserve_history_and_anchors() {
        let bytes = deterministic_deck_bytes();
        let left = DeckSession::open(&bytes, 711).unwrap();
        let right = DeckSession::open(&bytes, 711).unwrap();
        let pristine = left.snapshot().unwrap();
        let ctx = EditCtx::local("human");
        let slide_id = pristine.slides[0].id.clone();
        let story_ids = pristine.slides[0]
            .shapes
            .iter()
            .map(|shape| shape.text_stories[0].id.clone())
            .collect::<Vec<_>>();
        let mut anchors: Vec<CaretAnchor> = Vec::new();
        let mut root = String::new();
        for session in [&left, &right] {
            session.set_undo_capture_mode(UndoCaptureMode::Manual);
            let mut txn = session.doc.transact_mut_with("pptx:system");
            let mut migrated = 0;
            for story_id in &story_ids {
                let story = crate::story::story_ref(&txn, story_id).unwrap();
                for diff in story.diff(&txn, YChange::identity) {
                    let Out::YMap(map) = diff.insert else {
                        continue;
                    };
                    let json = map_string(&map, &txn, "bulletJson").unwrap();
                    let mut bullet: pptx_parse::Bullet = serde_json::from_str(&json).unwrap();
                    let pptx_parse::Bullet::AutoNumber { restart, .. } = &mut bullet else {
                        panic!("synthetic paragraphs must have automatic numbering");
                    };
                    assert!(*restart);
                    *restart = false;
                    map.insert(
                        &mut txn,
                        "bulletJson",
                        serde_json::to_string(&bullet).unwrap(),
                    );
                    migrated += 1;
                }
            }
            assert_eq!(migrated, 4);
            drop(txn);
            assert!(!session.can_undo());
            let epoch = session.epoch();
            crate::story::import_source_numbering_restarts(&session.doc, session.package())
                .unwrap();
            assert_eq!(session.epoch(), epoch + 1);
            for story_id in &story_ids {
                for paragraph in session.story(story_id).unwrap().paragraphs {
                    let bullet: pptx_parse::Bullet =
                        serde_json::from_str(&paragraph.bullet_json.unwrap()).unwrap();
                    assert!(matches!(
                        bullet,
                        pptx_parse::Bullet::AutoNumber { restart: true, .. }
                    ));
                }
            }
            let epoch = session.epoch();
            crate::story::import_source_numbering_restarts(&session.doc, session.package())
                .unwrap();
            assert_eq!(session.epoch(), epoch);
            assert_eq!(session.snapshot().unwrap(), pristine);
            session
                .set_comment_flavor(&ctx, CommentFlavor::Modern)
                .unwrap();
            root = add_test_comment(session, &ctx, &slide_id, "Root")
                .unwrap()
                .comment_id;
            for text in ["One", "Two", "Three"] {
                add_test_reply(session, &ctx, &root, text).unwrap();
            }
            add_test_comment(session, &ctx, &slide_id, "Other").unwrap();
            session.add_undo_barrier();
        }
        assert_equal_peers(&left, &right, "numbering migration and comment setup");
        for story_id in &story_ids {
            let anchor = left.anchor_caret(story_id, 3).unwrap();
            assert_eq!(anchor, right.anchor_caret(story_id, 3).unwrap());
            anchors.push(anchor);
        }
        let patch = TextStylePatch {
            bold: Some(true),
            italic: Some(true),
            font_size_pt: Some(28.0),
            color: Some("123ABC".into()),
            font_family: Some("Arial".into()),
            underline: Some("dbl".into()),
            strike: Some("sngStrike".into()),
            spacing_pt: Some(1.5),
            baseline_pct: Some(12.0),
        };
        for story_id in &story_ids {
            let end = left.story(story_id).unwrap().length - 1;
            let epoch = left.epoch();
            assert_eq!(
                left.format_text(&ctx, story_id, 1, end, &patch).unwrap(),
                right.format_text(&ctx, story_id, 1, end, &patch).unwrap()
            );
            assert_eq!(left.epoch(), epoch + 1);
            let formatted = left.story(story_id).unwrap();
            let style = &formatted.paragraphs[0].runs.last().unwrap().style;
            assert_eq!(style.bold, patch.bold);
            assert_eq!(style.italic, patch.italic);
            assert_eq!(style.font_size_pt, patch.font_size_pt);
            assert_eq!(style.color, patch.color);
            assert_eq!(style.font_family, patch.font_family);
            assert_eq!(style.underline, patch.underline);
            assert_eq!(style.strike, patch.strike);
            assert_eq!(style.spacing_pt, patch.spacing_pt);
            assert_eq!(style.baseline_pct, patch.baseline_pct);
            assert_eq!(formatted.paragraphs[0].runs[0].text, "A");
            assert_eq!(formatted.paragraphs[0].runs[0].style, TextStyle::default());
            let original = &pristine.slides[0]
                .shapes
                .iter()
                .find(|shape| shape.text_stories[0].id == *story_id)
                .unwrap()
                .text_stories[0];
            for (before, after) in original.paragraphs.iter().zip(&formatted.paragraphs) {
                assert_eq!(before.id, after.id);
                assert_eq!(before.bullet_json, after.bullet_json);
            }
            assert_equal_peers(&left, &right, "multi-attribute formatting");
        }
        left.add_undo_barrier();
        right.add_undo_barrier();
        for story_id in &story_ids {
            assert_eq!(
                left.insert_paragraph_break(&ctx, story_id, 2).unwrap(),
                right.insert_paragraph_break(&ctx, story_id, 2).unwrap()
            );
        }
        assert_equal_peers(
            &left,
            &right,
            "paragraph breaks after formatting and migration",
        );
        for anchor in &anchors {
            assert_eq!(left.resolve_caret_anchor(anchor), Some(4));
            assert_eq!(right.resolve_caret_anchor(anchor), Some(4));
        }
        left.add_undo_barrier();
        right.add_undo_barrier();
        assert_eq!(
            left.remove_comment(&ctx, &root).unwrap(),
            right.remove_comment(&ctx, &root).unwrap()
        );
        assert_eq!(left.comments().unwrap().len(), 1);
        assert_equal_peers(&left, &right, "root and reply deletion");
        left.add_undo_barrier();
        right.add_undo_barrier();
        assert_eq!(
            left.delete_slide(&ctx, &slide_id).unwrap(),
            right.delete_slide(&ctx, &slide_id).unwrap()
        );
        assert!(left.snapshot().unwrap().slides.is_empty());
        assert!(left.comments().unwrap().is_empty());
        assert_equal_peers(&left, &right, "slide comment deletion");
        assert_eq!(
            assert_history_paths_match(&left, &right, "formatting and map writes", &anchors),
            5
        );
        for anchor in anchors {
            assert_eq!(
                left.resolve_caret_anchor(&anchor),
                right.resolve_caret_anchor(&anchor)
            );
        }
    }

    #[test]
    fn rejected_comment_mutations_preserve_allocator_and_history() {
        let bytes = deterministic_deck_bytes();
        let ctx = EditCtx::local("human");
        for flavor in [CommentFlavor::Legacy, CommentFlavor::Modern] {
            let refused = DeckSession::open(&bytes, 712).unwrap();
            let fresh = DeckSession::open(&bytes, 712).unwrap();
            let slide_id = fresh.slide_ids().unwrap()[0].clone();
            let story_id = fresh.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
                .id
                .clone();
            let mut root = String::new();
            let mut reply = String::new();
            for session in [&refused, &fresh] {
                session.set_undo_capture_mode(UndoCaptureMode::Manual);
                session.set_comment_flavor(&ctx, flavor).unwrap();
                root = add_test_comment(session, &ctx, &slide_id, "Root")
                    .unwrap()
                    .comment_id;
                if flavor == CommentFlavor::Modern {
                    reply = add_test_reply(session, &ctx, &root, "Reply")
                        .unwrap()
                        .comment_id;
                }
                session.add_undo_barrier();
                session
                    .insert_text(&ctx, &story_id, 0, "redo", &TextStyle::default())
                    .unwrap();
                assert!(session.undo());
                assert!(session.can_redo());
            }
            assert_refused_without_changes(&refused, "missing status target", || {
                refused.set_comment_status(&ctx, "missing-comment", true)
            });
            assert_refused_without_changes(&refused, "missing position target", || {
                refused.set_comment_position(&ctx, "missing-comment", 0, 0)
            });
            assert_refused_without_changes(&refused, "unsafe position", || {
                refused.set_comment_position(&ctx, &root, i64::MAX, 0)
            });
            assert_refused_without_changes(&refused, "missing removal target", || {
                refused.remove_comment(&ctx, "missing-comment")
            });
            assert_refused_without_changes(&refused, "fixed flavor", || {
                refused.set_comment_flavor(&ctx, CommentFlavor::Modern)
            });
            assert_refused_without_changes(&refused, "missing notes target", || {
                refused.set_slide_notes(&ctx, "missing-slide", "Notes")
            });
            if flavor == CommentFlavor::Legacy {
                assert_refused_without_changes(&refused, "legacy status", || {
                    refused.set_comment_status(&ctx, &root, true)
                });
            } else {
                assert_refused_without_changes(&refused, "reply position", || {
                    refused.set_comment_position(&ctx, &reply, 0, 0)
                });
            }
            assert_equal_peers(&refused, &fresh, "comment refusals");
            for session in [&refused, &fresh] {
                session
                    .set_comment_position(&ctx, &root, 12700, 25400)
                    .unwrap();
                if flavor == CommentFlavor::Modern {
                    session.set_comment_status(&ctx, &root, true).unwrap();
                }
                session.remove_comment(&ctx, &root).unwrap();
                session
                    .set_comment_flavor(&ctx, CommentFlavor::Modern)
                    .unwrap();
                session.set_slide_notes(&ctx, &slide_id, "Notes").unwrap();
            }
            assert_equal_peers(&refused, &fresh, "comment retries");
            assert!(assert_history_paths_match(&refused, &fresh, "comment refusals", &[]) > 0);
        }
    }

    #[test]
    fn rejected_shape_creators_preflight_shape_order() {
        let bytes = deterministic_deck_bytes();
        let session = DeckSession::open(&bytes, 713).unwrap();
        let ctx = EditCtx::local("human");
        let slide_id = session.slide_ids().unwrap()[0].clone();
        let rect = ShapeRect {
            x: 0,
            y: 0,
            width: 1270000,
            height: 1270000,
        };
        let mut txn = session.doc.transact_mut_with("pptx:system");
        slide_ref(&txn, &slide_id)
            .unwrap()
            .insert(&mut txn, "shapes", "invalid");
        drop(txn);
        assert_refused_without_changes(&session, "text box shape order", || {
            session.add_text_box(
                &ctx,
                &slide_id,
                &ShapeDraft {
                    name: "Text".into(),
                    rect,
                    text: "Text".into(),
                    style: TextStyle::default(),
                    text_anchor: None,
                    autofit: None,
                    text_insets: None,
                },
            )
        });
        assert_refused_without_changes(&session, "preset shape order", || {
            session.add_shape(
                &ctx,
                &slide_id,
                &PresetShapeDraft {
                    name: "Shape".into(),
                    geometry: "rect".into(),
                    rect,
                    fill: None,
                    text: None,
                    style: None,
                    text_anchor: None,
                },
            )
        });
        assert_refused_without_changes(&session, "picture shape order", || {
            session.add_picture(
                &ctx,
                &slide_id,
                &PictureDraft {
                    name: "Picture".into(),
                    rect,
                    content_type: "image/png".into(),
                    media_bytes: vec![1],
                },
            )
        });
    }

    const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
    const HIDDEN_FIXTURE: &[u8] = include_bytes!("../tests/fixtures/hidden-shapes.pptx");

    fn assert_metadata_matches_snapshot(session: &DeckSession) {
        let snapshot = session.snapshot().unwrap();
        let slides: Vec<_> = snapshot
            .slides
            .iter()
            .enumerate()
            .map(|(index, slide)| {
                let mut entry = serde_json::json!({
                    "id": slide.id,
                    "index": index,
                    "name": slide.name,
                    "layoutPartPath": slide.layout_part_path,
                });
                if let Some(hidden) = slide.hidden {
                    entry["hidden"] = hidden.into();
                }
                entry
            })
            .collect();
        let layouts: Vec<_> = session
            .package()
            .layouts
            .iter()
            .map(|layout| {
                serde_json::json!({
                    "partPath": layout.part_path,
                    "name": layout.name,
                    "layoutType": layout.layout_type,
                    "masterPartPath": layout_master_path(session.package(), layout),
                })
            })
            .collect();
        assert_eq!(
            serde_json::to_value(session.session_metadata().unwrap()).unwrap(),
            serde_json::json!({
                "slides": slides,
                "layouts": layouts,
                "size": { "width": snapshot.width_emu, "height": snapshot.height_emu },
            })
        );
    }

    #[test]
    fn session_metadata_matches_snapshots_for_fixtures_and_updates() {
        let files: &[&[u8]] = &[
            FIXTURE,
            HIDDEN_FIXTURE,
            include_bytes!("../tests/fixtures/blip-shadow.pptx"),
            include_bytes!("../tests/fixtures/chart-text-overflow.pptx"),
            include_bytes!("../tests/fixtures/deck-schema-v2-connectors.pptx"),
            include_bytes!("../tests/fixtures/deck-schema-v2-nested-connectors.pptx"),
            include_bytes!("../tests/fixtures/deck-schema-v2.1-defaults.pptx"),
            include_bytes!("../tests/fixtures/deck-schema-v2.1-edits.pptx"),
            include_bytes!("../tests/fixtures/metafile-tracking.pptx"),
            include_bytes!("../tests/fixtures/modern-comments.pptx"),
            include_bytes!("../tests/fixtures/run-spacing-shadow.pptx"),
            include_bytes!("../../../packages/pptx/src/render/fixtures/tiff-image.pptx"),
        ];
        let context = EditCtx::local("test");
        for bytes in files {
            let session = DeckSession::open(bytes, 101).unwrap();
            assert_metadata_matches_snapshot(&session);
            let restored =
                DeckSession::open_from_update(&session.encode_state_as_update_v1(), 102).unwrap();
            assert_metadata_matches_snapshot(&restored);
            assert_eq!(
                session.session_metadata().unwrap(),
                restored.session_metadata().unwrap()
            );

            let layout = session
                .package()
                .layouts
                .first()
                .map(|layout| layout.part_path.as_str());
            let inserted = session.insert_slide(&context, 0, layout).unwrap();
            assert_metadata_matches_snapshot(&session);
            let last = session.slide_ids().unwrap().len() as u32 - 1;
            session
                .move_slide(&context, &inserted.slide_id, last)
                .unwrap();
            assert_metadata_matches_snapshot(&session);
            session.delete_slide(&context, &inserted.slide_id).unwrap();
            assert_metadata_matches_snapshot(&session);

            let restored =
                DeckSession::open_from_update(&session.encode_state_as_update_v1(), 102).unwrap();
            assert_metadata_matches_snapshot(&restored);
            assert_eq!(
                session.session_metadata().unwrap(),
                restored.session_metadata().unwrap()
            );
        }
    }

    #[test]
    fn session_metadata_matches_duplicate_order_and_optional_fields() {
        let session = DeckSession::open(FIXTURE, 103).unwrap();
        let id = session.slide_ids().unwrap()[0].clone();
        {
            let mut txn = session.doc.transact_mut();
            let order = required_order(&txn).unwrap();
            order.push_back(&mut txn, id.as_str());
            let slide = slide_ref(&txn, &id).unwrap();
            slide.remove(&mut txn, "name");
            slide.remove(&mut txn, "layoutPartPath");
        }
        assert_metadata_matches_snapshot(&session);
        {
            let mut txn = session.doc.transact_mut();
            let slide = slide_ref(&txn, &id).unwrap();
            slide.insert(&mut txn, "name", "Slide \"α\"\n");
            slide.insert(&mut txn, "layoutPartPath", "");
        }
        assert_metadata_matches_snapshot(&session);
    }

    #[test]
    fn session_metadata_tracks_empty_decks() {
        let session = DeckSession::open(FIXTURE, 104).unwrap();
        let context = EditCtx::local("test");
        for id in session.slide_ids().unwrap() {
            session.delete_slide(&context, &id).unwrap();
            assert_metadata_matches_snapshot(&session);
        }
        assert!(session.session_metadata().unwrap().slides.is_empty());
        session.insert_slide(&context, 0, None).unwrap();
        assert_metadata_matches_snapshot(&session);
    }

    #[test]
    fn a_reattached_source_restores_the_series_lines_a_stored_package_lacks() {
        let source = ChartSpace {
            plot_groups: vec![pptx_parse::ChartPlotGroup {
                series: vec![pptx_parse::ChartSeries {
                    line: Some(ooxml_drawingml::chart::ChartLine {
                        none: false,
                        color: Some("#FFFFFF".to_owned()),
                        width_emu: Some(41275.0),
                    }),
                    ..pptx_parse::ChartSeries::default()
                }],
                ..pptx_parse::ChartPlotGroup::default()
            }],
            ..ChartSpace::default()
        };
        let mut target = source.clone();
        target.plot_groups[0].series[0].line = None;

        assert!(merge_source_chart_properties(&mut target, &source));
        assert_eq!(target, source);
        assert!(!merge_source_chart_properties(&mut target, &source));
    }

    #[test]
    fn text_columns_are_restored_when_a_source_is_reattached() {
        let mut json = serde_json::to_value(pptx_parse::TextBody::default()).unwrap();
        json["numCol"] = 2.into();
        json["spcCol"] = 457_200.into();
        json["rtlCol"] = true.into();
        let source = serde_json::from_value(json).unwrap();
        let mut target = pptx_parse::TextBody::default();
        assert!(merge_source_text_body(&mut target, &source));
        assert_eq!(target, source);
        assert!(!merge_source_text_body(&mut target, &source));
    }

    #[test]
    fn a_reattached_source_restores_picture_paths_a_stored_package_lacks() {
        let source = vec![ShapeNode::Picture(pptx_parse::Picture {
            base: ShapeBase {
                id: 42,
                name: "Custom picture".to_owned(),
                title: None,
                description: None,
                decorative: false,
                hidden: false,
                placeholder: None,
                transform: pptx_parse::ShapeTransform::default(),
            },
            aspect_ratio_locked: false,
            relationship_id: None,
            media_part_path: None,
            crop: pptx_parse::PictureCrop::default(),
            effects: Vec::new(),
            geometry: "custom".to_owned(),
            paths: vec![pptx_parse::CustomGeometryPath {
                commands: vec![
                    ooxml_drawingml::GeometryPathCommand::Move { x: 0.0, y: 0.0 },
                    ooxml_drawingml::GeometryPathCommand::Line { x: 1.0, y: 1.0 },
                ],
                no_fill: true,
                no_stroke: false,
            }],
            adjust_values: BTreeMap::new(),
            fill: None,
            outline: None,
            shape_effects: None,
            style: None,
        })];
        let mut target = source.clone();
        let ShapeNode::Picture(picture) = &mut target[0] else {
            panic!("expected picture");
        };
        picture.paths.clear();

        assert!(merge_source_render_shapes(&mut target, &source));
        assert_eq!(target, source);
        assert!(!merge_source_render_shapes(&mut target, &source));
        let ShapeNode::Picture(picture) = &mut target[0] else {
            panic!("expected picture");
        };
        picture.paths[0].no_stroke = true;
        let before = target.clone();
        assert!(!merge_source_render_shapes(&mut target, &source));
        assert_eq!(target, before);
    }

    #[test]
    fn a_reattached_source_restores_the_right_margin_a_stored_package_lacks() {
        let source = pptx_parse::ParagraphProperties {
            margin_right: Some(914_400),
            ..pptx_parse::ParagraphProperties::default()
        };
        let mut target = pptx_parse::ParagraphProperties::default();

        assert!(merge_source_paragraph_properties(&mut target, &source));
        assert_eq!(target.margin_right, Some(914_400));
        assert!(!merge_source_paragraph_properties(&mut target, &source));
    }

    #[test]
    fn a_reattached_source_restores_the_paragraph_spacing_a_stored_package_lacks() {
        let source = pptx_parse::ParagraphProperties {
            space_before: Some(pptx_parse::LineSpacing::Points { value: 10.0 }),
            space_after: Some(pptx_parse::LineSpacing::Percent { value: 0.2 }),
            ..pptx_parse::ParagraphProperties::default()
        };
        let mut target = pptx_parse::ParagraphProperties::default();

        assert!(merge_source_paragraph_properties(&mut target, &source));
        assert_eq!(target.space_before, source.space_before);
        assert_eq!(target.space_after, source.space_after);
        assert!(!merge_source_paragraph_properties(&mut target, &source));
    }

    #[test]
    fn attaching_a_source_refreshes_chart_text_a_stored_package_never_carried() {
        use ooxml_drawingml::chart::{ChartLegend, ChartTextProperties};

        let styled = ChartTextProperties {
            spacing_pt: Some(3.0),
            ..ChartTextProperties::default()
        };
        let source = ChartSpace {
            text: Some(styled.clone()),
            title_text: Some(styled.clone()),
            legend: Some(ChartLegend {
                visible: true,
                text: Some(styled.clone()),
                ..ChartLegend::default()
            }),
            axis_list: Some(vec![ChartAxis {
                text: Some(styled.clone()),
                ..ChartAxis::default()
            }]),
            ..ChartSpace::default()
        };
        let mut target = ChartSpace {
            legend: Some(ChartLegend {
                visible: true,
                ..ChartLegend::default()
            }),
            axis_list: Some(vec![ChartAxis::default()]),
            ..ChartSpace::default()
        };
        assert!(merge_source_chart_properties(&mut target, &source));
        assert_eq!(target.text.as_ref(), Some(&styled));
        assert_eq!(target.title_text.as_ref(), Some(&styled));
        assert_eq!(target.legend.unwrap().text.as_ref(), Some(&styled));
        assert_eq!(target.axis_list.unwrap()[0].text.as_ref(), Some(&styled));
        assert!(!merge_source_chart_properties(&mut source.clone(), &source));
    }

    #[test]
    fn remote_text_insets_out_of_range_are_invalid_state() {
        let session = DeckSession::open(FIXTURE, 103).unwrap();
        let snapshot = session.snapshot().unwrap();
        let shape_id = &snapshot.slides[0].shapes[0].id;
        let before = session.encode_state_as_update_v1();
        let vector = session.encode_state_vector_v1();
        for insets in [r#"{"left":-1}"#, r#"{"left":2147483648}"#] {
            let remote = DeckSession::open_from_update(&before, 104).unwrap();
            {
                let mut txn = remote.doc.transact_mut();
                let shape = shape_ref(&txn, shape_id).unwrap();
                shape.insert(&mut txn, "textInsetsJson", insets);
            }
            let update = remote.encode_diff_v1(&vector).unwrap();
            assert!(matches!(
                session.apply_update_v1(&update),
                Err(EditError::InvalidState(message)) if message.contains("textInsets.left")
            ));
            assert_eq!(session.encode_state_as_update_v1(), before);
        }
    }

    #[test]
    fn remote_text_anchor_invalid_is_invalid_state() {
        let session = DeckSession::open(FIXTURE, 105).unwrap();
        let snapshot = session.snapshot().unwrap();
        let shape_id = &snapshot.slides[0].shapes[0].id;
        let before = session.encode_state_as_update_v1();
        let vector = session.encode_state_vector_v1();
        let remote = DeckSession::open_from_update(&before, 106).unwrap();
        {
            let mut txn = remote.doc.transact_mut();
            let shape = shape_ref(&txn, shape_id).unwrap();
            shape.insert(&mut txn, "textAnchor", "middle");
        }
        let update = remote.encode_diff_v1(&vector).unwrap();
        assert!(matches!(
            session.apply_update_v1(&update),
            Err(EditError::InvalidState(message)) if message.contains("textAnchor")
        ));
        assert_eq!(session.encode_state_as_update_v1(), before);
    }

    #[test]
    fn an_unmigratable_schema_version_is_reported_before_package_json() {
        let session = DeckSession::open(FIXTURE, 100).unwrap();
        {
            let mut txn = session.doc.transact_mut();
            let meta = required_map(&txn, META).unwrap();
            meta.insert(&mut txn, "schemaVersion", SCHEMA_VERSION + 1.0);
            meta.insert(
                &mut txn,
                "packageJson",
                Any::Buffer(Arc::from(b"{}".to_vec())),
            );
        }

        assert!(matches!(
            validate_doc(&session.doc),
            Err(EditError::InvalidState(message))
                if message == "unsupported deck schema version"
        ));
        assert!(matches!(
            DeckSession::open_from_update(&session.encode_state_as_update_v1(), 101),
            Err(EditError::InvalidState(message))
                if message == "unsupported deck schema version"
        ));
    }

    #[test]
    fn migration_leaves_a_current_document_untouched() {
        let session = DeckSession::open(FIXTURE, 102).unwrap();
        let before = session.encode_state_as_update_v1();
        migrate_doc(&session.doc).unwrap();
        assert_eq!(session.encode_state_as_update_v1(), before);
    }

    #[test]
    fn legacy_migrations_commit_once_and_normalise_the_package() {
        use std::sync::Mutex;

        const V1: &[u8] = include_bytes!("../tests/fixtures/deck-schema-v1.update.bin");
        const V2: &[u8] = include_bytes!("../tests/fixtures/deck-schema-v2-connectors.update.bin");
        for update in [V1, V2] {
            let doc = crate::doc_with_client_id(920);
            crate::hydrate_doc(&doc, update).unwrap();
            let before = snapshot_doc(&doc, &package_from_doc(&doc).unwrap()).unwrap();
            let observed = Arc::new(Mutex::new(Vec::new()));
            let events = observed.clone();
            let _subscription = doc
                .observe_update_v1(move |txn, _| {
                    let meta = required_map(txn, META).unwrap();
                    let Some(Out::Any(Any::Buffer(package))) = meta.get(txn, "packageJson") else {
                        panic!("missing package data");
                    };
                    events
                        .lock()
                        .unwrap()
                        .push((map_number(&meta, txn, "schemaVersion").unwrap(), package));
                })
                .unwrap();

            migrate_doc(&doc).unwrap();

            let events = observed.lock().unwrap();
            assert_eq!(
                events
                    .iter()
                    .map(|(version, _)| *version)
                    .collect::<Vec<_>>(),
                [SCHEMA_VERSION]
            );
            for (_, package) in events.iter() {
                let json: serde_json::Value = serde_json::from_slice(package).unwrap();
                assert!(json.get("charts").unwrap().is_array());
                assert!(json.get("shapeElements").is_none());
                assert!(json["presentation"].get("firstSlideNum").is_none());
            }
            let package = package_from_doc(&doc).unwrap();
            assert_eq!(snapshot_doc(&doc, &package).unwrap(), before);
            assert!(!package.models_connectors());
            assert_eq!(package.presentation.first_slide_num, 1);
        }
    }

    #[test]
    fn a_v2_hidden_snapshot_backfills_flags_without_rewriting_the_package() {
        use std::sync::Mutex;
        use yrs::Update;
        use yrs::updates::decoder::Decode;

        const V2: &[u8] = include_bytes!("../tests/fixtures/deck-schema-v2-hidden.update.bin");
        let doc = crate::doc_with_client_id(9430);
        doc.transact_mut()
            .apply_update(Update::decode_v1(V2).unwrap())
            .unwrap();
        let before = package_from_doc(&doc).unwrap();
        let observed = Arc::new(Mutex::new(Vec::new()));
        let events = observed.clone();
        let _subscription = doc
            .observe_update_v1(move |txn, _| {
                let meta = required_map(txn, META).unwrap();
                let shapes = required_map(txn, SHAPES).unwrap();
                let mut hidden: Vec<String> = shapes
                    .iter(txn)
                    .filter_map(|(id, value)| value.cast::<MapRef>().ok().map(|shape| (id, shape)))
                    .filter(|(_, shape)| map_bool(shape, txn, "hidden").unwrap_or(false))
                    .map(|(id, _)| id.to_owned())
                    .collect();
                hidden.sort();
                events.lock().unwrap().push((
                    map_number(&meta, txn, "schemaVersion").unwrap(),
                    package_from_meta(&meta, txn).unwrap(),
                    hidden,
                ));
            })
            .unwrap();
        migrate_doc(&doc).unwrap();
        let events = observed.lock().unwrap();
        assert_eq!(
            events
                .iter()
                .map(|(version, _, _)| *version)
                .collect::<Vec<_>>(),
            [SCHEMA_VERSION]
        );
        for (_, package, hidden) in events.iter() {
            assert_eq!(
                serde_json::to_vec(package).unwrap(),
                serde_json::to_vec(&before).unwrap()
            );
            assert_eq!(
                hidden,
                &[
                    "slide:0:256:shape:0",
                    "slide:0:256:shape:8",
                    "slide:0:256:shape:8.13",
                    "slide:1:257:shape:16",
                ]
            );
        }
    }

    /// `baseline_snapshot` must reproduce exactly what a freshly seeded
    /// scratch document snapshots to, including run merging under yrs'
    /// format-gap cleanup.
    #[test]
    fn baseline_matches_seeded_doc_snapshot() {
        let mut files: Vec<Vec<u8>> = vec![
            FIXTURE.to_vec(),
            HIDDEN_FIXTURE.to_vec(),
            include_bytes!("../tests/fixtures/blip-shadow.pptx").to_vec(),
            include_bytes!("../tests/fixtures/chart-text-overflow.pptx").to_vec(),
            include_bytes!("../tests/fixtures/deck-schema-v2-connectors.pptx").to_vec(),
            include_bytes!("../tests/fixtures/deck-schema-v2-nested-connectors.pptx").to_vec(),
            include_bytes!("../tests/fixtures/metafile-tracking.pptx").to_vec(),
            include_bytes!("../tests/fixtures/modern-comments.pptx").to_vec(),
            include_bytes!("../tests/fixtures/run-spacing-shadow.pptx").to_vec(),
        ];
        if let Ok(dir) = std::env::var("PPTX_DIR") {
            let mut extra: Vec<_> = std::fs::read_dir(dir)
                .unwrap()
                .filter_map(|e| e.ok().map(|e| e.path()))
                .filter(|p| p.extension().is_some_and(|e| e == "pptx"))
                .collect();
            extra.sort();
            files.extend(extra.iter().map(|path| std::fs::read(path).unwrap()));
        }
        for (index, bytes) in files.iter().enumerate() {
            let package = pptx_parse::parse_pptx(bytes).unwrap();
            let doc = crate::doc_with_client_id(crate::BOOTSTRAP_CLIENT_ID);
            seed_doc(&doc, &package, "").unwrap();
            let seeded = snapshot_doc(&doc, &package).unwrap();
            let direct = baseline_snapshot(&package).unwrap();
            assert_eq!(seeded, direct, "baseline snapshot differs for file {index}");
        }
    }

    #[test]
    fn seeding_stores_hidden_only_for_hidden_shapes() {
        assert!(hidden_keys(&DeckSession::open(FIXTURE, 103).unwrap()).is_empty());

        let session = DeckSession::open(HIDDEN_FIXTURE, 104).unwrap();
        assert_eq!(
            hidden_keys(&session),
            [
                "slide:0:256:shape:0",
                "slide:0:256:shape:8",
                "slide:0:256:shape:8.13",
                "slide:1:257:shape:16",
                "slide:1:257:shape:4",
            ]
        );
        let snapshot = session.snapshot().unwrap();
        let group = &snapshot.slides[0].shapes[8];
        assert!(snapshot.slides[0].shapes[0].hidden);
        assert!(group.hidden);
        assert_eq!(group.children.len(), 14);
        assert!(group.children[..13].iter().all(|child| !child.hidden));
        assert!(group.children[13].hidden);
    }

    #[test]
    fn hidden_flags_serialise_sparsely_and_round_trip() {
        let snapshot = DeckSession::open(HIDDEN_FIXTURE, 106)
            .unwrap()
            .snapshot()
            .unwrap();
        let json = serde_json::to_string(&snapshot).unwrap();
        assert_eq!(json.matches("\"hidden\":true").count(), 5);
        assert!(!json.contains("\"hidden\":false"));
        assert_eq!(
            serde_json::from_str::<DeckSnapshot>(&json).unwrap(),
            snapshot
        );
    }

    fn hidden_keys(session: &DeckSession) -> Vec<String> {
        let txn = session.doc.transact();
        let shapes = required_map(&txn, SHAPES).unwrap();
        let mut ids: Vec<String> = shapes
            .iter(&txn)
            .filter_map(|(id, value)| value.cast::<MapRef>().ok().map(|shape| (id, shape)))
            .filter(|(_, shape)| shape.get(&txn, "hidden").is_some())
            .map(|(id, _)| id.to_owned())
            .collect();
        ids.sort();
        ids
    }

    #[test]
    fn delete_operations_retain_owned_map_entries_for_undo() {
        let session = DeckSession::open(FIXTURE, 101).unwrap();
        let context = EditCtx::local("test");

        for cycle in 0..3 {
            let baseline = map_lengths(&session);
            let index = session.snapshot().unwrap().slides.len() as u32;
            let slide = session.insert_slide(&context, index, None).unwrap();
            let first = session
                .add_text_box(&context, &slide.slide_id, &draft(cycle, 0))
                .unwrap();
            session
                .add_text_box(&context, &slide.slide_id, &draft(cycle, 1))
                .unwrap();
            assert_eq!(map_lengths(&session), add_lengths(baseline, (1, 2, 2)));

            session.add_undo_barrier();
            session
                .remove_shape(&context, &slide.slide_id, &first.shape_id)
                .unwrap();
            assert_eq!(map_lengths(&session), add_lengths(baseline, (1, 2, 2)));

            session.delete_slide(&context, &slide.slide_id).unwrap();
            assert_eq!(map_lengths(&session), add_lengths(baseline, (1, 2, 2)));
        }
    }

    #[test]
    fn deleting_seeded_slide_retains_descendant_entries_for_undo() {
        let session = DeckSession::open(FIXTURE, 202).unwrap();
        let initial = session.snapshot().unwrap();
        let slide = &initial.slides[0];
        let before = map_lengths(&session);

        session
            .delete_slide(&EditCtx::local("test"), &slide.id)
            .unwrap();

        assert_eq!(map_lengths(&session), before);
        assert!(session.undo());
        assert_eq!(session.snapshot().unwrap(), initial);
    }

    fn draft(cycle: u32, index: u32) -> ShapeDraft {
        ShapeDraft {
            name: format!("Shape {cycle}:{index}"),
            rect: ShapeRect {
                x: 100_000,
                y: 100_000,
                width: 1_000_000,
                height: 500_000,
            },
            text: "Text".to_owned(),
            style: TextStyle::default(),
            text_anchor: None,
            autofit: None,
            text_insets: None,
        }
    }

    fn map_lengths(session: &DeckSession) -> (u32, u32, u32) {
        let txn = session.doc.transact();
        (
            required_map(&txn, SLIDES).unwrap().len(&txn),
            required_map(&txn, SHAPES).unwrap().len(&txn),
            required_map(&txn, STORIES).unwrap().len(&txn),
        )
    }

    fn add_lengths(left: (u32, u32, u32), right: (u32, u32, u32)) -> (u32, u32, u32) {
        (left.0 + right.0, left.1 + right.1, left.2 + right.2)
    }

    #[test]
    fn a_v2_comment_snapshot_records_its_flavour_while_deferring_the_import() {
        use std::sync::Mutex;
        use yrs::Update;
        use yrs::updates::decoder::Decode;

        const V2: &[u8] = include_bytes!("../tests/fixtures/deck-schema-v2-comments.update.bin");
        let doc = crate::doc_with_client_id(9620);
        doc.transact_mut()
            .apply_update(Update::decode_v1(V2).unwrap())
            .unwrap();
        let before = {
            let txn = doc.transact();
            let meta = required_map(&txn, META).unwrap();
            assert_eq!(map_number(&meta, &txn, "schemaVersion"), Some(2.0));
            assert!(meta.get(&txn, "commentFlavor").is_none());
            package_from_meta(&meta, &txn).unwrap()
        };
        let observed = Arc::new(Mutex::new(Vec::new()));
        let events = observed.clone();
        let _subscription = doc
            .observe_update_v1(move |txn, _| {
                let meta = required_map(txn, META).unwrap();
                events.lock().unwrap().push((
                    map_number(&meta, txn, "schemaVersion").unwrap(),
                    package_from_meta(&meta, txn).unwrap(),
                    map_string(&meta, txn, "commentFlavor"),
                    map_bool(&meta, txn, "commentsPendingSource"),
                ));
            })
            .unwrap();
        migrate_doc(&doc).unwrap();
        let events = observed.lock().unwrap();
        assert_eq!(
            *events,
            [(
                SCHEMA_VERSION,
                before,
                Some("legacy".to_owned()),
                Some(true)
            )]
        );
    }

    #[test]
    fn insert_slide_with_placeholders_instantiates_and_saves_layout_shapes() {
        let fixture_bytes = include_bytes!("../tests/fixtures/proposal-slide-props.pptx");
        let session = DeckSession::open(fixture_bytes, 205).unwrap();
        let metadata = session.session_metadata().unwrap();
        assert_eq!(metadata.layouts.len(), 3);
        let title_layout = &metadata.layouts[0];
        let context = EditCtx::local("test");
        let receipt = session
            .insert_slide_with_placeholders(&context, 1, Some(&title_layout.part_path))
            .unwrap();
        let snapshot = session.snapshot().unwrap();
        let inserted = snapshot
            .slides
            .iter()
            .find(|slide| slide.id == receipt.slide_id)
            .unwrap();
        assert_eq!(
            inserted.layout_part_path.as_deref(),
            Some(title_layout.part_path.as_str())
        );
        assert_eq!(inserted.shapes.len(), 1);
        assert_eq!(
            inserted.shapes[0]
                .placeholder
                .as_ref()
                .and_then(|p| p.placeholder_type.as_deref()),
            Some("title")
        );
        assert!(inserted.shapes[0].width > 0 && inserted.shapes[0].height > 0);

        let saved = session.save().unwrap();
        let reopened = DeckSession::open(&saved, 206).unwrap();
        let reopened_slide = &reopened.snapshot().unwrap().slides[1];
        assert_eq!(reopened_slide.shapes.len(), 1);
        assert_eq!(
            reopened_slide.shapes[0]
                .placeholder
                .as_ref()
                .and_then(|p| p.placeholder_type.as_deref()),
            Some("title")
        );
    }

    #[test]
    fn inserted_layout_placeholder_keeps_east_asian_typeface_through_save() {
        let fixture = include_bytes!("../tests/fixtures/proposal-slide-props.pptx");
        let session = DeckSession::open(fixture, 7128).unwrap();
        let metadata = session.session_metadata().unwrap();
        let context = EditCtx::local("title-placeholder");
        session
            .insert_slide_with_placeholders(&context, 1, Some(&metadata.layouts[0].part_path))
            .unwrap();
        let snapshot = session.snapshot().unwrap();
        let story = &snapshot.slides[1].shapes[0].text_stories[0];
        session
            .insert_text(&context, &story.id, 0, "中文", &TextStyle::default())
            .unwrap();
        session
            .format_text(
                &context,
                &story.id,
                0,
                2,
                &TextStylePatch {
                    font_family: Some("Microsoft YaHei".to_owned()),
                    ..TextStylePatch::default()
                },
            )
            .unwrap();

        let saved = session.save().unwrap();
        let reopened = DeckSession::open(&saved, 7129).unwrap();
        let snapshot = reopened.snapshot().unwrap();
        let slide = &snapshot.slides[1];
        assert_eq!(slide.shapes.len(), 1);
        assert_eq!(
            slide.shapes[0]
                .placeholder
                .as_ref()
                .and_then(|p| p.placeholder_type.as_deref()),
            Some("title")
        );
        let bytes = reopened
            .package()
            .part_bytes(slide.source_part_path.as_deref().unwrap())
            .unwrap();
        let xml = std::str::from_utf8(bytes).unwrap();
        let run_end = xml.find("<a:t>中文</a:t>").unwrap();
        let run = &xml[xml[..run_end].rfind("<a:r>").unwrap()..run_end];
        assert!(
            run.contains(r#"<a:ea typeface="Microsoft YaHei"/>"#),
            "{run}"
        );
    }

    #[test]
    fn insert_slide_with_placeholders_skips_master_footer_and_preserves_geometry() {
        let mut package = pptx_parse::parse_pptx(include_bytes!(
            "../tests/fixtures/proposal-slide-props.pptx"
        ))
        .unwrap();
        let master = &mut package.masters[0];
        master.shapes.push(ShapeNode::Shape(pptx_parse::Shape {
            base: pptx_parse::ShapeBase {
                id: 90,
                name: "Footer Placeholder".to_owned(),
                title: None,
                description: None,
                decorative: false,
                hidden: false,
                placeholder: Some(Placeholder {
                    placeholder_type: Some("ftr".to_owned()),
                    index: Some(1),
                    orientation: None,
                    size: None,
                }),
                transform: pptx_parse::ShapeTransform {
                    x: 100_000,
                    y: 6_000_000,
                    width: 2_000_000,
                    height: 300_000,
                    ..pptx_parse::ShapeTransform::default()
                },
            },
            geometry: "rect".to_owned(),
            has_preset_geometry: true,
            adjust_values: BTreeMap::new(),
            paths: Vec::new(),
            fill: None,
            picture_fill: None,
            use_bg_fill: false,
            outline: None,
            effects: None,
            style: None,
            text: None,
        }));
        let layout = &mut package.layouts[0];
        if let Some(ShapeNode::Shape(title)) = layout.shapes.first_mut() {
            title.geometry = "roundRect".to_owned();
            title.has_preset_geometry = true;
            title.adjust_values.insert("adj".to_owned(), 0.25);
        }
        // OOXML omits `type` on default `obj` content placeholders; a colliding master footer
        // `idx` must not suppress it, whereas an explicit layout `ftr` placeholder is skipped.
        layout.shapes.push(ShapeNode::Shape(pptx_parse::Shape {
            base: pptx_parse::ShapeBase {
                id: 91,
                name: "Content Placeholder 2".to_owned(),
                title: None,
                description: None,
                decorative: false,
                hidden: false,
                placeholder: Some(Placeholder {
                    placeholder_type: None,
                    index: Some(1),
                    orientation: None,
                    size: None,
                }),
                transform: pptx_parse::ShapeTransform {
                    x: 100_000,
                    y: 1_500_000,
                    width: 4_000_000,
                    height: 2_000_000,
                    ..pptx_parse::ShapeTransform::default()
                },
            },
            geometry: "rect".to_owned(),
            has_preset_geometry: true,
            adjust_values: BTreeMap::new(),
            paths: Vec::new(),
            fill: None,
            picture_fill: None,
            use_bg_fill: false,
            outline: None,
            effects: None,
            style: None,
            text: None,
        }));
        layout.shapes.push(ShapeNode::Shape(pptx_parse::Shape {
            base: pptx_parse::ShapeBase {
                id: 92,
                name: "Footer Placeholder".to_owned(),
                title: None,
                description: None,
                decorative: false,
                hidden: false,
                placeholder: Some(Placeholder {
                    placeholder_type: Some("ftr".to_owned()),
                    index: Some(11),
                    orientation: None,
                    size: None,
                }),
                transform: pptx_parse::ShapeTransform {
                    x: 100_000,
                    y: 6_000_000,
                    width: 2_000_000,
                    height: 300_000,
                    ..pptx_parse::ShapeTransform::default()
                },
            },
            geometry: "rect".to_owned(),
            has_preset_geometry: true,
            adjust_values: BTreeMap::new(),
            paths: Vec::new(),
            fill: None,
            picture_fill: None,
            use_bg_fill: false,
            outline: None,
            effects: None,
            style: None,
            text: None,
        }));

        let size = SlideSize {
            width: 12_192_000,
            height: 6_858_000,
        };
        let specs = layout_placeholder_specs(&package, Some(&package.layouts[0]), size).unwrap();
        assert_eq!(specs.len(), 2);
        assert_eq!(specs[0].geometry, "roundRect");
        assert!(specs[0].adjust_values_json.is_some());
        assert_eq!(specs[1].name, "Content Placeholder 2");

        let ctr = default_placeholder_transform("ctrTitle", 12_192_000, 6_858_000);
        let sub = default_placeholder_transform("subTitle", 12_192_000, 6_858_000);
        assert!(ctr.y + ctr.height < sub.y);
    }
}
