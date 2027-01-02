//! Edit-driven package writes. Parts the deck did not change are copied
//! through byte for byte; edited slides are patched at the XML level so
//! unmodeled markup survives.

use std::collections::hash_map::Entry;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::ops::Range;

use ooxml_drawingml::{
    ColorValue, GradientFill, ShapeFill, ShapeOutline, Theme, preset_geometry_adjustment_list,
    resolve_color_value_to_hex_with_theme,
};

use crate::PptxError;
use crate::comments::{CommentFlavor, CommentSlide, CommentsWrite, authors_xml, comments_xml};
use crate::drawing::{
    MAX_SAFE_EMU, numeric_attribute, parse_paragraph_properties, parse_run_properties,
};
use crate::model::{
    Bullet, PptxPackage, RunProperties, ShapeElements, SlideReference, TableProperties,
    TextAutofit, changed_marker_font,
};
use crate::regroup::{MovedShape, MovedShapes, group_element, take_moved_shapes};
use crate::timing::{drawing_ids, remove_animations};
use crate::transition::SlideTransition;
use crate::xml::{
    DRAWINGML_NS, OFFICE_RELATIONSHIPS_NS, PRESENTATIONML_NS, ParseBudget, ParseLimits,
    PlacedEvents, XmlElement, XmlNode, alternate_content_branch_index, local_name, parse_xml,
    serialize_xml, serialize_xml_fragment,
};

const SLIDE_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
const SLIDE_LAYOUT_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
const STRICT_SLIDE_LAYOUT_RELATIONSHIP_TYPE: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/slideLayout";
const SLIDE_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";
const IMAGE_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const TABLE_GRAPHIC_URI: &str = "http://schemas.openxmlformats.org/drawingml/2006/table";
const MIN_SLIDE_ID: u32 = 256;
const MAX_SLIDE_ID: u32 = 2_147_483_647;

/// The desired final deck, expressed against the parsed source package.
pub struct DeckWrite {
    /// The new slide width and height in EMU; `None` keeps the source `sldSz`.
    pub slide_size: Option<(i64, i64)>,
    pub slides: Vec<SlideWrite>,
    pub comments: Option<CommentsWrite>,
    pub notes: Option<NotesWrite>,
}

/// Changed speaker notes; empty text clears the body placeholder.
pub struct NotesWrite {
    pub per_slide: Vec<(CommentSlide, String)>,
}

const NOTES_SLIDE_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide";

pub enum SlideWrite {
    /// Copy the source part through untouched.
    Keep { part_path: String },
    /// Patch the source part; `shapes` is the full top-level list in final order.
    Patch {
        part_path: String,
        shapes: Vec<ShapeWrite>,
        background: Option<BackgroundWrite>,
        layout_part_path: Option<String>,
        /// `None` keeps the source `show` attribute.
        hidden: Option<bool>,
        transition: Option<TransitionWrite>,
    },
    Clone {
        part_path: String,
        shapes: Vec<ShapeWrite>,
        background: Option<BackgroundWrite>,
        layout_part_path: Option<String>,
        /// `None` keeps the source `show` attribute.
        hidden: Option<bool>,
        transition: Option<TransitionWrite>,
    },
    /// Mint a new slide part.
    Add {
        name: Option<String>,
        layout_part_path: Option<String>,
        /// Only [`ShapeWrite::Add`] and [`ShapeWrite::Group`] of these.
        shapes: Vec<ShapeWrite>,
        background: Option<Box<ShapeFill>>,
        hidden: bool,
        transition: Option<Box<SlideTransition>>,
    },
}

/// A slide background write: `Set` replaces the slide's `p:bg`, `Clear`
/// removes it so the layout or master background shows.
#[derive(Clone, Debug, PartialEq)]
pub enum BackgroundWrite {
    Set(Box<ShapeFill>),
    Clear,
}

/// A slide transition write: `Set` replaces the slide's transition, `Clear` removes it. An effect
/// that is not modeled can only be set where the slide has it already, and stays as it is.
#[derive(Clone, Debug, PartialEq)]
pub enum TransitionWrite {
    Set(Box<SlideTransition>),
    Clear,
}

impl TransitionWrite {
    fn apply(&self, root: &mut XmlElement, part_path: &str) -> Result<(), PptxError> {
        let transition = match self {
            Self::Set(transition) => Some(transition.as_ref()),
            Self::Clear => None,
        };
        if transition.is_some() && crate::transition::parse_transition(root).as_ref() == transition
        {
            return Ok(());
        }
        known_effect(transition, part_path)?;
        crate::transition::write_transition(root, transition);
        Ok(())
    }
}

fn known_effect(transition: Option<&SlideTransition>, part_path: &str) -> Result<(), PptxError> {
    match transition.map(|transition| &transition.effect) {
        Some(crate::TransitionEffect::Other { name }) => Err(write_error(
            part_path,
            format!("the transition effect {name:?} can only be kept, not written"),
        )),
        _ => Ok(()),
    }
}

pub enum ShapeWrite {
    /// Keep the source shape element untouched. `source_index` counts shape
    /// elements at the same nesting level, in document order.
    Keep {
        source_index: usize,
    },
    Patch {
        source_index: usize,
        patch: Box<ShapePatch>,
    },
    /// A source shape that leaves its level. `source_path` holds its ordinal at
    /// each level, from the slide's shape tree down.
    Move {
        source_path: Vec<usize>,
        patch: Box<ShapePatch>,
    },
    Add(Box<ShapeAdd>),
    Group(Box<GroupAdd>),
}

/// A new group. Its shapes keep their place in the child rectangle, which is
/// drawn at the group's own.
pub struct GroupAdd {
    pub name: String,
    pub title: Option<String>,
    pub description: Option<String>,
    pub hidden: bool,
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
    pub rotation_deg: f64,
    pub flip_h: bool,
    pub flip_v: bool,
    pub child_x: i64,
    pub child_y: i64,
    pub child_width: i64,
    pub child_height: i64,
    pub children: Vec<ShapeWrite>,
}

#[derive(Default)]
pub struct ShapePatch {
    pub placeholder: Option<crate::Placeholder>,
    /// The halves the edit changed. Transform pieces the source already
    /// spells out and the edit did not touch are left as they are.
    pub offset: Option<(i64, i64)>,
    pub extent: Option<(i64, i64)>,
    /// Clockwise degrees, when the edit changed them.
    pub rotation_deg: Option<f64>,
    /// Fills in transform pieces the source never spelled out.
    pub inherited: Option<InheritedTransform>,
    /// The source spells out no transform of its own, so `inherited` also
    /// sets the rotation and flips of an `a:xfrm` it already has.
    pub materializes: bool,
    pub fill: Option<ShapeFill>,
    /// A default outline clears the stroke.
    pub outline: Option<ShapeOutline>,
    pub adjust_values: Option<BTreeMap<String, f64>>,
    pub table_structure: Option<TableStructure>,
    pub texts: Vec<TextWrite>,
    #[doc(hidden)]
    pub link_text_colors: Vec<(TextTarget, Vec<Vec<LinkTextColor>>)>,
    /// Non-empty only when a group's child list must be rebuilt.
    pub children: Vec<ShapeWrite>,
    /// Horizontal and vertical, when the edit changed one of them.
    pub flips: Option<(bool, bool)>,
}

/// The transform a shape inherits from its layout or master placeholder.
#[derive(Clone, Copy)]
pub struct InheritedTransform {
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
    pub rotation_deg: f64,
    pub flip_horizontal: bool,
    pub flip_vertical: bool,
}

#[derive(
    Clone, Debug, PartialEq, serde::Serialize, serde::Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TableStructure {
    pub generation: String,
    pub story_keys: Vec<String>,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWholes")]
    pub grid: Vec<i64>,
    pub columns: Vec<usize>,
    pub copied_columns: Vec<bool>,
    pub rows: Vec<TableRowSource>,
}

#[derive(
    Clone, Debug, PartialEq, serde::Serialize, serde::Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TableRowSource {
    pub source_row: usize,
    pub copied: bool,
    pub copied_cells: Vec<bool>,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub height: i64,
    pub cells: Vec<[usize; 2]>,
}

pub struct TextWrite {
    pub target: TextTarget,
    pub autofit: Option<TextAutofit>,
    pub paragraphs: Vec<ParagraphWrite>,
}

#[derive(PartialEq, Eq, Hash)]
pub enum TextTarget {
    Body,
    TableCell { row: usize, cell: usize },
}

/// Linked text of a line.
#[derive(Clone)]
pub struct LinkTextColor {
    /// UTF-8 byte range within the paragraph.
    pub range: Range<usize>,
    pub relationship_id: Option<String>,
    pub action: Option<String>,
    /// The linked text keeps its own colour.
    pub keeps_color: bool,
}

impl LinkTextColor {
    pub fn ranges<'a>(
        colors: &'a [Self],
        start: usize,
        text: &'a str,
        run: &'a RunProperties,
    ) -> impl Iterator<Item = Range<usize>> + 'a {
        let first = colors.partition_point(|c| c.range.end <= start);
        colors[first..]
            .iter()
            .take_while(move |c| c.range.start < start + text.len())
            .filter(move |c| {
                c.keeps_color
                    && run.hyperlink_text_color == Some(false)
                    && run.hyperlink_relationship_id == c.relationship_id
                    && run.hyperlink_action == c.action
            })
            .filter_map(move |c| {
                let from = c.range.start.saturating_sub(start);
                let to = c.range.end.saturating_sub(start).min(text.len());
                (from < to && text.get(from..to).is_some()).then_some(from..to)
            })
    }
}

pub struct ParagraphWrite {
    /// Index of the paragraph in the source text body, when it survives.
    pub source_index: Option<usize>,
    pub source_paragraphs: Vec<Option<String>>,
    pub preserved_xml: Option<String>,
    /// `false` keeps the source paragraph verbatim.
    pub rebuild: bool,
    pub properties_changed: bool,
    pub alignment: Option<String>,
    pub level: u32,
    pub bullet: Option<Bullet>,
    /// Replaces the paragraph's `marL`, in EMU.
    pub margin_left: Option<i64>,
    /// Replaces the paragraph's `indent`, in EMU.
    pub indent: Option<i64>,
    pub runs: Vec<RunWrite>,
}

pub struct RunWrite {
    pub text: String,
    pub properties: RunProperties,
}

pub struct ShapeAdd {
    pub name: String,
    pub geometry: String,
    pub text_box: bool,
    pub connector: bool,
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
    pub rotation_deg: f64,
    pub flip_h: bool,
    pub flip_v: bool,
    pub adjust_values: BTreeMap<String, f64>,
    pub fill: Option<ShapeFill>,
    pub outline: Option<ShapeOutline>,
    pub placeholder: Option<crate::Placeholder>,
    pub text_anchor: Option<String>,
    pub autofit: Option<TextAutofit>,
    pub inset_left: Option<i64>,
    pub inset_top: Option<i64>,
    pub inset_right: Option<i64>,
    pub inset_bottom: Option<i64>,
    pub paragraphs: Option<Vec<ParagraphWrite>>,
    /// A picture instead of an autoshape; mints its own media part and relationship.
    pub picture: Option<PictureAdd>,
    /// A table instead of an autoshape.
    pub table: Option<TableAdd>,
}

/// A new `a:tbl`; every row holds one cell per grid column.
pub struct TableAdd {
    pub grid: Vec<i64>,
    pub properties: TableProperties,
    pub rows: Vec<TableRowAdd>,
}

pub struct TableRowAdd {
    pub height: i64,
    /// The paragraphs of each cell.
    pub cells: Vec<Vec<ParagraphWrite>>,
}

pub struct PictureAdd {
    pub media_bytes: Vec<u8>,
    pub content_type: String,
}

/// Writes the package with `deck` applied. Slides marked [`SlideWrite::Keep`]
/// and every non-slide part keep their exact source bytes.
pub fn write_pptx_with_edits(
    package: &PptxPackage,
    deck: &DeckWrite,
) -> Result<Vec<u8>, PptxError> {
    write_deck(package, deck, None)
}

#[doc(hidden)]
pub fn write_pptx_with_edits_reusing(
    package: &PptxPackage,
    deck: &DeckWrite,
    added: &mut Vec<u8>,
) -> Result<Vec<u8>, PptxError> {
    write_deck(package, deck, Some(added))
}

fn write_deck(
    package: &PptxPackage,
    deck: &DeckWrite,
    added: Option<&mut Vec<u8>>,
) -> Result<Vec<u8>, PptxError> {
    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);

    let final_paths: HashSet<&str> = deck
        .slides
        .iter()
        .filter_map(|slide| match slide {
            SlideWrite::Keep { part_path } | SlideWrite::Patch { part_path, .. } => {
                Some(part_path.as_str())
            }
            SlideWrite::Add { .. } | SlideWrite::Clone { .. } => None,
        })
        .collect();
    let removed: Vec<&SlideReference> = package
        .presentation
        .slides
        .iter()
        .filter(|reference| !final_paths.contains(reference.part_path.as_str()))
        .collect();

    let mut replacements: HashMap<String, Vec<u8>> = HashMap::new();
    let mut new_parts: Vec<(String, Vec<u8>)> = Vec::new();

    let mut minted = Vec::new();
    let mut next_slide_number = next_slide_number(package);
    let mut minted_slide_id: Option<u32> = None;
    let mut next_relationship = next_relationship_number(package);
    let mut structural = false;
    let mut final_order: Vec<FinalSlide<'_>> = Vec::new();
    let mut minted_by_slide: HashMap<usize, usize> = HashMap::new();
    let mut cloned_dependencies = Vec::new();
    {
        let mut sink = PartSink {
            package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };

        for slide in &deck.slides {
            if let SlideWrite::Patch {
                part_path,
                shapes,
                background,
                layout_part_path,
                hidden,
                transition,
            } = slide
            {
                let bytes = package
                    .part_bytes(part_path)
                    .ok_or_else(|| PptxError::MissingPart(part_path.clone()))?;
                let mut root = parse_xml(bytes, part_path, &mut budget)?;
                let original_root = root.clone();
                let theme =
                    crate::slide_theme(package, Some(part_path), layout_part_path.as_deref());
                patch_slide(
                    &mut root,
                    shapes,
                    background.as_ref(),
                    Some(&theme),
                    part_path,
                    package.shape_elements,
                    &mut sink,
                    &mut budget,
                )?;
                if (layout_part_path.is_some()
                    || hidden.is_some()
                    || has_placeholder_patch(shapes)
                    || transition.is_some())
                    && background.is_none()
                    && only_placeholder_edits(shapes)
                {
                    root.attributes.clone_from(&original_root.attributes);
                }
                if let Some(hidden) = hidden {
                    set_slide_hidden(&mut root, *hidden);
                }
                if let Some(transition) = transition {
                    transition.apply(&mut root, part_path)?;
                }
                if root != original_root {
                    let xml = if layout_part_path.is_some() || has_placeholder_patch(shapes) {
                        crate::attribute_patch::patch_attributes(bytes, &original_root, &root)
                            .or_else(|| {
                                crate::slide_splice::splice_slide(bytes, &original_root, &root)
                            })
                            .unwrap_or_else(|| serialize_xml(&root))
                    } else {
                        crate::slide_splice::splice_slide(bytes, &original_root, &root)
                            .unwrap_or_else(|| serialize_xml(&root))
                    };
                    sink.store(part_path, xml);
                }
                if let Some(layout) = layout_part_path {
                    patch_layout_relationship(&mut sink, part_path, layout, &mut budget)?;
                }
            }
        }

        for (slide_index, slide) in deck.slides.iter().enumerate() {
            match slide {
                SlideWrite::Keep { part_path } | SlideWrite::Patch { part_path, .. } => {
                    let reference = package
                        .presentation
                        .slides
                        .iter()
                        .find(|reference| &reference.part_path == part_path)
                        .ok_or_else(|| write_error(part_path, "not a slide of this deck"))?;
                    final_order.push(FinalSlide::Existing(reference));
                }
                SlideWrite::Add { .. } | SlideWrite::Clone { .. } => {
                    structural = true;
                    let part_path = format!("ppt/slides/slide{next_slide_number}.xml");
                    next_slide_number += 1;
                    let relationship_id = format!("rId{next_relationship}");
                    next_relationship += 1;
                    let slide_id = match minted_slide_id {
                        None => next_slide_id(package)?,
                        Some(previous) => previous
                            .checked_add(1)
                            .filter(|id| *id <= MAX_SLIDE_ID)
                            .ok_or_else(|| {
                                write_error(
                                    &package.presentation.part_path,
                                    "the slide id space is exhausted",
                                )
                            })?,
                    };
                    minted_slide_id = Some(slide_id);
                    match slide {
                        SlideWrite::Clone {
                            part_path: source,
                            shapes,
                            background,
                            layout_part_path,
                            hidden,
                            transition,
                        } => {
                            let bytes = package
                                .part_bytes(source)
                                .ok_or_else(|| PptxError::MissingPart(source.clone()))?;
                            let mut root = parse_xml(bytes, source, &mut budget)?;
                            let source_rels = slide_relationships_path(source);
                            if let Some(bytes) = package.part_bytes(&source_rels) {
                                let mut rels = parse_xml(bytes, &source_rels, &mut budget)?;
                                rels.children.retain(|child| match child {
                                    XmlNode::Element(element) => {
                                        element.attribute("Type").is_none_or(|kind| {
                                            !kind.ends_with("/comments")
                                                && !kind.ends_with("/comment")
                                        })
                                    }
                                    _ => true,
                                });
                                sink.store(
                                    &slide_relationships_path(&part_path),
                                    serialize_xml(&rels),
                                );
                            }
                            cloned_dependencies.extend(
                                package
                                    .relationships
                                    .get(source)
                                    .into_iter()
                                    .flatten()
                                    .filter(|relationship| {
                                        !relationship.has_type("/notesSlide")
                                            && !relationship.has_type("/comments")
                                            && !relationship.has_type("/comment")
                                    })
                                    .filter_map(|relationship| {
                                        relationship.resolved_target.clone()
                                    }),
                            );
                            cloned_dependencies.extend(clone_notes_part(
                                &mut sink,
                                source,
                                &part_path,
                                &mut budget,
                            )?);
                            if let Some(layout) = layout_part_path {
                                patch_layout_relationship(
                                    &mut sink,
                                    &part_path,
                                    layout,
                                    &mut budget,
                                )?;
                            }
                            let theme = crate::slide_theme(
                                package,
                                Some(source),
                                layout_part_path.as_deref(),
                            );
                            patch_slide(
                                &mut root,
                                shapes,
                                background.as_ref(),
                                Some(&theme),
                                &part_path,
                                package.shape_elements,
                                &mut sink,
                                &mut budget,
                            )?;
                            if let Some(hidden) = hidden {
                                set_slide_hidden(&mut root, *hidden);
                            }
                            if let Some(transition) = transition {
                                transition.apply(&mut root, &part_path)?;
                            }
                            sink.store(&part_path, serialize_xml(&root));
                        }
                        SlideWrite::Add {
                            name,
                            layout_part_path,
                            shapes,
                            background,
                            hidden,
                            transition,
                        } => {
                            let layout = layout_part_path
                                .clone()
                                .filter(|path| {
                                    package
                                        .layouts
                                        .iter()
                                        .any(|layout| &layout.part_path == path)
                                })
                                .or_else(|| {
                                    package
                                        .layouts
                                        .first()
                                        .map(|layout| layout.part_path.clone())
                                });
                            if let Some(layout) = &layout {
                                sink.store(
                                    &slide_relationships_path(&part_path),
                                    slide_relationships_xml(&part_path, layout),
                                );
                            }
                            let xml = slide_xml(
                                name.as_deref(),
                                shapes,
                                background.as_deref(),
                                *hidden,
                                transition.as_deref(),
                                &part_path,
                                &mut sink,
                                &mut budget,
                            )?;
                            sink.store(&part_path, xml);
                        }
                        _ => unreachable!(),
                    }
                    minted.push(MintedSlide {
                        part_path,
                        relationship_id,
                        slide_id,
                    });
                    minted_by_slide.insert(slide_index, minted.len() - 1);
                    final_order.push(FinalSlide::Added(minted.len() - 1));
                }
            }
        }
    }
    let original_paths: Vec<&str> = package
        .presentation
        .slides
        .iter()
        .map(|reference| reference.part_path.as_str())
        .collect();
    let kept_paths: Vec<&str> = final_order
        .iter()
        .filter_map(|slide| match slide {
            FinalSlide::Existing(reference) => Some(reference.part_path.as_str()),
            FinalSlide::Added(_) => None,
        })
        .collect();
    structural = structural || kept_paths != original_paths;

    let mut removed_paths = HashSet::new();
    for reference in &removed {
        removed_paths.insert(reference.part_path.clone());
        removed_paths.insert(slide_relationships_path(&reference.part_path));
    }
    let orphans = orphaned_parts(package, &removed, &cloned_dependencies);
    for orphan in &orphans {
        removed_paths.insert(orphan.clone());
        removed_paths.insert(slide_relationships_path(orphan));
    }

    if structural {
        patch_structure(
            package,
            &final_order,
            &minted,
            &removed,
            &orphans,
            &mut replacements,
            &mut budget,
        )?;
    }
    if let Some((width, height)) = deck.slide_size {
        if ![width, height].iter().all(|side| SLIDE_SIDE.contains(side)) {
            return Err(write_error(
                &package.presentation.part_path,
                format!("a slide of {width} by {height} EMU cannot be stored"),
            ));
        }
        let mut sink = PartSink {
            package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        patch_slide_size(
            &mut sink,
            &package.presentation.part_path,
            width,
            height,
            &mut budget,
        )?;
    }
    if let Some(comments) = &deck.comments {
        patch_comment_parts(
            package,
            comments,
            &MintedSlides {
                slides: &minted,
                by_slide_index: &minted_by_slide,
            },
            &mut replacements,
            &mut new_parts,
            &mut removed_paths,
            &mut budget,
        )?;
    }
    if let Some(notes) = &deck.notes {
        patch_notes_parts(
            package,
            notes,
            &MintedSlides {
                slides: &minted,
                by_slide_index: &minted_by_slide,
            },
            &mut replacements,
            &mut new_parts,
            &mut removed_paths,
            &mut budget,
        )?;
    }
    {
        let mut sink = PartSink {
            package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        for slide in &deck.slides {
            if let SlideWrite::Patch {
                part_path,
                layout_part_path: Some(_),
                ..
            } = slide
            {
                let path = slide_relationships_path(part_path);
                if let (Some(source), Some(current)) =
                    (package.part_bytes(&path), sink.current(&path))
                {
                    let before = parse_xml(source, &path, &mut budget)?;
                    let after = parse_xml(&current, &path, &mut budget)?;
                    if after.children.len() >= before.children.len() {
                        let mut retained = after.clone();
                        retained.children.truncate(before.children.len());
                        if let Some(bytes) =
                            crate::attribute_patch::patch_attributes(source, &before, &retained)
                                .and_then(|bytes| {
                                    append_relationships(
                                        bytes,
                                        &after.children[before.children.len()..],
                                    )
                                })
                        {
                            sink.store(&path, bytes);
                        }
                    }
                }
            }
        }
    }
    let mut parts = Vec::with_capacity(package.parts.len() + new_parts.len());
    for part in &package.parts {
        if removed_paths.contains(&part.path) {
            continue;
        }
        match replacements.remove(&part.path) {
            Some(bytes) => parts.push((part.path.clone(), bytes)),
            None => parts.push((part.path.clone(), part.bytes.clone())),
        }
    }
    parts.extend(new_parts);
    let source = package.source_container.as_bytes();
    match added {
        Some(added) => ooxml_opc::rezip_parts_reusing(&parts, source, added),
        None => ooxml_opc::rezip_parts_preserving(&parts, source),
    }
    .map_err(PptxError::Container)
}

struct MintedSlide {
    part_path: String,
    relationship_id: String,
    slide_id: u32,
}

enum FinalSlide<'a> {
    Existing(&'a SlideReference),
    Added(usize),
}

fn write_error(part: &str, message: impl Into<String>) -> PptxError {
    PptxError::Write {
        part: part.to_owned(),
        message: message.into(),
    }
}

fn next_slide_number(package: &PptxPackage) -> usize {
    let paths: HashSet<&str> = package
        .parts
        .iter()
        .map(|part| part.path.as_str())
        .collect();
    let mut number = package
        .parts
        .iter()
        .filter_map(|part| {
            part.path
                .strip_prefix("ppt/slides/slide")?
                .strip_suffix(".xml")?
                .parse::<usize>()
                .ok()
        })
        .max()
        .unwrap_or(0)
        + 1;
    while paths.contains(format!("ppt/slides/slide{number}.xml").as_str())
        || paths.contains(format!("ppt/slides/_rels/slide{number}.xml.rels").as_str())
    {
        number += 1;
    }
    number
}

fn next_slide_id(package: &PptxPackage) -> Result<u32, PptxError> {
    let next = package
        .presentation
        .slides
        .iter()
        .map(|reference| reference.id)
        .max()
        .unwrap_or(0)
        .max(MIN_SLIDE_ID - 1)
        .checked_add(1)
        .filter(|id| *id <= MAX_SLIDE_ID);
    next.ok_or_else(|| {
        write_error(
            &package.presentation.part_path,
            "the slide id space is exhausted",
        )
    })
}

fn next_relationship_number(package: &PptxPackage) -> usize {
    package
        .relationships
        .get(&package.presentation.part_path)
        .into_iter()
        .flatten()
        .filter_map(|relationship| relationship.id.strip_prefix("rId")?.parse::<usize>().ok())
        .max()
        .unwrap_or(0)
        + 1
}

fn slide_relationships_path(part_path: &str) -> String {
    match part_path.rsplit_once('/') {
        Some((directory, name)) => format!("{directory}/_rels/{name}.rels"),
        None => format!("_rels/{part_path}.rels"),
    }
}

/// Parts that were reachable from the package root only through the removed
/// slides (notes slides, media used nowhere else, ...), transitively.
fn orphaned_parts(
    package: &PptxPackage,
    removed: &[&SlideReference],
    cloned_dependencies: &[String],
) -> Vec<String> {
    if removed.is_empty() {
        return Vec::new();
    }
    let excluded: HashSet<&str> = removed
        .iter()
        .map(|reference| reference.part_path.as_str())
        .collect();
    let before = reachable_parts(package, &HashSet::new(), &[]);
    let after = reachable_parts(package, &excluded, cloned_dependencies);
    before
        .into_iter()
        .filter(|part| !after.contains(part) && !excluded.contains(part.as_str()))
        .collect()
}

fn reachable_parts(
    package: &PptxPackage,
    excluded: &HashSet<&str>,
    roots: &[String],
) -> HashSet<String> {
    let mut reachable: HashSet<String> = roots
        .iter()
        .filter(|part| !excluded.contains(part.as_str()))
        .cloned()
        .collect();
    let mut queue: Vec<String> = reachable.iter().cloned().collect();
    queue.push(String::new());
    while let Some(source) = queue.pop() {
        for relationship in package.relationships.get(&source).into_iter().flatten() {
            let Some(target) = &relationship.resolved_target else {
                continue;
            };
            if excluded.contains(target.as_str()) {
                continue;
            }
            if reachable.insert(target.clone()) {
                queue.push(target.clone());
            }
        }
    }
    reachable
}

fn relative_target(from_part: &str, to_part: &str) -> String {
    let from: Vec<&str> = from_part.split('/').collect();
    let to: Vec<&str> = to_part.split('/').collect();
    let from_directory = &from[..from.len().saturating_sub(1)];
    let to_directory = &to[..to.len().saturating_sub(1)];
    let shared = from_directory
        .iter()
        .zip(to_directory)
        .take_while(|(a, b)| a == b)
        .count();
    let mut segments: Vec<String> = vec!["..".to_owned(); from_directory.len() - shared];
    segments.extend(to[shared..].iter().map(|segment| (*segment).to_owned()));
    segments.join("/")
}

// --- structural parts -------------------------------------------------------

fn patch_structure(
    package: &PptxPackage,
    final_order: &[FinalSlide<'_>],
    minted: &[MintedSlide],
    removed: &[&SlideReference],
    orphans: &[String],
    replacements: &mut HashMap<String, Vec<u8>>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let presentation_path = package.presentation.part_path.as_str();
    let bytes = package
        .part_bytes(presentation_path)
        .ok_or_else(|| PptxError::MissingPart(presentation_path.to_owned()))?;
    let mut root = parse_xml(bytes, presentation_path, budget)?;
    patch_slide_id_list(&mut root, final_order, minted, presentation_path)?;
    prune_slide_references(&mut root, removed);
    replacements.insert(presentation_path.to_owned(), serialize_xml(&root));

    let relationships_path = slide_relationships_path(presentation_path);
    let bytes = package
        .part_bytes(&relationships_path)
        .ok_or_else(|| PptxError::MissingPart(relationships_path.clone()))?;
    let mut root = parse_xml(bytes, &relationships_path, budget)?;
    let removed_ids: HashSet<&str> = removed
        .iter()
        .map(|reference| reference.relationship_id.as_str())
        .collect();
    root.children.retain(|child| match child {
        XmlNode::Element(element) if element.local_name() == "Relationship" => element
            .attribute("Id")
            .is_none_or(|id| !removed_ids.contains(id)),
        _ => true,
    });
    for slide in minted {
        root.children.push(XmlNode::Element(
            XmlElement::new("Relationship")
                .with_attribute("Id", slide.relationship_id.clone())
                .with_attribute("Type", SLIDE_RELATIONSHIP_TYPE)
                .with_attribute(
                    "Target",
                    relative_target(presentation_path, &slide.part_path),
                ),
        ));
    }
    replacements.insert(relationships_path, serialize_xml(&root));

    let content_types_path = "[Content_Types].xml";
    let bytes = match replacements.get(content_types_path) {
        Some(bytes) => bytes.clone(),
        None => package
            .part_bytes(content_types_path)
            .ok_or_else(|| PptxError::MissingPart(content_types_path.to_owned()))?
            .to_vec(),
    };
    let mut root = parse_xml(&bytes, content_types_path, budget)?;
    let removed_names: HashSet<String> = removed
        .iter()
        .map(|reference| format!("/{}", reference.part_path))
        .chain(orphans.iter().map(|orphan| format!("/{orphan}")))
        .collect();
    root.children.retain(|child| match child {
        XmlNode::Element(element) if element.local_name() == "Override" => element
            .attribute("PartName")
            .is_none_or(|name| !removed_names.contains(name)),
        _ => true,
    });
    for slide in minted {
        root.children.push(XmlNode::Element(
            XmlElement::new("Override")
                .with_attribute("PartName", format!("/{}", slide.part_path))
                .with_attribute("ContentType", SLIDE_CONTENT_TYPE),
        ));
    }
    replacements.insert(content_types_path.to_owned(), serialize_xml(&root));
    Ok(())
}

const PACKAGE_RELATIONSHIPS_NS: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships";

struct MintedSlides<'a> {
    slides: &'a [MintedSlide],
    by_slide_index: &'a HashMap<usize, usize>,
}

impl MintedSlides<'_> {
    fn get(&self, slide_index: usize) -> Option<&MintedSlide> {
        self.by_slide_index
            .get(&slide_index)
            .and_then(|at| self.slides.get(*at))
    }
}

fn patch_comment_parts(
    package: &PptxPackage,
    write: &CommentsWrite,
    minted: &MintedSlides<'_>,
    replacements: &mut HashMap<String, Vec<u8>>,
    new_parts: &mut Vec<(String, Vec<u8>)>,
    removed_paths: &mut HashSet<String>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let mut taken: HashSet<String> = package
        .parts
        .iter()
        .map(|part| part.path.clone())
        .chain(
            package
                .relationships
                .values()
                .flatten()
                .filter(|relationship| relationship.is_type(write.comments_relationship_type()))
                .filter_map(|relationship| relationship.resolved_target.clone()),
        )
        .collect();

    let mut sink = PartSink {
        package,
        replacements,
        new_parts,
    };
    let mut shown: BTreeMap<String, HashSet<String>> = BTreeMap::new();
    for slide in &package.presentation.slides {
        if removed_paths.contains(&slide.part_path) {
            continue;
        }
        if let Some(part_path) = existing_comment_part(package, &slide.part_path, write) {
            let slides = shown.entry(part_path).or_default();
            slides.insert(slide.part_path.clone());
        }
    }
    shown.retain(|_, slides| slides.len() > 1);
    for (slide, comments) in &write.per_slide {
        let (slide_part_path, slide_id) = match slide {
            CommentSlide::Existing(part_path) => {
                let reference = package
                    .presentation
                    .slides
                    .iter()
                    .find(|reference| &reference.part_path == part_path)
                    .ok_or_else(|| write_error(part_path, "not a slide of this deck"))?;
                (part_path.clone(), reference.id)
            }
            CommentSlide::Added(index) => {
                let Some(slide) = minted.get(*index) else {
                    continue;
                };
                (slide.part_path.clone(), slide.slide_id)
            }
        };
        let relationships_path = slide_relationships_path(&slide_part_path);
        let mut existing = existing_comment_part(package, &slide_part_path, write);
        // A part that other slides show too stays as it was: this slide gets one of its own.
        let shared = existing.take_if(|part_path| {
            let slides = shown.get_mut(part_path);
            slides
                .map(|slides| slides.remove(&slide_part_path))
                .is_some()
        });

        if comments.is_empty() {
            let slide_had_comments = existing.is_some() || shared.is_some();
            if let Some(part_path) = existing {
                removed_paths.insert(slide_relationships_path(&part_path));
                removed_paths.insert(part_path.clone());
                sink.forget(&part_path);
                remove_content_type_override(&mut sink, &part_path, budget)?;
            }
            if slide_had_comments {
                remove_relationship(
                    &mut sink,
                    &relationships_path,
                    write.comments_relationship_type(),
                    budget,
                )?;
            }
            continue;
        }

        let is_existing = existing.is_some();
        let part_path = match existing {
            Some(part_path) => part_path,
            None => mint_comment_part_path(write, &slide_part_path, &mut taken),
        };
        removed_paths.remove(&part_path);
        let sources = comments
            .iter()
            .filter_map(|comment| comment.source.as_ref())
            .map(|(slide, _)| slide.as_str());
        let template = shared
            .iter()
            .map(|_| slide_part_path.as_str())
            .chain(sources)
            .find_map(|slide| {
                let path = existing_comment_part(package, slide, write)?;
                Some((package.part_bytes(&path)?, slide, path))
            });
        let bytes = match (sink.current(&part_path), template) {
            (Some(bytes), _) => crate::comment_patch::patch_comments_xml(
                &bytes,
                &part_path,
                write,
                comments,
                slide_id,
                crate::comment_patch::Origin {
                    slide: &slide_part_path,
                    own: true,
                    copying: false,
                    place: 0,
                },
                budget,
            )?,
            (None, Some((bytes, slide, source))) => {
                copy_relationships(&mut sink, &source, &part_path, removed_paths, budget)?;
                crate::comment_patch::patch_comments_xml(
                    bytes,
                    &part_path,
                    write,
                    comments,
                    slide_id,
                    crate::comment_patch::Origin {
                        slide,
                        own: slide == slide_part_path,
                        copying: true,
                        place: 0,
                    },
                    budget,
                )?
            }
            (None, None) => comments_xml(write, comments, slide_id),
        };
        sink.store(&part_path, bytes);
        if !is_existing {
            set_content_type_override(
                &mut sink,
                &part_path,
                write.comments_content_type(),
                budget,
            )?;
            set_relationship(
                &mut sink,
                &relationships_path,
                write.comments_relationship_type(),
                &relative_target(&slide_part_path, &part_path),
                budget,
            )?;
        }
    }

    for (part_path, _) in shown.into_iter().filter(|(_, slides)| slides.is_empty()) {
        remove_content_type_override(&mut sink, &part_path, budget)?;
        removed_paths.insert(slide_relationships_path(&part_path));
        removed_paths.insert(part_path);
    }

    let presentation_relationships = slide_relationships_path(&package.presentation.part_path);
    let authors_path = existing_authors_part(package, write)
        .unwrap_or_else(|| write.authors_part_path().to_owned());
    if write.authors.is_empty() {
        removed_paths.insert(authors_path.clone());
        sink.forget(&authors_path);
        remove_content_type_override(&mut sink, &authors_path, budget)?;
        remove_relationship(
            &mut sink,
            &presentation_relationships,
            write.authors_relationship_type(),
            budget,
        )?;
    } else {
        removed_paths.remove(&authors_path);
        let existing = sink.current(&authors_path);
        let bytes = match &existing {
            Some(bytes) => {
                crate::comment_patch::patch_authors_xml(bytes, &authors_path, write, budget)?
            }
            None => authors_xml(write),
        };
        sink.store(&authors_path, bytes);
        if existing.is_none() {
            set_content_type_override(
                &mut sink,
                &authors_path,
                write.authors_content_type(),
                budget,
            )?;
            set_relationship(
                &mut sink,
                &presentation_relationships,
                write.authors_relationship_type(),
                &relative_target(&package.presentation.part_path, &authors_path),
                budget,
            )?;
        }
    }

    if package.comment_flavor != Some(write.flavor) {
        drop_other_flavor(package, write, &mut sink, removed_paths, budget)?;
    }
    Ok(())
}

/// Gives the part `copy` the relationships of the part `source`, except those to removed parts.
fn copy_relationships(
    sink: &mut PartSink<'_>,
    source: &str,
    copy: &str,
    removed_paths: &HashSet<String>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let source_path = slide_relationships_path(source);
    let Some(bytes) = sink.package.part_bytes(&source_path) else {
        return Ok(());
    };
    let mut root = parse_xml(bytes, &source_path, budget)?;
    for mut child in std::mem::take(&mut root.children) {
        if let XmlNode::Element(element) = &mut child
            && element.attribute("TargetMode") != Some("External")
            && let Some(target) = element.attribute("Target")
        {
            let target = crate::relationships::resolve_target(source, target)?;
            if removed_paths.contains(&target) {
                continue;
            }
            element.set_attribute("Target", relative_target(copy, &target));
        }
        root.children.push(child);
    }
    sink.store(&slide_relationships_path(copy), serialize_xml(&root));
    Ok(())
}

fn clone_notes_part(
    sink: &mut PartSink<'_>,
    source_slide: &str,
    copy_slide: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<Vec<String>, PptxError> {
    let Some(source_notes) = existing_notes_part(sink.package, source_slide) else {
        return Ok(Vec::new());
    };
    let mut taken = sink
        .package
        .parts
        .iter()
        .map(|part| part.path.clone())
        .chain(sink.new_parts.iter().map(|(path, _)| path.clone()))
        .chain(
            sink.package
                .relationships
                .values()
                .flatten()
                .filter_map(|relationship| relationship.resolved_target.clone()),
        )
        .collect();
    let copy_notes = mint_notes_part_path(copy_slide, &mut taken);
    let bytes = sink
        .package
        .part_bytes(&source_notes)
        .ok_or_else(|| PptxError::MissingPart(source_notes.clone()))?
        .to_vec();
    sink.store(&copy_notes, bytes);
    set_content_type_override(sink, &copy_notes, crate::notes::CT_NOTES_SLIDE, budget)?;
    set_relationship(
        sink,
        &slide_relationships_path(copy_slide),
        NOTES_SLIDE_RELATIONSHIP_TYPE,
        &relative_target(copy_slide, &copy_notes),
        budget,
    )?;
    let source_rels = slide_relationships_path(&source_notes);
    let copy_rels = slide_relationships_path(&copy_notes);
    let mut dependencies = Vec::new();
    if let Some(bytes) = sink.package.part_bytes(&source_rels) {
        let mut root = parse_xml(bytes, &source_rels, budget)?;
        root.children.retain(|child| match child {
            XmlNode::Element(element) => element
                .attribute("Type")
                .is_none_or(|kind| !kind.ends_with("/comments") && !kind.ends_with("/comment")),
            _ => true,
        });
        for child in &mut root.children {
            let XmlNode::Element(element) = child else {
                continue;
            };
            if element.local_name() != "Relationship"
                || element.attribute("TargetMode") == Some("External")
            {
                continue;
            }
            let target = if element
                .attribute("Type")
                .is_some_and(|kind| kind.ends_with("/slide"))
            {
                copy_slide.to_owned()
            } else if let Some(target) = element.attribute("Target") {
                let target = crate::relationships::resolve_target(&source_notes, target)?;
                dependencies.push(target.clone());
                target
            } else {
                continue;
            };
            element.set_attribute("Target", relative_target(&copy_notes, &target));
        }
        sink.store(&copy_rels, serialize_xml(&root));
    }
    set_relationship(
        sink,
        &copy_rels,
        SLIDE_RELATIONSHIP_TYPE,
        &relative_target(&copy_notes, copy_slide),
        budget,
    )?;
    Ok(dependencies)
}

fn patch_notes_parts(
    package: &PptxPackage,
    write: &NotesWrite,
    minted: &MintedSlides<'_>,
    replacements: &mut HashMap<String, Vec<u8>>,
    new_parts: &mut Vec<(String, Vec<u8>)>,
    removed_paths: &mut HashSet<String>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let mut taken: HashSet<String> = package
        .parts
        .iter()
        .map(|part| part.path.clone())
        .chain(new_parts.iter().map(|(path, _)| path.clone()))
        .chain(
            package
                .relationships
                .values()
                .flatten()
                .filter(|relationship| relationship.is_type(NOTES_SLIDE_RELATIONSHIP_TYPE))
                .filter_map(|relationship| relationship.resolved_target.clone()),
        )
        .collect();

    let mut sink = PartSink {
        package,
        replacements,
        new_parts,
    };
    for (slide, text) in &write.per_slide {
        let slide_part_path = match slide {
            CommentSlide::Existing(part_path) => part_path.clone(),
            CommentSlide::Added(index) => {
                let Some(slide) = minted.get(*index) else {
                    continue;
                };
                slide.part_path.clone()
            }
        };
        let relationships_path = slide_relationships_path(&slide_part_path);
        let existing = sink
            .current(&relationships_path)
            .map(|bytes| {
                crate::relationships::parse_relationships(
                    &bytes,
                    &relationships_path,
                    &slide_part_path,
                    budget,
                )
            })
            .transpose()?
            .and_then(|relationships| crate::notes::slide_notes_part(&relationships));

        if text.is_empty() && existing.is_none() {
            continue;
        }

        let is_existing = existing.is_some();
        let part_path = match existing {
            Some(part_path) => part_path,
            None => mint_notes_part_path(&slide_part_path, &mut taken),
        };
        removed_paths.remove(&part_path);
        let bytes = match sink.current(&part_path) {
            Some(bytes) => crate::notes::patch_notes_xml(&bytes, &part_path, text, budget)?,
            None => crate::notes::notes_slide_xml(text),
        };
        sink.store(&part_path, bytes);
        if !is_existing {
            set_content_type_override(&mut sink, &part_path, crate::notes::CT_NOTES_SLIDE, budget)?;
            set_relationship(
                &mut sink,
                &relationships_path,
                NOTES_SLIDE_RELATIONSHIP_TYPE,
                &relative_target(&slide_part_path, &part_path),
                budget,
            )?;
            let notes_relationships = slide_relationships_path(&part_path);
            set_relationship(
                &mut sink,
                &notes_relationships,
                SLIDE_RELATIONSHIP_TYPE,
                &relative_target(&part_path, &slide_part_path),
                budget,
            )?;
            if let Some(master) = package
                .relationships
                .get(&package.presentation.part_path)
                .into_iter()
                .flatten()
                .find(|relationship| relationship.has_type("/notesMaster"))
                .and_then(|relationship| relationship.resolved_target.as_deref())
            {
                set_relationship(
                    &mut sink,
                    &notes_relationships,
                    &format!("{OFFICE_RELATIONSHIPS_NS}/notesMaster"),
                    &relative_target(&part_path, master),
                    budget,
                )?;
            }
        }
    }
    Ok(())
}

fn existing_notes_part(package: &PptxPackage, slide_part_path: &str) -> Option<String> {
    package
        .relationships
        .get(slide_part_path)?
        .iter()
        .find(|relationship| relationship.is_type(NOTES_SLIDE_RELATIONSHIP_TYPE))
        .and_then(|relationship| relationship.resolved_target.clone())
}

fn mint_notes_part_path(slide_part_path: &str, taken: &mut HashSet<String>) -> String {
    let preferred = slide_number(slide_part_path);
    let mut number = preferred;
    loop {
        let candidate = format!("ppt/notesSlides/notesSlide{number}.xml");
        if taken.insert(candidate.clone()) {
            return candidate;
        }
        number += 1;
    }
}

fn mint_comment_part_path(
    write: &CommentsWrite,
    slide_part_path: &str,
    taken: &mut HashSet<String>,
) -> String {
    let preferred = slide_number(slide_part_path);
    let mut number = preferred;
    loop {
        let candidate = write.comments_part_path(number);
        if taken.insert(candidate.clone()) {
            return candidate;
        }
        number += 1;
    }
}

fn drop_other_flavor(
    package: &PptxPackage,
    write: &CommentsWrite,
    sink: &mut PartSink<'_>,
    removed_paths: &mut HashSet<String>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let other = CommentsWrite {
        flavor: match write.flavor {
            CommentFlavor::Legacy => CommentFlavor::Modern,
            CommentFlavor::Modern => CommentFlavor::Legacy,
        },
        authors: Vec::new(),
        per_slide: Vec::new(),
    };
    for reference in &package.presentation.slides {
        let Some(part_path) = existing_comment_part(package, &reference.part_path, &other) else {
            continue;
        };
        removed_paths.insert(part_path.clone());
        sink.forget(&part_path);
        remove_content_type_override(sink, &part_path, budget)?;
        remove_relationship(
            sink,
            &slide_relationships_path(&reference.part_path),
            other.comments_relationship_type(),
            budget,
        )?;
    }
    let authors_path = existing_authors_part(package, &other)
        .unwrap_or_else(|| other.authors_part_path().to_owned());
    if package.part_bytes(&authors_path).is_some() {
        removed_paths.insert(authors_path.clone());
        sink.forget(&authors_path);
        remove_content_type_override(sink, &authors_path, budget)?;
        remove_relationship(
            sink,
            &slide_relationships_path(&package.presentation.part_path),
            other.authors_relationship_type(),
            budget,
        )?;
    }
    Ok(())
}

fn existing_authors_part(package: &PptxPackage, write: &CommentsWrite) -> Option<String> {
    package
        .relationships
        .get(&package.presentation.part_path)?
        .iter()
        .find(|relationship| relationship.is_type(write.authors_relationship_type()))
        .and_then(|relationship| relationship.resolved_target.clone())
}

fn existing_comment_part(
    package: &PptxPackage,
    slide_part_path: &str,
    write: &CommentsWrite,
) -> Option<String> {
    package
        .relationships
        .get(slide_part_path)?
        .iter()
        .find(|relationship| relationship.is_type(write.comments_relationship_type()))
        .and_then(|relationship| relationship.resolved_target.clone())
}

fn slide_number(slide_part_path: &str) -> usize {
    slide_part_path
        .rsplit_once("/slide")
        .and_then(|(_, tail)| tail.strip_suffix(".xml"))
        .and_then(|digits| digits.parse().ok())
        .unwrap_or(1)
}

struct PartSink<'a> {
    package: &'a PptxPackage,
    replacements: &'a mut HashMap<String, Vec<u8>>,
    new_parts: &'a mut Vec<(String, Vec<u8>)>,
}

impl PartSink<'_> {
    fn current(&self, path: &str) -> Option<Vec<u8>> {
        if let Some(bytes) = self.replacements.get(path) {
            return Some(bytes.clone());
        }
        if let Some((_, bytes)) = self.new_parts.iter().find(|(name, _)| name == path) {
            return Some(bytes.clone());
        }
        self.package.part_bytes(path).map(<[u8]>::to_vec)
    }

    fn store(&mut self, path: &str, bytes: Vec<u8>) {
        if self.package.part_bytes(path).is_some() {
            self.replacements.insert(path.to_owned(), bytes);
            return;
        }
        match self.new_parts.iter_mut().find(|(name, _)| name == path) {
            Some((_, existing)) => *existing = bytes,
            None => self.new_parts.push((path.to_owned(), bytes)),
        }
    }

    fn forget(&mut self, path: &str) {
        self.replacements.remove(path);
        self.new_parts.retain(|(name, _)| name != path);
    }
}

fn append_relationships(bytes: Vec<u8>, children: &[XmlNode]) -> Option<Vec<u8>> {
    if children.is_empty() {
        return Some(bytes);
    }
    let mut additions = Vec::new();
    for child in children {
        let XmlNode::Element(child) = child else {
            return None;
        };
        additions.extend(serialize_xml_fragment(child));
    }
    let mut events = PlacedEvents::new(&bytes);
    let mut depth = 0;
    loop {
        let (event, place) = events.read().ok()?;
        match event {
            quick_xml::events::Event::Start(_) => depth += 1,
            quick_xml::events::Event::End(_) => {
                depth -= 1;
                if depth == 0 {
                    let mut output = bytes[..place.start].to_vec();
                    output.extend(additions);
                    output.extend_from_slice(&bytes[place.start..]);
                    return Some(output);
                }
            }
            quick_xml::events::Event::Eof => return None,
            _ => {}
        }
    }
}

fn only_placeholder_edits(shapes: &[ShapeWrite]) -> bool {
    shapes.iter().all(|shape| match shape {
        ShapeWrite::Keep { .. } => true,
        ShapeWrite::Patch { patch, .. } => {
            patch.offset.is_none()
                && patch.extent.is_none()
                && patch.rotation_deg.is_none()
                && patch.flips.is_none()
                && patch.inherited.is_none()
                && !patch.materializes
                && patch.fill.is_none()
                && patch.outline.is_none()
                && patch.adjust_values.is_none()
                && patch.table_structure.is_none()
                && patch.texts.is_empty()
                && patch.link_text_colors.is_empty()
                && only_placeholder_edits(&patch.children)
        }
        ShapeWrite::Move { .. } | ShapeWrite::Add(_) | ShapeWrite::Group(_) => false,
    })
}

fn has_placeholder_patch(shapes: &[ShapeWrite]) -> bool {
    shapes.iter().any(|shape| {
        matches!(shape, ShapeWrite::Patch { patch, .. }
        if patch.placeholder.is_some() || has_placeholder_patch(&patch.children))
    })
}

fn is_slide_layout_relationship(element: &XmlElement) -> bool {
    element.local_name() == "Relationship"
        && matches!(
            element.attribute("Type"),
            Some(SLIDE_LAYOUT_RELATIONSHIP_TYPE | STRICT_SLIDE_LAYOUT_RELATIONSHIP_TYPE)
        )
}

fn patch_layout_relationship(
    sink: &mut PartSink<'_>,
    slide: &str,
    layout: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let path = slide_relationships_path(slide);
    let bytes = sink
        .current(&path)
        .ok_or_else(|| PptxError::InvalidSlideLayoutRelationships {
            part: slide.to_owned(),
            count: 0,
        })?;
    let mut root = parse_xml(&bytes, &path, budget)?;
    let before = root.clone();
    let count = root
        .child_elements()
        .filter(|element| is_slide_layout_relationship(element))
        .count();
    if count != 1 {
        return Err(PptxError::InvalidSlideLayoutRelationships {
            part: slide.to_owned(),
            count,
        });
    }
    for child in &mut root.children {
        if let XmlNode::Element(element) = child
            && is_slide_layout_relationship(element)
        {
            element.set_attribute("Target", relative_target(slide, layout));
        }
    }
    let output = crate::attribute_patch::patch_attributes(&bytes, &before, &root)
        .ok_or_else(|| write_error(&path, "could not patch slide layout relationship"))?;
    sink.store(&path, output);
    Ok(())
}

fn set_relationship(
    sink: &mut PartSink<'_>,
    relationships_path: &str,
    relationship_type: &str,
    target: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let mut root = match sink.current(relationships_path) {
        Some(bytes) => parse_xml(&bytes, relationships_path, budget)?,
        None => XmlElement::new("Relationships").with_attribute("xmlns", PACKAGE_RELATIONSHIPS_NS),
    };
    let existing = root.children.iter_mut().find_map(|child| match child {
        XmlNode::Element(element)
            if element.local_name() == "Relationship"
                && element.attribute("Type") == Some(relationship_type) =>
        {
            Some(element)
        }
        _ => None,
    });
    match existing {
        Some(element) => element.set_attribute("Target", target),
        None => {
            let id = format!("rId{}", max_relationship_id(&root) + 1);
            root.children.push(XmlNode::Element(
                XmlElement::new("Relationship")
                    .with_attribute("Id", id)
                    .with_attribute("Type", relationship_type)
                    .with_attribute("Target", target),
            ));
        }
    }
    sink.store(relationships_path, serialize_xml(&root));
    Ok(())
}

fn remove_relationship(
    sink: &mut PartSink<'_>,
    relationships_path: &str,
    relationship_type: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let Some(bytes) = sink.current(relationships_path) else {
        return Ok(());
    };
    let mut root = parse_xml(&bytes, relationships_path, budget)?;
    root.children.retain(|child| match child {
        XmlNode::Element(element) if element.local_name() == "Relationship" => {
            element.attribute("Type") != Some(relationship_type)
        }
        _ => true,
    });
    sink.store(relationships_path, serialize_xml(&root));
    Ok(())
}

fn max_relationship_id(root: &XmlElement) -> usize {
    root.children_named("Relationship")
        .filter_map(|element| element.attribute("Id"))
        .filter_map(|id| id.strip_prefix("rId"))
        .filter_map(|number| number.parse::<usize>().ok())
        .max()
        .unwrap_or(0)
}

fn set_content_type_override(
    sink: &mut PartSink<'_>,
    part_path: &str,
    content_type: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let path = "[Content_Types].xml";
    let bytes = sink
        .current(path)
        .ok_or_else(|| PptxError::MissingPart(path.to_owned()))?;
    let mut root = parse_xml(&bytes, path, budget)?;
    let prefix = root.name.rsplit_once(':').map_or("", |(prefix, _)| prefix);
    let override_name = qualified(prefix, "Override");
    let name = format!("/{part_path}");
    let existing = root.children.iter_mut().find_map(|child| match child {
        XmlNode::Element(element)
            if element.local_name() == "Override"
                && element.attribute("PartName") == Some(name.as_str()) =>
        {
            Some(element)
        }
        _ => None,
    });
    match existing {
        Some(element) => element.set_attribute("ContentType", content_type),
        None => root.children.push(XmlNode::Element(
            XmlElement::new(override_name)
                .with_attribute("PartName", name)
                .with_attribute("ContentType", content_type),
        )),
    }
    sink.store(path, serialize_xml(&root));
    Ok(())
}

fn remove_content_type_override(
    sink: &mut PartSink<'_>,
    part_path: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let path = "[Content_Types].xml";
    let Some(bytes) = sink.current(path) else {
        return Ok(());
    };
    let mut root = parse_xml(&bytes, path, budget)?;
    let name = format!("/{part_path}");
    root.children.retain(|child| match child {
        XmlNode::Element(element) if element.local_name() == "Override" => {
            element.attribute("PartName") != Some(name.as_str())
        }
        _ => true,
    });
    sink.store(path, serialize_xml(&root));
    Ok(())
}

/// Drops references to removed slides from custom shows (`r:id`) and
/// section lists (`p14:sldId` inside `extLst`).
fn prune_slide_references(root: &mut XmlElement, removed: &[&SlideReference]) {
    if removed.is_empty() {
        return;
    }
    let removed_relationship_ids: HashSet<&str> = removed
        .iter()
        .map(|reference| reference.relationship_id.as_str())
        .collect();
    let removed_slide_ids: HashSet<String> = removed
        .iter()
        .map(|reference| reference.id.to_string())
        .collect();
    for child in root.children.iter_mut() {
        let XmlNode::Element(element) = child else {
            continue;
        };
        match element.local_name() {
            "custShowLst" => remove_matching_descendants(element, &|candidate| {
                candidate.local_name() == "sld"
                    && candidate.attributes.iter().any(|(key, value)| {
                        key.ends_with(":id") && removed_relationship_ids.contains(value.as_str())
                    })
            }),
            "extLst" => remove_matching_descendants(element, &|candidate| {
                candidate.local_name() == "sldId"
                    && candidate
                        .attribute("id")
                        .is_some_and(|id| removed_slide_ids.contains(id))
            }),
            _ => {}
        }
    }
}

fn remove_matching_descendants(element: &mut XmlElement, matches: &dyn Fn(&XmlElement) -> bool) {
    element.children.retain(|child| match child {
        XmlNode::Element(candidate) => !matches(candidate),
        _ => true,
    });
    for child in element.children.iter_mut() {
        if let XmlNode::Element(child) = child {
            remove_matching_descendants(child, matches);
        }
    }
}

/// The shortest and longest side of a slide a PPTX file may store, in EMU.
pub const SLIDE_SIDE: std::ops::RangeInclusive<i64> = 914_400..=51_206_400;

/// Sizes the presentation schema names, in landscape EMU.
const SLIDE_SIZE_TYPES: [(i64, i64, &str); 10] = [
    (9_144_000, 6_858_000, "screen4x3"),
    (9_144_000, 5_143_500, "screen16x9"),
    (9_144_000, 5_715_000, "screen16x10"),
    (9_906_000, 6_858_000, "A4"),
    (12_801_600, 9_601_200, "A3"),
    (10_826_750, 8_120_063, "B4ISO"),
    (7_169_150, 5_376_863, "B5ISO"),
    (12_179_300, 9_134_475, "ledger"),
    (10_287_000, 6_858_000, "35mm"),
    (7_315_200, 914_400, "banner"),
];

fn patch_slide_size(
    sink: &mut PartSink<'_>,
    path: &str,
    width: i64,
    height: i64,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let bytes = sink
        .current(path)
        .ok_or_else(|| PptxError::MissingPart(path.to_owned()))?;
    let before = parse_xml(&bytes, path, budget)?;
    let mut root = before.clone();
    if root.child("sldSz").is_none() {
        let prefix = root
            .name
            .rsplit_once(':')
            .map_or("", |(prefix, _)| prefix)
            .to_owned();
        let position = root
            .children
            .iter()
            .rposition(|child| {
                matches!(child, XmlNode::Element(element) if matches!(
                    element.local_name(),
                    "sldMasterIdLst" | "notesMasterIdLst" | "handoutMasterIdLst" | "sldIdLst"
                ))
            })
            .map_or(0, |index| index + 1);
        let size = XmlElement::new(qualified(&prefix, "sldSz"));
        root.children.insert(position, XmlNode::Element(size));
    }
    let size = root
        .child_mut("sldSz")
        .ok_or_else(|| write_error(path, "missing slide size"))?;
    size.set_attribute("cx", width.to_string());
    size.set_attribute("cy", height.to_string());
    let long_short = (width.max(height), width.min(height));
    match SLIDE_SIZE_TYPES
        .iter()
        .find(|(width, height, _)| (*width, *height) == long_short)
    {
        Some((_, _, name)) => size.set_attribute("type", *name),
        None => {
            size.attributes.remove("type");
        }
    }
    let output = crate::slide_splice::splice_slide(&bytes, &before, &root)
        .unwrap_or_else(|| serialize_xml(&root));
    sink.store(path, output);
    Ok(())
}

fn patch_slide_id_list(
    root: &mut XmlElement,
    final_order: &[FinalSlide<'_>],
    minted: &[MintedSlide],
    part: &str,
) -> Result<(), PptxError> {
    let presentation_prefix = resolve_prefix(root, PRESENTATIONML_NS, "p");
    let relationship_prefix = resolve_prefix(root, OFFICE_RELATIONSHIPS_NS, "r");
    let list_name = qualified(&presentation_prefix, "sldIdLst");
    if root.child_mut("sldIdLst").is_none() {
        let position = root
            .children
            .iter()
            .rposition(|child| {
                let masters = ["sldMasterIdLst", "notesMasterIdLst", "handoutMasterIdLst"];
                matches!(child, XmlNode::Element(element) if masters.contains(&element.local_name()))
            })
            .map(|index| index + 1)
            .unwrap_or(0);
        root.children.insert(
            position,
            XmlNode::Element(XmlElement::new(list_name.clone())),
        );
    }
    let relationship_attribute = qualified(&relationship_prefix, "id");
    let list = root
        .child_mut("sldIdLst")
        .ok_or_else(|| write_error(part, "missing slide id list"))?;
    let mut existing: HashMap<String, XmlElement> = HashMap::new();
    for child in std::mem::take(&mut list.children) {
        if let XmlNode::Element(element) = child
            && element.local_name() == "sldId"
        {
            let relationship_id = element.attribute(&relationship_attribute).or_else(|| {
                element
                    .attributes
                    .iter()
                    .find(|(key, _)| key.ends_with(":id"))
                    .map(|(_, value)| value.as_str())
            });
            if let Some(id) = relationship_id {
                existing.insert(id.to_owned(), element);
            }
        }
    }
    let entry_name = qualified(&presentation_prefix, "sldId");
    for slide in final_order {
        let element = match slide {
            FinalSlide::Existing(reference) => existing
                .remove(&reference.relationship_id)
                .unwrap_or_else(|| {
                    XmlElement::new(entry_name.clone())
                        .with_attribute("id", reference.id.to_string())
                        .with_attribute(
                            relationship_attribute.clone(),
                            reference.relationship_id.clone(),
                        )
                }),
            FinalSlide::Added(index) => {
                let slide = &minted[*index];
                XmlElement::new(entry_name.clone())
                    .with_attribute("id", slide.slide_id.to_string())
                    .with_attribute(
                        relationship_attribute.clone(),
                        slide.relationship_id.clone(),
                    )
            }
        };
        list.children.push(XmlNode::Element(element));
    }
    Ok(())
}

// --- namespace prefixes -----------------------------------------------------

fn find_prefix(root: &XmlElement, namespace: &str) -> Option<String> {
    root.attributes.iter().find_map(|(key, value)| {
        if value != namespace {
            return None;
        }
        if key == "xmlns" {
            Some(String::new())
        } else {
            key.strip_prefix("xmlns:").map(str::to_owned)
        }
    })
}

fn resolve_prefix(root: &mut XmlElement, namespace: &str, fallback: &str) -> String {
    if let Some(prefix) = find_prefix(root, namespace) {
        return prefix;
    }
    root.set_attribute(format!("xmlns:{fallback}"), namespace);
    fallback.to_owned()
}

fn qualified(prefix: &str, local: &str) -> String {
    if prefix.is_empty() {
        local.to_owned()
    } else {
        format!("{prefix}:{local}")
    }
}

pub(crate) struct Prefixes {
    drawing: String,
    presentation: String,
    relationship: String,
}

impl Prefixes {
    fn from_root(root: &mut XmlElement) -> Self {
        Self {
            drawing: resolve_prefix(root, DRAWINGML_NS, "a"),
            presentation: resolve_prefix(root, PRESENTATIONML_NS, "p"),
            relationship: resolve_prefix(root, OFFICE_RELATIONSHIPS_NS, "r"),
        }
    }

    pub(crate) fn drawing(&self, local: &str) -> String {
        qualified(&self.drawing, local)
    }

    pub(crate) fn presentation(&self, local: &str) -> String {
        qualified(&self.presentation, local)
    }

    fn relationship(&self, local: &str) -> String {
        qualified(&self.relationship, local)
    }
}

// --- slide patching ---------------------------------------------------------

/// Resolves source ordinals with the original parser filter.
#[allow(clippy::too_many_arguments)]
fn patch_slide(
    root: &mut XmlElement,
    shapes: &[ShapeWrite],
    background: Option<&BackgroundWrite>,
    theme: Option<&Theme>,
    part: &str,
    elements: ShapeElements,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let prefixes = Prefixes::from_root(root);
    if let Some(background) = background {
        let common = root
            .child_mut("cSld")
            .ok_or_else(|| write_error(part, "slide has no common slide data"))?;
        patch_background(common, background, &prefixes, part)?;
    }
    let mut next_shape_id = max_shape_id(root).checked_add(1);
    let tree = root
        .child_mut("cSld")
        .and_then(|common| common.child_mut("spTree"))
        .ok_or_else(|| write_error(part, "slide has no shape tree"))?;
    let (mut moved, grouped) =
        take_moved_shapes(tree, shapes, elements).map_err(|message| write_error(part, message))?;
    let mut gone = drawing_ids(tree);
    patch_shape_children(
        tree,
        shapes,
        &mut moved,
        &mut next_shape_id,
        theme,
        &prefixes,
        part,
        elements,
        sink,
        budget,
    )?;
    let kept = drawing_ids(tree);
    gone.retain(|id| !kept.contains(id));
    if !gone.is_empty() {
        detach_connectors(tree, &gone);
    }
    gone.extend(grouped);
    if !gone.is_empty() {
        remove_animations(root, &gone);
    }
    Ok(())
}

/// Removes the connections of lines to the shapes in `gone`.
fn detach_connectors(element: &mut XmlElement, gone: &HashSet<String>) {
    element.children.retain_mut(|node| {
        let XmlNode::Element(child) = node else {
            return true;
        };
        match child.local_name() {
            "extLst" => true,
            "stCxn" | "endCxn" => child.attribute("id").is_none_or(|id| !gone.contains(id)),
            _ => {
                detach_connectors(child, gone);
                true
            }
        }
    });
}

/// A shown slide carries no `show`, which defaults to true.
fn set_slide_hidden(root: &mut XmlElement, hidden: bool) {
    if hidden {
        root.set_attribute("show", "0");
    } else {
        root.attributes.remove("show");
    }
}

/// Inserts, replaces or removes the slide's `p:bg` declaration.
fn patch_background(
    common: &mut XmlElement,
    background: &BackgroundWrite,
    prefixes: &Prefixes,
    part: &str,
) -> Result<(), PptxError> {
    common.children.retain(|child| match child {
        XmlNode::Element(element) => element.local_name() != "bg",
        _ => true,
    });
    if let BackgroundWrite::Set(fill) = background {
        common.children.insert(
            0,
            XmlNode::Element(background_element(fill, prefixes, part)?),
        );
    }
    Ok(())
}

/// `<p:bg><p:bgPr>…fill…<a:effectLst/></p:bgPr></p:bg>`, the first `cSld` child.
fn background_element(
    fill: &ShapeFill,
    prefixes: &Prefixes,
    part: &str,
) -> Result<XmlElement, PptxError> {
    Ok(XmlElement::new(prefixes.presentation("bg")).with_child(
        XmlElement::new(prefixes.presentation("bgPr"))
            .with_child(fill_element(fill, prefixes, part)?)
            .with_child(XmlElement::new(prefixes.drawing("effectLst"))),
    ))
}

fn max_shape_id(root: &XmlElement) -> u32 {
    root.descendants_named("cNvPr")
        .iter()
        .filter_map(|element| element.attribute("id")?.parse::<u32>().ok())
        .max()
        .unwrap_or(1)
}

fn alloc_shape_id(next_shape_id: &mut Option<u32>, part: &str) -> Result<u32, PptxError> {
    let shape_id =
        next_shape_id.ok_or_else(|| write_error(part, "the shape id space is exhausted"))?;
    if shape_id == 0 {
        return Err(write_error(part, "the shape id space is exhausted"));
    }
    *next_shape_id = shape_id.checked_add(1);
    Ok(shape_id)
}

/// A parsed shape's source element: a direct child of the tree, or one the
/// `mc:AlternateContent` at `position` contributes through `path`.
pub(crate) struct ShapeSlot {
    pub(crate) position: usize,
    pub(crate) path: Vec<usize>,
}

/// Rebuilds the shape run in place: non-shape siblings keep their slots
/// relative to the shape that follows them, and elements trailing the last
/// shape (`p:extLst` in particular) stay last.
#[allow(clippy::too_many_arguments)]
fn patch_shape_children(
    parent: &mut XmlElement,
    writes: &[ShapeWrite],
    moved: &mut MovedShapes,
    next_shape_id: &mut Option<u32>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
    part: &str,
    elements: ShapeElements,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let mut slots: Vec<Option<XmlNode>> = std::mem::take(&mut parent.children)
        .into_iter()
        .map(Some)
        .collect();
    let mut shape_slots = shape_slots(slots.iter().map(Option::as_ref), elements);
    let mut kept = vec![false; shape_slots.len()];
    for write in writes {
        if let ShapeWrite::Keep { source_index } | ShapeWrite::Patch { source_index, .. } = write
            && let Some(flag) = kept.get_mut(*source_index)
        {
            *flag = true;
            let slot = &shape_slots[*source_index];
            if let ShapeWrite::Patch { patch, .. } = write
                && let [parents @ .., read, _] = slot.path.as_slice()
                && let Some(node) = slots[slot.position].as_mut()
                && let Some(wrapper) = element_at_path(node, parents)
            {
                patch_twins(wrapper, *read, patch, prefixes, part);
            }
        }
    }
    let mut shape_positions = vec![false; slots.len()];
    let mut nested: BTreeMap<usize, (usize, Vec<Vec<usize>>)> = BTreeMap::new();
    for (slot, kept) in shape_slots.iter().zip(&kept) {
        if slot.path.is_empty() {
            shape_positions[slot.position] = true;
            continue;
        }
        let entry = nested.entry(slot.position).or_default();
        entry.0 += 1;
        if !kept {
            entry.1.push(slot.path.clone());
        }
    }
    for (position, (total, mut paths)) in nested {
        if paths.len() < total {
            shape_positions[position] = true;
        } else if branch_holds_only(&slots[position], &paths) {
            slots[position] = None;
            continue;
        }
        paths.sort();
        for path in paths.iter().rev() {
            let Some(node) = slots[position].as_mut() else {
                continue;
            };
            remove_at_path(node, path);
            for slot in shape_slots
                .iter_mut()
                .filter(|slot| slot.position == position)
            {
                shift_path(&mut slot.path, path);
            }
        }
    }
    let mut children = Vec::with_capacity(slots.len());
    let mut hosts: BTreeMap<usize, usize> = BTreeMap::new();
    let first_ext_list = |slots: &[Option<XmlNode>]| {
        slots
            .iter()
            .position(|slot| {
                matches!(slot, Some(XmlNode::Element(element)) if element.local_name() == "extLst")
            })
            .unwrap_or(slots.len())
    };
    let prologue_end = shape_slots
        .first()
        .map(|slot| slot.position)
        .unwrap_or_else(|| first_ext_list(&slots));
    emit_sibling_slots(&mut slots, &mut children, &shape_positions[..prologue_end]);
    let keeps_place =
        |write: &ShapeWrite| matches!(write, ShapeWrite::Keep { .. } | ShapeWrite::Patch { .. });
    let last_kept = writes.iter().rposition(keeps_place);
    for (index, write) in writes.iter().enumerate() {
        // A trailing add goes on top: after every remaining sibling
        // except a final extLst.
        if !keeps_place(write) && last_kept.is_none_or(|kept| index > kept) {
            let flush_end = first_ext_list(&slots);
            emit_sibling_slots(&mut slots, &mut children, &shape_positions[..flush_end]);
        }
        match write {
            ShapeWrite::Keep { source_index } | ShapeWrite::Patch { source_index, .. } => {
                let slot = shape_slots.get(*source_index).ok_or_else(|| {
                    write_error(part, format!("shape index {source_index} is not available"))
                })?;
                emit_sibling_slots(&mut slots, &mut children, &shape_positions[..slot.position]);
                let target = emit_source_element(&mut slots, &mut children, &mut hosts, slot)
                    .ok_or_else(|| {
                        write_error(
                            part,
                            format!("shape index {source_index} was already written"),
                        )
                    })?;
                if let ShapeWrite::Patch { patch, .. } = write {
                    let element =
                        element_at_path(&mut children[target], &slot.path).ok_or_else(|| {
                            write_error(
                                part,
                                format!("shape index {source_index} is not available"),
                            )
                        })?;
                    patch_shape(
                        element,
                        patch,
                        moved,
                        next_shape_id,
                        theme,
                        prefixes,
                        part,
                        elements,
                        sink,
                        budget,
                    )?;
                }
            }
            ShapeWrite::Move { source_path, patch } => {
                let MovedShape { mut node, path } = moved.remove(source_path).ok_or_else(|| {
                    write_error(part, format!("shape path {source_path:?} is not available"))
                })?;
                if let [parents @ .., read, _] = path.as_slice()
                    && let Some(wrapper) = element_at_path(&mut node, parents)
                {
                    patch_twins(wrapper, *read, patch, prefixes, part);
                }
                let element = element_at_path(&mut node, &path)
                    .ok_or_else(|| write_error(part, "a moved shape has no element"))?;
                patch_shape(
                    element,
                    patch,
                    moved,
                    next_shape_id,
                    theme,
                    prefixes,
                    part,
                    elements,
                    sink,
                    budget,
                )?;
                children.push(node);
            }
            ShapeWrite::Group(group) => {
                let id = alloc_shape_id(next_shape_id, part)?;
                let mut element = group_element(group, id, prefixes);
                patch_shape_children(
                    &mut element,
                    &group.children,
                    moved,
                    next_shape_id,
                    theme,
                    prefixes,
                    part,
                    elements,
                    sink,
                    budget,
                )?;
                children.push(XmlNode::Element(element));
            }
            ShapeWrite::Add(add) => {
                children.push(XmlNode::Element(add_shape_element(
                    add,
                    next_shape_id,
                    prefixes,
                    part,
                    sink,
                    budget,
                )?));
            }
        }
    }
    emit_sibling_slots(&mut slots, &mut children, &shape_positions);
    parent.children = children;
    Ok(())
}

/// Source ordinals in the order [`common_slide_data`] parses them.
pub(crate) fn shape_slots<'a>(
    slots: impl Iterator<Item = Option<&'a XmlNode>>,
    elements: ShapeElements,
) -> Vec<ShapeSlot> {
    let mut found = Vec::new();
    for (position, slot) in slots.enumerate() {
        let Some(XmlNode::Element(element)) = slot else {
            continue;
        };
        if elements.contains(element.local_name()) {
            found.push(ShapeSlot {
                position,
                path: Vec::new(),
            });
        } else if element.local_name() == "AlternateContent" {
            collect_branch_slots(element, position, &mut Vec::new(), elements, &mut found);
        }
    }
    found
}

fn collect_branch_slots(
    alternate: &XmlElement,
    position: usize,
    path: &mut Vec<usize>,
    elements: ShapeElements,
    found: &mut Vec<ShapeSlot>,
) {
    let Some(index) = alternate_content_branch_index(alternate) else {
        return;
    };
    let XmlNode::Element(branch) = &alternate.children[index] else {
        return;
    };
    path.push(index);
    for (index, child) in branch.children.iter().enumerate() {
        let XmlNode::Element(child) = child else {
            continue;
        };
        path.push(index);
        if elements.contains(child.local_name()) {
            found.push(ShapeSlot {
                position,
                path: path.clone(),
            });
        } else if child.local_name() == "AlternateContent" {
            collect_branch_slots(child, position, path, elements, found);
        }
        path.pop();
    }
    path.pop();
}

/// Moves a shape's source element into `children`, or reuses the
/// `mc:AlternateContent` already moved there for an earlier nested shape.
fn emit_source_element(
    slots: &mut [Option<XmlNode>],
    children: &mut Vec<XmlNode>,
    hosts: &mut BTreeMap<usize, usize>,
    slot: &ShapeSlot,
) -> Option<usize> {
    if let Some(host) = hosts.get(&slot.position) {
        return Some(*host);
    }
    let XmlNode::Element(element) = slots[slot.position].take()? else {
        return None;
    };
    children.push(XmlNode::Element(element));
    if !slot.path.is_empty() {
        hosts.insert(slot.position, children.len() - 1);
    }
    Some(children.len() - 1)
}

/// Whether the branch `slot` reads holds nothing but the elements at `paths`.
fn branch_holds_only(slot: &Option<XmlNode>, paths: &[Vec<usize>]) -> bool {
    let Some(XmlNode::Element(alternate)) = slot else {
        return true;
    };
    let Some(index) = alternate_content_branch_index(alternate) else {
        return true;
    };
    let XmlNode::Element(branch) = &alternate.children[index] else {
        return true;
    };
    branch.children.iter().enumerate().all(|(child, node)| {
        !matches!(node, XmlNode::Element(_)) || paths.iter().any(|path| path == &[index, child])
    })
}

fn remove_at_path(node: &mut XmlNode, path: &[usize]) {
    let Some((last, parents)) = path.split_last() else {
        return;
    };
    if let Some(parent) = element_at_path(node, parents)
        && *last < parent.children.len()
    {
        parent.children.remove(*last);
    }
}

/// Closes the gap [`remove_at_path`] leaves in the paths of its later siblings.
fn shift_path(path: &mut [usize], removed: &[usize]) {
    let Some((last, parents)) = removed.split_last() else {
        return;
    };
    if path.len() > parents.len() && path.starts_with(parents) && path[parents.len()] > *last {
        path[parents.len()] -= 1;
    }
}

pub(crate) fn element_at_path<'a>(
    node: &'a mut XmlNode,
    path: &[usize],
) -> Option<&'a mut XmlElement> {
    let XmlNode::Element(element) = node else {
        return None;
    };
    let mut current = element;
    for index in path {
        match current.children.get_mut(*index)? {
            XmlNode::Element(child) => current = child,
            XmlNode::Text(_) => return None,
        }
    }
    Some(current)
}

fn emit_sibling_slots(
    slots: &mut [Option<XmlNode>],
    children: &mut Vec<XmlNode>,
    shape_positions: &[bool],
) {
    for (slot, is_shape) in slots.iter_mut().zip(shape_positions) {
        if !is_shape && let Some(node) = slot.take() {
            children.push(node);
        }
    }
}

fn is_non_visual(element: &XmlElement) -> bool {
    matches!(
        element.local_name(),
        "nvSpPr" | "nvPicPr" | "nvGraphicFramePr" | "nvGrpSpPr" | "nvCxnSpPr" | "nvContentPartPr"
    )
}

pub(crate) fn non_visual(shape: &XmlElement) -> Option<&XmlElement> {
    shape.child_elements().find(|child| is_non_visual(child))
}

fn non_visual_mut(shape: &mut XmlElement) -> Option<&mut XmlElement> {
    shape.children.iter_mut().find_map(|node| match node {
        XmlNode::Element(nv) if is_non_visual(nv) => Some(nv),
        _ => None,
    })
}

fn single_drawing(node: &mut XmlNode) -> Option<(u32, &mut XmlElement)> {
    let branch = match node {
        XmlNode::Element(b) if matches!(b.local_name(), "Choice" | "Fallback") => b,
        _ => return None,
    };
    let mut drawings = branch.children.iter_mut().filter_map(|child| match child {
        XmlNode::Element(shape) => {
            let name = shape.local_name();
            (ShapeElements::WithConnectors.contains(name) || name == "contentPart").then_some(shape)
        }
        _ => None,
    });
    let shape = drawings.next()?;
    if drawings.next().is_some()
        || shape.local_name() == "grpSp"
        || (shape.local_name() == "contentPart" && shape.child("xfrm").is_none())
    {
        return None;
    }
    let common = non_visual_mut(shape)?.child("cNvPr")?;
    let id = common.attribute("id")?.parse().ok()?;
    Some((id, shape))
}

fn shape_transform(shape: &XmlElement) -> Option<&XmlElement> {
    shape.child("spPr").unwrap_or(shape).child("xfrm")
}

fn preset(shape: &XmlElement) -> Option<&str> {
    shape.child("spPr")?.child("prstGeom")?.attribute("prst")
}

fn patch_twins(
    wrapper: &mut XmlElement,
    read: usize,
    patch: &ShapePatch,
    prefixes: &Prefixes,
    part: &str,
) {
    let (before, rest) = wrapper.children.split_at_mut(read);
    let (branch, after) = rest.split_first_mut().expect("branch from shape slot");
    let Some((id, source)) = single_drawing(branch) else {
        return;
    };
    let old = shape_transform(source);
    let geometry = preset(source);
    let can_resize = patch.table_structure.is_none();
    for (other, twin) in before.iter_mut().chain(after).filter_map(single_drawing) {
        if other != id {
            continue;
        }
        let has_placeholder = placeholder_mut(twin).is_some();
        let can_outline = matches!(twin.local_name(), "sp" | "pic" | "cxnSp");
        let own = shape_transform(twin);
        let inherited = patch.inherited.filter(|t| {
            old.is_none() && own.is_none() && can_resize && t.width > 0 && t.height > 0
        });
        let delta = |name, x, y| {
            if inherited.is_some() {
                return Some((0, 0));
            }
            let (a, b) = (old?.child(name), own?.child(name));
            let dx = numeric_attribute(b, x)?.checked_sub(numeric_attribute(a, x)?)?;
            let dy = numeric_attribute(b, y)?.checked_sub(numeric_attribute(a, y)?)?;
            let within_margin = dx.unsigned_abs().max(dy.unsigned_abs()) <= 36_000;
            Some(if within_margin { (dx, dy) } else { (0, 0) })
        };
        let turned = |degrees: f64| {
            if inherited.is_some() {
                return Some(degrees);
            }
            let has_size = |transform: &&XmlElement| {
                let extent = transform.child("ext");
                ["cx", "cy"]
                    .into_iter()
                    .any(|name| numeric_attribute(extent, name).unwrap_or_default() > 0)
            };
            let (old, own) = (old.filter(has_size)?, own?);
            let angle = |transform| numeric_attribute(Some(transform), "rot").unwrap_or_default();
            let turn = (degrees * 60_000.0).round() as i64 - angle(old);
            Some(angle(own).saturating_add(turn).rem_euclid(21_600_000) as f64 / 60_000.0)
        };
        let same_preset = geometry.is_some() && geometry == preset(twin);
        let mut reduced = ShapePatch {
            inherited,
            rotation_deg: patch
                .rotation_deg
                .filter(|_| twin.local_name() != "graphicFrame")
                .and_then(turned),
            placeholder: patch.placeholder.clone().filter(|_| has_placeholder),
            outline: patch.outline.as_ref().filter(|_| can_outline).cloned(),
            adjust_values: patch
                .adjust_values
                .as_ref()
                .filter(|_| same_preset)
                .cloned(),
            flips: patch
                .flips
                .filter(|_| own.is_some() && twin.local_name() != "graphicFrame"),
            ..ShapePatch::default()
        };
        if let Some((dx, dy)) = delta("off", "x", "y")
            && let Some((dw, dh)) = delta("ext", "cx", "cy")
        {
            reduced.offset = patch
                .offset
                .map(|(x, y)| (x.saturating_add(dx), y.saturating_add(dy)));
            reduced.extent = patch
                .extent
                .filter(|_| can_resize)
                .map(|(w, h)| (w.saturating_add(dw).max(0), h.saturating_add(dh).max(0)));
        }
        let ignored_width = ignored_frame_width(twin);
        if patch_shape_properties(twin, &reduced, prefixes, part).is_ok()
            && let Some((width, _)) = reduced.extent
            && ignored_width != Some(width)
        {
            fit_table_grid(twin, width);
        }
    }
}

fn placeholder_mut(element: &mut XmlElement) -> Option<&mut XmlElement> {
    non_visual_mut(element)?.child_mut("nvPr")?.child_mut("ph")
}

fn patch_shape_properties(
    element: &mut XmlElement,
    patch: &ShapePatch,
    prefixes: &Prefixes,
    part: &str,
) -> Result<(), PptxError> {
    if let Some(placeholder) = &patch.placeholder {
        let non_visual = placeholder_mut(element)
            .ok_or_else(|| write_error(part, "mapped shape has no placeholder element"))?;
        non_visual
            .attributes
            .retain(|name, _| name == "xmlns" || name.starts_with("xmlns:"));
        for (name, value) in [
            ("type", placeholder.placeholder_type.clone()),
            ("idx", placeholder.index.map(|index| index.to_string())),
            ("orient", placeholder.orientation.clone()),
            ("sz", placeholder.size.clone()),
        ] {
            if let Some(value) = value {
                non_visual.set_attribute(name, value);
            }
        }
    }
    if patch.offset.is_some() || patch.extent.is_some() || patch.rotation_deg.is_some() {
        patch_transform(element, patch, prefixes, part)?;
    }
    if let Some((flip_h, flip_v)) = patch.flips {
        set_flips(element, flip_h, flip_v);
    }
    if let Some(fill) = &patch.fill {
        let properties = shape_properties_mut(element, part)?;
        set_fill(properties, fill, prefixes, part)?;
    }
    if let Some(outline) = &patch.outline {
        let properties = shape_properties_mut(element, part)?;
        set_outline(properties, outline, prefixes);
    }
    if let Some(adjust_values) = &patch.adjust_values {
        let properties = shape_properties_mut(element, part)?;
        set_adjust_values(properties, adjust_values, prefixes, part)?;
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn patch_shape(
    element: &mut XmlElement,
    patch: &ShapePatch,
    moved: &mut MovedShapes,
    next_shape_id: &mut Option<u32>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
    part: &str,
    elements: ShapeElements,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let ignored_width = ignored_frame_width(element);
    patch_shape_properties(element, patch, prefixes, part)?;
    if let Some(structure) = &patch.table_structure {
        patch_table(element, structure, part)?;
    }
    if let Some((width, _)) = patch.extent
        && ignored_width != Some(width)
    {
        fit_table_grid(element, width);
    }
    let mut sources = Vec::new();
    let mut texts = HashMap::new();
    if !patch.link_text_colors.is_empty() {
        texts.extend(patch.texts.iter().map(|text| (&text.target, text)));
    }
    for (target, _) in &patch.link_text_colors {
        sources.push(source_lines(text_body_mut(element, target, part)?));
    }
    for text in &patch.texts {
        let empty_runs = if patch.table_structure.is_some() {
            empty_table_runs(element, text, theme, prefixes)
        } else {
            Vec::new()
        };
        patch_text(element, text, theme, prefixes, part)?;
        if let TextTarget::TableCell { row, cell } = text.target {
            for (paragraph, run) in empty_runs {
                let body = table_cell_mut(element, row, cell)
                    .and_then(|cell| cell.child_mut("txBody"))
                    .ok_or_else(|| write_error(part, "table cell has no text body"))?;
                let paragraph = nth_child_mut(body, "p", paragraph)
                    .ok_or_else(|| write_error(part, "table cell paragraph is missing"))?;
                let at = paragraph.children.iter().position(|node| matches!(node, XmlNode::Element(element) if element.local_name() == "endParaRPr")).unwrap_or(paragraph.children.len());
                paragraph.children.insert(at, XmlNode::Element(run));
            }
        }
    }
    for ((target, colors), (lines, links)) in patch.link_text_colors.iter().zip(&sources) {
        let text = texts.get(target);
        let body = text_body_mut(element, target, part)?;
        let paragraphs = body.children.iter_mut().filter_map(|node| match node {
            XmlNode::Element(p) if p.local_name() == "p" => Some(p),
            _ => None,
        });
        for (line, (paragraph, ranges)) in paragraphs.zip(colors).enumerate() {
            if !ranges.is_empty() {
                let write = text.and_then(|text| text.paragraphs.get(line));
                if let Some(write) = write.filter(|write| write.rebuild) {
                    let source = write.source_index.and_then(|index| lines.get(index));
                    let is_source = write.source_paragraphs.is_empty()
                        && source.is_some_and(|source| {
                            *source == line_runs(paragraph).map(run_text).collect::<String>()
                        });
                    if !is_source {
                        give_links(paragraph, ranges, links, prefixes);
                    }
                }
                if ranges.iter().any(|range| range.keeps_color) {
                    apply_link_text_colors(paragraph, ranges, prefixes);
                }
            }
        }
    }
    if !patch.children.is_empty() {
        patch_shape_children(
            element,
            &patch.children,
            moved,
            next_shape_id,
            theme,
            prefixes,
            part,
            elements,
            sink,
            budget,
        )?;
    }
    Ok(())
}

fn shape_properties_mut<'a>(
    element: &'a mut XmlElement,
    part: &str,
) -> Result<&'a mut XmlElement, PptxError> {
    let container = match element.local_name() {
        "grpSp" => "grpSpPr",
        _ => "spPr",
    };
    element
        .child_mut(container)
        .ok_or_else(|| write_error(part, "shape has no properties element"))
}

/// Writes the edited transform halves. Pieces the source spells out and the
/// edit did not change are left untouched; pieces the source lacks come from
/// the inherited transform, and so do the rotation and flips when the
/// `a:xfrm` is new or the patch materializes it.
fn patch_transform(
    element: &mut XmlElement,
    patch: &ShapePatch,
    prefixes: &Prefixes,
    part: &str,
) -> Result<(), PptxError> {
    let offset = patch
        .offset
        .or(patch.inherited.map(|inherited| (inherited.x, inherited.y)));
    let extent = patch.extent.or(patch
        .inherited
        .map(|inherited| (inherited.width, inherited.height)));
    let (container, transform_name) = match element.local_name() {
        "graphicFrame" | "contentPart" => (None, prefixes.presentation("xfrm")),
        "grpSp" => (Some("grpSpPr"), prefixes.drawing("xfrm")),
        _ => (Some("spPr"), prefixes.drawing("xfrm")),
    };
    let parent = match container {
        Some(name) => element
            .child_mut(name)
            .ok_or_else(|| write_error(part, "shape has no properties element"))?,
        None => element,
    };
    let created = parent.child_mut("xfrm").is_none();
    if created {
        if offset.is_none() || extent.is_none() {
            return Err(write_error(
                part,
                "cannot write half a transform onto a shape without one",
            ));
        }
        let position = parent
            .children
            .iter()
            .position(|child| {
                matches!(child, XmlNode::Element(element) if element.local_name() != "nvGraphicFramePr")
            })
            .unwrap_or(parent.children.len());
        parent
            .children
            .insert(position, XmlNode::Element(XmlElement::new(transform_name)));
    }
    let transform = parent.child_mut("xfrm").expect("transform ensured above");
    if (created || patch.materializes)
        && let Some(inherited) = patch.inherited
    {
        if inherited.rotation_deg != 0.0 {
            transform.set_attribute("rot", format_fixed(inherited.rotation_deg * 60_000.0));
        }
        if inherited.flip_horizontal {
            transform.set_attribute("flipH", "1");
        }
        if inherited.flip_vertical {
            transform.set_attribute("flipV", "1");
        }
    }
    if let Some(degrees) = patch.rotation_deg {
        if degrees == 0.0 {
            transform.attributes.remove("rot");
        } else {
            transform.set_attribute("rot", format_fixed(degrees * 60_000.0));
        }
    }
    if let Some((x, y)) = offset
        && (patch.offset.is_some() || transform.child_mut("off").is_none())
    {
        if transform.child_mut("off").is_none() {
            transform.children.insert(
                0,
                XmlNode::Element(XmlElement::new(prefixes.drawing("off"))),
            );
        }
        let element = transform.child_mut("off").expect("offset ensured above");
        element.set_attribute("x", x.to_string());
        element.set_attribute("y", y.to_string());
    }
    if let Some((width, height)) = extent
        && (patch.extent.is_some() || transform.child_mut("ext").is_none())
    {
        if transform.child_mut("ext").is_none() {
            let position = transform
                .children
                .iter()
                .position(
                    |child| matches!(child, XmlNode::Element(element) if element.local_name() == "off"),
                )
                .map(|index| index + 1)
                .unwrap_or(transform.children.len());
            transform.children.insert(
                position,
                XmlNode::Element(XmlElement::new(prefixes.drawing("ext"))),
            );
        }
        let element = transform.child_mut("ext").expect("extent ensured above");
        element.set_attribute("cx", width.to_string());
        element.set_attribute("cy", height.to_string());
    }
    Ok(())
}

fn set_flips(element: &mut XmlElement, flip_h: bool, flip_v: bool) {
    let container = match element.local_name() {
        "grpSp" => element.child_mut("grpSpPr"),
        "graphicFrame" | "contentPart" => Some(element),
        _ => element.child_mut("spPr"),
    };
    let Some(transform) = container.and_then(|container| container.child_mut("xfrm")) else {
        return;
    };
    for (name, flipped) in [("flipH", flip_h), ("flipV", flip_v)] {
        if flipped {
            transform.set_attribute(name, "1");
        } else {
            transform.attributes.remove(name);
        }
    }
}

const FILL_ELEMENTS: [&str; 6] = [
    "noFill",
    "solidFill",
    "gradFill",
    "blipFill",
    "pattFill",
    "grpFill",
];
const POST_FILL_ELEMENTS: [&str; 6] = ["ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"];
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

fn valid_pattern_color(color: &ColorValue) -> bool {
    if let Some(rgb) = &color.rgb {
        return rgb.len() == 6 && rgb.bytes().all(|byte| byte.is_ascii_hexdigit());
    }
    color.theme_color.as_deref().is_some_and(|slot| {
        let scheme = ooxml_drawingml::ThemeColorScheme::default();
        scheme.get(slot).is_some() || matches!(slot, "bg1" | "bg2" | "tx1" | "tx2")
    })
}

fn set_fill(
    properties: &mut XmlElement,
    fill: &ShapeFill,
    prefixes: &Prefixes,
    part: &str,
) -> Result<(), PptxError> {
    let element = fill_element(fill, prefixes, part)?;
    let existing = properties.children.iter().position(|child| {
        matches!(child, XmlNode::Element(element) if FILL_ELEMENTS.contains(&element.local_name()))
    });
    match existing {
        Some(index) => properties.children[index] = XmlNode::Element(element),
        None => {
            let position = properties
                .children
                .iter()
                .position(|child| {
                    matches!(
                        child,
                        XmlNode::Element(element)
                            if POST_FILL_ELEMENTS.contains(&element.local_name())
                    )
                })
                .unwrap_or(properties.children.len());
            properties
                .children
                .insert(position, XmlNode::Element(element));
        }
    }
    Ok(())
}

fn fill_element(
    fill: &ShapeFill,
    prefixes: &Prefixes,
    part: &str,
) -> Result<XmlElement, PptxError> {
    if let Some(pattern) = &fill.pattern {
        if !PRESET_PATTERN_VALUES.contains(&pattern.preset.as_str()) {
            return Err(write_error(
                part,
                format!("unsupported pattern preset {:?}", pattern.preset),
            ));
        }
        if !valid_pattern_color(&pattern.fg) || !valid_pattern_color(&pattern.bg) {
            return Err(write_error(
                part,
                "pattern fill requires RGB or theme colors",
            ));
        }
        let fg = color_element(&pattern.fg, prefixes)
            .ok_or_else(|| write_error(part, "pattern fill without a foreground color"))?;
        let bg = color_element(&pattern.bg, prefixes)
            .ok_or_else(|| write_error(part, "pattern fill without a background color"))?;
        return Ok(XmlElement::new(prefixes.drawing("pattFill"))
            .with_attribute("prst", pattern.preset.clone())
            .with_child(XmlElement::new(prefixes.drawing("fgClr")).with_child(fg))
            .with_child(XmlElement::new(prefixes.drawing("bgClr")).with_child(bg)));
    }
    match fill.fill_type.as_str() {
        "none" => Ok(XmlElement::new(prefixes.drawing("noFill"))),
        "solid" => {
            let color = fill
                .color
                .as_ref()
                .and_then(|color| color_element(color, prefixes))
                .ok_or_else(|| write_error(part, "solid fill without a serializable color"))?;
            Ok(XmlElement::new(prefixes.drawing("solidFill")).with_child(color))
        }
        "gradient" => {
            let gradient = fill
                .gradient
                .as_ref()
                .ok_or_else(|| write_error(part, "gradient fill without stops"))?;
            gradient_element(gradient, prefixes)
                .ok_or_else(|| write_error(part, "gradient stop without a color"))
        }
        other => Err(write_error(
            part,
            format!("unsupported fill type {other:?}"),
        )),
    }
}

fn gradient_element(gradient: &GradientFill, prefixes: &Prefixes) -> Option<XmlElement> {
    let mut stops = XmlElement::new(prefixes.drawing("gsLst"));
    for stop in &gradient.stops {
        stops = stops.with_child(
            XmlElement::new(prefixes.drawing("gs"))
                .with_attribute("pos", format_fixed(stop.position))
                .with_child(color_element(&stop.color, prefixes)?),
        );
    }
    let mut element = XmlElement::new(prefixes.drawing("gradFill")).with_child(stops);
    match gradient.gradient_type.as_str() {
        "linear" => {
            element = element.with_child(
                XmlElement::new(prefixes.drawing("lin"))
                    .with_attribute(
                        "ang",
                        format_fixed(gradient.angle.unwrap_or_default() * 60_000.0),
                    )
                    .with_attribute("scaled", "1"),
            );
        }
        kind => {
            let path = match kind {
                "radial" => "circle",
                "rectangular" => "rect",
                _ => "shape",
            };
            element = element
                .with_child(XmlElement::new(prefixes.drawing("path")).with_attribute("path", path));
        }
    }
    Some(element)
}

fn color_element(color: &ColorValue, prefixes: &Prefixes) -> Option<XmlElement> {
    let mut element = if let Some(rgb) = &color.rgb {
        XmlElement::new(prefixes.drawing("srgbClr")).with_attribute("val", rgb.clone())
    } else if let Some(theme) = &color.theme_color {
        XmlElement::new(prefixes.drawing("schemeClr"))
            .with_attribute("val", denormalize_scheme_color(theme))
    } else {
        return None;
    };
    if !color.transforms.is_empty() {
        for transform in color.drawingml_transforms() {
            let mut child = XmlElement::new(prefixes.drawing(transform.xml_name()));
            if let Some(value) = transform.xml_value() {
                child = child.with_attribute("val", value);
            }
            element = element.with_child(child);
        }
        return Some(element);
    }
    let fractions = [
        ("alpha", color.alpha),
        ("lumMod", color.luminance_modulation),
        ("lumOff", color.luminance_offset),
        ("satMod", color.saturation_modulation),
    ];
    for (name, value) in fractions {
        if let Some(value) = value {
            element = element.with_child(
                XmlElement::new(prefixes.drawing(name))
                    .with_attribute("val", format_fixed(value * 100_000.0)),
            );
        }
    }
    let modifiers = [("tint", &color.theme_tint), ("shade", &color.theme_shade)];
    for (name, value) in modifiers {
        if let Some(byte) = value
            .as_deref()
            .and_then(|value| u8::from_str_radix(value, 16).ok())
        {
            element = element.with_child(
                XmlElement::new(prefixes.drawing(name))
                    .with_attribute("val", format_fixed(f64::from(byte) / 255.0 * 100_000.0)),
            );
        }
    }
    Some(element)
}

fn denormalize_scheme_color(value: &str) -> String {
    match value {
        "text1" => "tx1",
        "text2" => "tx2",
        "background1" => "bg1",
        "background2" => "bg2",
        value => value,
    }
    .to_owned()
}

fn format_fixed(value: f64) -> String {
    (value.round() as i64).to_string()
}

fn set_outline(properties: &mut XmlElement, outline: &ShapeOutline, prefixes: &Prefixes) {
    if let Some(line) = properties.child_mut("ln")
        && let Some(mut original) = crate::drawing::parse_outline_element(line)
    {
        original.width = outline.width;
        if original == *outline {
            if let Some(width) = outline.width {
                line.set_attribute("w", format_fixed(width));
            } else {
                line.attributes.remove("w");
            }
            return;
        }
    }
    let element = outline_element(outline, prefixes);
    let existing = properties.children.iter().position(
        |child| matches!(child, XmlNode::Element(element) if element.local_name() == "ln"),
    );
    match existing {
        Some(index) => properties.children[index] = XmlNode::Element(element),
        None => {
            let position = properties
                .children
                .iter()
                .position(|child| {
                    matches!(
                        child,
                        XmlNode::Element(element)
                            if POST_FILL_ELEMENTS[1..].contains(&element.local_name())
                    )
                })
                .unwrap_or(properties.children.len());
            properties
                .children
                .insert(position, XmlNode::Element(element));
        }
    }
}

fn outline_element(outline: &ShapeOutline, prefixes: &Prefixes) -> XmlElement {
    let mut element = XmlElement::new(prefixes.drawing("ln"));
    if *outline == ShapeOutline::default() {
        return element.with_child(XmlElement::new(prefixes.drawing("noFill")));
    }
    if let Some(width) = outline.width {
        element.set_attribute("w", format_fixed(width));
    }
    if let Some(cap) = &outline.cap {
        element.set_attribute("cap", cap.clone());
    }
    if let Some(color) = outline
        .color
        .as_ref()
        .and_then(|color| color_element(color, prefixes))
    {
        element =
            element.with_child(XmlElement::new(prefixes.drawing("solidFill")).with_child(color));
    } else if let Some(gradient) = outline
        .gradient
        .as_ref()
        .and_then(|gradient| gradient_element(gradient, prefixes))
    {
        element = element.with_child(gradient);
    }
    if let Some(style) = &outline.style {
        element = element.with_child(
            XmlElement::new(prefixes.drawing("prstDash")).with_attribute("val", style.clone()),
        );
    }
    if let Some(join) = &outline.join {
        element = element.with_child(XmlElement::new(prefixes.drawing(join)));
    }
    let ends = [
        ("headEnd", &outline.head_end),
        ("tailEnd", &outline.tail_end),
    ];
    for (name, end) in ends {
        if let Some(end) = end {
            let mut end_element = XmlElement::new(prefixes.drawing(name))
                .with_attribute("type", end.end_type.clone());
            if let Some(width) = &end.width {
                end_element.set_attribute("w", width.clone());
            }
            if let Some(length) = &end.length {
                end_element.set_attribute("len", length.clone());
            }
            element = element.with_child(end_element);
        }
    }
    element
}

fn set_adjust_values(
    properties: &mut XmlElement,
    adjust_values: &BTreeMap<String, f64>,
    prefixes: &Prefixes,
    part: &str,
) -> Result<(), PptxError> {
    let Some(geometry) = properties.child_mut("prstGeom") else {
        return Err(write_error(
            part,
            "cannot write adjustments onto a shape without preset geometry",
        ));
    };
    write_adjust_list(geometry, adjust_values, prefixes);
    Ok(())
}

/// Sets `values` in the `avLst` of a preset geometry. PowerPoint refuses a list that names only
/// some of the preset's adjustments, so the missing ones are added at their defaults.
fn write_adjust_list(
    geometry: &mut XmlElement,
    values: &BTreeMap<String, f64>,
    prefixes: &Prefixes,
) {
    let preset = geometry.attribute("prst").unwrap_or_default().to_owned();
    if geometry.child_mut("avLst").is_none() {
        let list = XmlElement::new(prefixes.drawing("avLst"));
        geometry.children.insert(0, XmlNode::Element(list));
    }
    let list = geometry.child_mut("avLst").expect("list ensured above");
    // Guides absent from the model (unevaluated formulas) are kept as-is.
    for (name, value) in values {
        let formula = adjust_formula(*value);
        match list.children.iter_mut().find_map(|child| match child {
            XmlNode::Element(guide) if guide_name(guide) == Some(name) => Some(guide),
            _ => None,
        }) {
            Some(guide) => guide.set_attribute("fmla", formula),
            None => insert_guide(list, name, formula, prefixes),
        }
    }
    if !list.children.iter().any(is_guide) {
        return;
    }
    for (name, value) in preset_geometry_adjustment_list(&preset) {
        let listed = list.children.iter().any(
            |child| matches!(child, XmlNode::Element(guide) if guide_name(guide) == Some(&name)),
        );
        if !listed {
            insert_guide(list, &name, adjust_formula(value), prefixes);
        }
    }
}

fn is_guide(node: &XmlNode) -> bool {
    matches!(node, XmlNode::Element(element) if element.local_name() == "gd")
}

fn guide_name(element: &XmlElement) -> Option<&str> {
    (element.local_name() == "gd")
        .then(|| element.attribute("name"))
        .flatten()
}

fn adjust_formula(value: f64) -> String {
    format!("val {}", format_fixed(value * 100_000.0))
}

/// Inserts a guide in name order, the order in which presets list theirs.
fn insert_guide(list: &mut XmlElement, name: &str, formula: String, prefixes: &Prefixes) {
    let at = list
        .children
        .iter()
        .position(|child| {
            matches!(child, XmlNode::Element(guide)
                if guide_name(guide).is_some_and(|other| other > name))
        })
        .unwrap_or(list.children.len());
    let guide = XmlElement::new(prefixes.drawing("gd"))
        .with_attribute("name", name.to_owned())
        .with_attribute("fmla", formula);
    list.children.insert(at, XmlNode::Element(guide));
}

/// The `prstGeom` of a new shape.
fn preset_geometry_element(add: &ShapeAdd, prefixes: &Prefixes) -> XmlElement {
    let mut geometry =
        XmlElement::new(prefixes.drawing("prstGeom")).with_attribute("prst", add.geometry.clone());
    write_adjust_list(&mut geometry, &add.adjust_values, prefixes);
    geometry
}

// --- text -------------------------------------------------------------------

/// Copies paragraph markup for a source text body.
pub fn text_paragraph_xml(
    package: &PptxPackage,
    part: &str,
    shape_path: &[usize],
    target: &TextTarget,
) -> Result<Vec<String>, PptxError> {
    let Some(bytes) = package.part_bytes(part) else {
        return Ok(Vec::new());
    };
    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);
    let mut root = parse_xml(bytes, part, &mut budget)?;
    let mut element = root
        .child_mut("cSld")
        .and_then(|data| data.child_mut("spTree"))
        .ok_or_else(|| write_error(part, "missing shape tree"))?
        .clone();
    for &index in shape_path {
        let mut slots: Vec<_> = element.children.into_iter().map(Some).collect();
        let paths = shape_slots(slots.iter().map(Option::as_ref), package.shape_elements);
        let slot = paths
            .get(index)
            .ok_or_else(|| write_error(part, "missing source shape"))?;
        element = element_at_path(slots[slot.position].as_mut().unwrap(), &slot.path)
            .ok_or_else(|| write_error(part, "missing source shape"))?
            .clone();
    }
    let body = match target {
        TextTarget::Body => element.child_mut("txBody"),
        TextTarget::TableCell { row, cell } => element
            .child_mut("graphic")
            .and_then(|graphic| graphic.child_mut("graphicData"))
            .and_then(|data| data.child_mut("tbl"))
            .and_then(|table| nth_child_mut(table, "tr", *row))
            .and_then(|row| nth_child_mut(row, "tc", *cell))
            .and_then(|cell| cell.child_mut("txBody")),
    };
    Ok(body
        .into_iter()
        .flat_map(|body| body.children_named("p"))
        .map(|paragraph| String::from_utf8(serialize_xml_fragment(paragraph)).unwrap())
        .collect())
}

/// A paragraph's markup with only its properties (`a:pPr`) and its end mark kept: a template that
/// gives a new paragraph the source's paragraph properties but none of its runs, so new text takes
/// no language or link from text it never held.
///
/// Shared with the PPTX edit crate; internal, not a stable API.
#[doc(hidden)]
pub fn paragraph_properties_template(xml: &str) -> Result<String, PptxError> {
    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);
    let mut paragraph = parse_xml(xml.as_bytes(), "paragraph", &mut budget)?;
    paragraph.children.retain(|child| {
        matches!(child, XmlNode::Element(element)
            if matches!(element.local_name(), "pPr" | "endParaRPr"))
    });
    if let Some(end) = paragraph.child_mut("endParaRPr") {
        end.attributes.remove("lang");
    }
    Ok(String::from_utf8(serialize_xml_fragment(&paragraph)).unwrap())
}

/// Letters that stand side by side in a line, and where the file has them.
///
/// Shared with the PPTX edit crate; internal, not a stable API.
#[doc(hidden)]
#[derive(Clone, Debug, PartialEq)]
pub struct Letters {
    pub text: String,
    /// The line of the file and the first byte in its text; `None` for letters that came later.
    pub place: Option<(usize, usize)>,
}

/// The lines of a text body as the file has them, for letters that stand in another line now.
///
/// Shared with the PPTX edit crate; internal, not a stable API.
#[doc(hidden)]
pub struct FileLines(Vec<FileLine>);

struct FileLine {
    name: String,
    namespaces: BTreeMap<String, String>,
    runs: Vec<XmlElement>,
    /// Where the text of each run ends in the text of the line.
    ends: Vec<usize>,
}

#[doc(hidden)]
impl FileLines {
    pub fn parse(lines: &[String]) -> Result<Self, PptxError> {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let lines = lines.iter().map(|xml| {
            let line = parse_xml(xml.as_bytes(), "paragraph", &mut budget)?;
            let runs: Vec<_> = line_runs(&line).cloned().collect();
            let mut end = 0;
            let ends = runs.iter().map(|run| {
                end += run_text(run).len();
                end
            });
            let ends = ends.collect();
            let namespaces = line.attributes.into_iter();
            Ok(FileLine {
                name: line.name,
                namespaces: namespaces.filter(|(name, _)| is_namespace(name)).collect(),
                runs,
                ends,
            })
        });
        lines.collect::<Result<_, _>>().map(Self)
    }

    /// The markup of a line of `letters` with the properties of `template`: every letter of the
    /// file in its run, every other one in a run without properties. It spells the line, so
    /// writing the line over it compares place with place. `None` where the file reads otherwise.
    pub fn line(
        &self,
        template: Option<&str>,
        letters: &[Letters],
    ) -> Result<Option<String>, PptxError> {
        let Some((first, _)) = letters.iter().find_map(|part| part.place) else {
            return Ok(None);
        };
        let Some(name) = self.0.get(first).map(|line| &line.name) else {
            return Ok(None);
        };
        let prefix = name.strip_suffix('p').unwrap_or_default();
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let mut paragraph = match template {
            Some(xml) => parse_xml(xml.as_bytes(), "paragraph", &mut budget)?,
            None => XmlElement::new(name.clone()),
        };
        if line_runs(&paragraph).next().is_some() {
            return Ok(None);
        }
        for part in letters {
            let Some((line, byte)) = part.place else {
                let text = XmlElement::new(format!("{prefix}t")).with_text(part.text.as_str());
                let run = XmlElement::new(format!("{prefix}r")).with_child(text);
                paragraph.children.push(XmlNode::Element(run));
                continue;
            };
            let Some(runs) = self.0.get(line).and_then(|line| line.cut(byte, &part.text)) else {
                return Ok(None);
            };
            paragraph
                .children
                .extend(runs.into_iter().map(XmlNode::Element));
        }
        Ok(Some(
            String::from_utf8(serialize_xml_fragment(&paragraph)).unwrap(),
        ))
    }
}

impl FileLine {
    /// The runs of `text`, which starts at `byte`.
    fn cut(&self, byte: usize, text: &str) -> Option<Vec<XmlElement>> {
        let first = self.ends.partition_point(|end| *end <= byte);
        let mut start = first.checked_sub(1).map_or(0, |before| self.ends[before]);
        let mut left = text;
        let mut runs = Vec::new();
        for (run, &end) in self.runs.iter().zip(&self.ends).skip(first) {
            if left.is_empty() {
                break;
            }
            #[cfg(test)]
            tests::RUNS_READ.with(|read| read.set(read.get() + 1));
            let own = run_text(run);
            let own = own.get(byte.max(start) - start..)?;
            let own = own.get(..own.len().min(left.len()))?;
            left = left.strip_prefix(own)?;
            runs.push(self.moved(run, own));
            start = end;
        }
        left.is_empty().then_some(runs)
    }

    /// A run for another line. Clicks stay behind, since the session knows which letters have
    /// one, a field becomes its text, and of the paint only a plain colour comes along: that the
    /// session compares with its own.
    fn moved(&self, run: &XmlElement, text: &str) -> XmlElement {
        let mut run = run.clone();
        if run.local_name() == "fld" {
            let prefix = run.name.strip_suffix("fld").unwrap_or_default();
            run.name = format!("{prefix}r");
            run.attributes.retain(|name, _| is_namespace(name));
            run.children.retain(|child| {
                matches!(child, XmlNode::Element(child) if matches!(child.local_name(), "rPr" | "t"))
            });
        }
        if let Some(t) = run.child_mut("t") {
            t.children = vec![XmlNode::Text(text.to_owned())];
        }
        let declared = run.attributes.clone();
        if let Some(properties) = run.child_mut("rPr") {
            let linked = properties.child("hlinkClick").is_some();
            properties.children.retain(|child| {
                let XmlNode::Element(child) = child else {
                    return true;
                };
                match child.local_name() {
                    "hlinkClick" | "hlinkMouseOver" => false,
                    "uFill" => !linked,
                    "solidFill" => child
                        .child_elements()
                        .flat_map(XmlElement::child_elements)
                        .all(|change| !change.local_name().starts_with("alpha")),
                    "noFill" | "gradFill" | "blipFill" | "pattFill" | "grpFill" => false,
                    _ => true,
                }
            });
            let namespaces = declared.into_iter().filter(|(name, _)| is_namespace(name));
            for (name, value) in namespaces.chain(self.namespaces.clone()) {
                properties.attributes.entry(name).or_insert(value);
            }
        }
        run
    }
}

fn table_cell_mut(element: &mut XmlElement, row: usize, cell: usize) -> Option<&mut XmlElement> {
    element
        .child_mut("graphic")
        .and_then(|graphic| graphic.child_mut("graphicData"))
        .and_then(|data| data.child_mut("tbl"))
        .and_then(|table| nth_child_mut(table, "tr", row))
        .and_then(|row| nth_child_mut(row, "tc", cell))
}

fn empty_table_runs(
    element: &mut XmlElement,
    text: &TextWrite,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> Vec<(usize, XmlElement)> {
    let TextTarget::TableCell { row, cell } = text.target else {
        return Vec::new();
    };
    let Some(body) = table_cell_mut(element, row, cell).and_then(|cell| cell.child_mut("txBody"))
    else {
        return Vec::new();
    };
    text.paragraphs
        .iter()
        .enumerate()
        .filter_map(|(index, paragraph)| {
            if !paragraph.rebuild || paragraph.runs.iter().any(|run| !run.text.is_empty()) {
                return None;
            }
            let source = body.children_named("p").nth(paragraph.source_index?)?;
            let mut run = source.children_named("r").next()?.clone();
            run.children.retain(
                |child| matches!(child, XmlNode::Element(element) if element.local_name() == "rPr"),
            );
            if let Some(style) = paragraph.runs.first() {
                if run.child("rPr").is_none() {
                    run.children.insert(
                        0,
                        XmlNode::Element(XmlElement::new(prefixes.drawing("rPr"))),
                    );
                }
                apply_run_properties(
                    run.child_mut("rPr").unwrap(),
                    &style.properties,
                    theme,
                    prefixes,
                );
            }
            let name = source.children_named("r").next()?.child("t")?.name.clone();
            run.children.push(XmlNode::Element(XmlElement::new(name)));
            Some((index, run))
        })
        .collect()
}

/// The frame width of a table whose grid adds up to another one.
fn ignored_frame_width(frame: &XmlElement) -> Option<i64> {
    let width = numeric_attribute(frame.child("xfrm")?.child("ext"), "cx")?;
    let table = frame.child("graphic")?.child("graphicData")?.child("tbl")?;
    let columns: i128 = column_widths(table.child("tblGrid")?)?
        .into_iter()
        .map(i128::from)
        .sum();
    (columns != i128::from(width)).then_some(width)
}

/// Every column's width, if the grid gives each one.
fn column_widths(grid: &XmlElement) -> Option<Vec<i64>> {
    grid.children_named("gridCol")
        .map(|column| numeric_attribute(Some(column), "w").filter(|width| *width > 0))
        .collect()
}

/// Scales a table's columns to its written width: PowerPoint sizes a table from
/// its grid, so a resized frame alone would be ignored.
fn fit_table_grid(frame: &mut XmlElement, width: i64) {
    let Some(grid) = frame
        .child_mut("graphic")
        .and_then(|graphic| graphic.child_mut("graphicData"))
        .and_then(|data| data.child_mut("tbl"))
        .and_then(|table| table.child_mut("tblGrid"))
    else {
        return;
    };
    let Some(columns) = column_widths(grid) else {
        return;
    };
    let count = columns.len() as i128;
    let total: i128 = columns.iter().copied().map(i128::from).sum();
    let spare = i128::from(width) - count;
    if columns.is_empty() || total == i128::from(width) || spare < 0 || width > MAX_SAFE_EMU {
        return;
    }
    // One unit per column first, or a narrow column rounds to none.
    let mut offset = 0;
    let mut widths = columns.into_iter().map(|column| {
        let start = offset * spare / total;
        offset += i128::from(column);
        1 + offset * spare / total - start
    });
    for node in &mut grid.children {
        if let XmlNode::Element(column) = node
            && column.local_name() == "gridCol"
            && let Some(width) = widths.next()
        {
            column.set_attribute("w", width.to_string());
        }
    }
}

fn patch_table(
    element: &mut XmlElement,
    structure: &TableStructure,
    part: &str,
) -> Result<(), PptxError> {
    if structure.grid.is_empty()
        || structure.rows.is_empty()
        || structure.grid.len() != structure.columns.len()
        || structure.grid.len() != structure.copied_columns.len()
        || structure.rows.iter().any(|row| {
            row.cells.len() != structure.grid.len()
                || row.copied_cells.len() != structure.grid.len()
        })
    {
        return Err(write_error(
            part,
            "table structure grid and cell counts must agree",
        ));
    }
    let table = element
        .child_mut("graphic")
        .and_then(|graphic| graphic.child_mut("graphicData"))
        .and_then(|data| data.child_mut("tbl"))
        .ok_or_else(|| write_error(part, "table structure target is not a table"))?;
    let mut used: HashSet<String> = table
        .descendants_named("rowId")
        .into_iter()
        .chain(table.descendants_named("colId"))
        .chain(table.descendants_named("creationId"))
        .flat_map(|element| element.attributes.values())
        .cloned()
        .collect();
    let mut next_id = used
        .iter()
        .filter_map(|value| value.parse::<u64>().ok())
        .max()
        .unwrap_or(0);
    let original_rows: Vec<_> = table.children_named("tr").cloned().collect();
    let grid = table
        .child_mut("tblGrid")
        .ok_or_else(|| write_error(part, "table has no grid"))?;
    let originals: Vec<_> = grid.children_named("gridCol").cloned().collect();
    let columns = structure
        .grid
        .iter()
        .zip(&structure.columns)
        .zip(&structure.copied_columns)
        .map(|((width, source), copied)| {
            let mut column = originals
                .get(*source)
                .cloned()
                .ok_or_else(|| write_error(part, "table source grid column is out of range"))?;
            column.set_attribute("w", width.to_string());
            if *copied {
                fresh_table_ids(&mut column, &mut next_id, &mut used, part)?;
            }
            Ok(XmlNode::Element(column))
        })
        .collect::<Result<Vec<_>, PptxError>>()?;
    replace_children(grid, "gridCol", columns);
    let rows = structure
        .rows
        .iter()
        .map(|source| {
            let mut row = original_rows
                .get(source.source_row)
                .cloned()
                .ok_or_else(|| write_error(part, "table source row is out of range"))?;
            row.set_attribute("h", source.height.to_string());
            let cells = source
                .cells
                .iter()
                .zip(&source.copied_cells)
                .map(|(&[r, c], copied)| {
                    let mut cell = original_rows
                        .get(r)
                        .and_then(|row| row.children_named("tc").nth(c))
                        .cloned()
                        .ok_or_else(|| write_error(part, "table source cell is out of range"))?;
                    if *copied && !source.copied {
                        fresh_table_ids(&mut cell, &mut next_id, &mut used, part)?;
                    }
                    Ok(XmlNode::Element(cell))
                })
                .collect::<Result<Vec<_>, PptxError>>()?;
            replace_children(&mut row, "tc", cells);
            if source.copied {
                fresh_table_ids(&mut row, &mut next_id, &mut used, part)?;
            }
            Ok(XmlNode::Element(row))
        })
        .collect::<Result<Vec<_>, PptxError>>()?;
    replace_children(table, "tr", rows);
    Ok(())
}

fn fresh_table_ids(
    element: &mut XmlElement,
    next: &mut u64,
    used: &mut HashSet<String>,
    part: &str,
) -> Result<(), PptxError> {
    if matches!(element.local_name(), "rowId" | "colId" | "creationId") {
        for (key, value) in &mut element.attributes {
            if matches!(key.rsplit(':').next(), Some("val" | "id")) {
                loop {
                    *next = next
                        .checked_add(1)
                        .filter(|id| *id <= u64::from(u32::MAX))
                        .ok_or_else(|| write_error(part, "table identifier range exhausted"))?;
                    let candidate = if value.parse::<u64>().is_ok() {
                        next.to_string()
                    } else {
                        format!("{{FFFFFFFF-FFFF-4FFF-8FFF-{:012X}}}", *next)
                    };
                    if used.insert(candidate.clone()) {
                        *value = candidate;
                        break;
                    }
                }
            }
        }
    }
    for child in &mut element.children {
        if let XmlNode::Element(child) = child {
            fresh_table_ids(child, next, used, part)?;
        }
    }
    Ok(())
}

fn replace_children(parent: &mut XmlElement, local: &str, replacements: Vec<XmlNode>) {
    let at = parent
        .children
        .iter()
        .position(
            |child| matches!(child, XmlNode::Element(element) if element.local_name() == local),
        )
        .unwrap_or(parent.children.len());
    parent.children.retain(
        |child| !matches!(child, XmlNode::Element(element) if element.local_name() == local),
    );
    parent.children.splice(at..at, replacements);
}

fn text_body_mut<'a>(
    element: &'a mut XmlElement,
    target: &TextTarget,
    part: &str,
) -> Result<&'a mut XmlElement, PptxError> {
    match *target {
        TextTarget::Body => element.child_mut("txBody"),
        TextTarget::TableCell { row, cell } => {
            table_cell_mut(element, row, cell).and_then(|cell| cell.child_mut("txBody"))
        }
    }
    .ok_or_else(|| write_error(part, "text target has no body"))
}

fn patch_text(
    element: &mut XmlElement,
    text: &TextWrite,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
    part: &str,
) -> Result<(), PptxError> {
    let body = text_body_mut(element, &text.target, part)?;
    if let Some(TextAutofit::Normal {
        font_scale,
        line_space_reduction,
    }) = &text.autofit
    {
        if body.child("bodyPr").is_none() {
            body.children.insert(
                0,
                XmlNode::Element(XmlElement::new(prefixes.drawing("bodyPr"))),
            );
        }
        let properties = body.child_mut("bodyPr").unwrap();
        if properties.child("normAutofit").is_none() {
            let position = properties.children.iter().position(|child| {
                matches!(child, XmlNode::Element(element) if matches!(element.local_name(), "scene3d" | "sp3d" | "flatTx" | "extLst"))
            }).unwrap_or(properties.children.len());
            properties.children.insert(
                position,
                XmlNode::Element(XmlElement::new(prefixes.drawing("normAutofit"))),
            );
        }
        let autofit = properties.child_mut("normAutofit").unwrap();
        if let Some(scale) = font_scale {
            autofit.set_attribute("fontScale", format_fixed(scale * 100_000.0));
        }
        if let Some(reduction) = line_space_reduction {
            autofit.set_attribute("lnSpcReduction", format_fixed(reduction * 100_000.0));
        }
    }
    rebuild_paragraphs(body, &text.paragraphs, theme, prefixes)?;
    Ok(())
}

fn nth_child_mut<'a>(
    parent: &'a mut XmlElement,
    local: &str,
    index: usize,
) -> Option<&'a mut XmlElement> {
    parent
        .children
        .iter_mut()
        .filter_map(|child| match child {
            XmlNode::Element(element) if element.local_name() == local => Some(element),
            _ => None,
        })
        .nth(index)
}

fn rebuild_paragraphs(
    body: &mut XmlElement,
    paragraphs: &[ParagraphWrite],
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> Result<(), PptxError> {
    let mut preamble = Vec::new();
    let mut originals: Vec<XmlElement> = Vec::new();
    for child in std::mem::take(&mut body.children) {
        match child {
            XmlNode::Element(element) if element.local_name() == "p" => {
                originals.push(element);
            }
            XmlNode::Text(text) if text.trim().is_empty() => {}
            other => preamble.push(other),
        }
    }
    let mut children = preamble;
    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);
    for paragraph in paragraphs {
        let source = if let Some(first) = paragraph.source_paragraphs.first() {
            first
                .as_ref()
                .map(|xml| parse_xml(xml.as_bytes(), "paragraph", &mut budget))
                .transpose()?
        } else if let Some(xml) = &paragraph.preserved_xml {
            Some(parse_xml(xml.as_bytes(), "paragraph", &mut budget)?)
        } else {
            paragraph
                .source_index
                .and_then(|index| originals.get(index).cloned())
        };
        let mut source = source;
        for xml in paragraph.source_paragraphs.iter().skip(1) {
            let source = source.get_or_insert_with(|| XmlElement::new(prefixes.drawing("p")));
            if let Some(xml) = xml {
                let next = parse_xml(xml.as_bytes(), "paragraph", &mut budget)?;
                if next.child("endParaRPr").is_some() {
                    source.children.retain(|child| {
                        !matches!(child, XmlNode::Element(element) if element.local_name() == "endParaRPr")
                    });
                }
                source.children.extend(
                    next.child_elements()
                        .filter(|child| {
                            is_run_element(child.local_name()) || child.local_name() == "endParaRPr"
                        })
                        .cloned()
                        .map(XmlNode::Element),
                );
            }
        }
        let element = match source {
            Some(element) if !paragraph.rebuild => element,
            source => build_paragraph(paragraph, source, theme, prefixes),
        };
        children.push(XmlNode::Element(element));
    }
    if children
        .iter()
        .all(|child| !matches!(child, XmlNode::Element(element) if element.local_name() == "p"))
    {
        children.push(XmlNode::Element(XmlElement::new(prefixes.drawing("p"))));
    }
    body.children = children;
    Ok(())
}

fn is_run_element(local: &str) -> bool {
    matches!(local, "r" | "br" | "fld")
}

/// A link's relationship id and action.
type LinkTarget = (Option<String>, Option<String>);

/// The target of a run's `a:hlinkClick`, if it has one.
fn link_target(run: &XmlElement) -> Option<LinkTarget> {
    let link = run.child("rPr")?.child("hlinkClick")?;
    let id = link
        .attribute("r:id")
        .or_else(|| link.attribute_local("id"));
    let action = link.attribute("action");
    Some((id.map(str::to_owned), action.map(str::to_owned)))
}

/// What a link looks like in the file, so that it can stand elsewhere in its text body.
#[derive(Clone, PartialEq)]
struct LinkMarkup {
    link: XmlElement,
    /// The `a:uFill` that hides the link's underline.
    underline: Option<XmlElement>,
    /// The namespaces declared on the line, the run and its properties.
    namespaces: BTreeMap<String, String>,
    /// Links to this target differ in the text body, in their tip for example: which of them a
    /// letter belongs to is not known, so it gets the target alone.
    bare: bool,
}

type Links = HashMap<LinkTarget, LinkMarkup>;

fn is_namespace(name: &str) -> bool {
    name == "xmlns" || name.starts_with("xmlns:")
}

fn line_runs(paragraph: &XmlElement) -> impl Iterator<Item = &XmlElement> {
    let children = paragraph.child_elements();
    children.filter(|child| is_run_element(child.local_name()))
}

/// The text of each line of a text body, and its links.
fn source_lines(body: &XmlElement) -> (Vec<String>, Links) {
    let mut links = Links::new();
    let lines = body.children_named("p").map(|paragraph| {
        let mut text = String::new();
        for run in line_runs(paragraph) {
            text.push_str(&run_text(run));
            collect_link(paragraph, run, &mut links);
        }
        text
    });
    (lines.collect(), links)
}

fn collect_link(paragraph: &XmlElement, run: &XmlElement, links: &mut Links) {
    let (Some(target), Some(properties)) = (link_target(run), run.child("rPr")) else {
        return;
    };
    let Some(link) = properties.child("hlinkClick") else {
        return;
    };
    let underline = properties.child("uFill");
    let namespaces = [paragraph, run, properties]
        .into_iter()
        .flat_map(|element| &element.attributes)
        .filter(|(name, _)| is_namespace(name))
        .map(|(name, value)| (name.clone(), value.clone()))
        .collect();
    match links.entry(target) {
        Entry::Vacant(entry) => {
            entry.insert(LinkMarkup {
                link: link.clone(),
                underline: underline.cloned(),
                namespaces,
                bare: false,
            });
        }
        Entry::Occupied(mut known) => {
            let known = known.get_mut();
            if !known.bare
                && (known.link != *link
                    || known.underline.as_ref() != underline
                    || known.namespaces != namespaces)
            {
                known.bare = true;
                known.underline = None;
                known.link.children.clear();
                known.link.attributes.retain(|name, _| {
                    is_namespace(name) || matches!(local_name(name), "id" | "action")
                });
            }
        }
    }
}

/// Rebuilt runs take their markup from the source run they resemble, or from none: gives letters
/// without a link the one they have in the session. A missing mark is no removed link: what has a
/// link or another click keeps it, and a link that the line has on a letter without a mark is not
/// given a second time.
fn give_links(
    paragraph: &mut XmlElement,
    ranges: &[LinkTextColor],
    links: &Links,
    prefixes: &Prefixes,
) {
    let within = |start: usize, end: usize| {
        let first = ranges.partition_point(|wanted| wanted.range.end <= start);
        let ranges = ranges[first..].iter();
        ranges.take_while(move |wanted| wanted.range.start < end)
    };
    let writable = |run: &XmlElement| {
        let click = run.child("rPr").and_then(|p| p.child("hlinkClick"));
        run.local_name() == "r" && click.is_none()
    };
    let mut unmarked = HashSet::new();
    let mut lacks = false;
    let mut offset = 0;
    for run in line_runs(paragraph) {
        let start = offset;
        offset += run_text(run).len();
        let marked: usize = within(start, offset)
            .map(|wanted| wanted.range.end.min(offset) - wanted.range.start.max(start))
            .sum();
        if marked < offset - start {
            unmarked.extend(link_target(run));
        }
        lacks |= marked > 0 && writable(run);
    }
    if !lacks {
        return;
    }
    let mut offset = 0;
    for node in std::mem::take(&mut paragraph.children) {
        let mut run = match node {
            XmlNode::Element(run) if is_run_element(run.local_name()) => run,
            other => {
                paragraph.children.push(other);
                continue;
            }
        };
        let text = run_text(&run);
        let start = offset;
        offset += text.len();
        let mut given = Vec::new();
        for wanted in within(start, offset).filter(|_| writable(&run)) {
            let from = wanted.range.start.saturating_sub(start);
            let to = wanted.range.end.min(offset) - start;
            let target = (wanted.relationship_id.clone(), wanted.action.clone());
            if from < to
                && !unmarked.contains(&target)
                && text.get(from..to).is_some()
                && let Some(markup) = links.get(&target)
            {
                given.push((from..to, markup));
            }
        }
        if given.is_empty() {
            paragraph.children.push(XmlNode::Element(run));
            continue;
        }
        if let Some(t) = run.child_mut("t") {
            t.children.clear();
        }
        let mut push = |range: Range<usize>, markup: Option<&LinkMarkup>| {
            if range.is_empty() {
                return;
            }
            let mut piece = run.clone();
            if let Some(t) = piece.child_mut("t") {
                t.children.push(XmlNode::Text(text[range].to_owned()));
            }
            if let Some(markup) = markup {
                set_link(&mut piece, markup, prefixes);
            }
            paragraph.children.push(XmlNode::Element(piece));
        };
        let mut cursor = 0;
        for (range, markup) in given {
            push(cursor..range.start, None);
            cursor = range.end;
            push(range, Some(markup));
        }
        push(cursor..text.len(), None);
    }
}

fn set_link(run: &mut XmlElement, markup: &LinkMarkup, prefixes: &Prefixes) {
    if run.child("rPr").is_none() {
        let properties = XmlElement::new(prefixes.drawing("rPr"));
        run.children.insert(0, XmlNode::Element(properties));
    }
    let Some(properties) = run.child_mut("rPr") else {
        return;
    };
    let underlined = properties.child("uFill").is_some() || properties.child("uFillTx").is_some();
    let mut insert = |mut element: XmlElement, followers: &[&str]| {
        for (name, value) in &markup.namespaces {
            if !element.attributes.contains_key(name) {
                element.set_attribute(name.clone(), value.clone());
            }
        }
        let follows = |child: &XmlNode| match child {
            XmlNode::Element(child) => followers.contains(&child.local_name()),
            XmlNode::Text(_) => false,
        };
        let at = properties.children.iter().position(follows);
        let at = at.unwrap_or(properties.children.len());
        properties.children.insert(at, XmlNode::Element(element));
    };
    insert(markup.link.clone(), &["hlinkMouseOver", "rtl", "extLst"]);
    if let Some(underline) = markup.underline.as_ref().filter(|_| !underlined) {
        insert(
            underline.clone(),
            &["latin", "ea", "cs", "sym", "hlinkClick"],
        );
    }
}

fn apply_link_text_colors(
    paragraph: &mut XmlElement,
    colors: &[LinkTextColor],
    prefixes: &Prefixes,
) {
    let mut offset = 0;
    for node in std::mem::take(&mut paragraph.children) {
        let XmlNode::Element(mut run) = node else {
            paragraph.children.push(node);
            continue;
        };
        if !is_run_element(run.local_name()) {
            paragraph.children.push(XmlNode::Element(run));
            continue;
        }
        let text = run_text(&run);
        let properties = parse_run_properties(run.child("rPr"));
        let field = run.local_name() == "fld";
        let ranges = LinkTextColor::ranges(colors, offset, &text, &properties)
            .filter(|range| !field || *range == (0..text.len()));
        offset += text.len();
        let mut cursor = 0;
        for range in ranges {
            if range.start == 0 && range.end == text.len() {
                keep_link_text_color(&mut run, prefixes);
                break;
            }
            if cursor == 0 {
                run.child_mut("t").unwrap().children.clear();
            }
            let piece = |value: &str| {
                let mut piece = run.clone();
                let t = piece.child_mut("t").unwrap();
                t.children.push(XmlNode::Text(value.to_owned()));
                piece
            };
            if cursor < range.start {
                let plain = piece(&text[cursor..range.start]);
                paragraph.children.push(XmlNode::Element(plain));
            }
            cursor = range.end;
            let mut flagged = piece(&text[range]);
            keep_link_text_color(&mut flagged, prefixes);
            paragraph.children.push(XmlNode::Element(flagged));
        }
        if cursor == 0 || cursor < text.len() {
            if cursor > 0 {
                let t = run.child_mut("t").unwrap();
                t.children.push(XmlNode::Text(text[cursor..].to_owned()));
            }
            paragraph.children.push(XmlNode::Element(run));
        }
    }
}

fn keep_link_text_color(run: &mut XmlElement, prefixes: &Prefixes) {
    const NAMESPACE: &str = "http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor";
    let Some(link) = run.child_mut("rPr").and_then(|p| p.child_mut("hlinkClick")) else {
        return;
    };
    if link.child("extLst").is_none() {
        let list = XmlElement::new(prefixes.drawing("extLst"));
        link.children.push(XmlNode::Element(list));
    }
    let list = link.child_mut("extLst").unwrap();
    for child in &mut list.children {
        if let XmlNode::Element(extension) = child
            && let Some(color) = extension.child_mut("hlinkClr")
        {
            color.set_attribute("val", "tx");
            return;
        }
    }
    let color = XmlElement::new("ahyp:hlinkClr")
        .with_attribute("xmlns:ahyp", NAMESPACE)
        .with_attribute("val", "tx");
    let extension = XmlElement::new(prefixes.drawing("ext"))
        .with_attribute("uri", "{A12FA001-AC4F-418D-AE19-62706E023703}")
        .with_child(color);
    list.children.push(XmlNode::Element(extension));
}

/// One piece of the paragraph's target text: a line break or a styled span.
struct RunSegment<'a> {
    line_break: bool,
    text: &'a str,
    properties: &'a RunProperties,
}

fn run_segments(runs: &[RunWrite]) -> Vec<RunSegment<'_>> {
    let mut segments = Vec::new();
    for run in runs {
        for (index, piece) in run.text.split('\n').enumerate() {
            if index > 0 {
                segments.push(RunSegment {
                    line_break: true,
                    text: "",
                    properties: &run.properties,
                });
            }
            if !piece.is_empty() {
                segments.push(RunSegment {
                    line_break: false,
                    text: piece,
                    properties: &run.properties,
                });
            }
        }
    }
    segments
}

/// Matches text and modeled styling against a source run.
fn segment_matches(element: &XmlElement, segment: &RunSegment<'_>, theme: Option<&Theme>) -> bool {
    if element.local_name() == "br" {
        return segment.line_break;
    }
    if segment.line_break {
        return false;
    }
    let text = element
        .child("t")
        .map(XmlElement::text_content)
        .unwrap_or_default();
    if text != segment.text {
        return false;
    }
    let source = parse_run_properties(element.child("rPr"));
    let target = segment.properties;
    source.baseline_pct == target.baseline_pct
        && source.bold == target.bold
        && source.italic == target.italic
        && source.font_size_pt == target.font_size_pt
        && source.spacing_pt == target.spacing_pt
        && source.kern_pt == target.kern_pt
        && source.underline == target.underline
        && source.strike == target.strike
        && source.caps == target.caps
        && source.font_family == target.font_family
        && target
            .east_asian_font_family
            .as_ref()
            .is_none_or(|ea| source.east_asian_font_family.as_ref() == Some(ea))
        && resolve_color_value_to_hex_with_theme(source.color.as_ref(), theme)
            == resolve_color_value_to_hex_with_theme(target.color.as_ref(), theme)
}

fn build_paragraph(
    write: &ParagraphWrite,
    source: Option<XmlElement>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> XmlElement {
    let (mut paragraph, source_runs) = match source {
        Some(mut element) => {
            let mut runs = Vec::new();
            let mut kept = Vec::new();
            for child in std::mem::take(&mut element.children) {
                match child {
                    XmlNode::Element(child) if is_run_element(child.local_name()) => {
                        runs.push(child);
                    }
                    XmlNode::Text(text) if text.trim().is_empty() => {}
                    other => kept.push(other),
                }
            }
            element.children = kept;
            (element, runs)
        }
        None => (XmlElement::new(prefixes.drawing("p")), Vec::new()),
    };
    let fresh = write.source_index.is_none();
    if write.properties_changed || fresh {
        apply_paragraph_properties(&mut paragraph, write, prefixes);
    }
    let segments = run_segments(&write.runs);
    let mut front = 0;
    let mut back = 0;
    while front < source_runs.len()
        && front < segments.len()
        && segment_matches(&source_runs[front], &segments[front], theme)
    {
        let steals = front + 1 < source_runs.len() - back
            && segment_matches(&source_runs[front + 1], &segments[front], theme)
            && source_span_len(&source_runs, front + 1..source_runs.len() - back)
                > target_span_len(&segments, front + 1..segments.len() - back);
        if steals {
            break;
        }
        front += 1;
    }
    while back < source_runs.len() - front
        && back < segments.len() - front
        && segment_matches(
            &source_runs[source_runs.len() - 1 - back],
            &segments[segments.len() - 1 - back],
            theme,
        )
    {
        let src = source_runs.len() - 1 - back;
        let seg = segments.len() - 1 - back;
        let steals = src > front
            && segment_matches(&source_runs[src - 1], &segments[seg], theme)
            && source_span_len(&source_runs, front..src) > target_span_len(&segments, front..seg);
        if steals {
            break;
        }
        back += 1;
    }
    let tail_start = source_runs.len() - back;
    let rebuilt = span_elements(
        &segments[front..segments.len() - back],
        &source_runs,
        front..tail_start,
        theme,
        prefixes,
    );
    let mut runs: Vec<XmlNode> = Vec::with_capacity(segments.len());
    let mut source_runs = source_runs.into_iter();
    for (element, segment) in source_runs.by_ref().take(front).zip(&segments) {
        let element = sized_line_break(element, segment, &paragraph, prefixes);
        runs.push(XmlNode::Element(element));
    }
    runs.extend(rebuilt);
    let tail = &segments[segments.len() - back..];
    for (element, segment) in source_runs.skip(tail_start - front).zip(tail) {
        let element = sized_line_break(element, segment, &paragraph, prefixes);
        runs.push(XmlNode::Element(element));
    }
    let position = paragraph
        .children
        .iter()
        .position(|child| {
            matches!(child, XmlNode::Element(element) if element.local_name() == "endParaRPr")
        })
        .unwrap_or(paragraph.children.len());
    paragraph.children.splice(position..position, runs);
    paragraph
}

/// A run of the file as it is, or a line break with the size it was given: a line break draws
/// nothing, but its size makes its line higher. One that holds anything but its properties stays as
/// it is.
fn sized_line_break(
    mut element: XmlElement,
    segment: &RunSegment<'_>,
    paragraph: &XmlElement,
    prefixes: &Prefixes,
) -> XmlElement {
    let source = parse_run_properties(element.child("rPr")).font_size_pt;
    let size = segment.properties.font_size_pt;
    let (true, Some(size)) = (segment.line_break && size != source, size) else {
        return element;
    };
    let plain = is_drawing(&element, "br", &[&element, paragraph], prefixes)
        && element.child_elements().count() < 2
        && element.children.iter().all(|child| match child {
            XmlNode::Element(own) => is_drawing(own, "rPr", &[own, &element, paragraph], prefixes),
            XmlNode::Text(text) => text.trim().is_empty(),
        });
    if !plain {
        return element;
    }
    if element.child_elements().next().is_none() {
        let prefix = element.name.strip_suffix("br").unwrap_or_default();
        let properties = XmlNode::Element(XmlElement::new(format!("{prefix}rPr")));
        element.children.insert(0, properties);
    }
    if let Some(properties) = element.child_mut("rPr") {
        properties.set_attribute("sz", format_fixed(size * 100.0));
    }
    element
}

/// Whether `element` is the DrawingML element `local`. Its prefix is the one a scope declares for it,
/// the nearest first, or else the one the slide uses.
fn is_drawing(
    element: &XmlElement,
    local: &str,
    scopes: &[&XmlElement],
    prefixes: &Prefixes,
) -> bool {
    let (prefix, name) = element.name.split_once(':').unwrap_or(("", &element.name));
    let declaration = match prefix {
        "" => "xmlns".to_owned(),
        prefix => format!("xmlns:{prefix}"),
    };
    let declared = scopes
        .iter()
        .find_map(|scope| scope.attribute(&declaration));
    name == local && declared.map_or(prefix == prefixes.drawing, |space| space == DRAWINGML_NS)
}

/// Target slice rebuilt onto one source run.
struct TargetRange {
    end: usize,
    source: usize,
    /// Source text kept unchanged, in order.
    verbatim: bool,
    /// Intact `a:fld` kept as a field.
    field: bool,
}

/// Rebuilds the span onto source runs, preserving unmodeled markup.
fn span_elements(
    segments: &[RunSegment<'_>],
    source_runs: &[XmlElement],
    span: Range<usize>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> Vec<XmlNode> {
    if source_runs.is_empty() {
        return segments
            .iter()
            .map(|segment| XmlNode::Element(segment_element(segment, None, theme, prefixes)))
            .collect();
    }
    let ranges = align_span(segments, source_runs, span);
    let mut output = Vec::new();
    let mut last_source = None;
    let mut offset = 0;
    let mut range_index = 0;
    let mut range_start = 0;
    for segment in segments {
        let mut remaining = segment.text;
        loop {
            while ranges[range_index].end <= offset {
                range_start = ranges[range_index].end;
                range_index += 1;
            }
            let range = &ranges[range_index];
            let source = &source_runs[range.source];
            if segment.line_break {
                let template = if source.local_name() == "br"
                    || source
                        .child("rPr")
                        .is_some_and(|properties| properties.child("gradFill").is_some())
                {
                    source.child("rPr")
                } else {
                    None
                };
                output.push(XmlNode::Element(segment_element(
                    segment, template, theme, prefixes,
                )));
                last_source = None;
                offset += 1;
                break;
            }
            let length = remaining.len().min(range.end - offset);
            let piece = RunSegment {
                text: &remaining[..length],
                ..*segment
            };
            let element = if range.field && offset == range_start && offset + length == range.end {
                field_element(source, &piece, theme, prefixes)
            } else {
                segment_element(&piece, source.child("rPr"), theme, prefixes)
            };
            let previous = output.last_mut().and_then(|node| match node {
                XmlNode::Element(previous)
                    if last_source == Some(range.source)
                        && previous.local_name() == "r"
                        && element.local_name() == "r"
                        && previous.child("rPr") == element.child("rPr") =>
                {
                    previous.child_mut("t")
                }
                _ => None,
            });
            if let Some(previous) = previous {
                previous.children.push(XmlNode::Text(piece.text.to_owned()));
            } else {
                output.push(XmlNode::Element(element));
            }
            last_source = Some(range.source);
            offset += length;
            remaining = &remaining[length..];
            if remaining.is_empty() {
                break;
            }
        }
    }
    output
}

fn run_text(run: &XmlElement) -> String {
    if run.local_name() == "br" {
        return "\n".to_owned();
    }
    run.child("t")
        .map(XmlElement::text_content)
        .unwrap_or_default()
}

fn segment_text<'a>(segment: &RunSegment<'a>) -> &'a str {
    if segment.line_break {
        "\n"
    } else {
        segment.text
    }
}

fn source_span_len(runs: &[XmlElement], span: Range<usize>) -> usize {
    runs[span].iter().map(|run| run_text(run).len()).sum()
}

fn target_span_len(segments: &[RunSegment<'_>], span: Range<usize>) -> usize {
    segments[span]
        .iter()
        .map(|segment| segment_text(segment).len())
        .sum()
}

fn push_range(ranges: &mut Vec<TargetRange>, end: usize, source: usize, verbatim: bool) {
    if end <= ranges.last().map_or(0, |last| last.end) {
        return;
    }
    match ranges.last_mut() {
        Some(last) if last.source == source && last.verbatim == verbatim => last.end = end,
        _ => ranges.push(TargetRange {
            end,
            source,
            verbatim,
            field: false,
        }),
    }
}

fn align_span(
    segments: &[RunSegment<'_>],
    source_runs: &[XmlElement],
    span: Range<usize>,
) -> Vec<TargetRange> {
    let runs = &source_runs[span.clone()];
    let mut source_text = String::new();
    let mut source_ends = Vec::with_capacity(runs.len());
    for run in runs {
        source_text.push_str(&run_text(run));
        source_ends.push(source_text.len());
    }
    let target_text: String = segments.iter().map(segment_text).collect();
    let run_at = |offset: usize| {
        span.start
            + source_ends
                .iter()
                .position(|&end| end > offset)
                .unwrap_or(source_ends.len().saturating_sub(1))
    };
    let prefix: usize = source_text
        .chars()
        .zip(target_text.chars())
        .take_while(|(left, right)| left == right)
        .map(|(value, _)| value.len_utf8())
        .sum();
    let suffix: usize = source_text[prefix..]
        .chars()
        .rev()
        .zip(target_text[prefix..].chars().rev())
        .take_while(|(left, right)| left == right)
        .map(|(value, _)| value.len_utf8())
        .sum();
    let source_end = source_text.len() - suffix;
    let target_end = target_text.len() - suffix;

    let mut ranges: Vec<TargetRange> = Vec::new();
    for (index, &end) in source_ends.iter().enumerate() {
        push_range(&mut ranges, end.min(prefix), span.start + index, true);
    }
    let seed = span.start.saturating_sub(1);
    let (mut source_offset, mut target_offset) = (prefix, prefix);
    let mut replaced: Option<usize> = None;
    for op in char_diff(
        &source_text[prefix..source_end],
        &target_text[prefix..target_end],
    ) {
        match op {
            DiffOp::Match(length) => {
                let mut done = 0;
                while done < length {
                    let run = run_at(source_offset + done);
                    let piece =
                        (source_ends[run - span.start] - (source_offset + done)).min(length - done);
                    push_range(&mut ranges, target_offset + done + piece, run, true);
                    done += piece;
                }
                source_offset += length;
                target_offset += length;
                replaced = None;
            }
            DiffOp::Delete(length) => {
                if replaced.is_none() {
                    replaced = Some(run_at(source_offset));
                }
                source_offset += length;
            }
            DiffOp::Insert(length) => {
                let source = replaced
                    .take()
                    .or_else(|| ranges.last().map(|range| range.source))
                    .unwrap_or(seed);
                push_range(&mut ranges, target_offset + length, source, false);
                target_offset += length;
            }
        }
    }
    for (index, &end) in source_ends.iter().enumerate() {
        if end > source_end {
            push_range(
                &mut ranges,
                target_end + end - source_end,
                span.start + index,
                true,
            );
        }
    }
    let mut kept = vec![false; runs.len()];
    for range in &ranges {
        if range.verbatim {
            kept[range.source - span.start] = true;
        }
    }
    for field_idx in 0..runs.len() {
        if runs[field_idx].local_name() != "fld" || kept[field_idx] {
            continue;
        }
        let field_text = run_text(&runs[field_idx]);
        if field_text.is_empty() {
            continue;
        }
        let mut donor: Option<usize> = None;
        for candidate in [
            field_idx.checked_sub(1),
            field_idx.checked_add(1).filter(|next| *next < runs.len()),
        ]
        .into_iter()
        .flatten()
        {
            if runs[candidate].local_name() == "r"
                && kept[candidate]
                && run_text(&runs[candidate]) == field_text
            {
                donor = Some(candidate);
                break;
            }
        }
        if let Some(donor) = donor {
            for range in &mut ranges {
                if range.verbatim && range.source == span.start + donor {
                    range.source = span.start + field_idx;
                }
            }
            kept[donor] = false;
            kept[field_idx] = true;
        }
    }

    let mut verbatim_ranges = vec![0usize; runs.len()];
    for range in ranges.iter().filter(|range| range.verbatim) {
        verbatim_ranges[range.source - span.start] += 1;
    }
    let mut merged: Vec<TargetRange> = Vec::with_capacity(ranges.len());
    let mut start = 0;
    for mut range in ranges {
        range.field = range.verbatim && {
            let relative = range.source - span.start;
            let run_start = relative
                .checked_sub(1)
                .map_or(0, |previous| source_ends[previous]);
            runs[relative].local_name() == "fld"
                && verbatim_ranges[relative] == 1
                && range.end - start == source_ends[relative] - run_start
        };
        start = range.end;
        match merged.last_mut() {
            Some(last) if last.source == range.source && !last.field && !range.field => {
                last.end = range.end
            }
            _ => merged.push(range),
        }
    }
    merged
}

/// Diff step in bytes.
enum DiffOp {
    Match(usize),
    Delete(usize),
    Insert(usize),
}

const DIFF_CELL_LIMIT: usize = 1 << 20;

fn push_op(ops: &mut Vec<DiffOp>, op: DiffOp) {
    match (ops.last_mut(), op) {
        (Some(DiffOp::Match(last)), DiffOp::Match(length))
        | (Some(DiffOp::Delete(last)), DiffOp::Delete(length))
        | (Some(DiffOp::Insert(last)), DiffOp::Insert(length)) => *last += length,
        (_, op) => ops.push(op),
    }
}

/// LCS alignment; ties delete first, oversized counts as replacement.
fn char_diff(source: &str, target: &str) -> Vec<DiffOp> {
    let source_chars: Vec<char> = source.chars().collect();
    let target_chars: Vec<char> = target.chars().collect();
    let (rows, columns) = (source_chars.len(), target_chars.len());
    let mut ops = Vec::new();
    if rows == 0 || columns == 0 || rows.saturating_mul(columns) > DIFF_CELL_LIMIT {
        if rows > 0 {
            push_op(&mut ops, DiffOp::Delete(source.len()));
        }
        if columns > 0 {
            push_op(&mut ops, DiffOp::Insert(target.len()));
        }
        return ops;
    }
    let width = columns + 1;
    let mut table = vec![0u16; (rows + 1) * width];
    for row in (0..rows).rev() {
        for column in (0..columns).rev() {
            table[row * width + column] = if source_chars[row] == target_chars[column] {
                table[(row + 1) * width + column + 1] + 1
            } else {
                table[(row + 1) * width + column].max(table[row * width + column + 1])
            };
        }
    }
    let (mut row, mut column) = (0, 0);
    while row < rows && column < columns {
        if source_chars[row] == target_chars[column] {
            push_op(&mut ops, DiffOp::Match(source_chars[row].len_utf8()));
            row += 1;
            column += 1;
        } else if table[(row + 1) * width + column] >= table[row * width + column + 1] {
            push_op(&mut ops, DiffOp::Delete(source_chars[row].len_utf8()));
            row += 1;
        } else {
            push_op(&mut ops, DiffOp::Insert(target_chars[column].len_utf8()));
            column += 1;
        }
    }
    for value in &source_chars[row..] {
        push_op(&mut ops, DiffOp::Delete(value.len_utf8()));
    }
    for value in &target_chars[column..] {
        push_op(&mut ops, DiffOp::Insert(value.len_utf8()));
    }
    ops
}

fn segment_properties(
    segment: &RunSegment<'_>,
    template: Option<&XmlElement>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> Option<XmlElement> {
    match template {
        Some(template) => {
            let mut base = template.clone();
            apply_run_properties(&mut base, segment.properties, theme, prefixes);
            Some(base)
        }
        None => run_properties_element(segment.properties, prefixes),
    }
}

fn segment_element(
    segment: &RunSegment<'_>,
    template: Option<&XmlElement>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> XmlElement {
    let mut element =
        XmlElement::new(prefixes.drawing(if segment.line_break { "br" } else { "r" }));
    if let Some(properties) = segment_properties(segment, template, theme, prefixes) {
        element = element.with_child(properties);
    }
    if segment.line_break {
        element
    } else {
        element.with_child(XmlElement::new(prefixes.drawing("t")).with_text(segment.text))
    }
}

/// Intact `a:fld` keeps its binding.
fn field_element(
    source: &XmlElement,
    segment: &RunSegment<'_>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> XmlElement {
    let mut element = XmlElement::new(source.name.clone());
    element.attributes = source.attributes.clone();
    if let Some(properties) = segment_properties(segment, source.child("rPr"), theme, prefixes) {
        element.children.push(XmlNode::Element(properties));
    }
    element.children.extend(
        source
            .child_elements()
            .filter(|child| !matches!(child.local_name(), "rPr" | "t"))
            .cloned()
            .map(XmlNode::Element),
    );
    element.children.push(XmlNode::Element(
        XmlElement::new(prefixes.drawing("t")).with_text(segment.text),
    ));
    element
}

const POST_LATIN_ELEMENTS: [&str; 7] = [
    "ea",
    "cs",
    "sym",
    "hlinkClick",
    "hlinkMouseOver",
    "rtl",
    "extLst",
];

fn is_flattened_colour_snapshot(
    authored: Option<&ColorValue>,
    requested: Option<&ColorValue>,
    theme: Option<&Theme>,
) -> bool {
    let (Some(authored), Some(requested)) = (authored, requested) else {
        return false;
    };
    if !requested.transforms.is_empty()
        || requested.theme_color.is_some()
        || requested.theme_tint.is_some()
        || requested.theme_shade.is_some()
        || requested.auto.is_some()
        || requested.luminance_modulation.is_some()
        || requested.luminance_offset.is_some()
        || requested.saturation_modulation.is_some()
    {
        return false;
    }
    if requested.alpha.is_some()
        && ooxml_drawingml::resolve_color_value_alpha(requested)
            != ooxml_drawingml::resolve_color_value_alpha(authored)
    {
        return false;
    }
    resolve_color_value_to_hex_with_theme(Some(authored), theme)
        .zip(requested.rgb.as_deref())
        .is_some_and(|(hex, rgb)| rgb.eq_ignore_ascii_case(&hex[1..]))
}

/// Updates modeled styling while preserving unmodeled XML.
fn apply_run_properties(
    base: &mut XmlElement,
    properties: &RunProperties,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) {
    match properties.font_size_pt {
        Some(size) => base.set_attribute("sz", format_fixed(size * 100.0)),
        None => {
            base.attributes.remove("sz");
        }
    }
    match properties.spacing_pt {
        Some(spacing) => base.set_attribute("spc", format_fixed(spacing * 100.0)),
        None => {
            base.attributes.remove("spc");
        }
    }
    match properties.kern_pt {
        Some(kern) => base.set_attribute("kern", format_fixed(kern * 100.0)),
        None => {
            base.attributes.remove("kern");
        }
    }
    match properties.baseline_pct {
        Some(baseline) => base.set_attribute("baseline", format_fixed(baseline * 1000.0)),
        None => {
            base.attributes.remove("baseline");
        }
    }
    match properties.caps {
        Some(caps) => base.set_attribute("cap", caps.as_attribute()),
        None => {
            base.attributes.remove("cap");
        }
    }
    let toggles = [("b", properties.bold), ("i", properties.italic)];
    for (name, value) in toggles {
        match value {
            Some(value) => base.set_attribute(name, if value { "1" } else { "0" }),
            None => {
                base.attributes.remove(name);
            }
        }
    }
    match &properties.underline {
        Some(underline) => base.set_attribute("u", underline.clone()),
        None => {
            base.attributes.remove("u");
        }
    }
    match &properties.strike {
        Some(strike) => base.set_attribute("strike", strike.clone()),
        None => {
            base.attributes.remove("strike");
        }
    }
    let authored = parse_run_properties(Some(base)).color;
    let keeps_fill = authored == properties.color
        || is_flattened_colour_snapshot(authored.as_ref(), properties.color.as_ref(), theme);
    // A colour write replaces the whole fill choice; clearing the colour only
    // drops an explicit solidFill so an unmodeled noFill/gradFill survives.
    let removed_fills: &[&str] = if keeps_fill {
        &[]
    } else if properties.color.is_some() {
        &FILL_ELEMENTS
    } else {
        &["solidFill"]
    };
    base.children.retain(|child| {
        !matches!(
            child,
            XmlNode::Element(element) if removed_fills.contains(&element.local_name())
        )
    });
    if let Some(color) = properties
        .color
        .as_ref()
        .filter(|_| !keeps_fill)
        .and_then(|color| color_element(color, prefixes))
    {
        let position = base
            .children
            .iter()
            .position(
                |child| matches!(child, XmlNode::Element(element) if element.local_name() != "ln"),
            )
            .unwrap_or(base.children.len());
        base.children.insert(
            position,
            XmlNode::Element(XmlElement::new(prefixes.drawing("solidFill")).with_child(color)),
        );
    }
    if let Some(family) = &properties.font_family {
        set_typeface_child(base, "latin", family, &POST_LATIN_ELEMENTS, prefixes);
    } else {
        base.children.retain(|child| {
            !matches!(
                child,
                XmlNode::Element(element) if element.local_name() == "latin"
            )
        });
    }
    if let Some(family) = &properties.east_asian_font_family {
        set_typeface_child(base, "ea", family, &POST_LATIN_ELEMENTS[1..], prefixes);
    }
}

fn set_typeface_child(
    base: &mut XmlElement,
    local_name: &str,
    family: &str,
    post_elements: &[&str],
    prefixes: &Prefixes,
) {
    if let Some(existing) = base.child_mut(local_name) {
        if existing.attribute("typeface") != Some(family) {
            // panose, pitchFamily and charset describe the old face.
            existing
                .attributes
                .retain(|name, _| name == "xmlns" || name.starts_with("xmlns:"));
            existing.set_attribute("typeface", family.to_owned());
        }
    } else {
        let position = base
            .children
            .iter()
            .position(|child| {
                matches!(
                    child,
                    XmlNode::Element(element) if post_elements.contains(&element.local_name())
                )
            })
            .unwrap_or(base.children.len());
        base.children.insert(
            position,
            XmlNode::Element(
                XmlElement::new(prefixes.drawing(local_name))
                    .with_attribute("typeface", family.to_owned()),
            ),
        );
    }
}

fn apply_paragraph_properties(
    paragraph: &mut XmlElement,
    write: &ParagraphWrite,
    prefixes: &Prefixes,
) {
    let needs_properties = write.alignment.is_some()
        || write.level > 0
        || write.bullet.is_some()
        || write.margin_left.is_some()
        || write.indent.is_some();
    if paragraph.child_mut("pPr").is_none() {
        if !needs_properties {
            return;
        }
        paragraph.children.insert(
            0,
            XmlNode::Element(XmlElement::new(prefixes.drawing("pPr"))),
        );
    }
    let properties = paragraph.child_mut("pPr").expect("ensured above");
    match &write.alignment {
        Some(alignment) => properties.set_attribute("algn", alignment.clone()),
        None => {
            properties.attributes.remove("algn");
        }
    }
    if write.level > 0 {
        properties.set_attribute("lvl", write.level.to_string());
    } else {
        properties.attributes.remove("lvl");
    }
    for (name, value) in [("marL", write.margin_left), ("indent", write.indent)] {
        if let Some(value) = value {
            properties.set_attribute(name, value.to_string());
        }
    }
    let own = parse_paragraph_properties(Some(&*properties)).bullet;
    let font = write
        .bullet
        .as_ref()
        .and_then(|bullet| changed_marker_font(own.as_ref(), bullet));
    let taken_back = write.bullet.is_none() && own.is_some();
    if font.is_some() || taken_back {
        properties.children.retain(|child| {
            let XmlNode::Element(element) = child else {
                return true;
            };
            match element.local_name() {
                "buFont" | "buFontTx" => false,
                "buClr" | "buClrTx" | "buSzPct" | "buSzPts" | "buSzTx" => !taken_back,
                _ => true,
            }
        });
    }
    properties.children.retain(|child| {
        !matches!(
            child,
            XmlNode::Element(element)
                if matches!(element.local_name(), "buNone" | "buChar" | "buAutoNum")
                    || (write.bullet.is_some() && element.local_name() == "buBlip")
        )
    });
    let bullet = match &write.bullet {
        Some(Bullet::Character { value }) => {
            Some(XmlElement::new(prefixes.drawing("buChar")).with_attribute("char", value.clone()))
        }
        Some(Bullet::AutoNumber {
            scheme,
            start_at,
            restart,
        }) => {
            let mut element = XmlElement::new(prefixes.drawing("buAutoNum"))
                .with_attribute("type", scheme.clone());
            if *restart || *start_at != 1 {
                element.set_attribute("startAt", start_at.to_string());
            }
            Some(element)
        }
        Some(Bullet::None) => Some(XmlElement::new(prefixes.drawing("buNone"))),
        None => None,
    };
    let font = font
        .map(|font| XmlElement::new(prefixes.drawing("buFont")).with_attribute("typeface", font));
    for bullet in font.into_iter().chain(bullet) {
        let position = properties
            .children
            .iter()
            .position(|child| {
                matches!(
                    child,
                    XmlNode::Element(element)
                        if matches!(element.local_name(), "tabLst" | "defRPr" | "extLst")
                )
            })
            .unwrap_or(properties.children.len());
        properties
            .children
            .insert(position, XmlNode::Element(bullet));
    }
}

fn run_properties_element(properties: &RunProperties, prefixes: &Prefixes) -> Option<XmlElement> {
    let mut element = XmlElement::new(prefixes.drawing("rPr"));
    let mut present = false;
    if let Some(language) = &properties.language {
        element.set_attribute("lang", language.clone());
        present = true;
    }
    if let Some(size) = properties.font_size_pt {
        element.set_attribute("sz", format_fixed(size * 100.0));
        present = true;
    }
    if let Some(spacing) = properties.spacing_pt {
        element.set_attribute("spc", format_fixed(spacing * 100.0));
        present = true;
    }
    if let Some(kern) = properties.kern_pt {
        element.set_attribute("kern", format_fixed(kern * 100.0));
        present = true;
    }
    if let Some(baseline) = properties.baseline_pct {
        element.set_attribute("baseline", format_fixed(baseline * 1000.0));
        present = true;
    }
    if let Some(bold) = properties.bold {
        element.set_attribute("b", if bold { "1" } else { "0" });
        present = true;
    }
    if let Some(italic) = properties.italic {
        element.set_attribute("i", if italic { "1" } else { "0" });
        present = true;
    }
    if let Some(underline) = &properties.underline {
        element.set_attribute("u", underline.clone());
        present = true;
    }
    if let Some(strike) = &properties.strike {
        element.set_attribute("strike", strike.clone());
        present = true;
    }
    if let Some(caps) = properties.caps {
        element.set_attribute("cap", caps.as_attribute());
        present = true;
    }
    if let Some(color) = properties
        .color
        .as_ref()
        .and_then(|color| color_element(color, prefixes))
    {
        element =
            element.with_child(XmlElement::new(prefixes.drawing("solidFill")).with_child(color));
        present = true;
    }
    if let Some(family) = &properties.font_family {
        element = element.with_child(
            XmlElement::new(prefixes.drawing("latin")).with_attribute("typeface", family.clone()),
        );
        present = true;
    }
    if let Some(family) = &properties.east_asian_font_family {
        element = element.with_child(
            XmlElement::new(prefixes.drawing("ea")).with_attribute("typeface", family.clone()),
        );
        present = true;
    }
    present.then_some(element)
}

// --- new shapes and slides --------------------------------------------------

fn shape_element(
    add: &ShapeAdd,
    next_shape_id: &mut Option<u32>,
    prefixes: &Prefixes,
    part: &str,
) -> Result<XmlElement, PptxError> {
    if matches!(add.geometry.as_str(), "custom" | "group") {
        return Err(write_error(
            part,
            format!("unsupported geometry {:?} for a new shape", add.geometry),
        ));
    }
    let shape_id = alloc_shape_id(next_shape_id, part)?;
    let mut non_visual_properties = XmlElement::new(prefixes.presentation("cNvSpPr"));
    if add.text_box {
        non_visual_properties.set_attribute("txBox", "1");
    }
    let mut nv_pr = XmlElement::new(prefixes.presentation("nvPr"));
    if let Some(placeholder) = &add.placeholder {
        let mut ph = XmlElement::new(prefixes.presentation("ph"));
        if let Some(kind) = &placeholder.placeholder_type {
            ph.set_attribute("type", kind.clone());
        }
        if let Some(index) = placeholder.index {
            ph.set_attribute("idx", index.to_string());
        }
        if let Some(orientation) = &placeholder.orientation {
            ph.set_attribute("orient", orientation.clone());
        }
        if let Some(size) = &placeholder.size {
            ph.set_attribute("sz", size.clone());
        }
        nv_pr = nv_pr.with_child(ph);
    }
    let non_visual = XmlElement::new(prefixes.presentation("nvSpPr"))
        .with_child(
            XmlElement::new(prefixes.presentation("cNvPr"))
                .with_attribute("id", shape_id.to_string())
                .with_attribute("name", add.name.clone()),
        )
        .with_child(non_visual_properties)
        .with_child(nv_pr);
    let mut properties = XmlElement::new(prefixes.presentation("spPr"));
    if add.placeholder.is_none() || !add.geometry.is_empty() {
        let geometry = preset_geometry_element(add, prefixes);
        properties = properties
            .with_child(shape_add_transform(add, prefixes))
            .with_child(geometry);
    }
    if let Some(fill) = &add.fill {
        properties = properties.with_child(fill_element(fill, prefixes, part)?);
    }
    if let Some(outline) = &add.outline {
        properties = properties.with_child(outline_element(outline, prefixes));
    }
    let mut shape = XmlElement::new(prefixes.presentation("sp"))
        .with_child(non_visual)
        .with_child(properties);
    if let Some(paragraphs) = &add.paragraphs {
        let mut body_properties = XmlElement::new(prefixes.drawing("bodyPr"));
        if let Some(left) = add.inset_left {
            body_properties.set_attribute("lIns", left.to_string());
        }
        if let Some(top) = add.inset_top {
            body_properties.set_attribute("tIns", top.to_string());
        }
        if let Some(right) = add.inset_right {
            body_properties.set_attribute("rIns", right.to_string());
        }
        if let Some(bottom) = add.inset_bottom {
            body_properties.set_attribute("bIns", bottom.to_string());
        }
        if let Some(anchor) = &add.text_anchor {
            body_properties.set_attribute("anchor", anchor.clone());
        }
        match &add.autofit {
            Some(TextAutofit::Normal {
                font_scale,
                line_space_reduction,
            }) => {
                let mut autofit = XmlElement::new(prefixes.drawing("normAutofit"));
                if let Some(scale) = font_scale {
                    autofit.set_attribute("fontScale", format_fixed(scale * 100_000.0));
                }
                if let Some(reduction) = line_space_reduction {
                    autofit.set_attribute("lnSpcReduction", format_fixed(reduction * 100_000.0));
                }
                body_properties = body_properties.with_child(autofit);
            }
            Some(TextAutofit::None) => {
                body_properties =
                    body_properties.with_child(XmlElement::new(prefixes.drawing("noAutofit")));
            }
            Some(TextAutofit::Shape) => {
                body_properties =
                    body_properties.with_child(XmlElement::new(prefixes.drawing("spAutoFit")));
            }
            None => {}
        }
        let mut body = XmlElement::new(prefixes.presentation("txBody"))
            .with_child(body_properties)
            .with_child(XmlElement::new(prefixes.drawing("lstStyle")));
        for paragraph in paragraphs {
            body = body.with_child(build_paragraph(paragraph, None, None, prefixes));
        }
        if paragraphs.is_empty() {
            body = body.with_child(XmlElement::new(prefixes.drawing("p")));
        }
        shape = shape.with_child(body);
    }
    Ok(shape)
}

/// A new shape, or a picture that also needs a media part and relationship.
fn shape_add_transform(add: &ShapeAdd, prefixes: &Prefixes) -> XmlElement {
    transform_element(
        (add.x, add.y, add.width, add.height),
        (add.rotation_deg, add.flip_h, add.flip_v),
        prefixes,
    )
}

fn transform_element(
    (x, y, width, height): (i64, i64, i64, i64),
    (rotation_deg, flip_h, flip_v): (f64, bool, bool),
    prefixes: &Prefixes,
) -> XmlElement {
    let mut transform = XmlElement::new(prefixes.drawing("xfrm"))
        .with_child(
            XmlElement::new(prefixes.drawing("off"))
                .with_attribute("x", x.to_string())
                .with_attribute("y", y.to_string()),
        )
        .with_child(
            XmlElement::new(prefixes.drawing("ext"))
                .with_attribute("cx", width.to_string())
                .with_attribute("cy", height.to_string()),
        );
    if rotation_deg != 0.0 {
        transform.set_attribute("rot", format_fixed(rotation_deg * 60_000.0));
    }
    if flip_h {
        transform.set_attribute("flipH", "1");
    }
    if flip_v {
        transform.set_attribute("flipV", "1");
    }
    transform
}

pub(crate) fn group_transform(add: &GroupAdd, prefixes: &Prefixes) -> XmlElement {
    transform_element(
        (add.x, add.y, add.width, add.height),
        (add.rotation_deg, add.flip_h, add.flip_v),
        prefixes,
    )
    .with_child(
        XmlElement::new(prefixes.drawing("chOff"))
            .with_attribute("x", add.child_x.to_string())
            .with_attribute("y", add.child_y.to_string()),
    )
    .with_child(
        XmlElement::new(prefixes.drawing("chExt"))
            .with_attribute("cx", add.child_width.to_string())
            .with_attribute("cy", add.child_height.to_string()),
    )
}

/// `p:spPr` of a new connector, which never inherits a placeholder's geometry.
fn connector_properties_element(
    add: &ShapeAdd,
    prefixes: &Prefixes,
    part: &str,
) -> Result<XmlElement, PptxError> {
    let geometry = preset_geometry_element(add, prefixes);
    let mut properties = XmlElement::new(prefixes.presentation("spPr"))
        .with_child(shape_add_transform(add, prefixes))
        .with_child(geometry);
    if let Some(fill) = &add.fill {
        properties = properties.with_child(fill_element(fill, prefixes, part)?);
    }
    if let Some(outline) = &add.outline {
        properties = properties.with_child(outline_element(outline, prefixes));
    }
    Ok(properties)
}

fn connector_shape_element(
    add: &ShapeAdd,
    next_shape_id: &mut Option<u32>,
    prefixes: &Prefixes,
    part: &str,
) -> Result<XmlElement, PptxError> {
    if matches!(add.geometry.as_str(), "custom" | "group") {
        return Err(write_error(
            part,
            format!(
                "unsupported geometry {:?} for a new connector",
                add.geometry
            ),
        ));
    }
    if add.paragraphs.is_some() {
        return Err(write_error(part, "connectors cannot carry a text body"));
    }
    let shape_id = alloc_shape_id(next_shape_id, part)?;
    let non_visual = XmlElement::new(prefixes.presentation("nvCxnSpPr"))
        .with_child(
            XmlElement::new(prefixes.presentation("cNvPr"))
                .with_attribute("id", shape_id.to_string())
                .with_attribute("name", add.name.clone()),
        )
        .with_child(XmlElement::new(prefixes.presentation("cNvCxnSpPr")))
        .with_child(XmlElement::new(prefixes.presentation("nvPr")));
    let properties = connector_properties_element(add, prefixes, part)?;
    Ok(XmlElement::new(prefixes.presentation("cxnSp"))
        .with_child(non_visual)
        .with_child(properties))
}

/// A new shape, connector, table, or picture that also needs a media part and relationship.
fn add_shape_element(
    add: &ShapeAdd,
    next_shape_id: &mut Option<u32>,
    prefixes: &Prefixes,
    part: &str,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<XmlElement, PptxError> {
    if let Some(table) = &add.table {
        return table_shape_element(add, table, next_shape_id, prefixes, part);
    }
    match &add.picture {
        Some(picture) => {
            picture_shape_element(add, picture, next_shape_id, prefixes, part, sink, budget)
        }
        None if add.connector => connector_shape_element(add, next_shape_id, prefixes, part),
        None => shape_element(add, next_shape_id, prefixes, part),
    }
}

fn image_content_type_extension(content_type: &str) -> Option<&'static str> {
    match content_type {
        "image/png" => Some("png"),
        "image/jpeg" | "image/jpg" => Some("jpeg"),
        "image/gif" => Some("gif"),
        "image/bmp" => Some("bmp"),
        "image/tiff" => Some("tiff"),
        "image/webp" => Some("webp"),
        "image/svg+xml" => Some("svg"),
        _ => None,
    }
}

fn image_extension(content_type: &str) -> Result<&'static str, PptxError> {
    image_content_type_extension(content_type)
        .ok_or_else(|| write_error("media", format!("unsupported image type {content_type:?}")))
}

/// Whether [`write_pptx_with_edits`] can mint a media part for this MIME type.
pub fn is_supported_image_content_type(content_type: &str) -> bool {
    image_content_type_extension(content_type).is_some()
}

fn next_media_part_path(
    package: &PptxPackage,
    new_parts: &[(String, Vec<u8>)],
    extension: &str,
) -> String {
    let existing: HashSet<&str> = package
        .parts
        .iter()
        .map(|part| part.path.as_str())
        .chain(new_parts.iter().map(|(path, _)| path.as_str()))
        .collect();
    let mut number = 1_u64;
    while existing.contains(format!("ppt/media/image{number}.{extension}").as_str()) {
        number += 1;
    }
    format!("ppt/media/image{number}.{extension}")
}

/// Registers the extension as a package-wide default, unless already declared.
fn ensure_media_content_type(
    sink: &mut PartSink<'_>,
    extension: &str,
    part_path: &str,
    content_type: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let path = "[Content_Types].xml";
    let bytes = sink
        .current(path)
        .ok_or_else(|| PptxError::MissingPart(path.to_owned()))?;
    let mut root = parse_xml(&bytes, path, budget)?;
    let default = root.children.iter().find_map(|child| match child {
        XmlNode::Element(element)
            if element.local_name() == "Default"
                && element
                    .attribute("Extension")
                    .is_some_and(|value| value.eq_ignore_ascii_case(extension)) =>
        {
            Some(element)
        }
        _ => None,
    });
    if let Some(default) = default {
        if default.attribute("ContentType") != Some(content_type) {
            set_content_type_override(sink, part_path, content_type, budget)?;
        }
    } else {
        let prefix = root.name.rsplit_once(':').map_or("", |(prefix, _)| prefix);
        root.children.push(XmlNode::Element(
            XmlElement::new(qualified(prefix, "Default"))
                .with_attribute("Extension", extension)
                .with_attribute("ContentType", content_type),
        ));
        sink.store(path, serialize_xml(&root));
    }
    Ok(())
}

/// Unlike [`set_relationship`], always mints a fresh one rather than
/// replacing an existing match, since a slide can carry many images.
fn add_relationship(
    sink: &mut PartSink<'_>,
    relationships_path: &str,
    relationship_type: &str,
    target: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<String, PptxError> {
    let mut root = match sink.current(relationships_path) {
        Some(bytes) => parse_xml(&bytes, relationships_path, budget)?,
        None => XmlElement::new("Relationships").with_attribute("xmlns", PACKAGE_RELATIONSHIPS_NS),
    };
    let used: HashSet<&str> = root
        .children_named("Relationship")
        .filter_map(|element| element.attribute("Id"))
        .collect();
    let mut number = 1_u64;
    while used.contains(format!("rId{number}").as_str()) {
        number += 1;
    }
    let id = format!("rId{number}");
    let prefix = root.name.rsplit_once(':').map_or("", |(prefix, _)| prefix);
    root.children.push(XmlNode::Element(
        XmlElement::new(qualified(prefix, "Relationship"))
            .with_attribute("Id", id.clone())
            .with_attribute("Type", relationship_type)
            .with_attribute("Target", target),
    ));
    sink.store(relationships_path, serialize_xml(&root));
    Ok(id)
}

fn picture_shape_element(
    add: &ShapeAdd,
    picture: &PictureAdd,
    next_shape_id: &mut Option<u32>,
    prefixes: &Prefixes,
    slide_part_path: &str,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<XmlElement, PptxError> {
    let extension = image_extension(&picture.content_type)?;
    let media_part_path = next_media_part_path(sink.package, sink.new_parts.as_slice(), extension);
    sink.store(&media_part_path, picture.media_bytes.clone());
    ensure_media_content_type(
        sink,
        extension,
        &media_part_path,
        &picture.content_type,
        budget,
    )?;
    let relationships_path = slide_relationships_path(slide_part_path);
    let target = relative_target(slide_part_path, &media_part_path);
    let relationship_id = add_relationship(
        sink,
        &relationships_path,
        IMAGE_RELATIONSHIP_TYPE,
        &target,
        budget,
    )?;

    let shape_id = alloc_shape_id(next_shape_id, slide_part_path)?;
    let non_visual = XmlElement::new(prefixes.presentation("nvPicPr"))
        .with_child(
            XmlElement::new(prefixes.presentation("cNvPr"))
                .with_attribute("id", shape_id.to_string())
                .with_attribute("name", add.name.clone()),
        )
        .with_child(
            XmlElement::new(prefixes.presentation("cNvPicPr")).with_child(
                XmlElement::new(prefixes.drawing("picLocks")).with_attribute("noChangeAspect", "1"),
            ),
        )
        .with_child(XmlElement::new(prefixes.presentation("nvPr")));
    let blip_fill = XmlElement::new(prefixes.presentation("blipFill"))
        .with_child(
            XmlElement::new(prefixes.drawing("blip"))
                .with_attribute(prefixes.relationship("embed"), relationship_id),
        )
        .with_child(
            XmlElement::new(prefixes.drawing("stretch"))
                .with_child(XmlElement::new(prefixes.drawing("fillRect"))),
        );
    let transform = shape_add_transform(add, prefixes);
    let geometry = XmlElement::new(prefixes.drawing("prstGeom"))
        .with_attribute("prst", "rect")
        .with_child(XmlElement::new(prefixes.drawing("avLst")));
    let properties = XmlElement::new(prefixes.presentation("spPr"))
        .with_child(transform)
        .with_child(geometry);
    Ok(XmlElement::new(prefixes.presentation("pic"))
        .with_child(non_visual)
        .with_child(blip_fill)
        .with_child(properties))
}

/// The run that keeps the look of a line without text in a new table's cell.
fn empty_run(write: &ParagraphWrite, prefixes: &Prefixes) -> Option<XmlElement> {
    let run = write.runs.first()?;
    if write.runs.iter().any(|run| !run.text.is_empty()) {
        return None;
    }
    let segment = RunSegment {
        line_break: false,
        text: "",
        properties: &run.properties,
    };
    let run = segment_element(&segment, None, None, prefixes);
    run.child("rPr").is_some().then_some(run)
}

fn table_shape_element(
    add: &ShapeAdd,
    table: &TableAdd,
    next_shape_id: &mut Option<u32>,
    prefixes: &Prefixes,
    part: &str,
) -> Result<XmlElement, PptxError> {
    if table.grid.is_empty()
        || table.rows.is_empty()
        || table
            .rows
            .iter()
            .any(|row| row.cells.len() != table.grid.len())
    {
        return Err(write_error(
            part,
            "a new table needs one cell per row and column",
        ));
    }
    let shape_id = alloc_shape_id(next_shape_id, part)?;
    let non_visual = XmlElement::new(prefixes.presentation("nvGraphicFramePr"))
        .with_child(
            XmlElement::new(prefixes.presentation("cNvPr"))
                .with_attribute("id", shape_id.to_string())
                .with_attribute("name", add.name.clone()),
        )
        .with_child(
            XmlElement::new(prefixes.presentation("cNvGraphicFramePr")).with_child(
                XmlElement::new(prefixes.drawing("graphicFrameLocks")).with_attribute("noGrp", "1"),
            ),
        )
        .with_child(XmlElement::new(prefixes.presentation("nvPr")));
    let mut transform = shape_add_transform(add, prefixes);
    transform.name = prefixes.presentation("xfrm");
    let flags = &table.properties;
    let mut properties = XmlElement::new(prefixes.drawing("tblPr"));
    for (name, set) in [
        ("firstRow", flags.first_row),
        ("firstCol", flags.first_col),
        ("lastRow", flags.last_row),
        ("lastCol", flags.last_col),
        ("bandRow", flags.band_row),
        ("bandCol", flags.band_col),
    ] {
        if set {
            properties.set_attribute(name, "1");
        }
    }
    if let Some(style_id) = &flags.style_id {
        let mut style = XmlElement::new(prefixes.drawing("tableStyleId"));
        style.children.push(XmlNode::Text(style_id.clone()));
        properties = properties.with_child(style);
    }
    let mut grid = XmlElement::new(prefixes.drawing("tblGrid"));
    for width in &table.grid {
        grid = grid.with_child(
            XmlElement::new(prefixes.drawing("gridCol")).with_attribute("w", width.to_string()),
        );
    }
    let mut element = XmlElement::new(prefixes.drawing("tbl"))
        .with_child(properties)
        .with_child(grid);
    for row in &table.rows {
        let mut row_element =
            XmlElement::new(prefixes.drawing("tr")).with_attribute("h", row.height.to_string());
        for paragraphs in &row.cells {
            let mut body = XmlElement::new(prefixes.drawing("txBody"))
                .with_child(XmlElement::new(prefixes.drawing("bodyPr")))
                .with_child(XmlElement::new(prefixes.drawing("lstStyle")));
            for paragraph in paragraphs {
                let mut line = build_paragraph(paragraph, None, None, prefixes);
                if let Some(run) = empty_run(paragraph, prefixes) {
                    line = line.with_child(run);
                }
                body = body.with_child(line);
            }
            if paragraphs.is_empty() {
                body = body.with_child(XmlElement::new(prefixes.drawing("p")));
            }
            row_element = row_element.with_child(
                XmlElement::new(prefixes.drawing("tc"))
                    .with_child(body)
                    .with_child(XmlElement::new(prefixes.drawing("tcPr"))),
            );
        }
        element = element.with_child(row_element);
    }
    let data = XmlElement::new(prefixes.drawing("graphicData"))
        .with_attribute("uri", TABLE_GRAPHIC_URI)
        .with_child(element);
    let mut frame = XmlElement::new(prefixes.presentation("graphicFrame"))
        .with_child(non_visual)
        .with_child(transform)
        .with_child(XmlElement::new(prefixes.drawing("graphic")).with_child(data));
    fit_table_grid(&mut frame, add.width);
    Ok(frame)
}

#[allow(clippy::too_many_arguments)]
fn slide_xml(
    name: Option<&str>,
    shapes: &[ShapeWrite],
    background: Option<&ShapeFill>,
    hidden: bool,
    transition: Option<&SlideTransition>,
    part: &str,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<Vec<u8>, PptxError> {
    let mut root = XmlElement::new("p:sld")
        .with_attribute("xmlns:a", DRAWINGML_NS)
        .with_attribute("xmlns:r", OFFICE_RELATIONSHIPS_NS)
        .with_attribute("xmlns:p", PRESENTATIONML_NS);
    set_slide_hidden(&mut root, hidden);
    let prefixes = Prefixes {
        drawing: "a".to_owned(),
        presentation: "p".to_owned(),
        relationship: "r".to_owned(),
    };
    let group_transform = XmlElement::new(prefixes.drawing("xfrm"))
        .with_child(
            XmlElement::new(prefixes.drawing("off"))
                .with_attribute("x", "0")
                .with_attribute("y", "0"),
        )
        .with_child(
            XmlElement::new(prefixes.drawing("ext"))
                .with_attribute("cx", "0")
                .with_attribute("cy", "0"),
        )
        .with_child(
            XmlElement::new(prefixes.drawing("chOff"))
                .with_attribute("x", "0")
                .with_attribute("y", "0"),
        )
        .with_child(
            XmlElement::new(prefixes.drawing("chExt"))
                .with_attribute("cx", "0")
                .with_attribute("cy", "0"),
        );
    let mut tree = XmlElement::new(prefixes.presentation("spTree"))
        .with_child(
            XmlElement::new(prefixes.presentation("nvGrpSpPr"))
                .with_child(
                    XmlElement::new(prefixes.presentation("cNvPr"))
                        .with_attribute("id", "1")
                        .with_attribute("name", ""),
                )
                .with_child(XmlElement::new(prefixes.presentation("cNvGrpSpPr")))
                .with_child(XmlElement::new(prefixes.presentation("nvPr"))),
        )
        .with_child(XmlElement::new(prefixes.presentation("grpSpPr")).with_child(group_transform));
    patch_shape_children(
        &mut tree,
        shapes,
        &mut MovedShapes::new(),
        &mut Some(2),
        None,
        &prefixes,
        part,
        sink.package.shape_elements,
        sink,
        budget,
    )?;
    let mut common = XmlElement::new(prefixes.presentation("cSld"));
    if let Some(name) = name {
        common.set_attribute("name", name);
    }
    if let Some(fill) = background {
        common = common.with_child(background_element(fill, &prefixes, part)?);
    }
    root = root.with_child(common.with_child(tree)).with_child(
        XmlElement::new(prefixes.presentation("clrMapOvr"))
            .with_child(XmlElement::new(prefixes.drawing("masterClrMapping"))),
    );
    if transition.is_some() {
        known_effect(transition, part)?;
        crate::transition::write_transition(&mut root, transition);
    }
    Ok(serialize_xml(&root))
}

fn slide_relationships_xml(part_path: &str, layout_part_path: &str) -> Vec<u8> {
    let root = XmlElement::new("Relationships")
        .with_attribute(
            "xmlns",
            "http://schemas.openxmlformats.org/package/2006/relationships",
        )
        .with_child(
            XmlElement::new("Relationship")
                .with_attribute("Id", "rId1")
                .with_attribute("Type", SLIDE_LAYOUT_RELATIONSHIP_TYPE)
                .with_attribute("Target", relative_target(part_path, layout_part_path)),
        );
    serialize_xml(&root)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::ParseLimits;
    use crate::drawing::{paragraph_without_runs, parse_run_properties};
    use crate::model::ShapeElements;
    use crate::xml::{ParseBudget, parse_xml};

    #[test]
    fn a_new_paragraph_takes_the_size_of_the_end_mark_and_not_its_language() {
        let source = r#"<a:p xmlns:a="a"><a:pPr marL="7"/><a:r><a:t>x</a:t></a:r><a:endParaRPr lang="ja-JP" sz="3200"/></a:p>"#;
        let paragraph = paragraph_without_runs(&paragraph_properties_template(source).unwrap());
        let paragraph = paragraph.unwrap();
        let end = paragraph.end_properties.unwrap();
        assert_eq!(paragraph.properties.margin_left, Some(7));
        assert_eq!((end.font_size_pt, end.language), (Some(32.0), None));
    }

    std::thread_local! {
        pub(super) static RUNS_READ: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    }

    fn letters(text: &str, place: impl Into<Option<(usize, usize)>>) -> Letters {
        Letters {
            text: text.to_owned(),
            place: place.into(),
        }
    }

    #[test]
    fn letters_take_their_runs_along_without_clicks_fields_and_paint() {
        let lines = [
            concat!(
                r#"<a:p xmlns:x="urn:x"><a:r><a:rPr lang="de-DE"><a:uFill><a:noFill/></a:uFill>"#,
                r#"<a:hlinkClick x:id="1"/><a:hlinkMouseOver x:id="2"/></a:rPr><a:t>See</a:t></a:r>"#,
                r#"<a:fld id="{A}" type="slidenum"><a:rPr lang="fr-FR"/><a:pPr/><a:t>7</a:t></a:fld>"#,
                r#"</a:p>"#,
            )
            .to_owned(),
            concat!(
                r#"<a:p><a:r><a:rPr lang="en-US"><a:gradFill/><a:highlight/></a:rPr><a:t>l</a:t></a:r>"#,
                r#"<a:r><a:rPr><a:solidFill><a:srgbClr val="1"/></a:solidFill></a:rPr><a:t>e</a:t></a:r>"#,
                r#"<a:r><a:rPr><a:solidFill><a:srgbClr val="1"><a:alpha val="2"/></a:srgbClr></a:solidFill>"#,
                r#"</a:rPr><a:t>ft</a:t></a:r></a:p>"#,
            )
            .to_owned(),
        ];
        let lines = FileLines::parse(&lines).unwrap();
        let template = Some(r#"<a:p><a:pPr lvl="1"/></a:p>"#);
        let moved = [
            letters("e", None),
            letters("ee7", (0, 1)),
            letters("lef", (1, 0)),
        ];
        assert_eq!(
            lines.line(template, &moved).unwrap().unwrap(),
            concat!(
                r#"<a:p><a:pPr lvl="1"/><a:r><a:t>e</a:t></a:r>"#,
                r#"<a:r><a:rPr lang="de-DE" xmlns:x="urn:x"/><a:t>ee</a:t></a:r>"#,
                r#"<a:r><a:rPr lang="fr-FR" xmlns:x="urn:x"/><a:t>7</a:t></a:r>"#,
                r#"<a:r><a:rPr lang="en-US"><a:highlight/></a:rPr><a:t>l</a:t></a:r>"#,
                r#"<a:r><a:rPr><a:solidFill><a:srgbClr val="1"/></a:solidFill></a:rPr><a:t>e</a:t></a:r>"#,
                r#"<a:r><a:rPr/><a:t>f</a:t></a:r></a:p>"#,
            )
        );
        for part in [
            letters("see", (0, 0)),
            letters("ftx", (1, 2)),
            letters("x", (2, 0)),
            letters("x", None),
        ] {
            assert_eq!(
                lines.line(None, std::slice::from_ref(&part)).unwrap(),
                None,
                "{part:?}"
            );
        }
        let written = Some("<a:p><a:r><a:t>own</a:t></a:r></a:p>");
        assert_eq!(lines.line(written, &[letters("l", (1, 0))]).unwrap(), None);
    }

    #[test]
    fn a_thousand_new_lines_read_each_run_of_a_long_line_once() {
        let line: String = (0..10_000)
            .map(|_| "<a:r><a:t>word</a:t></a:r><a:br/>")
            .collect();
        let lines = FileLines::parse(&[format!("<a:p>{line}</a:p>")]).unwrap();
        RUNS_READ.set(0);
        for index in 0..1_000 {
            let moved = [letters("word\nword\n", (0, index * 10))];
            assert!(lines.line(None, &moved).unwrap().is_some());
        }
        assert_eq!(RUNS_READ.get(), 4_000);
    }

    #[test]
    fn a_labelled_ellipse_is_not_written_as_a_text_box() {
        let add = ShapeAdd {
            name: "Labelled ellipse".to_owned(),
            geometry: "ellipse".to_owned(),
            text_box: false,
            connector: false,
            x: 0,
            y: 0,
            width: 1_000_000,
            height: 500_000,
            rotation_deg: 0.0,
            flip_h: false,
            flip_v: false,
            adjust_values: BTreeMap::new(),
            fill: None,
            outline: None,
            placeholder: None,
            text_anchor: None,
            autofit: None,
            inset_left: None,
            inset_top: None,
            inset_right: None,
            inset_bottom: None,
            paragraphs: Some(vec![ParagraphWrite {
                source_paragraphs: Vec::new(),
                source_index: None,
                preserved_xml: None,
                rebuild: true,
                properties_changed: true,
                alignment: None,
                level: 0,
                bullet: None,
                margin_left: None,
                indent: None,
                runs: vec![RunWrite {
                    text: "Ellipse label".to_owned(),
                    properties: RunProperties::default(),
                }],
            }]),
            picture: None,
            table: None,
        };
        let mut root = XmlElement::new("p:sld");
        let prefixes = Prefixes::from_root(&mut root);
        let shape = shape_element(&add, &mut Some(2), &prefixes, "ppt/slides/slide1.xml").unwrap();
        assert!(shape.child("txBody").unwrap().child("p").is_some());
        assert_eq!(
            shape
                .child("spPr")
                .unwrap()
                .child("prstGeom")
                .unwrap()
                .attribute("prst"),
            Some("ellipse")
        );
        assert_eq!(
            shape
                .child("nvSpPr")
                .unwrap()
                .child("cNvSpPr")
                .unwrap()
                .attribute("txBox"),
            None
        );
    }

    #[test]
    fn changing_outline_width_preserves_unchanged_color_source() {
        let limits = ParseLimits::default();
        let mut properties = parse_xml(
            br#"<p:spPr><a:ln w="9525"><a:solidFill><a:schemeClr val="accent1"><a:tint val="50%"/><a:lumMod val="60000"/><a:extLst/></a:schemeClr></a:solidFill></a:ln></p:spPr>"#,
            "shape.xml",
            &mut ParseBudget::new(&limits),
        )
        .unwrap();
        let original_color = properties
            .child("ln")
            .unwrap()
            .child("solidFill")
            .unwrap()
            .clone();
        let mut outline =
            crate::drawing::parse_outline_element(properties.child("ln").unwrap()).unwrap();
        outline.width = Some(19050.0);
        let prefixes = Prefixes::from_root(&mut properties);
        set_outline(&mut properties, &outline, &prefixes);
        let line = properties.child("ln").unwrap();
        assert_eq!(line.attribute("w"), Some("19050"));
        assert_eq!(line.child("solidFill"), Some(&original_color));
    }

    #[test]
    fn rebuilt_color_preserves_transform_order_and_exact_percentages() {
        let limits = ParseLimits::default();
        let source = parse_xml(
            br#"<a:solidFill><a:srgbClr val="4472C4"><a:tint val="50000"/><a:lumMod val="75000"/><a:shade val="12345"/><a:shade val="60000"/><a:hueOff val="-5400000"/><a:comp/><a:alpha val="50000"/></a:srgbClr></a:solidFill>"#,
            "color.xml",
            &mut ParseBudget::new(&limits),
        )
        .unwrap();
        let color = crate::drawing::parse_color_container(&source).unwrap();
        let mut properties = XmlElement::new("p:spPr");
        let prefixes = Prefixes::from_root(&mut properties);
        let written = color_element(&color, &prefixes).unwrap();
        assert_eq!(
            written
                .child_elements()
                .map(|child| (child.local_name(), child.attribute("val")))
                .collect::<Vec<_>>(),
            vec![
                ("tint", Some("50000")),
                ("lumMod", Some("75000")),
                ("shade", Some("12345")),
                ("shade", Some("60000")),
                ("hueOff", Some("-5400000")),
                ("comp", None),
                ("alpha", Some("50000")),
            ]
        );
        assert_eq!(
            crate::drawing::parse_color_container(
                &XmlElement::new("a:solidFill").with_child(written)
            ),
            Some(color)
        );
    }

    #[test]
    fn mixed_color_alpha_survives_serialization() {
        use ooxml_drawingml::{ColorTransform, resolve_color_value_to_rgba_hex};

        for step in [None, Some(ColorTransform::AlphaMod(0.5))] {
            let color = ColorValue {
                rgb: Some("112233".to_owned()),
                theme_tint: Some("00".to_owned()),
                alpha: Some(0.25),
                transforms: std::iter::once(ColorTransform::Tint(1.0))
                    .chain(step)
                    .collect(),
                ..Default::default()
            };
            let mut properties = XmlElement::new("p:spPr");
            let prefixes = Prefixes::from_root(&mut properties);
            let written = color_element(&color, &prefixes).unwrap();
            assert_eq!(written.child("alpha").is_some(), step.is_none());
            assert_eq!(written.child_elements().count(), 2);
            let reopened = crate::drawing::parse_color_container(
                &XmlElement::new("a:solidFill").with_child(written),
            )
            .unwrap();
            let expected = if step.is_none() {
                "#11223340"
            } else {
                "#11223380"
            };
            assert_eq!(
                resolve_color_value_to_rgba_hex(Some(&reopened), None).as_deref(),
                Some(expected)
            );
        }
    }

    #[test]
    fn a_new_gradient_outline_writes_its_stops_and_angle() {
        let package =
            crate::parse_pptx(include_bytes!("../tests/fixtures/gradient-outline.pptx")).unwrap();
        let crate::ShapeNode::Shape(shape) = &package.slides[0].shapes[0] else {
            panic!("shape")
        };
        let outline = shape.outline.as_ref().unwrap();
        let mut properties = XmlElement::new("p:spPr");
        let prefixes = Prefixes::from_root(&mut properties);
        set_outline(&mut properties, outline, &prefixes);
        let line = properties.child("ln").unwrap();
        assert_eq!(line.attribute("w"), Some("76200"));
        let gradient = line.child("gradFill").unwrap();
        assert_eq!(gradient.child("gsLst").unwrap().child_elements().count(), 3);
        assert_eq!(gradient.child("lin").unwrap().attribute("ang"), Some("0"));
        assert!(line.child("solidFill").is_none());
        assert_eq!(
            crate::drawing::parse_outline_element(line).as_ref(),
            Some(outline)
        );
    }

    #[test]
    fn source_ordinals_cover_the_shapes_an_alternate_content_contributes() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let part = "ppt/slides/slide1.xml";
        let mut root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="one"/></p:nvSpPr></p:sp><mc:AlternateContent><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:sp><p:nvSpPr><p:cNvPr id="3" name="choice"/></p:nvSpPr></p:sp></mc:Choice><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="4" name="two"/></p:nvSpPr></p:sp><p:pic><p:nvPicPr><p:cNvPr id="5" name="three"/></p:nvPicPr></p:pic></mc:Fallback></mc:AlternateContent><p:sp><p:nvSpPr><p:cNvPr id="6" name="four"/></p:nvSpPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            part,
            &mut budget,
        )
        .unwrap();
        let parsed = crate::drawing::common_slide_data(
            &root,
            &[],
            part,
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let tree = root
            .child_mut("cSld")
            .and_then(|common| common.child_mut("spTree"))
            .unwrap();
        let slots: Vec<Option<XmlNode>> = std::mem::take(&mut tree.children)
            .into_iter()
            .map(Some)
            .collect();

        let found = shape_slots(
            slots.iter().map(Option::as_ref),
            ShapeElements::WithConnectors,
        );

        assert_eq!(found.len(), parsed.shapes.len());
        let names: Vec<String> = found
            .iter()
            .map(|slot| {
                let mut node = slots[slot.position].clone().unwrap();
                let element = element_at_path(&mut node, &slot.path).unwrap();
                element.descendants_named("cNvPr")[0]
                    .attribute("name")
                    .unwrap()
                    .to_owned()
            })
            .collect();
        assert_eq!(names, ["one", "two", "three", "four"]);
    }

    #[test]
    fn deleting_one_of_the_shapes_a_branch_holds_leaves_the_others_in_place() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let part = "ppt/slides/slide1.xml";
        let mut root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="one"/></p:nvSpPr><p:spPr/></p:sp><mc:AlternateContent><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="3" name="two"/></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="4" name="three"/></p:nvSpPr><p:spPr/></p:sp></mc:Fallback></mc:AlternateContent></p:spTree></p:cSld></p:sld>"#,
            part,
            &mut budget,
        )
        .unwrap();

        let package = PptxPackage::default();
        let mut replacements = HashMap::new();
        let mut new_parts = Vec::new();
        let mut sink = PartSink {
            package: &package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        patch_slide(
            &mut root,
            &[
                ShapeWrite::Keep { source_index: 0 },
                ShapeWrite::Patch {
                    source_index: 2,
                    patch: Box::new(ShapePatch {
                        fill: Some(ShapeFill {
                            color: Some(ColorValue::from_attribute("DC2626")),
                            ..ShapeFill::named("solid")
                        }),
                        ..ShapePatch::default()
                    }),
                },
            ],
            None,
            None,
            part,
            ShapeElements::WithConnectors,
            &mut sink,
            &mut budget,
        )
        .unwrap();

        let xml = String::from_utf8(serialize_xml(&root)).unwrap();
        assert!(xml.contains(r#"name="one""#));
        assert!(!xml.contains(r#"name="two""#), "{xml}");
        let survivor = xml.split(r#"name="three""#).nth(1).unwrap();
        assert!(survivor.contains(r#"<a:srgbClr val="DC2626"/>"#), "{xml}");
    }

    fn patch_background_fixture(xml: &[u8], background: Option<&BackgroundWrite>) -> String {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let part = "ppt/slides/slide1.xml";
        let mut root = parse_xml(xml, part, &mut budget).unwrap();
        let package = PptxPackage::default();
        let mut replacements = HashMap::new();
        let mut new_parts = Vec::new();
        let mut sink = PartSink {
            package: &package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        patch_slide(
            &mut root,
            &[ShapeWrite::Keep { source_index: 0 }],
            background,
            None,
            part,
            ShapeElements::WithConnectors,
            &mut sink,
            &mut budget,
        )
        .unwrap();
        String::from_utf8(serialize_xml(&root)).unwrap()
    }

    #[test]
    fn a_new_background_precedes_the_shape_tree() {
        let xml = patch_background_fixture(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="one"/></p:nvSpPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            Some(&BackgroundWrite::Set(Box::new(ShapeFill {
                color: Some(ColorValue::from_attribute("0F1720")),
                ..ShapeFill::named("solid")
            }))),
        );
        let common = xml.find("<p:cSld>").unwrap();
        let bg = xml.find("<p:bg>").unwrap();
        let effects = xml.find("<a:effectLst/>").unwrap();
        let tree = xml.find("<p:spTree>").unwrap();
        assert!(common < bg && bg < effects && effects < tree, "{xml}");
        assert!(xml.contains(r#"<a:srgbClr val="0F1720"/>"#), "{xml}");
    }

    #[test]
    fn clearing_a_background_removes_only_the_declaration() {
        let xml = patch_background_fixture(
            br#"<p:sld><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="0F1720"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="one"/></p:nvSpPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            Some(&BackgroundWrite::Clear),
        );
        assert!(!xml.contains("<p:bg>"), "{xml}");
        assert!(xml.contains(r#"name="one""#), "{xml}");
    }

    #[test]
    fn an_untouched_background_survives_a_shape_patch() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let part = "ppt/slides/slide1.xml";
        let mut root = parse_xml(
            br#"<p:sld><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="0F1720"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="one"/></p:nvSpPr><p:spPr/></p:sp></p:spTree></p:cSld></p:sld>"#,
            part,
            &mut budget,
        )
        .unwrap();
        let package = PptxPackage::default();
        let mut replacements = HashMap::new();
        let mut new_parts = Vec::new();
        let mut sink = PartSink {
            package: &package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        patch_slide(
            &mut root,
            &[ShapeWrite::Patch {
                source_index: 0,
                patch: Box::new(ShapePatch {
                    fill: Some(ShapeFill {
                        color: Some(ColorValue::from_attribute("DC2626")),
                        ..ShapeFill::named("solid")
                    }),
                    ..ShapePatch::default()
                }),
            }],
            None,
            None,
            part,
            ShapeElements::WithConnectors,
            &mut sink,
            &mut budget,
        )
        .unwrap();

        let xml = String::from_utf8(serialize_xml(&root)).unwrap();
        assert!(xml.contains(r#"<a:srgbClr val="0F1720"/>"#), "{xml}");
        assert!(xml.contains(r#"<a:srgbClr val="DC2626"/>"#), "{xml}");
    }

    #[test]
    fn a_patched_use_bg_fill_shape_keeps_the_attribute() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let part = "ppt/slides/slide1.xml";
        let mut root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp useBgFill="1"><p:nvSpPr><p:cNvPr id="2" name="one"/></p:nvSpPr><p:spPr/></p:sp></p:spTree></p:cSld></p:sld>"#,
            part,
            &mut budget,
        )
        .unwrap();
        let package = PptxPackage::default();
        let mut replacements = HashMap::new();
        let mut new_parts = Vec::new();
        let mut sink = PartSink {
            package: &package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        patch_slide(
            &mut root,
            &[ShapeWrite::Patch {
                source_index: 0,
                patch: Box::new(ShapePatch {
                    fill: Some(ShapeFill {
                        color: Some(ColorValue::from_attribute("DC2626")),
                        ..ShapeFill::named("solid")
                    }),
                    ..ShapePatch::default()
                }),
            }],
            None,
            None,
            part,
            ShapeElements::WithConnectors,
            &mut sink,
            &mut budget,
        )
        .unwrap();

        let xml = String::from_utf8(serialize_xml(&root)).unwrap();
        assert!(xml.contains(r#"useBgFill="1""#), "{xml}");
        assert!(xml.contains(r#"<a:srgbClr val="DC2626"/>"#), "{xml}");
    }

    #[test]
    fn an_added_slide_background_precedes_the_shape_tree() {
        let package = PptxPackage::default();
        let mut replacements = HashMap::new();
        let mut new_parts = Vec::new();
        let mut sink = PartSink {
            package: &package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let fill = ShapeFill {
            color: Some(ColorValue::from_attribute("F8FAFC")),
            ..ShapeFill::named("solid")
        };
        let xml = slide_xml(
            None,
            &[],
            Some(&fill),
            false,
            None,
            "ppt/slides/slide9.xml",
            &mut sink,
            &mut budget,
        )
        .unwrap();
        let xml = String::from_utf8(xml).unwrap();
        let common = xml.find("<p:cSld>").unwrap();
        let bg = xml.find("<p:bg>").unwrap();
        let tree = xml.find("<p:spTree>").unwrap();
        assert!(common < bg && bg < tree, "{xml}");
        assert!(xml.contains(r#"<a:srgbClr val="F8FAFC"/>"#), "{xml}");
    }

    #[test]
    fn a_branch_that_still_holds_unmodeled_markup_outlives_its_only_shape() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let part = "ppt/slides/slide1.xml";
        let mut root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><mc:AlternateContent><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="2" name="one"/></p:nvSpPr></p:sp><p:cxnSp><p:nvCxnSpPr><p:cNvPr id="3" name="two"/></p:nvCxnSpPr></p:cxnSp></mc:Fallback></mc:AlternateContent></p:spTree></p:cSld></p:sld>"#,
            part,
            &mut budget,
        )
        .unwrap();

        let package = PptxPackage::default();
        let mut replacements = HashMap::new();
        let mut new_parts = Vec::new();
        let mut sink = PartSink {
            package: &package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        patch_slide(
            &mut root,
            &[],
            None,
            None,
            part,
            ShapeElements::WithoutConnectors,
            &mut sink,
            &mut budget,
        )
        .unwrap();

        let xml = String::from_utf8(serialize_xml(&root)).unwrap();
        assert!(!xml.contains(r#"name="one""#), "{xml}");
        assert!(xml.contains(r#"name="two""#), "{xml}");
    }

    fn run_properties(xml: &[u8]) -> (XmlElement, Prefixes, RunProperties) {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let mut root = parse_xml(xml, "ppt/slides/slide1.xml", &mut budget).unwrap();
        let prefixes = Prefixes::from_root(&mut root);
        let properties = parse_run_properties(Some(&root));
        (root, prefixes, properties)
    }

    #[test]
    fn an_unedited_gradient_fill_survives_a_rewrite() {
        let (mut element, prefixes, properties) = run_properties(
            br#"<a:rPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" lang="en"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst></a:gradFill></a:rPr>"#,
        );
        assert!(
            properties.color.is_some(),
            "the gradient should flatten to a colour"
        );
        let gradient = element.child("gradFill").unwrap().clone();
        apply_run_properties(&mut element, &properties, None, &prefixes);
        assert_eq!(element.child("gradFill"), Some(&gradient));
        let serialized = String::from_utf8(serialize_xml(&element)).unwrap();
        assert!(
            serialized.contains("gradFill"),
            "the authored gradient must be left alone"
        );
        assert!(
            !serialized.contains("solidFill"),
            "it must not be rewritten as a solid fill"
        );
    }

    #[test]
    fn a_lowercase_flattened_colour_keeps_the_gradient() {
        let (mut element, prefixes, mut properties) = run_properties(
            br#"<a:rPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" lang="en"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst></a:gradFill></a:rPr>"#,
        );
        properties.color = Some(ColorValue {
            rgb: Some("ff0000".to_owned()),
            ..ColorValue::default()
        });
        let gradient = element.child("gradFill").unwrap().clone();
        apply_run_properties(&mut element, &properties, None, &prefixes);
        assert_eq!(element.child("gradFill"), Some(&gradient));
    }

    #[test]
    fn an_edited_colour_replaces_the_gradient() {
        let (mut element, prefixes, mut properties) = run_properties(
            br#"<a:rPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" lang="en"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst></a:gradFill></a:rPr>"#,
        );
        properties.color = Some(ColorValue {
            rgb: Some("FF0000".to_owned()),
            ..ColorValue::default()
        });
        apply_run_properties(&mut element, &properties, None, &prefixes);
        let serialized = String::from_utf8(serialize_xml(&element)).unwrap();
        assert!(!serialized.contains("gradFill"));
        assert!(serialized.contains("solidFill"));
        assert_eq!(parse_run_properties(Some(&element)).color, properties.color);
    }

    /// The children of `a:rPr` in the order `CT_TextCharacterProperties` asks for.
    const RUN_PROPERTY_ORDER: [&[&str]; 14] = [
        &["ln"],
        &FILL_ELEMENTS,
        &["effectLst", "effectDag"],
        &["highlight"],
        &["uLnTx", "uLn"],
        &["uFillTx", "uFill"],
        &["latin"],
        &["ea"],
        &["cs"],
        &["sym"],
        &["hlinkClick"],
        &["hlinkMouseOver"],
        &["rtl"],
        &["extLst"],
    ];

    /// Whether the children stand in `order`, at most one of each kind.
    fn in_order(properties: &XmlElement, order: &[&[&str]]) -> bool {
        let elements = properties.children.iter().filter_map(|child| match child {
            XmlNode::Element(element) => Some(element.local_name()),
            XmlNode::Text(_) => None,
        });
        elements
            .map(|name| order.iter().position(|names| names.contains(&name)))
            .is_sorted_by(|one, next| one.is_some() && one < next)
    }

    #[test]
    fn an_edited_run_keeps_its_children_in_schema_order() {
        const FILLS: [&str; 5] = [
            "",
            "<a:noFill/>",
            r#"<a:solidFill><a:srgbClr val="112233"/></a:solidFill>"#,
            r#"<a:solidFill><a:srgbClr val="112233"><a:alpha val="50000"/></a:srgbClr></a:solidFill>"#,
            r#"<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst></a:gradFill>"#,
        ];
        const AROUND: [&str; 6] = [
            r#"<a:ln w="9525"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln>"#,
            "<a:effectLst/>",
            r#"<a:highlight><a:srgbClr val="FFFF00"/></a:highlight>"#,
            r#"<a:latin typeface="Georgia"/>"#,
            r#"<a:cs typeface="Arial"/>"#,
            "<a:rtl/>",
        ];
        type Edit = fn(&mut RunProperties);
        let edits: [Edit; 7] = [
            |run| {
                run.color = Some(ColorValue {
                    rgb: Some("00FF00".to_owned()),
                    ..ColorValue::default()
                });
            },
            |run| run.color = None,
            |run| run.font_size_pt = Some(31.0),
            |run| run.font_family = Some("Lato".to_owned()),
            |run| run.font_family = None,
            |run| run.east_asian_font_family = Some("Yu Gothic".to_owned()),
            |run| run.bold = Some(true),
        ];
        for (fill, present) in FILLS
            .iter()
            .flat_map(|fill| (0..1 << AROUND.len()).map(move |present| (fill, present)))
        {
            let mut children: Vec<&str> = (0..AROUND.len())
                .filter(|index| present & (1 << index) != 0)
                .map(|index| AROUND[index])
                .collect();
            children.insert(present & 1, fill);
            children.retain(|child| !child.is_empty());
            for between in ["", "\n  "] {
                let xml = format!(
                    r#"<a:rPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" lang="en">{between}{}{between}</a:rPr>"#,
                    children.join(between)
                );
                for edit in edits {
                    let (mut element, prefixes, mut properties) = run_properties(xml.as_bytes());
                    let outline = element.child("ln").cloned();
                    edit(&mut properties);
                    apply_run_properties(&mut element, &properties, None, &prefixes);
                    let written = String::from_utf8(serialize_xml(&element)).unwrap();
                    assert!(
                        in_order(&element, &RUN_PROPERTY_ORDER),
                        "{xml} was written as {written}"
                    );
                    assert_eq!(element.child("ln"), outline.as_ref(), "{written}");
                    let color = parse_run_properties(Some(&element)).color;
                    assert!(
                        properties.color.is_none() || color == properties.color,
                        "{written}"
                    );
                }
            }
        }
    }

    #[test]
    fn the_first_slide_is_listed_behind_every_master() {
        for masters in [
            "<p:sldMasterIdLst/>",
            "<p:sldMasterIdLst/><p:notesMasterIdLst/>",
            "<p:sldMasterIdLst/><p:handoutMasterIdLst/>",
            "<p:sldMasterIdLst/><p:notesMasterIdLst/><p:handoutMasterIdLst/>",
            "\n<p:sldMasterIdLst/>\n<p:notesMasterIdLst/>\n",
        ] {
            let xml = format!(
                r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">{masters}<p:sldSz cx="1" cy="1"/></p:presentation>"#
            );
            let limits = ParseLimits::default();
            let mut budget = ParseBudget::new(&limits);
            let part = "ppt/presentation.xml";
            let mut root = parse_xml(xml.as_bytes(), part, &mut budget).unwrap();
            patch_slide_id_list(&mut root, &[], &[], part).unwrap();
            let written = String::from_utf8(serialize_xml(&root)).unwrap();
            let list = written.find("<p:sldIdLst").unwrap();
            assert!(written.rfind("MasterIdLst").unwrap() < list, "{written}");
            assert!(list < written.find("<p:sldSz").unwrap(), "{written}");
        }
    }

    #[test]
    fn a_new_bullet_keeps_the_paragraph_in_schema_order() {
        const ORDER: [&[&str]; 10] = [
            &["lnSpc"],
            &["spcBef"],
            &["spcAft"],
            &["buClrTx", "buClr"],
            &["buSzTx", "buSzPct", "buSzPts"],
            &["buFontTx", "buFont"],
            &["buNone", "buAutoNum", "buChar", "buBlip"],
            &["tabLst"],
            &["defRPr"],
            &["extLst"],
        ];
        const AROUND: [&str; 9] = [
            r#"<a:lnSpc><a:spcPct val="90000"/></a:lnSpc>"#,
            r#"<a:spcBef><a:spcPts val="600"/></a:spcBef>"#,
            r#"<a:spcAft><a:spcPts val="600"/></a:spcAft>"#,
            r#"<a:buClr><a:srgbClr val="FF0000"/></a:buClr>"#,
            r#"<a:buSzPct val="100000"/>"#,
            r#"<a:buFont typeface="Arial"/>"#,
            "<a:tabLst/>",
            "<a:defRPr/>",
            "<a:extLst/>",
        ];
        const BULLETS: [&str; 5] = [
            "",
            "<a:buNone/>",
            r#"<a:buAutoNum type="arabicPeriod"/>"#,
            r#"<a:buChar char="-"/>"#,
            r#"<a:buBlip><a:blip r:embed="rId2"/></a:buBlip>"#,
        ];
        let written = [
            None,
            Some(Bullet::None),
            Some(Bullet::Character {
                value: "+".to_owned(),
            }),
            Some(Bullet::AutoNumber {
                scheme: "arabicPeriod".to_owned(),
                start_at: 1,
                restart: false,
            }),
        ];
        for (source, present) in BULLETS
            .iter()
            .flat_map(|source| (0..1 << AROUND.len()).map(move |present| (source, present)))
        {
            let part = |(index, child): (usize, &&'static str)| {
                (present & (1 << index) != 0).then_some(*child)
            };
            let before = AROUND.iter().enumerate().take(6).filter_map(part);
            let behind = AROUND.iter().enumerate().skip(6).filter_map(part);
            let own = Some(*source).filter(|source| !source.is_empty());
            let children: Vec<&str> = before.chain(own).chain(behind).collect();
            for (between, bullet) in ["", "\n  "]
                .into_iter()
                .flat_map(|between| written.iter().map(move |bullet| (between, bullet)))
            {
                let xml = format!(
                    r#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:pPr>{between}{}{between}</a:pPr></a:p>"#,
                    children.join(between)
                );
                let limits = ParseLimits::default();
                let mut budget = ParseBudget::new(&limits);
                let mut root = parse_xml(xml.as_bytes(), "slide1.xml", &mut budget).unwrap();
                let prefixes = Prefixes::from_root(&mut root);
                let write = ParagraphWrite {
                    source_paragraphs: Vec::new(),
                    source_index: Some(0),
                    preserved_xml: None,
                    rebuild: true,
                    properties_changed: true,
                    alignment: None,
                    level: 0,
                    bullet: bullet.clone(),
                    margin_left: None,
                    indent: None,
                    runs: Vec::new(),
                };
                apply_paragraph_properties(&mut root, &write, &prefixes);
                let properties = root.child("pPr").unwrap();
                let after = String::from_utf8(serialize_xml(properties)).unwrap();
                assert!(in_order(properties, &ORDER), "{xml} was written as {after}");
                let picture = bullet.is_none() && source.contains("buBlip");
                assert_eq!(properties.child("buBlip").is_some(), picture, "{after}");
            }
        }
    }

    #[test]
    fn the_writer_recognises_exactly_what_the_parser_reads() {
        for local in ["sp", "cxnSp", "pic", "graphicFrame", "grpSp"] {
            assert!(
                ShapeElements::WithConnectors.contains(local),
                "{local} is parsed as a shape but not recognised here"
            );
        }
        for local in ["txBody", "nvGrpSpPr", "extLst"] {
            assert!(
                !ShapeElements::WithConnectors.contains(local),
                "{local} is not a shape element"
            );
        }
    }

    #[test]
    fn the_pre_connector_set_leaves_out_only_connectors() {
        assert!(!ShapeElements::WithoutConnectors.contains("cxnSp"));
        for local in ["sp", "pic", "graphicFrame", "grpSp"] {
            assert!(ShapeElements::WithoutConnectors.contains(local));
        }
    }

    const LINKED_PARAGRAPH: &[u8] = br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:r><a:rPr lang="en-US" dirty="0"/><a:t>See </a:t></a:r><a:r><a:rPr lang="en-US" strike="sngStrike"><a:hlinkClick r:id="rId2"/></a:rPr><a:t>the docs</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t> today</a:t></a:r></a:p>"#;
    const LINK_PROPERTIES: &str =
        r#"<a:rPr lang="en-US" strike="sngStrike"><a:hlinkClick r:id="rId2"/></a:rPr>"#;
    const FIELD_PARAGRAPH: &[u8] = br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld><a:r><a:rPr lang="en-US"/><a:t> of </a:t></a:r><a:fld id="{B}" type="datetime1"><a:rPr lang="en-US"/><a:t>2024</a:t></a:fld></a:p>"#;

    fn rebuilt_paragraph(xml: &[u8], runs: &[(&str, RunProperties)]) -> String {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let mut root = parse_xml(xml, "ppt/slides/slide1.xml", &mut budget).unwrap();
        let prefixes = Prefixes::from_root(&mut root);
        let write = ParagraphWrite {
            source_paragraphs: Vec::new(),
            source_index: Some(0),
            preserved_xml: None,
            rebuild: true,
            properties_changed: false,
            alignment: None,
            level: 0,
            bullet: None,
            margin_left: None,
            indent: None,
            runs: runs
                .iter()
                .map(|(text, properties)| RunWrite {
                    text: (*text).to_owned(),
                    properties: properties.clone(),
                })
                .collect(),
        };
        let paragraph = build_paragraph(&write, Some(root), None, &prefixes);
        String::from_utf8(serialize_xml(&paragraph)).unwrap()
    }

    #[test]
    fn a_rebuilt_run_writes_its_literal_strike() {
        for authored in [None, Some("noStrike"), Some("sngStrike"), Some("dblStrike")] {
            for strike in [None, Some("noStrike"), Some("sngStrike"), Some("dblStrike")] {
                let attribute = authored
                    .map(|strike| format!(r#" strike="{strike}""#))
                    .unwrap_or_default();
                let source = format!(
                    r#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"{attribute}><a:ea typeface="Yu Gothic"/></a:rPr><a:t>text</a:t></a:r></a:p>"#
                );
                for text in ["text", "edited"] {
                    let xml = rebuilt_paragraph(
                        source.as_bytes(),
                        &[(
                            text,
                            RunProperties {
                                strike: strike.map(str::to_owned),
                                ..RunProperties::default()
                            },
                        )],
                    );
                    if let Some(strike) = strike {
                        assert!(xml.contains(&format!(r#"strike="{strike}""#)), "{xml}");
                    } else {
                        assert!(!xml.contains("strike="), "{xml}");
                    }
                    assert!(xml.contains(r#"lang="en-US""#), "{xml}");
                    assert!(xml.contains(r#"<a:ea typeface="Yu Gothic"/>"#), "{xml}");
                }
            }
        }
    }

    #[test]
    fn a_strike_clear_preserves_a_matched_styled_line_break() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:t>First</a:t></a:r><a:br><a:rPr lang="en-US" strike="dblStrike"/></a:br><a:r><a:t>Second</a:t></a:r></a:p>"#,
            &[("First\nSecond", RunProperties::default())],
        );
        assert!(
            xml.contains(r#"<a:br><a:rPr lang="en-US" strike="dblStrike"/></a:br>"#),
            "{xml}"
        );
    }

    #[test]
    fn an_edit_spanning_several_runs_keeps_each_survivor_on_its_source_run() {
        let xml = rebuilt_paragraph(
            LINKED_PARAGRAPH,
            &[
                ("See", RunProperties::default()),
                (
                    "the doc",
                    RunProperties {
                        strike: Some("sngStrike".to_owned()),
                        ..RunProperties::default()
                    },
                ),
                (" now", RunProperties::default()),
            ],
        );
        assert!(
            xml.contains(r#"<a:r><a:rPr dirty="0" lang="en-US"/><a:t>See</a:t></a:r>"#),
            "{xml}"
        );
        assert!(
            xml.contains(&format!("<a:r>{LINK_PROPERTIES}<a:t>the doc</a:t></a:r>")),
            "{xml}"
        );
        assert!(
            xml.contains(r#"<a:r><a:rPr lang="en-US"/><a:t> now</a:t></a:r>"#),
            "{xml}"
        );
        assert_eq!(xml.matches("<a:r>").count(), 3, "{xml}");
    }

    #[test]
    fn a_line_break_inside_the_span_keeps_the_runs_around_it_aligned() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:r><a:rPr lang="en-US"/><a:t>First</a:t></a:r><a:br/><a:r><a:rPr><a:hlinkClick r:id="rId2"/></a:rPr><a:t>Second</a:t></a:r></a:p>"#,
            &[("Firs\nSecond!", RunProperties::default())],
        );
        assert!(
            xml.contains(
                r#"<a:r><a:rPr lang="en-US"/><a:t>Firs</a:t></a:r><a:br/><a:r><a:rPr><a:hlinkClick r:id="rId2"/></a:rPr><a:t>Second!</a:t></a:r>"#
            ),
            "{xml}"
        );
    }

    const FONT_PARAGRAPH: &str = r#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US"><a:highlight><a:srgbClr val="FFFF00"/></a:highlight><a:latin charset="0" panose="020B0604020202020204" pitchFamily="34" typeface="Arial" vendorHint="1"/><a:cs charset="0" panose="020B0604020202020204" pitchFamily="34" typeface="Arial"/></a:rPr><a:t>38.8%</a:t></a:r><a:r><a:rPr b="1" lang="en-US"><a:latin charset="0" panose="020B0604020202020204" pitchFamily="34" typeface="Arial"/></a:rPr><a:t> of cases</a:t></a:r></a:p>"#;
    const ARIAL_LATIN: &str = r#"<a:latin charset="0" panose="020B0604020202020204" pitchFamily="34" typeface="Arial" vendorHint="1"/>"#;

    fn font_runs(family: &str) -> [(&'static str, RunProperties); 2] {
        let arial = RunProperties {
            font_family: Some("Arial".to_owned()),
            ..RunProperties::default()
        };
        [
            (
                "39.8%",
                RunProperties {
                    font_family: Some(family.to_owned()),
                    ..RunProperties::default()
                },
            ),
            (
                " of cases",
                RunProperties {
                    bold: Some(true),
                    ..arial
                },
            ),
        ]
    }

    fn edited_font_body(latin: &str) -> String {
        let (_, body) = FONT_PARAGRAPH.split_once('>').unwrap();
        let edited = body.replace("38.8%", "39.8%");
        edited.replacen(ARIAL_LATIN, latin, 1)
    }

    #[test]
    fn a_text_edit_keeps_the_latin_font_element_whole() {
        let xml = rebuilt_paragraph(FONT_PARAGRAPH.as_bytes(), &font_runs("Arial"));
        assert!(xml.ends_with(&edited_font_body(ARIAL_LATIN)), "{xml}");
    }

    #[test]
    fn a_new_font_family_drops_the_old_face_metrics_in_place() {
        let xml = rebuilt_paragraph(FONT_PARAGRAPH.as_bytes(), &font_runs("Calibri"));
        let calibri = edited_font_body(r#"<a:latin typeface="Calibri"/>"#);
        assert!(xml.ends_with(&calibri), "{xml}");
    }

    const FILL_PARAGRAPH: &str = r#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="accent6"><a:lumMod val="75000"/></a:schemeClr></a:solidFill></a:rPr><a:t>amongst</a:t></a:r><a:r><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:rPr><a:t> them</a:t></a:r></a:p>"#;

    /// Each run's colour flattened to hex, as the editor snapshot hands it back.
    fn hex_runs() -> Vec<(&'static str, RunProperties)> {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let path = "ppt/slides/slide1.xml";
        let root = parse_xml(FILL_PARAGRAPH.as_bytes(), path, &mut budget).unwrap();
        root.child_elements()
            .zip(["among", " then"])
            .map(|(run, text)| {
                let color = parse_run_properties(run.child("rPr")).color;
                let hex = resolve_color_value_to_hex_with_theme(color.as_ref(), None);
                let color = ColorValue {
                    rgb: hex.map(|hex| hex[1..].to_owned()),
                    ..ColorValue::default()
                };
                let properties = RunProperties {
                    color: Some(color),
                    ..RunProperties::default()
                };
                (text, properties)
            })
            .collect()
    }

    #[test]
    fn a_text_edit_keeps_theme_colours_and_their_transforms() {
        let xml = rebuilt_paragraph(FILL_PARAGRAPH.as_bytes(), &hex_runs());
        let (_, body) = FILL_PARAGRAPH.split_once('>').unwrap();
        let edited = body.replace("amongst", "among").replace(" them", " then");
        assert!(xml.ends_with(&edited), "{xml}");
    }

    #[test]
    fn an_explicit_colour_edit_replaces_the_theme_fill() {
        let mut runs = hex_runs();
        runs[0].1.color = Some(ColorValue {
            rgb: Some("FF0000".to_owned()),
            ..ColorValue::default()
        });
        let xml = rebuilt_paragraph(FILL_PARAGRAPH.as_bytes(), &runs);
        let red = r#"<a:rPr lang="en-US"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>among</a:t>"#;
        assert!(xml.contains(red), "{xml}");
        assert!(xml.contains(r#"<a:schemeClr val="tx1"/>"#), "{xml}");
    }

    #[test]
    fn an_alpha_change_on_an_unchanged_theme_colour_is_written() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="tx1"><a:alpha val="50000"/></a:schemeClr></a:solidFill></a:rPr><a:t>amongst</a:t></a:r></a:p>"#,
            &[(
                "among",
                RunProperties {
                    color: Some(ColorValue {
                        theme_color: Some("text1".to_owned()),
                        alpha: Some(1.0),
                        ..ColorValue::default()
                    }),
                    ..RunProperties::default()
                },
            )],
        );
        assert!(
            xml.contains(r#"<a:schemeClr val="tx1"><a:alpha val="100000"/></a:schemeClr>"#),
            "{xml}"
        );
        assert!(!xml.contains(r#"val="50000""#), "{xml}");
    }

    #[test]
    fn switching_theme_slots_with_the_same_rgb_writes_the_new_slot() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:rPr><a:t>amongst</a:t></a:r></a:p>"#,
            &[(
                "among",
                RunProperties {
                    color: Some(ColorValue {
                        theme_color: Some("dk1".to_owned()),
                        ..ColorValue::default()
                    }),
                    ..RunProperties::default()
                },
            )],
        );
        assert!(xml.contains(r#"<a:schemeClr val="dk1"/>"#), "{xml}");
        assert!(!xml.contains(r#"<a:schemeClr val="tx1"/>"#), "{xml}");
    }

    #[test]
    fn an_unchanged_transformed_theme_colour_survives_byte_identical() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill></a:rPr><a:t>amongst</a:t></a:r></a:p>"#,
            &[(
                "among",
                RunProperties {
                    color: Some(ColorValue {
                        rgb: Some("8FAADC".to_owned()),
                        ..ColorValue::default()
                    }),
                    ..RunProperties::default()
                },
            )],
        );
        assert!(
            xml.contains(
                r#"<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill>"#
            ),
            "{xml}"
        );
        assert!(!xml.contains("8FAADC"), "{xml}");
    }

    #[test]
    fn an_edit_spanning_a_styled_line_break_keeps_the_break_properties() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"/><a:t>First line</a:t></a:r><a:br><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill><a:latin charset="0" panose="020B0604020202020204" pitchFamily="34" typeface="Arial"/><a:ea typeface="MS Gothic"/><a:cs typeface="Arial"/></a:rPr></a:br><a:r><a:rPr lang="en-US"/><a:t>Second line</a:t></a:r></a:p>"#,
            &[(
                "First line changed\nSecond line changed",
                RunProperties {
                    color: Some(ColorValue {
                        rgb: Some("8FAADC".to_owned()),
                        ..ColorValue::default()
                    }),
                    font_family: Some("Arial".to_owned()),
                    ..RunProperties::default()
                },
            )],
        );
        assert!(
            xml.contains(
                r#"<a:br><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill><a:latin charset="0" panose="020B0604020202020204" pitchFamily="34" typeface="Arial"/><a:ea typeface="MS Gothic"/><a:cs typeface="Arial"/></a:rPr></a:br>"#
            ),
            "{xml}"
        );
    }

    #[test]
    fn an_inserted_line_break_does_not_inherit_a_neighbouring_run_properties() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:r><a:rPr lang="en-US" strike="sngStrike"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:hlinkClick r:id="rId2"/></a:rPr><a:t>HelloWorld</a:t></a:r></a:p>"#,
            &[("Hello\nWorld", RunProperties::default())],
        );
        assert!(xml.contains("<a:br/>"), "{xml}");
    }

    #[test]
    fn a_field_survives_an_edit_around_it_and_degrades_once_its_text_changes() {
        let xml = rebuilt_paragraph(
            FIELD_PARAGRAPH,
            &[("1 out of 2025", RunProperties::default())],
        );
        assert!(
            xml.contains(
                r#"<a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld><a:r><a:rPr lang="en-US"/><a:t> out of </a:t></a:r><a:r><a:rPr lang="en-US"/><a:t>2025</a:t></a:r>"#
            ),
            "{xml}"
        );
        assert!(!xml.contains("datetime1"), "{xml}");

        let xml = rebuilt_paragraph(FIELD_PARAGRAPH, &[("1X of 2024", RunProperties::default())]);
        assert!(
            xml.contains(
                r#"<a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld><a:r><a:rPr lang="en-US"/><a:t>X</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t> of </a:t></a:r><a:fld id="{B}" type="datetime1"><a:rPr lang="en-US"/><a:t>2024</a:t></a:fld>"#
            ),
            "{xml}"
        );
    }

    #[test]
    fn text_typed_at_the_end_of_a_link_stays_inside_it() {
        let xml = rebuilt_paragraph(
            LINKED_PARAGRAPH,
            &[
                ("See ", RunProperties::default()),
                (
                    "the docsX",
                    RunProperties {
                        strike: Some("sngStrike".to_owned()),
                        ..RunProperties::default()
                    },
                ),
                (" today", RunProperties::default()),
            ],
        );
        assert!(
            xml.contains(&format!("<a:r>{LINK_PROPERTIES}<a:t>the docsX</a:t></a:r>")),
            "{xml}"
        );

        let bold = RunProperties {
            bold: Some(true),
            strike: Some("sngStrike".to_owned()),
            ..RunProperties::default()
        };
        let xml = rebuilt_paragraph(
            LINKED_PARAGRAPH,
            &[
                ("See ", RunProperties::default()),
                (
                    "the docs",
                    RunProperties {
                        strike: Some("sngStrike".to_owned()),
                        ..RunProperties::default()
                    },
                ),
                ("X", bold),
                (" today", RunProperties::default()),
            ],
        );
        assert!(
            xml.contains(&format!(
                r#"<a:r>{LINK_PROPERTIES}<a:t>the docs</a:t></a:r><a:r><a:rPr b="1" lang="en-US" strike="sngStrike"><a:hlinkClick r:id="rId2"/></a:rPr><a:t>X</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t> today</a:t></a:r>"#
            )),
            "{xml}"
        );
    }

    #[test]
    fn deleting_a_linked_run_drops_its_link() {
        let xml = rebuilt_paragraph(
            LINKED_PARAGRAPH,
            &[("See  today", RunProperties::default())],
        );
        assert!(!xml.contains("hlinkClick"), "{xml}");
        assert!(
            xml.contains(
                r#"<a:r><a:rPr dirty="0" lang="en-US"/><a:t>See </a:t></a:r><a:r><a:rPr lang="en-US"/><a:t> today</a:t></a:r>"#
            ),
            "{xml}"
        );
    }

    #[test]
    fn a_plain_duplicate_at_the_front_does_not_steal_the_field() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"/><a:t>1</a:t></a:r><a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld></a:p>"#,
            &[("1", RunProperties::default())],
        );
        assert!(
            xml.contains(
                r#"<a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld>"#
            ),
            "{xml}"
        );
        assert_eq!(xml.matches("<a:r>").count(), 0, "{xml}");
    }

    #[test]
    fn a_plain_duplicate_at_the_back_does_not_steal_the_field() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"/><a:t>X</a:t></a:r><a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld><a:r><a:rPr lang="en-US"/><a:t>1</a:t></a:r></a:p>"#,
            &[
                ("X", RunProperties::default()),
                ("1", RunProperties::default()),
            ],
        );
        assert!(
            xml.contains(
                r#"<a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld>"#
            ),
            "{xml}"
        );
        assert_eq!(xml.matches("<a:r>").count(), 1, "{xml}");
        assert!(
            !xml.contains(r#"<a:r><a:rPr lang="en-US"/><a:t>1</a:t></a:r>"#),
            "{xml}"
        );
    }

    #[test]
    fn adjustments_without_preset_geometry_error_instead_of_no_opting() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let part = "ppt/slides/slide1.xml";
        let mut root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="custom"/></p:nvSpPr><p:spPr><a:custGeom><a:pathLst><a:path w="10" h="10"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:close/></a:path></a:pathLst></a:custGeom></p:spPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            part,
            &mut budget,
        )
        .unwrap();

        let package = PptxPackage::default();
        let mut replacements = HashMap::new();
        let mut new_parts = Vec::new();
        let mut sink = PartSink {
            package: &package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        let error = patch_slide(
            &mut root,
            &[ShapeWrite::Patch {
                source_index: 0,
                patch: Box::new(ShapePatch {
                    adjust_values: Some(BTreeMap::from([("adj".to_owned(), 0.25)])),
                    ..ShapePatch::default()
                }),
            }],
            None,
            None,
            part,
            ShapeElements::WithConnectors,
            &mut sink,
            &mut budget,
        )
        .unwrap_err();
        assert!(
            matches!(error, crate::PptxError::Write { ref message, .. } if message.contains("preset geometry")),
            "{error:?}"
        );
    }

    #[test]
    fn connector_shape_element_writes_cxn_sp_flips_dash_and_line_ends() {
        let prefixes = Prefixes {
            presentation: "p".to_owned(),
            drawing: "a".to_owned(),
            relationship: "r".to_owned(),
        };
        let add = ShapeAdd {
            name: "Flow Arrow".to_owned(),
            geometry: "line".to_owned(),
            text_box: false,
            connector: true,
            x: 100_000,
            y: 200_000,
            width: 500_000,
            height: 300_000,
            rotation_deg: 0.0,
            flip_h: true,
            flip_v: true,
            adjust_values: BTreeMap::new(),
            fill: None,
            outline: Some(ShapeOutline {
                width: Some(25_400.0),
                style: Some("dash".to_owned()),
                color: Some(ColorValue {
                    rgb: Some("1D4ED8".to_owned()),
                    ..ColorValue::default()
                }),
                head_end: Some(ooxml_drawingml::LineEnd {
                    end_type: "oval".to_owned(),
                    width: Some("sm".to_owned()),
                    length: Some("sm".to_owned()),
                }),
                tail_end: Some(ooxml_drawingml::LineEnd {
                    end_type: "stealth".to_owned(),
                    width: Some("lg".to_owned()),
                    length: Some("med".to_owned()),
                }),
                ..ShapeOutline::default()
            }),
            placeholder: None,
            text_anchor: None,
            autofit: None,
            inset_left: None,
            inset_top: None,
            inset_right: None,
            inset_bottom: None,
            paragraphs: None,
            picture: None,
            table: None,
        };
        let mut next_id = Some(7);
        let element =
            connector_shape_element(&add, &mut next_id, &prefixes, "ppt/slides/slide1.xml")
                .unwrap();
        let xml = String::from_utf8(serialize_xml_fragment(&element)).unwrap();
        assert!(xml.starts_with("<p:cxnSp><p:nvCxnSpPr>"), "{xml}");
        assert!(
            xml.contains(r#"<p:cNvPr id="7" name="Flow Arrow"/>"#),
            "{xml}"
        );
        assert!(xml.contains("<p:cNvCxnSpPr/>"), "{xml}");
        assert!(xml.contains(r#"<a:xfrm flipH="1" flipV="1">"#), "{xml}");
        assert!(xml.contains(r#"<a:off x="100000" y="200000"/>"#), "{xml}");
        assert!(xml.contains(r#"<a:ext cx="500000" cy="300000"/>"#), "{xml}");
        assert!(
            xml.contains(r#"<a:prstGeom prst="line"><a:avLst/></a:prstGeom>"#),
            "{xml}"
        );
        assert!(xml.contains(r#"<a:ln w="25400">"#), "{xml}");
        assert!(xml.contains(r#"<a:srgbClr val="1D4ED8"/>"#), "{xml}");
        assert!(xml.contains(r#"<a:prstDash val="dash"/>"#), "{xml}");
        assert!(
            xml.contains(r#"<a:headEnd len="sm" type="oval" w="sm"/>"#),
            "{xml}"
        );
        assert!(
            xml.contains(r#"<a:tailEnd len="med" type="stealth" w="lg"/>"#),
            "{xml}"
        );
        assert!(xml.ends_with("</p:cxnSp>"), "{xml}");

        let with_text = ShapeAdd {
            paragraphs: Some(Vec::new()),
            ..add
        };
        assert!(
            connector_shape_element(&with_text, &mut next_id, &prefixes, "ppt/slides/slide1.xml")
                .is_err()
        );
    }

    #[test]
    fn shape_element_writes_body_pr_anchor_when_present() {
        let mut root = XmlElement::new("p:sld");
        let prefixes = Prefixes::from_root(&mut root);
        let base = ShapeAdd {
            name: "Card".to_owned(),
            geometry: "roundRect".to_owned(),
            text_box: false,
            connector: false,
            x: 0,
            y: 0,
            width: 1_000_000,
            height: 500_000,
            rotation_deg: 0.0,
            flip_h: false,
            flip_v: false,
            adjust_values: BTreeMap::new(),
            fill: None,
            outline: None,
            placeholder: None,
            text_anchor: Some("ctr".to_owned()),
            autofit: None,
            inset_left: None,
            inset_top: None,
            inset_right: None,
            inset_bottom: None,
            paragraphs: Some(vec![ParagraphWrite {
                source_paragraphs: Vec::new(),
                source_index: None,
                preserved_xml: None,
                rebuild: true,
                properties_changed: true,
                alignment: None,
                level: 0,
                bullet: None,
                margin_left: None,
                indent: None,
                runs: vec![RunWrite {
                    text: "Centered".to_owned(),
                    properties: RunProperties::default(),
                }],
            }]),
            picture: None,
            table: None,
        };
        let anchored =
            shape_element(&base, &mut Some(3), &prefixes, "ppt/slides/slide1.xml").unwrap();
        let anchored_xml = String::from_utf8(serialize_xml_fragment(&anchored)).unwrap();
        assert!(
            anchored_xml.contains(r#"<p:txBody><a:bodyPr anchor="ctr"/>"#),
            "{anchored_xml}"
        );

        let unanchored = shape_element(
            &ShapeAdd {
                text_anchor: None,
                ..base
            },
            &mut Some(4),
            &prefixes,
            "ppt/slides/slide1.xml",
        )
        .unwrap();
        let unanchored_xml = String::from_utf8(serialize_xml_fragment(&unanchored)).unwrap();
        assert!(
            unanchored_xml.contains("<p:txBody><a:bodyPr/>"),
            "{unanchored_xml}"
        );
    }
}
