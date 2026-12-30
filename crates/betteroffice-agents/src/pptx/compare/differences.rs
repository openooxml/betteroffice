use betteroffice_pptx::{CommentSnapshot, DeckSnapshot, ShapeSnapshot, ShapeTarget};
use pptx_parse::{
    GraphicFrameData, ParagraphProperties, RunProperties, ShapeNode, TextBody, TextParagraph,
    TextRun,
};

use super::{
    Anchor, Comparison, Item, Page, Shapes, Side, Text, back, is_field, lines, pair, pieces, rect,
};

pub(super) fn differences(found: &mut Comparison, old: &Side, new: &Side) {
    let (package, new_package) = (old.file.package(), new.file.package());
    for (differs, code, message) in [
        (
            (old.saved.width_emu, old.saved.height_emu)
                != (new.saved.width_emu, new.saved.height_emu)
                || package.presentation.first_slide_num != new_package.presentation.first_slide_num,
            "SLIDE_SIZE",
            "The size of the slides or the number of the first one differs.",
        ),
        (
            package.masters != new_package.masters
                || package.layouts != new_package.layouts
                || package.themes != new_package.themes
                || package.table_styles != new_package.table_styles,
            "TEMPLATE",
            "The masters, layouts, themes or table styles differ.",
        ),
        (
            comments(&old.saved) != comments(&new.saved),
            "COMMENTS",
            "The comments differ.",
        ),
    ] {
        if differs {
            found.differs(code, None, message);
        }
    }
    let (pages, new_pages) = (old.pages(), new.pages());
    let to = pair(
        pages.iter().map(|page| page.key),
        new_pages.iter().map(|page| page.key),
    );
    for (i, from) in back(&to, new_pages.len()).iter().enumerate() {
        if from.is_none() {
            let message = format!("The other file has a new slide {}.", i + 1);
            found.differs("SLIDE_ADDED", None, message);
        }
    }
    for (i, (page, to)) in pages.iter().zip(&to).enumerate() {
        let shape = |shape: &ShapeSnapshot| {
            Anchor::Shape(ShapeTarget {
                slide_id: page.open.id.clone(),
                shape_id: shape.id.clone(),
            })
        };
        let first = page.open.shapes.first().map(shape);
        let Some(other) = to.map(|to| &new_pages[to]) else {
            let message = format!("Slide {} is gone.", i + 1);
            found.differs("SLIDE_REMOVED", first, message);
            continue;
        };
        if page.saved.notes != other.saved.notes {
            let message = format!("The notes of slide {} differ.", i + 1);
            found.differs("NOTES", first.clone(), message);
        }
        // Another program may number the parts of the layouts anew.
        let layout_differs = page.source.layout_part_path != other.source.layout_part_path
            && (package.layouts == new_package.layouts || old.layout(page) != new.layout(other));
        if layout_differs || bare_slide(old, page) != bare_slide(new, other) {
            let message = format!(
                "The layout, background, name, visibility or other content of slide {} differs.",
                i + 1
            );
            found.differs("SLIDE", first, message);
        }
        shapes(found, i + 1, &shape, (old, page), (new, other));
    }
    if !to.iter().flatten().is_sorted() {
        found.differs("SLIDE_ORDER", None, "The slides stand in another order.");
    }
}

/// The comments of a deck, without the IDs they have in this session.
fn comments(deck: &DeckSnapshot) -> Vec<(CommentSnapshot, Option<usize>)> {
    let comments = deck.comments.iter().map(|comment| {
        let mut comment = comment.clone();
        comment.id = String::new();
        comment.slide_id = comment.slide_id.rsplit(':').next().unwrap_or("").to_owned();
        let parent = comment.parent_id.take();
        let parent = parent.and_then(|id| deck.comments.iter().position(|c| c.id == id));
        (comment, parent)
    });
    comments.collect()
}

fn bare_slide<'a>(side: &'a Side, page: &Page<'a>) -> impl PartialEq + use<'a> {
    let slide = page.source;
    let picture = slide.background_picture.as_deref();
    let omitted = page
        .inventory
        .into_iter()
        .flat_map(|source| &source.omitted);
    let omitted = omitted.map(|other| (&other.element, &other.name, &other.description));
    (
        (&slide.background, &slide.background_reference),
        picture.map(|picture| side.fill(picture)),
        (&slide.name, slide.hidden == Some(true)),
        (slide.show_master_shapes, &slide.color_map_override),
        omitted.collect::<Vec<_>>(),
    )
}

fn shapes(
    found: &mut Comparison,
    slide: usize,
    anchor: &dyn Fn(&ShapeSnapshot) -> Anchor,
    (old_side, old_page): (&Side, &Page<'_>),
    (new_side, new_page): (&Side, &Page<'_>),
) {
    let shapes = Shapes::new(old_page, new_page);
    let mut differs = |code: &str, item: &Item<'_>, what: &str| {
        let message = format!("Slide {slide}, {}: {what}.", quoted(&item.saved.name));
        found.differs(code, Some(anchor(item.open)), message);
    };
    for item in shapes.removed() {
        differs("SHAPE_REMOVED", item, "the shape is gone");
    }
    for (old, new) in shapes.pairs() {
        if !shapes.same_group(old, new) {
            differs("SHAPE_GROUP", old, "the shape was grouped or ungrouped");
        }
        let inherit = (old.inherits_place(), new.inherits_place());
        let places = [old, new].map(|item| (rect(item.saved), turn(item.saved), item.inner()));
        if inherit != (true, true) && places[0] != places[1] {
            differs("SHAPE_PLACE", old, "the place, size or rotation differs");
        } else if inherit.0 != inherit.1 {
            let what = "the place comes from the layout in one of the files only";
            differs("SHAPE_PLACE", old, what);
        }
        let (texts, new_texts) = (old.texts(), new.texts());
        let tables = [old, new].map(|item| {
            let ShapeNode::GraphicFrame(frame) = item.node else {
                return false;
            };
            matches!(frame.data, GraphicFrameData::Table(_))
        });
        let tables = tables == [true, true];
        let all = [&texts, &new_texts];
        let [lines, new_lines] = all.map(|texts| texts.iter().map(lines).collect::<Vec<_>>());
        if !same_stories(&lines, &new_lines, tables) || old.omitted() != new.omitted() {
            differs("TEXT", old, "the text differs");
        } else {
            let [links, new_links] =
                all.map(|texts| texts.iter().map(|text| &text.links).collect::<Vec<_>>());
            if !same_stories(&links, &new_links, tables) {
                differs("LINK", old, "a link in the text differs");
            }
            let [looks, new_looks] = all.map(|texts| texts.iter().map(looks).collect::<Vec<_>>());
            if !same_stories(&looks, &new_looks, tables) {
                differs("TEXT_FORMAT", old, "the format of the text differs");
            }
        }
        if picture(old_side, old.node) != picture(new_side, new.node) {
            differs("PICTURE", old, "the picture or its crop differs");
        }
        if !same_graphic((old_side, old.node), (new_side, new.node)) {
            differs("GRAPHIC", old, "the table, chart or diagram differs");
        }
        if bare_shape(old.saved) != bare_shape(new.saved)
            || drawn(old_side, old.node) != drawn(new_side, new.node)
        {
            let what = "the name, description, outline, fill, effects, form or text box differs";
            differs("SHAPE", old, what);
        }
    }
    let first = old_page.open.shapes.first().map(anchor);
    for item in shapes.added() {
        let name = quoted(&item.saved.name);
        let message = format!("Slide {slide}: there is a new shape {name}.");
        found.differs("SHAPE_ADDED", first.clone(), message);
    }
    let old = shapes.old.iter().zip(&shapes.to);
    let stayed = old.filter_map(|(old, to)| {
        let to = (*to)?;
        shapes.same_group(old, &shapes.new[to]).then_some(to)
    });
    if !stayed.is_sorted() {
        let message = format!("Slide {slide}: the shapes lie in another order.");
        found.differs("SHAPE_ORDER", first, message);
    }
}

fn turn(shape: &ShapeSnapshot) -> (f64, bool, bool) {
    let own = (shape.rotation_deg, shape.flip_h, shape.flip_v);
    let inherited = shape
        .inherited
        .map(|i| (i.rotation_deg, i.flip_h, i.flip_v));
    inherited.unwrap_or(own)
}

fn quoted(name: &str) -> String {
    let short: String = name.chars().take(80).collect();
    format!("\"{short}\"")
}

/// Compares the texts of two shapes in order. Rows that a table has more are not a difference in
/// text.
fn same_stories<T: PartialEq>(a: &[T], b: &[T], tables: bool) -> bool {
    if a.len() == b.len() {
        return a == b;
    }
    let (less, more) = if a.len() < b.len() { (a, b) } else { (b, a) };
    let mut more = more.iter();
    tables && less.iter().all(|cell| more.any(|other| other == cell))
}

pub(super) type Link = (usize, usize, (Option<String>, Option<String>));

/// The links of each paragraph, with the characters they span, a field counted as one.
pub(super) fn links(page: &Page<'_>, paragraphs: &[&TextParagraph]) -> Vec<Vec<Link>> {
    let paragraph = |paragraph: &TextParagraph| {
        let (mut at, mut links) = (0, Vec::<Link>::new());
        for run in &paragraph.runs {
            let start = at;
            at += length(run);
            let Some(link) = page.side.link(page.source, run) else {
                continue;
            };
            match links.last_mut() {
                Some((_, end, last)) if *end == start && *last == link => *end = at,
                _ => links.push((start, at, link)),
            }
        }
        links
    };
    paragraphs.iter().map(|p| paragraph(p)).collect()
}

fn length(run: &TextRun) -> usize {
    if is_field(run) {
        1
    } else {
        run.text.chars().count()
    }
}

/// The format of each paragraph and of the characters in it, a field counted as one.
fn looks<'a>(text: &Text<'a>) -> Vec<(&'a ParagraphProperties, Vec<(usize, RunProperties)>)> {
    let looks = text.paragraphs.iter().map(|paragraph| {
        let mut runs: Vec<(usize, RunProperties)> = Vec::new();
        for piece in pieces(paragraph) {
            let length = match piece.field {
                Some(_) => 1,
                None => piece.text.chars().count(),
            };
            match runs.last_mut() {
                Some((count, look)) if *look == piece.look => *count += length,
                _ => runs.push((length, piece.look)),
            }
        }
        (&paragraph.properties, runs)
    });
    looks.collect()
}

fn picture<'a>(side: &'a Side, node: &'a ShapeNode) -> impl PartialEq + 'a {
    let picture = match node {
        ShapeNode::Picture(picture) => Some(picture),
        ShapeNode::GraphicFrame(frame) => match &frame.data {
            GraphicFrameData::Unknown { picture, .. } => picture.as_deref(),
            _ => None,
        },
        _ => None,
    };
    picture.map(|picture| {
        let bytes = side.media(picture.media_part_path.as_deref());
        (bytes, &picture.crop, &picture.effects)
    })
}

/// Compares what a table, chart or diagram shows, not where its parts lie. Cell texts of a table
/// are texts of its shape.
fn same_graphic(
    (old, old_node): (&Side, &ShapeNode),
    (new, new_node): (&Side, &ShapeNode),
) -> bool {
    use GraphicFrameData::{Chart, Diagram, Table, Unknown};
    let (ShapeNode::GraphicFrame(a), ShapeNode::GraphicFrame(b)) = (old_node, new_node) else {
        return true;
    };
    match (&a.data, &b.data) {
        (Chart { part_path: a, .. }, Chart { part_path: b, .. }) => {
            fn chart<'a>(side: &'a Side, path: &Option<String>) -> impl PartialEq + use<'a> {
                let mut parts = side.file.package().charts.iter();
                let part = parts.find(|part| Some(&part.part_path) == path.as_ref());
                part.map(|part| &part.chart)
            }
            chart(old, a) == chart(new, b)
        }
        (
            Diagram {
                drawing_part_path: a,
                ..
            },
            Diagram {
                drawing_part_path: b,
                ..
            },
        ) => {
            fn drawing<'a>(side: &'a Side, path: &Option<String>) -> impl PartialEq + use<'a> {
                let mut parts = side.file.package().diagram_drawings.iter();
                let part = parts.find(|part| Some(&part.part_path) == path.as_ref());
                part.map(|part| &part.shapes)
            }
            drawing(old, a) == drawing(new, b)
        }
        (Table(a), Table(b)) => {
            let [cells, others] = [a, b].map(|table| table.rows.iter().flat_map(|row| &row.cells));
            let mut cells = cells.zip(others);
            let same_fills = cells.all(|(a, b)| match (&a.picture_fill, &b.picture_fill) {
                (Some(a), Some(b)) => old.fill(a) == new.fill(b),
                (a, b) => a.is_none() && b.is_none(),
            });
            let [mut a, mut b] = [a, b].map(Clone::clone);
            for table in [&mut a, &mut b] {
                for cell in table.rows.iter_mut().flat_map(|row| &mut row.cells) {
                    cell.text.paragraphs.clear();
                    cell.picture_fill = None;
                }
            }
            same_fills && a == b
        }
        (Unknown { uri: a, .. }, Unknown { uri: b, .. }) => a == b,
        _ => false,
    }
}

/// What the engine does not show of a shape, but the file has.
fn drawn<'a>(side: &'a Side, node: &'a ShapeNode) -> impl PartialEq + 'a {
    match node {
        ShapeNode::Shape(shape) => {
            let fill = shape.picture_fill.as_deref().map(|fill| side.fill(fill));
            // How far a text shrinks to fit is a result: the shape shows whether it does.
            let text = shape.text.as_ref().map(|text| TextBody {
                paragraphs: Vec::new(),
                autofit: None,
                ..text.clone()
            });
            let look = (&shape.paths, &shape.style, &shape.effects);
            (Some(look), None, shape.use_bg_fill, fill, text)
        }
        ShapeNode::Picture(picture) => {
            let look = (&picture.paths, &picture.style, &picture.shape_effects);
            let mask = (&picture.geometry, &picture.adjust_values);
            (Some(look), Some(mask), false, None, None)
        }
        _ => (None, None, false, None, None),
    }
}

/// A shape without what is compared on its own, and without the IDs of this session.
fn bare_shape(shape: &ShapeSnapshot) -> ShapeSnapshot {
    let mut bare = ShapeSnapshot {
        text_stories: Vec::new(),
        children: Vec::new(),
        ..shape.clone()
    };
    (bare.id, bare.x, bare.y, bare.width, bare.height) = Default::default();
    (bare.rotation_deg, bare.flip_h, bare.flip_v, bare.inherited) = Default::default();
    (bare.media_part_path, bare.pending_media, bare.blip_effects) = Default::default();
    (bare.graphic, bare.table_structure) = Default::default();
    // Colours of the theme differ with the template.
    (bare.resolved_fill_color, bare.resolved_outline_color) = Default::default();
    bare
}
