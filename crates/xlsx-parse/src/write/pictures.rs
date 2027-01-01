use std::collections::hash_map::Entry;

use xlsx_model::{AnchorCell, AnchorExtent, AnchorPos, PictureContent, PictureTurn, SheetPicture};

use super::*;
use crate::chart::{NS_RELATIONSHIPS, NS_SPREADSHEET_DRAWING};
use crate::tree::{Element, parse_tree};

const CT_DRAWING: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
const NS_ART: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";

pub(super) type Placements = BTreeMap<usize, Vec<(SheetPicture, AnchorPos)>>;

#[derive(Default)]
pub(super) struct Plan {
    pub drawings: BTreeMap<String, Patch>,
    pub types: BTreeMap<String, &'static str>,
    attach: Vec<(usize, String)>,
}

#[derive(Default)]
pub(crate) struct Patch {
    pub anchors: BTreeMap<usize, Option<ChartAnchor>>,
    pub additions: String,
}

fn stale() -> ParseError {
    ParseError::UnsupportedEdit("The picture is missing or has changed.".into())
}

fn relationships(parts: &PartStore<'_>, path: &str) -> Result<Vec<Relationship>, ParseError> {
    Ok(parts
        .get(&relationship_part_path(path))
        .map(parse_relationships)
        .transpose()?
        .unwrap_or_default())
}

fn ids(relationships: &[Relationship]) -> HashSet<String> {
    relationships
        .iter()
        .filter_map(Relationship::id)
        .map(str::to_owned)
        .collect()
}

fn collect_ids(element: &Element, objects: &mut HashSet<u32>, references: &mut HashSet<String>) {
    if element.local_name() == "cNvPr"
        && let Some(id) = element.attribute_local("id").and_then(|id| id.parse().ok())
    {
        objects.insert(id);
    }
    for attr in &element.attributes {
        if attr.namespace.as_deref() == Some(NS_RELATIONSHIPS) {
            references.insert(attr.value.clone());
        }
    }
    for child in element.child_elements() {
        collect_ids(child, objects, references);
    }
}

fn file_name(path: &str) -> String {
    let name = path.rsplit(['/', '\\']).next().unwrap_or(path);
    name.to_ascii_lowercase()
}

fn mentioned_file_names(package: &PreservedPackage) -> HashSet<String> {
    let overrides = package
        .content_types
        .iter()
        .filter_map(|entry| entry.attribute("PartName").map(file_name));
    let targets = package
        .parts
        .iter()
        .filter(|(path, _)| path.ends_with(".rels"))
        .flat_map(|(_, bytes)| parse_relationships(bytes).unwrap_or_default())
        .filter_map(|relationship| relationship.attribute("Target").map(file_name));
    overrides.chain(targets).collect()
}

fn allocate(
    used: &mut HashSet<String>,
    mentioned: &HashSet<String>,
    base: &str,
    extension: &str,
) -> String {
    for number in 1_u64.. {
        let path = format!("{base}{number}.{extension}");
        if !mentioned.contains(&file_name(&path))
            && !used.contains(&normalized_part_name(&relationship_part_path(&path)))
            && used.insert(normalized_part_name(&path))
        {
            return path;
        }
    }
    unreachable!()
}

fn markup(
    root: &Element,
    id: u32,
    rel: &str,
    picture: &xlsx_model::workbook::AddedPicture,
    turn: PictureTurn,
    [from, to]: [AnchorCell; 2],
    pos: AnchorPos,
) -> Result<String, ParseError> {
    let ChartAnchor::OneCell {
        extent: AnchorExtent { cx, cy },
        ..
    } = picture.anchor
    else {
        return Err(stale());
    };
    let p = root.name.strip_suffix("wsDr").ok_or_else(stale)?;
    let a = if p == "a:" { "art" } else { "a" };
    let r = if p == "r:" { "rel" } else { "r" };
    let AnchorPos { x, y } = pos;
    // `a:xfrm` has the sides of the picture before its turn, about the same middle.
    let (x, y, cx, cy) = if turn.swaps_sides() {
        let aside = cx.saturating_sub(cy) / 2;
        (x.saturating_add(aside), y.saturating_sub(aside), cy, cx)
    } else {
        (x, y, cx, cy)
    };
    let mut turned = String::new();
    if turn.rotation != 0 {
        turned.push_str(&format!(r#" rot="{}""#, turn.rotation));
    }
    for (name, flip) in [("flipH", turn.flip_h), ("flipV", turn.flip_v)] {
        if flip {
            turned.push_str(&format!(r#" {name}="1""#));
        }
    }
    let start = crate::chart::marker_markup(root, from);
    let end = crate::chart::marker_markup(root, to);
    let description = picture
        .alt_text
        .as_deref()
        .map(|text| {
            let text = escape_xml_attr(text)
                .replace('\n', "&#10;")
                .replace('\t', "&#9;");
            format!(r#" descr="{text}""#)
        })
        .unwrap_or_default();
    Ok(format!(
        concat!(
            r#"<{p}twoCellAnchor editAs="oneCell" xmlns:{a}="{art}" xmlns:{r}="{rels}">"#,
            "<{p}from>{start}</{p}from><{p}to>{end}</{p}to>",
            r#"<{p}pic><{p}nvPicPr><{p}cNvPr id="{id}" name="Picture {id}"{description}/>"#,
            r#"<{p}cNvPicPr><{a}:picLocks noChangeAspect="1"/></{p}cNvPicPr></{p}nvPicPr>"#,
            r#"<{p}blipFill><{a}:blip {r}:embed="{rel}"/>"#,
            "<{a}:stretch><{a}:fillRect/></{a}:stretch></{p}blipFill>",
            r#"<{p}spPr><{a}:xfrm{turned}><{a}:off x="{x}" y="{y}"/><{a}:ext cx="{cx}" cy="{cy}"/></{a}:xfrm>"#,
            r#"<{a}:prstGeom prst="rect"><{a}:avLst/></{a}:prstGeom></{p}spPr>"#,
            "</{p}pic><{p}clientData/></{p}twoCellAnchor>"
        ),
        p = p,
        a = a,
        r = r,
        art = NS_ART,
        rels = NS_RELATIONSHIPS,
        start = start,
        end = end,
        id = id,
        description = description,
        rel = rel,
        turned = turned,
        x = x,
        y = y,
        cx = cx,
        cy = cy,
    ))
}

impl Plan {
    pub(super) fn prepare(
        wb: &Workbook,
        package: &PreservedPackage,
        sheets: &[PlannedSheet],
        placed: &Placements,
        used: &mut HashSet<String>,
        parts: &mut PartStore<'_>,
    ) -> Result<Self, ParseError> {
        let mut plan = Plan::default();
        if placed.is_empty() {
            return Ok(plan);
        }
        let mentioned = mentioned_file_names(package);
        let mut media = HashMap::<String, String>::new();
        for (&index, pictures) in placed {
            let sheet = sheets.get(index).ok_or_else(stale)?;
            let edits = &wb.sheets[index].pictures;
            let existing =
                PreservedPackage::picture_drawing(Some(package), sheet.origin, edits, false)?;
            let path = match existing {
                Some(path) => path,
                None if edits.changed.is_empty() => {
                    let path = allocate(used, &mentioned, "xl/drawings/drawing", "xml");
                    let xml = format!(r#"<xdr:wsDr xmlns:xdr="{NS_SPREADSHEET_DRAWING}"/>"#);
                    parts.set(path.clone(), xml.into_bytes())?;
                    plan.attach.push((index, path.clone()));
                    plan.types.insert(path.clone(), CT_DRAWING);
                    path
                }
                None => return Err(stale()),
            };
            let root = parse_tree(parts.get(&path).ok_or_else(stale)?)?;
            let mut patch = Patch::default();
            let mut objects = HashSet::new();
            let mut references = HashSet::new();
            collect_ids(&root, &mut objects, &mut references);
            let mut rels = relationships(parts, &path)?;
            let mut used_ids = ids(&rels);
            used_ids.extend(references);
            let mut next = 1_u32;
            for (picture, pos) in pictures {
                if !picture.drawing.is_empty() {
                    if picture.drawing != path {
                        return Err(stale());
                    }
                    patch
                        .anchors
                        .insert(picture.anchor_index, Some(picture.anchor));
                    continue;
                }
                let added = edits.added.get(picture.anchor_index).ok_or_else(stale)?;
                let ChartAnchor::TwoCell { from, to, .. } = picture.anchor else {
                    return Err(stale());
                };
                let PictureContent::Image { turn, .. } = picture.content else {
                    return Err(stale());
                };
                let target = match media.entry(added.media.clone()) {
                    Entry::Occupied(entry) => entry.into_mut(),
                    Entry::Vacant(entry) => {
                        let data = wb.picture_media.get(&added.media).ok_or_else(stale)?;
                        let (extension, mime) = if added.media.ends_with(".png") {
                            ("png", "image/png")
                        } else {
                            ("jpeg", "image/jpeg")
                        };
                        let existing = package.parts.iter().find(|(path, bytes)| {
                            path.starts_with("xl/media/")
                                && bytes.as_slice() == data.as_ref()
                                && source_content_type(package, path) == Some(mime)
                        });
                        if let Some((path, _)) = existing {
                            entry.insert(path.clone())
                        } else {
                            let path = allocate(used, &mentioned, "xl/media/image", extension);
                            parts.budget = parts.budget.saturating_add(data.len());
                            parts.set(path.clone(), data.to_vec())?;
                            plan.types.insert(path.clone(), mime);
                            entry.insert(path)
                        }
                    }
                };
                let rel = next_relationship_id(&mut used_ids);
                rels.push(new_relationship(
                    rel.clone(),
                    &format!("{NS_R}/image"),
                    format!("/{target}"),
                ));
                while !objects.insert(next) {
                    next += 1;
                }
                patch.additions.push_str(&markup(
                    &root,
                    next,
                    &rel,
                    added,
                    turn,
                    [from, to],
                    *pos,
                )?);
            }
            let mut removed = HashSet::new();
            for (ordinal, anchor) in root
                .child_elements()
                .filter(crate::chart::is_anchor)
                .enumerate()
            {
                let key = format!("{path}#{ordinal}");
                if edits.changed.get(&key).is_some_and(|change| change.removed) {
                    if anchor.child("pic").is_none() {
                        return Err(stale());
                    }
                    collect_ids(anchor, &mut objects, &mut removed);
                    patch.anchors.insert(ordinal, None);
                }
            }
            if patch.anchors.len() != edits.changed.len() {
                return Err(stale());
            }
            if !removed.is_empty() {
                let mut retained = HashSet::new();
                let mut ordinal = 0;
                for child in root.child_elements() {
                    if crate::chart::is_anchor(&child) {
                        ordinal += 1;
                        if patch.anchors.get(&(ordinal - 1)) == Some(&None) {
                            continue;
                        }
                    }
                    collect_ids(child, &mut objects, &mut retained);
                }
                for attr in &root.attributes {
                    if attr.namespace.as_deref() == Some(NS_RELATIONSHIPS) {
                        retained.insert(attr.value.clone());
                    }
                }
                rels.retain(|rel| {
                    !rel.has_type("image")
                        || !rel
                            .id()
                            .is_some_and(|id| removed.contains(id) && !retained.contains(id))
                });
            }
            if !removed.is_empty() || !edits.added.is_empty() {
                parts.set(relationship_part_path(&path), relationships_xml(&rels)?)?;
            }
            if plan.drawings.insert(path, patch).is_some() {
                return Err(stale());
            }
        }
        Ok(plan)
    }

    pub(super) fn attach(
        &self,
        sheets: &[PlannedSheet],
        parts: &mut PartStore<'_>,
    ) -> Result<(), ParseError> {
        for (index, drawing) in &self.attach {
            let path = &sheets[*index].path;
            let mut rels = relationships(parts, path)?;
            let id = next_relationship_id(&mut ids(&rels));
            rels.push(new_relationship(
                id.clone(),
                &format!("{NS_R}/drawing"),
                format!("/{drawing}"),
            ));
            parts.set(relationship_part_path(path), relationships_xml(&rels)?)?;
            let template = XmlTemplate::capture(parts.get(path).ok_or_else(stale)?)?;
            let xml = format!(r#"<drawing xmlns:r="{NS_R}" r:id="{id}"/>"#);
            let sheet = template.render(
                vec![("drawing", Some(xml.into_bytes()))],
                worksheet_child_rank,
            )?;
            let replaced = parts.get(path).map_or(0, <[u8]>::len);
            parts.budget = parts.budget.saturating_add(replaced);
            parts.set(path.clone(), sheet)?;
        }
        Ok(())
    }
}
