//! What a sheet's drawings anchor besides charts, as a frame draws it: pictures, shapes, form
//! controls and box plots.

use ooxml_drawingml::chart::parse_anchored_shapes;
use xlsx_model::styles::Theme;
use xlsx_model::{PictureContent, PictureCrop, PictureTurn, SheetPicture};

use crate::MAX_CHART_ANCHORS;
use crate::cell_pictures::sheet_cell_pictures;
use crate::chart::{
    ChartNode, NS_RELATIONSHIPS, NS_SPREADSHEET_DRAWING, anchor_geometry, directory_of,
    drawing_theme, is_anchor, parse_relationships, relationship_part_path, sheet_drawings, type_is,
};
use crate::drawing_objects::{anchored_control, box_plot, chart_ex_relationship, control_states};
use crate::package::{PreservedPackage, PreservedSheet, attributes_from_fragment};
use crate::tree::{Element, Part, parse_tree};
use crate::xml::{find_part, resolve_part_path};

/// The parts besides drawings and images that [`sheet_pictures`] reads, as the relationship part
/// `rels` of `owner` names them.
pub fn picture_source_parts(rels: &[u8], owner: &str) -> Vec<String> {
    parse_relationships(rels)
        .unwrap_or_default()
        .iter()
        .filter(|(_, kind, _)| type_is(kind, "vmlDrawing") || type_is(kind, "chartEx"))
        .map(|(_, _, target)| resolve_part_path(directory_of(owner), target))
        .collect()
}

/// The anchors of a drawing with the number of direct ones before each, which is the index charts
/// count by. Excel wraps the anchor of a form control in `mc:AlternateContent`; it is not direct.
fn drawing_anchors(root: &Element) -> Vec<(usize, &Element, bool)> {
    let mut anchors = Vec::new();
    let mut direct = 0usize;
    for child in root.child_elements() {
        if is_anchor(&child) {
            anchors.push((direct, child, false));
            direct += 1;
        } else if child.local_name() == "AlternateContent"
            && let Some(choice) = child.child("Choice")
        {
            anchors.extend(
                choice
                    .child_elements()
                    .filter(is_anchor)
                    .map(|anchor| (direct, anchor, true)),
            );
        }
    }
    anchors
}

/// Every object besides charts that the drawings of the sheet stored at `sheet_path` anchor and do
/// not hide, in drawing then anchor order, at most [`MAX_CHART_ANCHORS`] of them. `parts` must
/// carry the sheet's relationship part, its drawing parts, their relationship parts and the
/// [`picture_source_parts`] of both; one that is missing or does not read contributes nothing.
pub fn sheet_pictures(
    parts: &[(String, Vec<u8>)],
    sheet_path: &str,
    theme: &Theme,
) -> Vec<SheetPicture> {
    let Ok(drawings) = sheet_drawings(parts, sheet_path) else {
        return Vec::new();
    };
    let theme = drawing_theme(theme);
    let controls = find_part(parts, &relationship_part_path(sheet_path))
        .map(|rels| picture_source_parts(rels, sheet_path))
        .unwrap_or_default()
        .iter()
        .filter_map(|path| find_part(parts, path))
        .flat_map(control_states)
        .collect();
    let mut pictures = Vec::new();
    for (drawing, bytes) in drawings {
        let Ok(part) = Part::decode(bytes) else {
            continue;
        };
        let Ok(root) = part.tree() else {
            continue;
        };
        if !root.is(NS_SPREADSHEET_DRAWING, "wsDr") {
            continue;
        }
        let relationships = find_part(parts, &relationship_part_path(&drawing))
            .and_then(|rels| parse_relationships(rels).ok())
            .unwrap_or_default();
        let base = directory_of(&drawing);
        let related = |id: &str, suffix: &str| {
            relationships
                .iter()
                .find(|(rel_id, kind, _)| rel_id == id && type_is(kind, suffix))
                .map(|(_, _, target)| resolve_part_path(base, target))
        };
        let anchors = drawing_anchors(&root).into_iter().take(MAX_CHART_ANCHORS);
        for (anchor_index, element, wrapped) in anchors {
            let Ok(anchor) = anchor_geometry(element) else {
                continue;
            };
            let pic = element
                .child_elements()
                .find(|child| child.is(NS_SPREADSHEET_DRAWING, "pic"));
            let content = if let Some(pic) = pic {
                image(pic, wrapped, |id| related(id, "image"))
            } else if let Some(id) = chart_ex_relationship(element) {
                related(id, "chartEx")
                    .and_then(|path| parse_tree(find_part(parts, &path)?).ok())
                    .and_then(|chart| box_plot(&ChartNode::within(&chart, &theme, None)))
                    .map(PictureContent::BoxPlot)
            } else {
                let node = ChartNode::within(element, &theme, Some(&part));
                anchored_control(&node, &controls)
                    .map(PictureContent::Control)
                    .or_else(|| {
                        let shapes = parse_anchored_shapes(&node);
                        (!shapes.is_empty()).then_some(PictureContent::Shapes(shapes))
                    })
            };
            let Some(content) = content else {
                continue;
            };
            pictures.push(SheetPicture {
                content,
                drawing: drawing.clone(),
                anchor_index,
                anchor,
                handle: None,
            });
            if pictures.len() >= MAX_CHART_ANCHORS {
                return pictures;
            }
        }
    }
    pictures
}

/// The image an `xdr:pic` shows; `None` when it is hidden or `media` cannot place its embed id.
fn image(
    pic: &Element,
    wrapped: bool,
    media: impl Fn(&str) -> Option<String>,
) -> Option<PictureContent> {
    let properties = pic
        .child("nvPicPr")
        .and_then(|properties| properties.child("cNvPr"));
    let hidden = properties
        .and_then(|properties| properties.attribute_local("hidden"))
        .is_some_and(|hidden| matches!(hidden, "1" | "true"));
    if hidden {
        return None;
    }
    let fill = pic.child("blipFill")?;
    let embed = fill
        .child("blip")?
        .attribute_ns(NS_RELATIONSHIPS, "embed")?;
    Some(PictureContent::Image {
        media: media(embed)?,
        crop: fill.child("srcRect").map(source_rect).unwrap_or_default(),
        alt_text: properties
            .and_then(|properties| properties.attribute_local("descr"))
            .map(str::to_owned),
        turn: turn(pic),
        wrapped,
    })
}

fn source_rect(rect: &Element) -> PictureCrop {
    let inset = |name: &str| {
        rect.attribute_local(name)
            .and_then(|value| value.trim().parse().ok())
            .unwrap_or(0)
    };
    PictureCrop {
        left: inset("l"),
        top: inset("t"),
        right: inset("r"),
        bottom: inset("b"),
    }
}

fn unreadable() -> crate::ParseError {
    crate::ParseError::UnsupportedEdit(
        "This worksheet drawing is missing, unreadable or uses a strict namespace.".into(),
    )
}

fn drawing_id(sheet: &PreservedSheet) -> Result<String, crate::ParseError> {
    let child = sheet.template.child("drawing").ok_or_else(unreadable)?;
    let attributes = attributes_from_fragment(&child.bytes).map_err(|_| unreadable())?;
    for attr in &attributes {
        if let Some(prefix) = attr.name.strip_suffix(":id") {
            let declaration = format!("xmlns:{prefix}");
            let bound = attributes
                .iter()
                .find(|item| item.name == declaration)
                .map_or_else(
                    || sheet.template.declares_namespace(prefix, NS_RELATIONSHIPS),
                    |item| item.value == NS_RELATIONSHIPS,
                );
            if bound {
                return Ok(attr.value.clone());
            }
        }
    }
    Err(unreadable())
}

pub(crate) fn turn(pic: &Element) -> PictureTurn {
    const FULL: i64 = 360 * 60_000;
    let mut properties = pic
        .child("spPr")
        .into_iter()
        .flat_map(Element::child_elements);
    let Some(xfrm) = properties.find(|child| child.is(crate::write::NS_DML, "xfrm")) else {
        return PictureTurn::default();
    };
    let flip = |name| {
        let value = xfrm.attribute(None, name).map(str::trim);
        matches!(value, Some("1" | "true"))
    };
    let rotation = xfrm
        .attribute(None, "rot")
        .and_then(|rot| rot.trim().parse::<i64>().ok())
        .unwrap_or(0);
    PictureTurn {
        rotation: rotation.rem_euclid(FULL) as u32,
        flip_h: flip("flipH"),
        flip_v: flip("flipV"),
    }
}

impl PreservedPackage {
    #[doc(hidden)]
    pub fn picture_drawing(
        package: Option<&Self>,
        origin: Option<usize>,
        edits: &xlsx_model::workbook::PictureEdits,
        inserting: bool,
    ) -> Result<Option<String>, crate::ParseError> {
        let (drawing, count) = match package {
            Some(package) => package.source_drawing(origin)?,
            None if origin.is_none() => (None, 0),
            None => return Err(unreadable()),
        };
        if drawing.is_none() && !edits.changed.is_empty() {
            return Err(unreadable());
        }
        let removed = edits
            .changed
            .values()
            .filter(|picture| picture.removed)
            .count();
        let total = count.saturating_sub(removed) + edits.added.len() + usize::from(inserting);
        if count > MAX_CHART_ANCHORS || total > MAX_CHART_ANCHORS {
            return Err(crate::ParseError::UnsupportedEdit(
                "This drawing has too many objects.".into(),
            ));
        }
        Ok(drawing)
    }

    fn source_drawing(
        &self,
        origin: Option<usize>,
    ) -> Result<(Option<String>, usize), crate::ParseError> {
        use crate::ParseError::UnsupportedEdit;

        if self.workbook_template.root_namespace() != Some(crate::write::NS_MAIN)
            || self
                .workbook_template
                .namespace_binding("/officeDocument/relationships")
                .is_some_and(|(_, ns)| ns != NS_RELATIONSHIPS)
        {
            return Err(unreadable());
        }
        let paths = |sheet: &PreservedSheet| {
            self.part_bytes(&relationship_part_path(&sheet.path))
                .map(|rels| crate::chart::sheet_drawing_paths(rels, &sheet.path))
                .transpose()
                .map(Option::unwrap_or_default)
                .map_err(|_| unreadable())
        };
        let mut count = 0_usize;
        let mut drawing = None;
        if let Some(origin) = origin {
            let sheet = self.sheets.get(origin).ok_or_else(unreadable)?;
            if sheet.template.root_namespace() != Some(crate::write::NS_MAIN) {
                return Err(unreadable());
            }
            sheet
                .template
                .require_unwrapped_child("drawing")
                .map_err(|_| unreadable())?;
            let targets = paths(sheet)?;
            if targets.len() != sheet.template.children_named("drawing").count()
                || targets.len() > 1
            {
                return Err(unreadable());
            }
            if let Some(path) = targets.into_iter().next() {
                let id = drawing_id(sheet)?;
                let rels = self
                    .part_bytes(&relationship_part_path(&sheet.path))
                    .ok_or_else(unreadable)?;
                if !parse_relationships(rels)
                    .map_err(|_| unreadable())?
                    .iter()
                    .any(|(key, kind, _)| {
                        key == &id && kind == &format!("{NS_RELATIONSHIPS}/drawing")
                    })
                {
                    return Err(unreadable());
                }
                for (other, sheet) in self.sheets.iter().enumerate() {
                    if other != origin
                        && paths(sheet)?.iter().any(|p| p.eq_ignore_ascii_case(&path))
                    {
                        return Err(UnsupportedEdit("Two sheets share this drawing.".into()));
                    }
                }
                if let Some(rels) = self.part_bytes(&relationship_part_path(&path)) {
                    let root = parse_tree(rels).map_err(|_| unreadable())?;
                    if !root.is(crate::chart::NS_PACKAGE_RELATIONSHIPS, "Relationships") {
                        return Err(unreadable());
                    }
                    crate::package::parse_relationships(rels).map_err(|_| unreadable())?;
                }
                let root = parse_tree(self.part_bytes(&path).ok_or_else(unreadable)?)
                    .map_err(|_| unreadable())?;
                if !root.is(NS_SPREADSHEET_DRAWING, "wsDr")
                    || !crate::tree::names_are_resolvable(&root)
                {
                    return Err(unreadable());
                }
                for anchor in root.child_elements().filter(is_anchor) {
                    anchor_geometry(anchor).map_err(|_| unreadable())?;
                    count += 1;
                }
                drawing = Some(path);
            }
        }
        Ok((drawing, count))
    }

    /// [`sheet_cell_pictures`] and [`sheet_pictures`] of source sheet `index`.
    pub fn source_sheet_pictures(&self, index: usize, theme: &Theme) -> Vec<SheetPicture> {
        let Some(path) = self.source_sheet_part(index) else {
            return Vec::new();
        };
        let mut pictures = sheet_cell_pictures(&self.parts, path);
        pictures.extend(sheet_pictures(&self.parts, path, theme));
        pictures
    }
}

#[cfg(test)]
mod tests {
    use xlsx_model::{AnchorCell, AnchorEditAs, AnchorExtent, ChartAnchor};

    use super::*;

    const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
    const DOC_RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    fn rels(entries: &[(&str, &str, &str)]) -> Vec<u8> {
        let entries: String = entries
            .iter()
            .map(|(id, kind, target)| {
                format!(r#"<Relationship Id="{id}" Type="{DOC_RELS}/{kind}" Target="{target}"/>"#)
            })
            .collect();
        format!(r#"<Relationships xmlns="{RELS}">{entries}</Relationships>"#).into_bytes()
    }

    fn pic(embed: &str, extra: &str) -> String {
        format!(
            r#"<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo"{extra}/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="{embed}"/><a:srcRect l="10000" r="-5000"/><a:stretch/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/>"#
        )
    }

    fn parts(anchors: &str) -> Vec<(String, Vec<u8>)> {
        vec![
            (
                "xl/worksheets/_rels/sheet1.xml.rels".into(),
                rels(&[("d", "drawing", "../drawings/drawing1.xml")]),
            ),
            (
                "xl/drawings/drawing1.xml".into(),
                format!(
                    r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{DOC_RELS}">{anchors}</xdr:wsDr>"#
                )
                .into_bytes(),
            ),
            (
                "xl/drawings/_rels/drawing1.xml.rels".into(),
                rels(&[
                    ("img", "image", "../media/image1.png"),
                    ("chart", "chart", "../charts/chart1.xml"),
                ]),
            ),
        ]
    }

    fn marker(tag: &str, col: u32, row: u32) -> String {
        format!(
            "<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{tag}>"
        )
    }

    #[test]
    fn reads_visible_pictures_with_their_anchor_order_media_and_crop() {
        let anchors = [
            format!(
                "<xdr:twoCellAnchor editAs=\"oneCell\">{}{}{}</xdr:twoCellAnchor>",
                marker("from", 1, 2),
                marker("to", 3, 5),
                pic("img", "")
            ),
            format!(
                "<xdr:oneCellAnchor>{}<xdr:ext cx=\"914400\" cy=\"457200\"/><xdr:graphicFrame><a:graphic><a:graphicData><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"chart\"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>",
                marker("from", 0, 0)
            ),
            format!(
                "<xdr:oneCellAnchor>{}<xdr:ext cx=\"914400\" cy=\"457200\"/>{}</xdr:oneCellAnchor>",
                marker("from", 4, 4),
                pic("img", " hidden=\"1\"")
            ),
            format!(
                "<xdr:oneCellAnchor>{}<xdr:ext cx=\"914400\" cy=\"457200\"/>{}</xdr:oneCellAnchor>",
                marker("from", 6, 7),
                pic("img", "")
            ),
            format!(
                "<xdr:oneCellAnchor>{}<xdr:ext cx=\"1\" cy=\"1\"/>{}</xdr:oneCellAnchor>",
                marker("from", 0, 0),
                pic("missing", "")
            ),
        ]
        .concat();
        let pictures = sheet_pictures(
            &parts(&anchors),
            "xl/worksheets/sheet1.xml",
            &Theme::default(),
        );
        let cell = |col, row| AnchorCell {
            col,
            col_off: 0,
            row,
            row_off: 0,
        };
        let content = PictureContent::Image {
            media: "xl/media/image1.png".into(),
            crop: PictureCrop {
                left: 10_000,
                right: -5_000,
                ..PictureCrop::default()
            },
            alt_text: None,
            turn: PictureTurn::default(),
            wrapped: false,
        };
        assert_eq!(
            pictures,
            vec![
                SheetPicture {
                    content: content.clone(),
                    drawing: "xl/drawings/drawing1.xml".into(),
                    anchor_index: 0,
                    anchor: ChartAnchor::TwoCell {
                        from: cell(1, 2),
                        to: cell(3, 5),
                        edit_as: AnchorEditAs::OneCell,
                    },
                    handle: None,
                },
                SheetPicture {
                    content,
                    drawing: "xl/drawings/drawing1.xml".into(),
                    anchor_index: 3,
                    anchor: ChartAnchor::OneCell {
                        from: cell(6, 7),
                        extent: AnchorExtent {
                            cx: 914_400,
                            cy: 457_200,
                        },
                    },
                    handle: None,
                },
            ]
        );
    }

    #[test]
    fn a_sheet_without_drawings_has_no_pictures() {
        assert!(sheet_pictures(&[], "xl/worksheets/sheet1.xml", &Theme::default()).is_empty());
    }

    fn one_cell(col: u32, content: &str) -> String {
        format!(
            "<xdr:oneCellAnchor>{}<xdr:ext cx=\"914400\" cy=\"457200\"/>{content}</xdr:oneCellAnchor>",
            marker("from", col, 0)
        )
    }

    fn contents(parts: &[(String, Vec<u8>)]) -> Vec<(usize, PictureContent)> {
        sheet_pictures(parts, "xl/worksheets/sheet1.xml", &Theme::default())
            .into_iter()
            .map(|picture| (picture.anchor_index, picture.content))
            .collect()
    }

    #[test]
    fn a_text_box_and_a_line_are_read_with_their_text_and_equation() {
        let anchors = [
            one_cell(
                0,
                r#"<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="T"/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>Note</a:t></a:r></a:p><a:p><a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x+1</m:t></m:r></m:oMath></a14:m></a:p></xdr:txBody></xdr:sp>"#,
            ),
            one_cell(
                2,
                r#"<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="3" name="L"/></xdr:nvCxnSpPr><xdr:spPr><a:prstGeom prst="straightConnector1"/><a:ln w="9525"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:tailEnd type="triangle"/></a:ln></xdr:spPr></xdr:cxnSp>"#,
            ),
            one_cell(
                4,
                r#"<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="4" name="H" hidden="1"/></xdr:nvSpPr><xdr:spPr/></xdr:sp>"#,
            ),
        ]
        .concat();
        let contents = contents(&parts(&anchors));
        let [
            (0, PictureContent::Shapes(note)),
            (1, PictureContent::Shapes(line)),
        ] = contents.as_slice()
        else {
            panic!("{contents:?}");
        };
        let paragraphs = &note[0].text.as_ref().unwrap().paragraphs;
        assert_eq!(paragraphs[0].runs[0].text, "Note");
        let formula = paragraphs[1].runs[0].formula.as_ref().unwrap();
        assert!(formula.width > 0.0 && !formula.items.is_empty());
        assert_eq!(line[0].geometry.as_deref(), Some("straightConnector1"));
        assert_eq!(line[0].arrows, [false, true]);
    }

    #[test]
    fn a_grouped_alternative_keeps_its_place_and_an_unreadable_outline_draws_nothing() {
        let shape = |geometry: &str| {
            format!(
                r#"<xdr:sp><xdr:spPr><a:xfrm><a:off x="50" y="0"/><a:ext cx="50" cy="100"/></a:xfrm>{geometry}<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></xdr:spPr></xdr:sp>"#
            )
        };
        let group = one_cell(
            0,
            &format!(
                r#"<xdr:grpSp><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></xdr:grpSpPr><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a14">{}</mc:Choice></mc:AlternateContent>{}</xdr:grpSp>"#,
                shape(r#"<a:prstGeom prst="rect"/>"#),
                shape(
                    r#"<a:custGeom><a:pathLst><a:path w="1" h="1"><a:arcTo/></a:path></a:pathLst></a:custGeom>"#
                )
            ),
        );
        let contents = contents(&parts(&group));
        let [(0, PictureContent::Shapes(shapes))] = contents.as_slice() else {
            panic!("{contents:?}");
        };
        let bounds = shapes[0].bounds.unwrap();
        assert_eq!((bounds.x, bounds.w), (0.5, 0.5));
        assert!(shapes[0].fill.is_some());
        assert!(shapes[1].fill.is_none() && shapes[1].line.is_none());
    }

    #[test]
    fn a_check_box_takes_its_state_from_the_vml_shape_it_names() {
        let control = |id: &str| {
            format!(
                r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a14">{}</mc:Choice><mc:Fallback/></mc:AlternateContent>"#,
                one_cell(
                    0,
                    &format!(
                        r#"<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="5" name="C" hidden="1"><a:extLst><a:ext><a14:compatExt xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" spid="{id}"/></a:ext></a:extLst></xdr:cNvPr></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>Done</a:t></a:r></a:p></xdr:txBody></xdr:sp>"#
                    )
                )
            )
        };
        let mut parts = parts(&[control("s1"), control("s2"), control("s3")].concat());
        parts[0].1 = rels(&[
            ("d", "drawing", "../drawings/drawing1.xml"),
            ("v", "vmlDrawing", "../drawings/vmlDrawing1.vml"),
        ]);
        parts.push((
            "xl/drawings/vmlDrawing1.vml".into(),
            br#"<xml><v:shapetype id="t"></v:shapetype><v:shape id="s1" type="t"><br><x:ClientData ObjectType="Checkbox"><x:Checked>1</x:Checked><x:FmlaLink>'A&amp;B'!$C$2</x:FmlaLink></x:ClientData></v:shape><v:shape id="Option_x0020_1" o:spid="s2"><x:ClientData ObjectType="Radio"></x:ClientData></v:shape><v:shape id="s3"><x:ClientData ObjectType="Button"></x:ClientData></v:shape></xml>"#.to_vec(),
        ));
        let contents = contents(&parts);
        let [
            (0, PictureContent::Control(check)),
            (0, PictureContent::Control(radio)),
        ] = contents.as_slice()
        else {
            panic!("{contents:?}");
        };
        assert_eq!((check.option, radio.option), (None, Some(1)));
        assert_eq!((check.checked, radio.checked), (Some(true), Some(false)));
        assert_eq!(check.link.as_deref(), Some("'A&B'!$C$2"));
        let label = check.label.as_ref().unwrap();
        assert_eq!(label.paragraphs[0].runs[0].text, "Done");
    }

    #[test]
    fn a_control_hidden_in_its_vml_is_not_drawn() {
        for (style, drawn) in [
            ("style='position:absolute;visibility:hidden'", 0),
            ("style=\"position:absolute; visibility: hidden\"", 0),
            ("style='position:absolute'", 1),
        ] {
            let anchor = one_cell(
                0,
                r#"<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="5" name="C" hidden="1"><a:extLst><a:ext><a14:compatExt xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" spid="s1"/></a:ext></a:extLst></xdr:cNvPr></xdr:nvSpPr><xdr:spPr/></xdr:sp>"#,
            );
            let mut parts = parts(&anchor);
            parts[0].1 = rels(&[
                ("d", "drawing", "../drawings/drawing1.xml"),
                ("v", "vmlDrawing", "../drawings/vmlDrawing1.vml"),
            ]);
            parts.push((
                "xl/drawings/vmlDrawing1.vml".into(),
                format!(r#"<xml><v:shape id="s1" {style}><v:textbox style='mso-fit:t'/><x:ClientData ObjectType="Checkbox"/></v:shape></xml>"#).into_bytes(),
            ));
            assert_eq!(contents(&parts).len(), drawn, "{style}");
        }
    }

    #[test]
    fn option_buttons_are_numbered_in_their_group_and_share_its_link() {
        let button = |id: &str, inner: &str| {
            format!(
                r#"<v:shape id="{id}"><x:ClientData ObjectType="Radio">{inner}</x:ClientData></v:shape>"#
            )
        };
        let vml = [
            button("a1", "<x:FmlaLink>$A$1</x:FmlaLink><x:FirstButton/>"),
            button("a2", "<x:Checked>1</x:Checked>"),
            r#"<v:shape id="c"><x:ClientData ObjectType="Checkbox"></x:ClientData></v:shape>"#
                .to_owned(),
            button("a3", ""),
            button("b1", "<x:FirstButton/>"),
            button("b2", "<x:FmlaLink>$B$1</x:FmlaLink>"),
        ]
        .concat();
        let states = control_states(vml.as_bytes());
        let state = |id: &str| states[id].option_and_link();
        assert_eq!(state("a1"), (Some(1), Some("$A$1")));
        assert_eq!(state("a2"), (Some(2), Some("$A$1")));
        assert_eq!(state("c"), (None, None));
        assert_eq!(state("a3"), (Some(3), Some("$A$1")));
        assert_eq!(state("b1"), (Some(1), Some("$B$1")));
        assert_eq!(state("b2"), (Some(2), Some("$B$1")));
    }

    #[test]
    fn a_reference_is_read_where_edits_moved_its_cells() {
        use xlsx_model::{Cell, CellRef, CellValue, Sheet, SheetId, Workbook};
        let mut sheet = Sheet::new("It's");
        // A1:A3 once held 1, 2 and 3; a row and a column were inserted before them and 2 deleted.
        for (row, value) in [(1, 1.0), (2, 3.0)] {
            let value = CellValue::Number { value };
            sheet.set_cell(
                CellRef::new(row, 1),
                Cell {
                    value,
                    ..Cell::default()
                },
            );
        }
        let mut workbook = Workbook::default();
        workbook.sheets.push(sheet);
        let mut axes = crate::SheetAxes::default();
        axes.rows.insert(0, 1);
        axes.cols.insert(0, 1);
        axes.rows.delete(2, 1);
        let axes = [Some(axes)];
        let named = |name: &str| (name == "It's").then_some(0);
        let values =
            |formula: &str| crate::reference_values(formula, &workbook, SheetId(0), &axes, named);
        let read = |formula: &str| values(formula).unwrap();
        let numbers = [1.0, 3.0].map(|value| CellValue::Number { value });
        assert_eq!(read("$A$1:$A$3"), numbers);
        assert_eq!(read("'It''s'!$A$1:$A$3"), numbers);
        assert!(read("$A$2").is_empty());
        assert!(values("Gone!$A$1").is_none());
    }

    #[test]
    fn a_wrapped_anchor_counts_the_direct_ones_before_it() {
        let wrapped = |col: u32| {
            format!(
                r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a14">{}</mc:Choice></mc:AlternateContent>"#,
                one_cell(col, &pic("img", ""))
            )
        };
        let anchors = [wrapped(0), one_cell(1, &pic("img", "")), wrapped(2)].concat();
        let indexes: Vec<_> = contents(&parts(&anchors))
            .into_iter()
            .map(|(index, _)| index)
            .collect();
        assert_eq!(indexes, [0, 0, 1]);
    }

    #[test]
    fn blank_points_of_a_cached_box_plot_keep_the_others_in_their_category() {
        let chart = parse_tree(
            br#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:lvl ptCount="4"><cx:pt idx="0">a</cx:pt><cx:pt idx="1">a</cx:pt><cx:pt idx="3">b</cx:pt></cx:lvl></cx:strDim><cx:numDim type="val"><cx:lvl ptCount="4"><cx:pt idx="0">1</cx:pt><cx:pt idx="2">x</cx:pt><cx:pt idx="3">4</cx:pt></cx:lvl></cx:numDim></cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="boxWhisker"><cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>"#,
        )
        .unwrap();
        let theme = drawing_theme(&Theme::default());
        let plot = box_plot(&ChartNode::within(&chart, &theme, None)).unwrap();
        let series = &plot.series[0];
        assert_eq!(series.categories, ["a", "a", "", "b"]);
        let [first, blank, text, last] = series.values[..] else {
            panic!("{series:?}");
        };
        assert_eq!((first, last), (1.0, 4.0));
        assert!(blank.is_nan() && text.is_nan());
    }

    #[test]
    fn a_box_plot_is_read_and_another_chart_of_its_kind_is_not() {
        let frame = |id: &str| {
            one_cell(
                0,
                &format!(
                    r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="cx1"><xdr:graphicFrame><a:graphic><a:graphicData><cx:chart xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" r:id="{id}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback/></mc:AlternateContent>"#
                ),
            )
        };
        let chart = |layout: &str| {
            format!(
                r#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chartData><cx:data id="7"><cx:numDim type="val"><cx:f>S!$A$1:$A$3</cx:f><cx:lvl><cx:pt idx="0">1</cx:pt><cx:pt idx="1">4.5</cx:pt></cx:lvl></cx:numDim></cx:data></cx:chartData><cx:chart><cx:title><cx:tx><cx:txData><cx:v>Spread</cx:v></cx:txData></cx:tx></cx:title><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="{layout}"><cx:tx><cx:txData><cx:v>One</cx:v></cx:txData></cx:tx><cx:dataId val="7"/><cx:layoutPr><cx:visibility outliers="0"/><cx:statistics quartileMethod="inclusive"/></cx:layoutPr></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>"#
            )
            .into_bytes()
        };
        let mut parts = parts(&[frame("b"), frame("f")].concat());
        parts[2].1 = rels(&[
            ("b", "chartEx", "../charts/chartEx1.xml"),
            ("f", "chartEx", "../charts/chartEx2.xml"),
        ]);
        parts.push(("xl/charts/chartEx1.xml".into(), chart("boxWhisker")));
        parts.push(("xl/charts/chartEx2.xml".into(), chart("funnel")));
        let contents = contents(&parts);
        let [(0, PictureContent::BoxPlot(plot))] = contents.as_slice() else {
            panic!("{contents:?}");
        };
        assert_eq!(plot.title.as_deref(), Some("Spread"));
        let series = &plot.series[0];
        assert_eq!(series.name.as_deref(), Some("One"));
        assert_eq!(series.formula.as_deref(), Some("S!$A$1:$A$3"));
        assert_eq!(series.values, [1.0, 4.5]);
        assert_eq!(
            (series.exclusive, series.outliers, series.mean_marker),
            (false, false, true)
        );
    }

    #[test]
    fn a_sheet_with_many_drawings_reads_at_most_the_anchor_bound_of_pictures() {
        let anchor = format!(
            "<xdr:oneCellAnchor>{}<xdr:ext cx=\"1\" cy=\"1\"/>{}</xdr:oneCellAnchor>",
            marker("from", 0, 0),
            pic("img", "")
        );
        let mut parts = parts(&anchor.repeat(MAX_CHART_ANCHORS));
        parts[0].1 = rels(&[
            ("d1", "drawing", "../drawings/drawing1.xml"),
            ("d2", "drawing", "../drawings/drawing2.xml"),
            ("d3", "drawing", "../drawings/drawing3.xml"),
        ]);
        let (drawing, drawing_rels) = (parts[1].1.clone(), parts[2].1.clone());
        for n in [2, 3] {
            parts.push((format!("xl/drawings/drawing{n}.xml"), drawing.clone()));
            parts.push((
                format!("xl/drawings/_rels/drawing{n}.xml.rels"),
                drawing_rels.clone(),
            ));
        }
        let pictures = sheet_pictures(&parts, "xl/worksheets/sheet1.xml", &Theme::default());
        assert_eq!(pictures.len(), MAX_CHART_ANCHORS);
        assert!(
            pictures
                .iter()
                .all(|picture| picture.drawing == "xl/drawings/drawing1.xml")
        );
    }

    #[test]
    fn a_turn_is_read_as_excel_reads_it() {
        let read = |attributes: &str| {
            let xml = format!(
                "<xdr:pic xmlns:xdr=\"{NS_SPREADSHEET_DRAWING}\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><xdr:spPr><xdr:xfrm rot=\"60000\"/><a:xfrm{attributes}/></xdr:spPr></xdr:pic>"
            );
            let turn = turn(&parse_tree(xml.as_bytes()).unwrap());
            (turn.rotation / 60_000, turn.flip_h, turn.flip_v)
        };
        for (attributes, expected) in [
            ("", (0, false, false)),
            (" rot=\"5400000\"", (90, false, false)),
            (" rot=\"-5400000\" flipH=\"1\"", (270, true, false)),
            (" rot=\"27000000\" flipV=\" true \"", (90, false, true)),
            (" rot=\"21600000\" flipH=\"0\"", (0, false, false)),
            (" xdr:rot=\"5400000\" xdr:flipH=\"1\"", (0, false, false)),
        ] {
            assert_eq!(read(attributes), expected, "{attributes}");
        }
    }
}
