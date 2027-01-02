//! S4 drawing and media projection.

use std::collections::HashSet;
use std::sync::Arc;

use base64::Engine as _;
use indexmap::IndexMap;
use serde::{Deserialize, Serialize};

use crate::canonical::{canonical_sha256, from_serializable, to_canonical_bytes};
use crate::chart::{
    Chart, DrawingChart, is_chart_part, parse_chart_from_drawing, parse_chart_parts,
};
use crate::image::parse_drawing;
use crate::media::{MediaFile, build_media_map};
use crate::relationships::{RelationshipMap, parse_relationships};
use crate::shape::{is_shape_drawing, parse_shape_from_drawing, resolve_shape_fill_pictures};
use crate::smart_art::{
    SmartArtContext, create_smart_art_context, is_smart_art_drawing, parse_smart_art_from_drawing,
};
use crate::text_box::parse_text_box;
use crate::vml::{Watermark, extract_watermark, vml_image_content, vml_story_image_contents};
use crate::xml::{ParseBudget, ParseError, ParseLimits, XmlElement, parse_xml};

const MAX_PROJECTION_DEPTH: usize = 64;
const MAX_DRAWING_LEAVES: usize = 100_000;

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct S4Projection {
    #[hyperfly(via = "crate::s9::MediaList")]
    pub media_entries: Vec<(String, Arc<MediaFile>)>,
    #[hyperfly(via = "crate::s9::ChartList")]
    pub chart_entries: Vec<(String, Chart)>,
    pub xml_parts: Vec<S4XmlPart>,
    pub smart_art_warnings: Vec<String>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub warnings: Vec<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct S4XmlPart {
    pub path: String,
    pub drawings: Vec<DrawingLeaf>,
    pub vml_images: Vec<DrawingLeaf>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub watermark: Option<Watermark>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct DrawingLeaf {
    pub element: String,
    pub kind: String,
    pub value: serde_json::Value,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct S4WireEnvelope {
    pub wire_version: u8,
    pub projection: S4Projection,
    pub canonical_base64: String,
    pub canonical_sha256: String,
}

pub fn parse_docx_s4_projection(data: &[u8]) -> Result<S4Projection, ParseError> {
    let parts = ooxml_opc::unzip_parts(data).map_err(ParseError::Container)?;
    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);
    let media = build_media_map(&parts);
    let all_xml = parts
        .iter()
        .filter(|(path, _)| {
            let lower = path.to_ascii_lowercase();
            lower.ends_with(".xml") || lower.ends_with(".rels")
        })
        .map(|(path, bytes)| (path.clone(), bytes.as_slice()))
        .collect::<IndexMap<String, &[u8]>>();
    let charts = parse_chart_parts(&all_xml, &limits);
    let mut smart_art = create_smart_art_context(&all_xml);
    let RelationshipParts {
        parts: relationship_parts,
        unreadable,
        warnings,
    } = read_relationship_parts(&all_xml, &mut budget)?;
    let document_relationships = relationship_parts.get(DOCUMENT_RELATIONSHIPS);
    let mut xml_parts = Vec::new();
    for (path, &xml) in &all_xml {
        // Chart parts carry no drawing, VML or watermark leaf, and
        // `parse_chart_parts` has already read them on their own budget.
        if !path.to_ascii_lowercase().ends_with(".xml") || is_chart_part(path) || xml.contains(&0) {
            continue;
        }
        let document = parse_xml(xml, path, &mut budget)?;
        let Some(root) = document.root() else {
            continue;
        };
        let owner_path = relationship_path_for_part(path).to_ascii_lowercase();
        let relationships = if unreadable.contains(&owner_path) {
            None
        } else {
            relationship_parts
                .get(&owner_path)
                .or(document_relationships)
        };
        if let Some(part) = project_s4_xml_part(
            path,
            root,
            relationships,
            &media,
            &charts,
            &mut smart_art,
            &mut budget,
        )? {
            xml_parts.push(part);
        }
    }
    Ok(S4Projection {
        media_entries: media.into_iter().collect(),
        chart_entries: charts.into_iter().collect(),
        xml_parts,
        smart_art_warnings: smart_art.warnings,
        warnings,
    })
}

const DOCUMENT_RELATIONSHIPS: &str = "word/_rels/document.xml.rels";

struct RelationshipParts {
    parts: IndexMap<String, RelationshipMap>,
    unreadable: HashSet<String>,
    warnings: Vec<String>,
}

/// Every relationships part of the package. One that cannot be read costs only
/// the part it belongs to, and what it spent of `budget`, with a warning; the
/// document's own still fails, as opening the document does.
fn read_relationship_parts(
    all_xml: &IndexMap<String, &[u8]>,
    budget: &mut ParseBudget<'_>,
) -> Result<RelationshipParts, ParseError> {
    let mut read = RelationshipParts {
        parts: IndexMap::new(),
        unreadable: HashSet::new(),
        warnings: Vec::new(),
    };
    for (path, &xml) in all_xml {
        if !path.to_ascii_lowercase().ends_with(".rels") {
            continue;
        }
        let mut attempt = budget.clone();
        match parse_relationships(xml, path, &mut attempt) {
            Ok(relationships) => {
                *budget = attempt;
                read.parts.insert(path.to_ascii_lowercase(), relationships);
            }
            Err(error) if path.eq_ignore_ascii_case(DOCUMENT_RELATIONSHIPS) => return Err(error),
            Err(_) => {
                read.warnings.push(format!(
                    "{path} could not be read, so its part's references were left unresolved."
                ));
                read.unreadable.insert(path.to_ascii_lowercase());
            }
        }
    }
    Ok(read)
}

#[allow(clippy::too_many_arguments)]
pub fn project_s4_xml_part(
    path: &str,
    root: &XmlElement,
    relationships: Option<&RelationshipMap>,
    media: &crate::media::MediaMap,
    charts: &crate::chart::ChartPartsMap,
    smart_art: &mut SmartArtContext,
    budget: &mut ParseBudget<'_>,
) -> Result<Option<S4XmlPart>, ParseError> {
    let watermark = extract_watermark(Some(root), relationships, Some(media));
    let mut part = S4XmlPart {
        path: path.to_owned(),
        drawings: Vec::new(),
        vml_images: Vec::new(),
        watermark,
    };
    collect_projection_leaves(
        root,
        relationships,
        media,
        charts,
        smart_art,
        budget,
        &mut part,
        0,
    )?;
    Ok(
        (!part.drawings.is_empty() || !part.vml_images.is_empty() || part.watermark.is_some())
            .then_some(part),
    )
}

#[allow(clippy::too_many_arguments)]
fn collect_projection_leaves(
    element: &XmlElement,
    relationships: Option<&RelationshipMap>,
    media: &crate::media::MediaMap,
    charts: &crate::chart::ChartPartsMap,
    smart_art: &mut SmartArtContext,
    budget: &mut ParseBudget<'_>,
    output: &mut S4XmlPart,
    depth: usize,
) -> Result<(), ParseError> {
    if depth > MAX_PROJECTION_DEPTH
        || output.drawings.len() + output.vml_images.len() >= MAX_DRAWING_LEAVES
    {
        return Ok(());
    }
    match element.local_name() {
        "drawing" => {
            if let Some(leaf) =
                project_drawing(element, relationships, media, charts, smart_art, budget)?
            {
                output.drawings.push(leaf);
            }
        }
        "pict" | "object" => {
            let remaining = MAX_DRAWING_LEAVES - output.drawings.len() - output.vml_images.len();
            let images = if element.local_name() == "object"
                || crate::paragraph::has_ole_object(element, 0)
            {
                vml_image_content(element, relationships, Some(media), Some(budget))
                    .into_iter()
                    .collect()
            } else {
                vml_story_image_contents(element, relationships, Some(media), Some(budget))
            };
            for image in images.into_iter().take(remaining) {
                output.vml_images.push(DrawingLeaf {
                    element: element.local_name().to_owned(),
                    kind: "vmlImage".to_owned(),
                    value: serde_json::json!({ "type": "drawing", "image": image }),
                });
            }
        }
        _ => {}
    }
    for child in element.child_elements() {
        collect_projection_leaves(
            child,
            relationships,
            media,
            charts,
            smart_art,
            budget,
            output,
            depth + 1,
        )?;
        if output.drawings.len() + output.vml_images.len() >= MAX_DRAWING_LEAVES {
            break;
        }
    }
    Ok(())
}

fn project_drawing(
    drawing: &XmlElement,
    relationships: Option<&RelationshipMap>,
    media: &crate::media::MediaMap,
    charts: &crate::chart::ChartPartsMap,
    smart_art: &mut SmartArtContext,
    budget: &mut ParseBudget<'_>,
) -> Result<Option<DrawingLeaf>, ParseError> {
    let chart = parse_chart_from_drawing(drawing, relationships, Some(charts))?;
    let (kind, value) = if let Some(text_box) = parse_text_box(drawing) {
        (
            "textBox",
            serde_json::to_string(&text_box)
                .and_then(|s| serde_json::from_str::<serde_json::Value>(&s)),
        )
    } else if let DrawingChart::Chart(chart) = &chart {
        (
            "chart",
            serde_json::to_string(&chart)
                .and_then(|s| serde_json::from_str::<serde_json::Value>(&s)),
        )
    } else if matches!(chart, DrawingChart::Unread) {
        return Ok(None);
    } else if is_smart_art_drawing(drawing) {
        let Some(shape) = parse_smart_art_from_drawing(
            drawing,
            relationships,
            Some(media),
            Some(smart_art),
            budget,
        )?
        else {
            return Ok(None);
        };
        (
            "smartArt",
            serde_json::to_string(&shape)
                .and_then(|s| serde_json::from_str::<serde_json::Value>(&s)),
        )
    } else if is_shape_drawing(drawing) {
        let Some(mut shape) = parse_shape_from_drawing(drawing) else {
            return Ok(None);
        };
        resolve_shape_fill_pictures(&mut shape, relationships, Some(media));
        (
            "shape",
            serde_json::to_string(&shape)
                .and_then(|s| serde_json::from_str::<serde_json::Value>(&s)),
        )
    } else {
        let Some(image) = parse_drawing(drawing, relationships, Some(media)) else {
            return Ok(None);
        };
        (
            "image",
            serde_json::to_string(&image)
                .and_then(|s| serde_json::from_str::<serde_json::Value>(&s)),
        )
    };
    Ok(Some(DrawingLeaf {
        element: "drawing".to_owned(),
        kind: kind.to_owned(),
        value: value.map_err(|error| ParseError::Canonical(error.to_string()))?,
    }))
}

pub fn s4_wire_envelope(projection: S4Projection) -> Result<S4WireEnvelope, ParseError> {
    let canonical =
        from_serializable(&projection).map_err(|error| ParseError::Canonical(error.to_string()))?;
    let bytes =
        to_canonical_bytes(&canonical).map_err(|error| ParseError::Canonical(error.to_string()))?;
    let sha =
        canonical_sha256(&canonical).map_err(|error| ParseError::Canonical(error.to_string()))?;
    Ok(S4WireEnvelope {
        wire_version: 1,
        projection,
        canonical_base64: base64::engine::general_purpose::STANDARD.encode(bytes),
        canonical_sha256: sha,
    })
}

pub fn parse_docx_s4_wire(data: &[u8]) -> Result<S4WireEnvelope, ParseError> {
    s4_wire_envelope(parse_docx_s4_projection(data)?)
}

fn relationship_path_for_part(path: &str) -> String {
    match path.rsplit_once('/') {
        Some((directory, filename)) => format!("{directory}/_rels/{filename}.rels"),
        None => format!("_rels/{path}.rels"),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn project_vml(xml: &str) -> S4XmlPart {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let document = parse_xml(xml.as_bytes(), "word/document.xml", &mut budget).unwrap();
        project_s4_xml_part(
            "word/document.xml",
            document.root().unwrap(),
            None,
            &Default::default(),
            &Default::default(),
            &mut create_smart_art_context(&IndexMap::<String, Vec<u8>>::new()),
            &mut budget,
        )
        .unwrap()
        .unwrap()
    }

    #[test]
    fn ole_objects_project_only_their_first_vml_preview() {
        for wrapper in ["object", "pict"] {
            let part = project_vml(&format!(
                r#"<w:{wrapper} xmlns:w="w" xmlns:v="v" xmlns:r="r" xmlns:o="o"><v:group style="width:100px;height:100px"><v:shape style="width:500;height:500"><v:imagedata r:id="rId1"/></v:shape><v:shape style="width:500;height:500"><v:imagedata r:id="rId2"/></v:shape></v:group><o:OLEObject/></w:{wrapper}>"#
            ));
            assert_eq!(part.vml_images.len(), 1);
            assert_eq!(part.vml_images[0].value["image"]["rId"], "rId1");
        }
    }

    #[test]
    fn textbox_only_picture_projects_once() {
        let part = project_vml(
            r#"<w:pict xmlns:w="w" xmlns:v="v" xmlns:r="r"><v:shape style="width:200px;height:100px"><v:textbox><w:txbxContent><w:p><w:r><w:pict><v:shape style="width:20px;height:10px"><v:imagedata r:id="rId1"/></v:shape></w:pict></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>"#,
        );
        assert_eq!(part.vml_images.len(), 1);
        assert_eq!(part.vml_images[0].value["image"]["rId"], "rId1");
    }

    #[test]
    fn nested_textbox_picture_projects_once_with_its_own_size() {
        let part = project_vml(
            r#"<w:pict xmlns:w="w" xmlns:v="v" xmlns:r="r"><v:shape style="width:200px;height:100px"><v:imagedata r:id="rIdOuter"/><v:textbox><w:txbxContent><w:p><w:r><w:pict><v:shape style="width:20px;height:10px"><v:imagedata r:id="rId1"/></v:shape></w:pict></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>"#,
        );
        assert_eq!(part.vml_images.len(), 2);
        assert_eq!(part.vml_images[0].value["image"]["rId"], "rIdOuter");
        assert_eq!(part.vml_images[1].value["image"]["rId"], "rId1");
        assert_eq!(
            part.vml_images[1].value["image"]["size"]["width"],
            190_500.0
        );
        assert_eq!(
            part.vml_images[1].value["image"]["size"]["height"],
            95_250.0
        );
    }

    #[test]
    fn relationship_owner_paths_and_empty_envelope_are_stable() {
        assert_eq!(
            relationship_path_for_part("word/header1.xml"),
            "word/_rels/header1.xml.rels"
        );
        assert_eq!(
            relationship_path_for_part("word/diagrams/drawing1.xml"),
            "word/diagrams/_rels/drawing1.xml.rels"
        );
        let envelope = s4_wire_envelope(S4Projection {
            media_entries: Vec::new(),
            chart_entries: Vec::new(),
            xml_parts: Vec::new(),
            smart_art_warnings: Vec::new(),
            warnings: Vec::new(),
        })
        .unwrap();
        assert!(
            !String::from_utf8(
                base64::engine::general_purpose::STANDARD
                    .decode(&envelope.canonical_base64)
                    .unwrap()
            )
            .unwrap()
            .contains("warnings\":[")
        );
        assert_eq!(envelope.wire_version, 1);
        assert_eq!(envelope.canonical_sha256.len(), 64);
    }

    const PNG: &str = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYPj/HwADAgH/5ncLrgAAAABJRU5ErkJggg==";

    fn package(header_rels: Option<&str>, document_rels: &str) -> Vec<u8> {
        let mut parts: Vec<(String, Vec<u8>)> = vec![
            ("[Content_Types].xml".to_owned(), br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec()),
            ("word/document.xml".to_owned(), br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>"#.to_vec()),
            ("word/header1.xml".to_owned(), br#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:p><w:r><w:pict><v:shape style="width:10px;height:10px"><v:imagedata r:id="rId1"/></v:shape></w:pict></w:r></w:p></w:hdr>"#.to_vec()),
            ("word/_rels/document.xml.rels".to_owned(), document_rels.as_bytes().to_vec()),
            ("word/media/image1.png".to_owned(), base64::engine::general_purpose::STANDARD.decode(PNG).unwrap()),
        ];
        if let Some(rels) = header_rels {
            parts.push((
                "word/_rels/header1.xml.rels".to_owned(),
                rels.as_bytes().to_vec(),
            ));
        }
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    const DOCUMENT_RELS: &str = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>"#;

    fn header_image(projection: &S4Projection) -> serde_json::Value {
        projection
            .xml_parts
            .iter()
            .find(|part| part.path == "word/header1.xml")
            .unwrap()
            .vml_images[0]
            .value["image"]
            .clone()
    }

    #[test]
    fn an_unreadable_part_relationships_warns_and_borrows_nothing_from_the_document() {
        let borrowed = parse_docx_s4_projection(&package(None, DOCUMENT_RELS)).unwrap();
        assert!(borrowed.warnings.is_empty());
        assert!(
            header_image(&borrowed)["src"].is_string(),
            "{}",
            header_image(&borrowed)
        );

        let projection =
            parse_docx_s4_projection(&package(Some("<Relationships><not closed"), DOCUMENT_RELS))
                .unwrap();
        assert_eq!(projection.warnings.len(), 1);
        assert!(projection.warnings[0].contains("word/_rels/header1.xml.rels"));
        assert_eq!(header_image(&projection)["rId"], "rId1");
        assert!(
            header_image(&projection)["src"].is_null(),
            "{}",
            header_image(&projection)
        );
    }

    #[test]
    fn an_unreadable_relationships_part_named_in_another_case_borrows_nothing_either() {
        let bytes = package(None, DOCUMENT_RELS);
        let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
        parts.push((
            "word/_rels/Header1.xml.RELS".to_owned(),
            b"<Relationships><not closed".to_vec(),
        ));
        let projection =
            parse_docx_s4_projection(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
        assert_eq!(projection.warnings.len(), 1);
        assert!(header_image(&projection)["src"].is_null());
    }

    #[test]
    fn a_readable_relationships_part_named_in_another_case_is_the_part_s_own() {
        let bytes = package(None, DOCUMENT_RELS);
        let borrowed = header_image(&parse_docx_s4_projection(&bytes).unwrap());
        let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
        let mut other = base64::engine::general_purpose::STANDARD
            .decode(PNG)
            .unwrap();
        other.push(0);
        parts.push(("word/media/image2.png".to_owned(), other));
        parts.push((
            "word/_rels/Header1.xml.RELS".to_owned(),
            DOCUMENT_RELS
                .replace("image1.png", "image2.png")
                .into_bytes(),
        ));
        let projection =
            parse_docx_s4_projection(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
        let own = header_image(&projection);
        assert!(projection.warnings.is_empty());
        assert!(own["src"].is_string(), "{own}");
        assert_ne!(own["src"], borrowed["src"]);
    }

    #[test]
    fn unreadable_document_relationships_still_fail() {
        assert!(parse_docx_s4_projection(&package(None, "<Relationships><not closed")).is_err());
    }

    #[test]
    fn an_unreadable_part_spends_none_of_the_budget() {
        let limits = ParseLimits {
            max_relationships: 2,
            ..ParseLimits::default()
        };
        let mut budget = ParseBudget::new(&limits);
        let rel = |id: &str| format!(r#"<Relationship Id="{id}" Type="image" Target="a.png"/>"#);
        let big = format!(
            "<Relationships>{}{}{}</Relationships>",
            rel("rId1"),
            rel("rId2"),
            rel("rId3")
        );
        let small = format!(
            "<Relationships>{}{}</Relationships>",
            rel("rId1"),
            rel("rId2")
        );
        let parts = IndexMap::from([
            ("word/_rels/header1.xml.rels".to_owned(), big.as_bytes()),
            (DOCUMENT_RELATIONSHIPS.to_owned(), small.as_bytes()),
        ]);
        let read = read_relationship_parts(&parts, &mut budget).unwrap();
        assert!(read.unreadable.contains("word/_rels/header1.xml.rels"));
        assert_eq!(read.parts[DOCUMENT_RELATIONSHIPS].len(), 2);
    }
}
