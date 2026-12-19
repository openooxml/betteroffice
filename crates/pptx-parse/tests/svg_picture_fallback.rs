//! Pins the `svg-fallback` contract: with `svg-fallback`, an added SVG
//! picture mints the vector original plus a rasterised PNG twin and points its
//! blip at the PNG with the SVG relationship in an `a:extLst` extension, while
//! an SVG the rasteriser refuses (or any SVG without `svg-fallback`) keeps the
//! single vector part with no extension and no PNG.

use std::collections::BTreeMap;

use ooxml_opc::{rezip_parts, unzip_parts};
use pptx_parse::{
    DeckWrite, PictureAdd, ShapeAdd, ShapeNode, ShapeWrite, SlideWrite, parse_pptx,
    write_pptx_with_edits,
};

const ROOT_START: &str = r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">"#;

const SVG_BYTES: &[u8] =
    br##"<svg xmlns="http://www.w3.org/2000/svg" width="16" height="8"><rect width="16" height="8" fill="#ff0000"/></svg>"##;

#[cfg(feature = "svg-fallback")]
const PNG_SIGNATURE: &[u8] = b"\x89PNG\r\n\x1a\n";

const IMAGE_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

#[cfg(feature = "svg-fallback")]
const SVG_BLIP_EXTENSION_URI: &str = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";

#[cfg(feature = "svg-fallback")]
const SVG_NAMESPACE: &str = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";

fn deck(slide: &str) -> Vec<u8> {
    let parts: Vec<(String, Vec<u8>)> = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#,
        ),
        (
            "ppt/presentation.xml",
            r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>"#,
        ),
        (
            "ppt/_rels/presentation.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#,
        ),
        ("ppt/slides/slide1.xml", slide),
        (
            "ppt/slides/_rels/slide1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#,
        ),
    ]
    .into_iter()
    .map(|(path, body)| (path.to_owned(), body.as_bytes().to_vec()))
    .collect();
    rezip_parts(&parts).unwrap()
}

fn slide_xml(body: &str) -> String {
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n{ROOT_START}<p:cSld name=\"Custom\">{body}</p:cSld><p:clrMapOvr><a:overrideClrMapping bg1=\"lt1\" tx1=\"dk1\"/></p:clrMapOvr></p:sld>"
    )
}

fn sp_tree(inner: &str) -> String {
    format!(
        "<p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{inner}</p:spTree>"
    )
}

/// An empty-spTree slide, the same minimal deck the splice tests use.
fn empty_deck() -> Vec<u8> {
    deck(&slide_xml(&sp_tree("")))
}

fn picture_add_with_content_type(media_bytes: Vec<u8>, content_type: &str) -> ShapeAdd {
    ShapeAdd {
        name: "Picture".to_owned(),
        geometry: "rect".to_owned(),
        text_box: false,
        connector: false,
        x: 100,
        y: 200,
        width: 1600,
        height: 800,
        rotation_deg: 0.0,
        flip_h: false,
        flip_v: false,
        adjust_values: BTreeMap::new(),
        fill: None,
        outline: None,
        autofit: None,
        inset_left: None,
        inset_top: None,
        inset_right: None,
        inset_bottom: None,
        placeholder: None,
        paragraphs: None,
        picture: Some(PictureAdd {
            media_bytes,
            content_type: content_type.to_owned(),
        }),
    }
}

#[cfg(feature = "svg-fallback")]
fn picture_add(media_bytes: Vec<u8>) -> ShapeAdd {
    picture_add_with_content_type(media_bytes, "image/svg+xml")
}

fn save_all(adds: Vec<ShapeAdd>) -> Vec<u8> {
    let package = parse_pptx(&empty_deck()).unwrap();
    write_pptx_with_edits(
        &package,
        &DeckWrite {
            slides: vec![SlideWrite::Patch {
                part_path: "ppt/slides/slide1.xml".to_owned(),
                shapes: adds
                    .into_iter()
                    .map(|add| ShapeWrite::Add(Box::new(add)))
                    .collect(),
                background: None,
                layout_part_path: None,
            }],
            comments: None,
            notes: None,
        },
    )
    .unwrap()
}

fn save(add: ShapeAdd) -> Vec<u8> {
    save_all(vec![add])
}

fn saved_parts(saved: &[u8]) -> BTreeMap<String, Vec<u8>> {
    unzip_parts(saved).unwrap().into_iter().collect()
}

fn saved_text(parts: &BTreeMap<String, Vec<u8>>, path: &str) -> String {
    String::from_utf8(parts[path].clone()).unwrap()
}

#[cfg(feature = "svg-fallback")]
#[test]
fn an_added_svg_picture_mints_a_png_twin_and_an_svg_blip_extension() {
    let saved = save(picture_add(SVG_BYTES.to_vec()));
    let parts = saved_parts(&saved);

    assert_eq!(parts["ppt/media/image2.svg"].as_slice(), SVG_BYTES);
    let png = &parts["ppt/media/image1.png"];
    assert!(
        png.starts_with(PNG_SIGNATURE),
        "the fallback part is a PNG: {:?}",
        &png[..png.len().min(8)]
    );

    let content_types = saved_text(&parts, "[Content_Types].xml");
    assert!(
        content_types.contains(r#"<Default ContentType="image/svg+xml" Extension="svg"/>"#),
        "{content_types}"
    );
    assert!(
        content_types.contains(r#"<Default ContentType="image/png" Extension="png"/>"#),
        "{content_types}"
    );

    let relationships = saved_text(&parts, "ppt/slides/_rels/slide1.xml.rels");
    assert!(
        relationships.contains(&format!(
            r#"<Relationship Id="rId1" Target="../media/image1.png" Type="{IMAGE_RELATIONSHIP_TYPE}"/>"#
        )),
        "{relationships}"
    );
    assert!(
        relationships.contains(&format!(
            r#"<Relationship Id="rId2" Target="../media/image2.svg" Type="{IMAGE_RELATIONSHIP_TYPE}"/>"#
        )),
        "{relationships}"
    );

    let slide = saved_text(&parts, "ppt/slides/slide1.xml");
    let blip = format!(
        r#"<a:blip r:embed="rId1"><a:extLst><a:ext uri="{SVG_BLIP_EXTENSION_URI}"><asvg:svgBlip r:embed="rId2" xmlns:asvg="{SVG_NAMESPACE}"/></a:ext></a:extLst></a:blip>"#
    );
    assert!(slide.contains(&blip), "{slide}");
    assert_eq!(slide.matches("asvg:svgBlip").count(), 1, "{slide}");

    let package = parse_pptx(&saved).unwrap();
    let ShapeNode::Picture(picture) = &package.slides[0].shapes[0] else {
        panic!(
            "the added picture parses as a picture: {:?}",
            package.slides[0].shapes[0]
        );
    };
    assert_eq!(
        picture.media_part_path.as_deref(),
        Some("ppt/media/image1.png")
    );
    assert_eq!(picture.relationship_id.as_deref(), Some("rId1"));

    let svg_part = package
        .media
        .iter()
        .find(|part| part.part_path == "ppt/media/image2.svg")
        .expect("the vector original survives");
    assert_eq!(svg_part.content_type, "image/svg+xml");
    assert_eq!(svg_part.bytes.as_slice(), SVG_BYTES);

    let png_part = package
        .media
        .iter()
        .find(|part| part.part_path == "ppt/media/image1.png")
        .expect("the raster twin survives");
    assert_eq!(png_part.content_type, "image/png");
    assert!(png_part.bytes.starts_with(PNG_SIGNATURE));
    assert_eq!(package.media.len(), 2);
}

#[cfg(feature = "svg-fallback")]
#[test]
fn multiple_added_svg_pictures_use_distinct_media_stems() {
    let second_svg = br##"<svg xmlns="http://www.w3.org/2000/svg" width="8" height="8"><circle cx="4" cy="4" r="3" fill="#00ff00"/></svg>"##;
    let saved = save_all(vec![
        picture_add(SVG_BYTES.to_vec()),
        picture_add(second_svg.to_vec()),
    ]);
    let parts = saved_parts(&saved);

    assert!(parts["ppt/media/image1.png"].starts_with(PNG_SIGNATURE));
    assert_eq!(parts["ppt/media/image2.svg"].as_slice(), SVG_BYTES);
    assert!(parts["ppt/media/image3.png"].starts_with(PNG_SIGNATURE));
    assert_eq!(parts["ppt/media/image4.svg"].as_slice(), second_svg);
    assert!(!parts.contains_key("ppt/media/image2.png"));

    let relationships = saved_text(&parts, "ppt/slides/_rels/slide1.xml.rels");
    for (id, target) in [
        ("rId1", "../media/image1.png"),
        ("rId2", "../media/image2.svg"),
        ("rId3", "../media/image3.png"),
        ("rId4", "../media/image4.svg"),
    ] {
        assert!(
            relationships.contains(&format!(
                r#"<Relationship Id="{id}" Target="{target}" Type="{IMAGE_RELATIONSHIP_TYPE}"/>"#
            )),
            "{relationships}"
        );
    }

    let slide = saved_text(&parts, "ppt/slides/slide1.xml");
    assert_eq!(slide.matches("asvg:svgBlip").count(), 2, "{slide}");
    assert!(slide.contains(&format!(
        r#"<a:blip r:embed="rId1"><a:extLst><a:ext uri="{SVG_BLIP_EXTENSION_URI}"><asvg:svgBlip r:embed="rId2" xmlns:asvg="{SVG_NAMESPACE}"/></a:ext></a:extLst></a:blip>"#
    )));
    assert!(slide.contains(&format!(
        r#"<a:blip r:embed="rId3"><a:extLst><a:ext uri="{SVG_BLIP_EXTENSION_URI}"><asvg:svgBlip r:embed="rId4" xmlns:asvg="{SVG_NAMESPACE}"/></a:ext></a:extLst></a:blip>"#
    )));

    let package = parse_pptx(&saved).unwrap();
    assert_eq!(package.media.len(), 4);
}

#[cfg(feature = "svg-fallback")]
#[test]
fn a_refused_svg_keeps_the_single_vector_part_without_a_blip_extension() {
    const NOT_SVG: &[u8] = b"not an svg at all";

    let saved = save(picture_add_with_content_type(
        NOT_SVG.to_vec(),
        "IMAGE/SVG+XML",
    ));
    let parts = saved_parts(&saved);

    assert!(
        !parts
            .keys()
            .any(|path| path.starts_with("ppt/media/") && path.ends_with(".png")),
        "no raster part: {:?}",
        parts.keys().collect::<Vec<_>>()
    );
    assert_eq!(parts["ppt/media/image1.svg"].as_slice(), NOT_SVG);

    let content_types = saved_text(&parts, "[Content_Types].xml");
    assert!(
        content_types.contains(r#"<Default ContentType="image/svg+xml" Extension="svg"/>"#),
        "{content_types}"
    );
    assert!(!content_types.contains("IMAGE/SVG+XML"), "{content_types}");
    assert!(
        !content_types.contains(r#"Extension="png""#),
        "{content_types}"
    );
    assert!(!content_types.contains("image/png"), "{content_types}");

    let relationships = saved_text(&parts, "ppt/slides/_rels/slide1.xml.rels");
    assert!(
        relationships.contains(&format!(
            r#"<Relationship Id="rId1" Target="../media/image1.svg" Type="{IMAGE_RELATIONSHIP_TYPE}"/>"#
        )),
        "{relationships}"
    );
    assert!(!relationships.contains("rId2"), "{relationships}");
    assert!(!relationships.contains(".png"), "{relationships}");

    let slide = saved_text(&parts, "ppt/slides/slide1.xml");
    assert!(slide.contains(r#"<a:blip r:embed="rId1"/>"#), "{slide}");
    assert!(!slide.contains("asvg:svgBlip"), "{slide}");
    assert!(!slide.contains("a:extLst"), "{slide}");

    let package = parse_pptx(&saved).unwrap();
    assert_eq!(package.media.len(), 1);
    assert_eq!(package.media[0].part_path, "ppt/media/image1.svg");
    assert_eq!(package.media[0].content_type, "image/svg+xml");
    assert_eq!(package.media[0].bytes.as_slice(), NOT_SVG);

    let ShapeNode::Picture(picture) = &package.slides[0].shapes[0] else {
        panic!(
            "the added picture parses as a picture: {:?}",
            package.slides[0].shapes[0]
        );
    };
    assert_eq!(
        picture.media_part_path.as_deref(),
        Some("ppt/media/image1.svg")
    );
    assert_eq!(picture.relationship_id.as_deref(), Some("rId1"));
}

#[cfg(feature = "svg-fallback")]
#[test]
fn an_added_svg_with_text_or_image_stays_svg_only() {
    const TEXT_SVG: &[u8] = br#"<svg xmlns="http://www.w3.org/2000/svg" width="80" height="24" viewBox="0 0 80 24"><text x="4" y="18"><tspan>Hello</tspan></text></svg>"#;
    const IMAGE_SVG: &[u8] = br#"<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 16 16"><image href="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==" width="16" height="16"/></svg>"#;

    for svg in [TEXT_SVG, IMAGE_SVG] {
        let saved = save(picture_add(svg.to_vec()));
        let parts = saved_parts(&saved);

        assert!(
            !parts
                .keys()
                .any(|path| path.starts_with("ppt/media/") && path.ends_with(".png")),
            "no raster part: {:?}",
            parts.keys().collect::<Vec<_>>()
        );
        assert_eq!(parts["ppt/media/image1.svg"].as_slice(), svg);

        let content_types = saved_text(&parts, "[Content_Types].xml");
        assert!(
            content_types.contains(r#"<Default ContentType="image/svg+xml" Extension="svg"/>"#),
            "{content_types}"
        );
        assert!(
            !content_types.contains(r#"Extension="png""#),
            "{content_types}"
        );
        assert!(!content_types.contains("image/png"), "{content_types}");

        let relationships = saved_text(&parts, "ppt/slides/_rels/slide1.xml.rels");
        assert!(
            relationships.contains(&format!(
                r#"<Relationship Id="rId1" Target="../media/image1.svg" Type="{IMAGE_RELATIONSHIP_TYPE}"/>"#
            )),
            "{relationships}"
        );
        assert!(!relationships.contains("rId2"), "{relationships}");
        assert!(!relationships.contains(".png"), "{relationships}");

        let slide = saved_text(&parts, "ppt/slides/slide1.xml");
        assert!(slide.contains(r#"<a:blip r:embed="rId1"/>"#), "{slide}");
        assert!(!slide.contains("asvg:svgBlip"), "{slide}");
        assert!(!slide.contains("a:extLst"), "{slide}");

        let package = parse_pptx(&saved).unwrap();
        assert_eq!(package.media.len(), 1);
        assert_eq!(package.media[0].part_path, "ppt/media/image1.svg");
        assert_eq!(package.media[0].content_type, "image/svg+xml");
        assert_eq!(package.media[0].bytes.as_slice(), svg);

        let ShapeNode::Picture(picture) = &package.slides[0].shapes[0] else {
            panic!(
                "the added picture parses as a picture: {:?}",
                package.slides[0].shapes[0]
            );
        };
        assert_eq!(
            picture.media_part_path.as_deref(),
            Some("ppt/media/image1.svg")
        );
        assert_eq!(picture.relationship_id.as_deref(), Some("rId1"));
    }
}

#[cfg(not(feature = "svg-fallback"))]
#[test]
fn an_added_svg_picture_stays_svg_only_without_the_fallback_feature() {
    let saved = save(picture_add_with_content_type(
        SVG_BYTES.to_vec(),
        "IMAGE/SVG+XML",
    ));
    let parts = saved_parts(&saved);

    assert!(
        !parts
            .keys()
            .any(|path| path.starts_with("ppt/media/") && path.ends_with(".png")),
        "no raster part without svg-fallback: {:?}",
        parts.keys().collect::<Vec<_>>()
    );
    assert_eq!(parts["ppt/media/image1.svg"].as_slice(), SVG_BYTES);

    let content_types = saved_text(&parts, "[Content_Types].xml");
    assert!(
        content_types.contains(r#"<Default ContentType="image/svg+xml" Extension="svg"/>"#),
        "{content_types}"
    );
    assert!(!content_types.contains("IMAGE/SVG+XML"), "{content_types}");
    assert!(!content_types.contains("image/png"), "{content_types}");

    let relationships = saved_text(&parts, "ppt/slides/_rels/slide1.xml.rels");
    assert!(
        relationships.contains(&format!(
            r#"<Relationship Id="rId1" Target="../media/image1.svg" Type="{IMAGE_RELATIONSHIP_TYPE}"/>"#
        )),
        "{relationships}"
    );
    assert!(!relationships.contains("rId2"), "{relationships}");

    let slide = saved_text(&parts, "ppt/slides/slide1.xml");
    assert!(slide.contains(r#"<a:blip r:embed="rId1"/>"#), "{slide}");
    assert!(!slide.contains("asvg:svgBlip"), "{slide}");
    assert!(!slide.contains("a:extLst"), "{slide}");

    let package = parse_pptx(&saved).unwrap();
    assert_eq!(package.media.len(), 1);
    assert_eq!(package.media[0].part_path, "ppt/media/image1.svg");
    assert_eq!(package.media[0].content_type, "image/svg+xml");
    assert_eq!(package.media[0].bytes.as_slice(), SVG_BYTES);

    let ShapeNode::Picture(picture) = &package.slides[0].shapes[0] else {
        panic!(
            "the added picture parses as a picture: {:?}",
            package.slides[0].shapes[0]
        );
    };
    assert_eq!(
        picture.media_part_path.as_deref(),
        Some("ppt/media/image1.svg")
    );
    assert_eq!(picture.relationship_id.as_deref(), Some("rId1"));
}
