use docx_edit::{EngineSession, seed_from_docx};
use serde_json::{Value, json};

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const GEOMETRY: &str = concat!(
    r#"<w:type w:val="nextPage"/><w:pgSz w:w="12240" w:h="15840"/>"#,
    r#"<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>"#,
);

fn band_xml(root: &str, label: &str) -> String {
    format!(
        concat!(
            "<w:{root} {ns}>",
            r#"<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="1800" w:lineRule="exact"/></w:pPr>"#,
            "<w:r><w:t>{label}</w:t></w:r></w:p></w:{root}>",
        ),
        root = root,
        ns = fixture::NS,
        label = label,
    )
}

fn check_layouts(
    bytes: &[u8],
    section_count: usize,
    mut check: impl FnMut(&str, &[Value], &[Value]),
) {
    let engine = EngineSession::new(76503);
    seed_from_docx(engine.doc(), bytes).unwrap();
    let sections: Vec<_> = engine
        .doc()
        .list_sections()
        .unwrap()
        .into_iter()
        .map(|section| {
            json!({"sectionId": section.closing_paragraph_id, "properties": section.authored})
        })
        .collect();
    assert_eq!(sections.len(), section_count);
    let package = docx_parse::parse_docx_s9_wire(bytes, Default::default())
        .unwrap()
        .document
        .package;
    let package = serde_json::to_value(package).unwrap();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let request = json!({
        "bodyStory": "body",
        "regions": {"sections": sections, "settings": package["settings"]},
        "measurement": {
            "fontChains": {"calibri|0|0": [font]},
            "defaults": {"fontFamily": "Calibri", "fontSize": 12}
        },
        "renderEnv": {}
    });
    let mut resolved_request = docx_edit::layout_request::region_layout_request(&package, 0.0);
    resolved_request["measurement"] = request["measurement"].clone();

    for (source, request) in [("authored", request), ("resolved", resolved_request)] {
        let output = engine
            .layout_document_with_regions_json(&request.to_string())
            .unwrap();
        let layout: Value = serde_json::from_str(&output).unwrap();
        let pages = layout["layout"]["pages"].as_array().unwrap();
        let display: Value =
            serde_json::from_str(&engine.build_display_list_json(&output).unwrap()).unwrap();
        let display_pages = display["pages"].as_array().unwrap();
        assert_eq!(display_pages.len(), pages.len(), "{source}");
        check(source, pages, display_pages);
    }
}

fn assert_band(
    page: &Value,
    painted: &Value,
    kind: &str,
    edge: &str,
    expected: Option<&str>,
    source: &str,
) {
    let number = &page["number"];
    let margins = page.get("bodyMargins").unwrap_or(&page["margins"]);
    let margin = margins[edge].as_f64().unwrap();
    if let Some(r_id) = expected {
        assert_eq!(painted[kind]["rId"], r_id, "{source} page {number}");
        assert!(
            margin > 96.0,
            "{source} page {number} {edge} margin was {margin}"
        );
    } else {
        assert!(
            painted[kind].is_null(),
            "{source} page {number} paints a {kind}"
        );
        assert_eq!(margin, 96.0, "{source} page {number} {edge} margin");
    }
}

fn assert_first_page_band_stays_in_its_section(kind: &'static str, root: &str, edge: &str) {
    let lines = concat!(
        r#"<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>"#,
        "<w:r><w:t>Body line</w:t></w:r></w:p>",
    )
    .repeat(130);
    let body = format!(
        r#"<w:p><w:pPr><w:sectPr><w:{kind}Reference w:type="first" r:id="rIdBand"/>{GEOMETRY}<w:titlePg/></w:sectPr></w:pPr><w:r><w:t>Cover</w:t></w:r></w:p>{lines}<w:sectPr>{GEOMETRY}</w:sectPr>"#
    );
    let bytes = fixture::Package::new(&body)
        .part(
            &format!("{kind}.xml"),
            "rIdBand",
            kind,
            kind,
            &band_xml(root, "First page band"),
        )
        .bytes();
    check_layouts(&bytes, 2, |source, pages, display_pages| {
        assert!(pages.len() >= 3, "{source}");
        for (index, (page, painted)) in pages.iter().zip(display_pages).enumerate() {
            assert_eq!(page["sectionIndex"], u64::from(index != 0), "{source}");
            let expected = (index == 0).then_some("rIdBand");
            assert_band(page, painted, kind, edge, expected, source);
        }
    });
}

#[test]
fn an_inherited_first_header_does_not_reserve_or_paint_a_default_header() {
    assert_first_page_band_stays_in_its_section("header", "hdr", "top");
}

#[test]
fn an_inherited_first_footer_does_not_reserve_or_paint_a_default_footer() {
    assert_first_page_band_stays_in_its_section("footer", "ftr", "bottom");
}

fn check_missing_parts(variant: &str, refs: [&[(&str, &str)]; 2], expected: [(&str, &str); 2]) {
    let title = if variant == "first" {
        "<w:titlePg/>"
    } else {
        ""
    };
    let mut bands = [Vec::new(), Vec::new()];
    for include_missing in [false, true] {
        let [first, last] = refs.map(|references| {
            let mut refs = String::new();
            for &(kind, id) in references {
                if include_missing || !id.starts_with("missing") {
                    refs.push_str(&format!(
                        r#"<w:{kind}Reference w:type="{variant}" r:id="{id}"/>"#
                    ));
                }
            }
            format!("<w:sectPr>{refs}{GEOMETRY}{title}</w:sectPr>")
        });
        let xml = format!(
            "<w:p><w:pPr>{first}</w:pPr><w:r><w:t>One</w:t></w:r></w:p>\
             <w:p><w:r><w:t>Two</w:t></w:r></w:p>{last}"
        );
        let mut package = fixture::Package::new(&xml)
            .part("h.xml", "h", "header", "header", &band_xml("hdr", "Head"))
            .part("f.xml", "f", "footer", "footer", &band_xml("ftr", "Foot"))
            .rel("missingH", "header", "absent.xml");
        if variant == "even" {
            package = package.part(
                "settings.xml",
                "settings",
                "settings",
                "settings",
                &format!(
                    "<w:settings {}><w:evenAndOddHeaders/></w:settings>",
                    fixture::NS
                ),
            );
        }
        check_layouts(&package.bytes(), 2, |source, layout, pages| {
            assert_eq!(pages.len(), expected.len(), "{source}");
            for (page, painted) in layout.iter().zip(pages) {
                assert!(page["margins"]["top"].is_number(), "{source}");
                bands[usize::from(include_missing)].push(json!([
                    page["margins"],
                    page["bodyMargins"],
                    painted["header"],
                    painted["footer"]
                ]));
            }
            for (page, (header, footer)) in pages.iter().zip(expected) {
                for (kind, label) in [("header", header), ("footer", footer)] {
                    let text: String = page[kind]["primitives"]
                        .as_array()
                        .into_iter()
                        .flatten()
                        .filter_map(|primitive| primitive["text"].as_str())
                        .collect();
                    assert_eq!(text, label, "{source} {kind} in {xml}");
                }
            }
        });
    }
    let [without, with] = bands;
    assert_eq!(with, without, "margins and bands");
}

#[test]
fn missing_default_first_and_even_references_inherit_the_matching_header_and_footer() {
    for variant in ["default", "first", "even"] {
        let bands = ("Head", "Foot");
        let cover = if variant == "even" { ("", "") } else { bands };
        check_missing_parts(
            variant,
            [
                &[("header", "h"), ("footer", "f")],
                &[("header", "missingH"), ("footer", "missingF")],
            ],
            [cover, bands],
        );
    }
}

#[test]
fn missing_first_section_header_and_later_footer_keep_the_other_band() {
    check_missing_parts(
        "default",
        [
            &[("header", "missingH"), ("footer", "f")],
            &[("header", "h"), ("footer", "missingF")],
        ],
        [("", "Foot"), ("Head", "Foot")],
    );
}

#[test]
fn missing_duplicate_does_not_mask_a_valid_default_header() {
    check_missing_parts(
        "default",
        [&[("header", "h"), ("header", "missingH")], &[]],
        [("Head", ""), ("Head", "")],
    );
}

#[test]
fn every_reference_missing_leaves_both_pages_empty_of_headers_and_footers() {
    check_missing_parts(
        "default",
        [&[("header", "missingH")], &[("footer", "missingF")]],
        [("", ""), ("", "")],
    );
}

fn assert_header_pages(bytes: &[u8], section_count: usize, expected: &[(u64, Option<&str>)]) {
    check_layouts(bytes, section_count, |source, pages, display_pages| {
        assert_eq!(pages.len(), expected.len(), "{source}");
        for ((page, painted), &(section, header)) in pages.iter().zip(display_pages).zip(expected) {
            assert_eq!(
                page["sectionIndex"], section,
                "{source} page {}",
                page["number"]
            );
            assert_band(page, painted, "header", "top", header, source);
        }
    });
}

#[test]
fn inherited_even_headers_still_reserve_and_paint_on_even_pages() {
    let body = format!(
        concat!(
            r#"<w:p><w:pPr><w:sectPr><w:headerReference w:type="first" r:id="rIdFirst"/>"#,
            r#"<w:headerReference w:type="even" r:id="rIdEven"/>{geometry}<w:titlePg/></w:sectPr>"#,
            "</w:pPr><w:r><w:t>Cover</w:t></w:r></w:p>",
            "<w:p><w:r><w:t>Second section</w:t></w:r></w:p>",
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Odd page</w:t></w:r></w:p>",
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Even page</w:t></w:r></w:p>",
            "<w:sectPr>{geometry}</w:sectPr>",
        ),
        geometry = GEOMETRY,
    );
    let bytes = fixture::Package::new(&body)
        .part(
            "first.xml",
            "rIdFirst",
            "header",
            "header",
            &band_xml("hdr", "First header"),
        )
        .part(
            "even.xml",
            "rIdEven",
            "header",
            "header",
            &band_xml("hdr", "Even header"),
        )
        .part(
            "settings.xml",
            "rIdSettings",
            "settings",
            "settings",
            &format!(
                "<w:settings {}><w:evenAndOddHeaders/></w:settings>",
                fixture::NS
            ),
        )
        .bytes();
    assert_header_pages(
        &bytes,
        2,
        &[
            (0, Some("rIdFirst")),
            (1, Some("rIdEven")),
            (1, None),
            (1, Some("rIdEven")),
        ],
    );
}

#[test]
fn a_title_section_inherits_its_first_header_through_a_section_without_a_title_page() {
    let body = format!(
        concat!(
            r#"<w:p><w:pPr><w:sectPr><w:headerReference w:type="first" r:id="rIdFirst"/>"#,
            "{geometry}<w:titlePg/></w:sectPr></w:pPr><w:r><w:t>Section A</w:t></w:r></w:p>",
            "<w:p><w:r><w:t>Section B</w:t></w:r></w:p>",
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>More of B</w:t></w:r></w:p>",
            "<w:p><w:pPr><w:sectPr>{geometry}</w:sectPr></w:pPr><w:r><w:t>End of B</w:t></w:r></w:p>",
            "<w:p><w:r><w:t>Section C</w:t></w:r></w:p>",
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>More of C</w:t></w:r></w:p>",
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>End of C</w:t></w:r></w:p>",
            "<w:sectPr>{geometry}<w:titlePg/></w:sectPr>",
        ),
        geometry = GEOMETRY,
    );
    let bytes = fixture::Package::new(&body)
        .part(
            "first.xml",
            "rIdFirst",
            "header",
            "header",
            &band_xml("hdr", "First header"),
        )
        .bytes();
    assert_header_pages(
        &bytes,
        3,
        &[
            (0, Some("rIdFirst")),
            (1, None),
            (1, None),
            (2, Some("rIdFirst")),
            (2, None),
            (2, None),
        ],
    );
}

fn review_header_layout() -> (EngineSession, Value) {
    let body = format!(
        concat!(
            r#"<w:p><w:pPr><w:sectPr><w:headerReference w:type="first" r:id="rIdFirst"/>"#,
            "{geometry}<w:titlePg/></w:sectPr></w:pPr><w:r><w:t>Cover</w:t></w:r></w:p>",
            "<w:p><w:r><w:t>Section B</w:t></w:r></w:p>",
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>More of B</w:t></w:r></w:p>",
            "<w:sectPr>{geometry}</w:sectPr>",
        ),
        geometry = GEOMETRY,
    );
    let bytes = fixture::Package::new(&body)
        .part(
            "first.xml",
            "rIdFirst",
            "header",
            "header",
            &band_xml("hdr", "First header"),
        )
        .bytes();
    let engine = EngineSession::new(76503);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let measurement = json!({
        "fontChains": {"calibri|0|0": [font]},
        "defaults": {"fontFamily": "Calibri", "fontSize": 12}
    });
    (engine, measurement)
}

fn assert_review_header_reservation(layout: &Value) {
    let pages = layout["pages"].as_array().unwrap();
    assert_eq!(pages.len(), 3);
    for (page, section) in pages.iter().zip([0, 1, 1]) {
        assert_eq!(page["sectionIndex"], section, "page {}", page["number"]);
        let margins = page.get("bodyMargins").unwrap_or(&page["margins"]);
        let top = margins["top"].as_f64().unwrap();
        if section == 0 {
            assert!(top > 96.0, "cover top margin was {top}");
        } else {
            assert_eq!(top, 96.0, "page {} top margin", page["number"]);
        }
    }
}

#[test]
#[ignore = "pre-existing: Measured body reserves inherited first headers"]
fn review_p3_pre_measured_body_does_not_reserve_an_inherited_first_header() {
    let (engine, measurement) = review_header_layout();
    let sections = engine.doc().list_sections().unwrap();
    assert_eq!(sections.len(), 2);
    assert!(sections[1].authored["headerReferences"].is_null());
    assert_eq!(
        sections[1].resolved["headerReferences"],
        json!([{"type": "first", "rId": "rIdFirst"}])
    );
    let authored: Vec<_> = sections
        .iter()
        .map(|section| json!({"properties": section.authored}))
        .collect();
    let mut request = json!({
        "bodyStory": "body",
        "regions": {"sections": authored},
        "measurement": measurement,
        "renderEnv": {}
    });
    let measured: Value = serde_json::from_str(
        &engine
            .layout_document_with_regions_json(&request.to_string())
            .unwrap(),
    )
    .unwrap();
    request.as_object_mut().unwrap().remove("bodyStory");
    request["measured"] = measured["measured"].clone();
    request["regions"]["sections"][1]["properties"] = sections[1].resolved.clone();
    let output: Value = serde_json::from_str(
        &engine
            .layout_document_with_regions_json(&request.to_string())
            .unwrap(),
    )
    .unwrap();
    assert_review_header_reservation(&output["layout"]);
}

#[test]
#[ignore = "pre-existing: Worker variants promote inherited first headers"]
fn review_p4_worker_header_variants_do_not_promote_an_inherited_first_header() {
    let (engine, measurement) = review_header_layout();
    let request = json!({
        "measured": [],
        "options": {"margins": {
            "top": 96, "right": 96, "bottom": 96, "left": 96, "header": 48, "footer": 48
        }},
        "workerOwned": {"bodyStory": "body", "measurement": measurement, "renderEnv": {}},
        "workerHeadersFooters": {
            "titlePageSections": [0],
            "variants": [
                {"sectionIndex": 0, "kind": "header", "type": "first", "rId": "rIdFirst"},
                {"sectionIndex": 1, "kind": "header", "type": "first", "rId": "rIdFirst"}
            ]
        }
    });
    let layout: Value =
        serde_json::from_str(&engine.layout_document_json(&request.to_string()).unwrap()).unwrap();
    let headers: Value =
        serde_json::from_str(&engine.retained_headers_footers_json().unwrap().unwrap()).unwrap();
    let variants = headers["variants"].as_array().unwrap();
    assert_eq!(variants.len(), 1, "{variants:?}");
    assert_eq!(variants[0]["sectionIndex"], 0);
    assert_eq!(variants[0]["type"], "first");
    assert_eq!(variants[0]["rId"], "rIdFirst");
    assert_review_header_reservation(&layout);
}
