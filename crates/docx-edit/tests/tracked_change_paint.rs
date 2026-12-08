use docx_edit::{EditCtx, EngineSession, FormatPolicy, Position, seed_from_docx};
use serde_json::{Value, json};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NUMBERING: &str = r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="7"/></w:lvlOverride></w:num>"#;

fn revision(kind: &str, id: u32, author: &str, content: &str) -> String {
    format!(
        r#"<w:{kind} w:id="{id}" w:author="{author}" w:date="2026-01-01T00:00:00Z">{content}</w:{kind}>"#
    )
}

fn text(value: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{value}</w:t></w:r>"#)
}

fn deleted(value: &str) -> String {
    format!(r#"<w:r><w:delText xml:space="preserve">{value}</w:delText></w:r>"#)
}

fn document(body: &str) -> Vec<u8> {
    document_with_settings(body, "", "")
}

fn document_with_settings(body: &str, settings: &str, section: &str) -> Vec<u8> {
    document_with_resources(body, settings, "settings.xml", section)
}

fn document_with_resources(
    body: &str,
    settings: &str,
    settings_path: &str,
    section: &str,
) -> Vec<u8> {
    let settings_part = format!("word/{settings_path}");
    let parts = [
        ("[Content_Types].xml", format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/{settings_part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>"#)),
        ("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned()),
        ("word/_rels/document.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="num" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship Id="settings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="{settings_path}"/></Relationships>"#)),
        ("word/numbering.xml", format!(r#"<w:numbering xmlns:w="{W}">{NUMBERING}</w:numbering>"#)),
        ("word/document.xml", format!(r#"<w:document xmlns:w="{W}"><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>{section}</w:sectPr></w:body></w:document>"#)),
        (settings_part.as_str(), format!(r#"<w:settings xmlns:w="{W}">{settings}</w:settings>"#)),
    ];
    ooxml_opc::rezip_parts(
        &parts
            .into_iter()
            .map(|(name, value)| (name.to_owned(), value.into_bytes()))
            .collect::<Vec<_>>(),
    )
    .unwrap()
}

fn primitives(bytes: &[u8], appearance: Option<&str>) -> Vec<Value> {
    let engine = EngineSession::new(75302);
    seed_from_docx(engine.doc(), bytes).unwrap();
    pages(&engine, bytes, appearance)[0]["primitives"]
        .as_array()
        .unwrap()
        .clone()
}

fn pages(engine: &EngineSession, bytes: &[u8], appearance: Option<&str>) -> Vec<Value> {
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let package = docx_parse::parse_docx_s9_wire(bytes, Default::default())
        .unwrap()
        .document
        .package;
    let render_env = appearance.map_or_else(|| json!({}), |appearance| {
        json!({ "trackedChangeAppearance": appearance })
    });
    let output = engine
        .layout_document_with_regions_json(
            &json!({
                "bodyStory": "body", "renderEnv": render_env,
                "regions": {"sections": [{"properties": package.document.final_section_properties}]},
                "measurement": {"fontChains": {"calibri|0|0": [font]}, "defaults": {"fontFamily": "Calibri", "fontSize": 11}}
            })
            .to_string(),
        )
        .unwrap();
    let display: Value =
        serde_json::from_str(&engine.build_display_list_json(&output).unwrap()).unwrap();
    display["pages"].as_array().unwrap().clone()
}

fn in_paragraph(primitives: &[Value], index: usize) -> Vec<&Value> {
    primitives
        .iter()
        .filter(|primitive| primitive["blockKey"] == format!("body:p{index}"))
        .collect()
}

/// Paragraph `index`'s painted text, merged into runs of one color.
fn painted(primitives: &[Value], index: usize) -> Vec<(String, String)> {
    let mut runs: Vec<(String, String)> = Vec::new();
    for primitive in in_paragraph(primitives, index) {
        if primitive["kind"] != "text" || primitive["listMarker"] == true {
            continue;
        }
        let (text, color) = (
            primitive["text"].as_str().unwrap(),
            primitive["color"].as_str().unwrap(),
        );
        match runs.last_mut() {
            Some((run, last)) if last == color => run.push_str(text),
            _ => runs.push((text.to_owned(), color.to_owned())),
        }
    }
    runs
}

fn text_color(primitives: &[Value], index: usize, value: &str) -> String {
    painted(primitives, index)
        .into_iter()
        .find(|(text, _)| text == value)
        .unwrap_or_else(|| panic!("no {value:?} in paragraph {index}"))
        .1
}

/// Paragraph `index`'s distinct revision rules, in paint order.
fn rules(primitives: &[Value], index: usize) -> Vec<(String, String, Option<String>)> {
    let mut rules = Vec::new();
    for primitive in in_paragraph(primitives, index) {
        if primitive["kind"] != "decoration" || primitive["listMarker"] == true {
            continue;
        }
        let rule = (
            primitive["deco"].as_str().unwrap().to_owned(),
            primitive["color"].as_str().unwrap().to_owned(),
            primitive["style"].as_str().map(str::to_owned),
        );
        if !rules.contains(&rule) {
            rules.push(rule);
        }
    }
    rules
}

fn rule(deco: &str, color: &str, style: Option<&str>) -> (String, String, Option<String>) {
    (deco.to_owned(), color.to_owned(), style.map(str::to_owned))
}

#[test]
fn word_author_colors_are_stable_across_revision_order() {
    docx_layout::clear_measure_fonts();
    let ada = format!("<w:p>{}</w:p>", revision("ins", 1, "Ada", &text("ada")));
    let bea = format!("<w:p>{}</w:p>", revision("del", 2, "Bea", &deleted("bea")));
    for (body, ada_index, bea_index) in [
        (format!("{ada}{bea}"), 0, 1),
        (format!("{bea}{ada}"), 1, 0),
    ] {
        let primitives = primitives(&document(&body), Some("word"));
        assert_eq!(text_color(&primitives, ada_index, "ada"), "#5D5A58");
        assert_eq!(text_color(&primitives, bea_index, "bea"), "#8E562E");
    }
}

#[test]
fn word_moves_paint_green_double_rules() {
    docx_layout::clear_measure_fonts();
    let body = format!(
        "<w:p>{}</w:p><w:p>{}</w:p>",
        revision("moveTo", 6, "Ann", &text("moved")),
        revision("moveFrom", 7, "Ann", &deleted("old"))
    );
    let primitives = primitives(&document(&body), Some("word"));
    assert_eq!(text_color(&primitives, 0, "moved"), "#2C6234");
    assert_eq!(
        rules(&primitives, 0),
        [rule("underline", "#2C6234", Some("double"))]
    );
    assert_eq!(text_color(&primitives, 1, "old"), "#2C6234");
    assert_eq!(
        rules(&primitives, 1),
        [rule("strike", "#2C6234", Some("double"))]
    );
}

#[test]
fn new_author_keeps_word_color_after_save_and_reopen() {
    docx_layout::clear_measure_fonts();
    let first = revision("ins", 1, "Ann", &text("first"));
    let bytes = document(&format!("<w:p>{first}</w:p><w:p>{}</w:p>", text("second")));
    let engine = EngineSession::new(75302);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    let initial = pages(&engine, &bytes, Some("word"));
    assert_eq!(
        text_color(initial[0]["primitives"].as_array().unwrap(), 0, "first"),
        "#D13438"
    );
    let ctx = EditCtx::local("Bea", "2026-01-02T00:00:00Z").suggesting();
    engine
        .doc()
        .insert_text(&ctx, Position::new("body", 8), "added", FormatPolicy::Plain)
        .unwrap();
    let before = pages(&engine, &bytes, Some("word"));
    let after = primitives(&engine.doc().save_docx().unwrap().bytes, Some("word"));
    let color = |primitives: &[Value]| {
        primitives
            .iter()
            .find(|primitive| primitive["kind"] == "text" && primitive["text"] == "added")
            .unwrap()["color"]
            .as_str()
            .unwrap()
            .to_owned()
    };
    assert_eq!(
        color(before[0]["primitives"].as_array().unwrap()),
        color(&after)
    );
    assert_eq!(color(&after), "#8E562E");
}

#[test]
fn word_bars_use_the_outside_margin_on_mirrored_physical_pages() {
    docx_layout::clear_measure_fonts();
    let body = format!(
        "<w:p>{}</w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr>{}</w:p>",
        revision("ins", 1, "Ann", &text("first")),
        revision("ins", 2, "Ann", &text("second")),
    );
    let bytes =
        document_with_settings(&body, "<w:mirrorMargins/>", r#"<w:pgNumType w:start="8"/>"#);
    let engine = EngineSession::new(75302);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    let pages = pages(&engine, &bytes, Some("word"));
    assert_eq!(pages.len(), 2);
    assert_eq!(pages[0]["pageLabel"], "8");
    assert_eq!(pages[1]["pageLabel"], "9");
    let bar_positions: Vec<_> = pages
        .iter()
        .flat_map(|page| page["primitives"].as_array().unwrap())
        .filter(|primitive| primitive["kind"] == "rect" && primitive["w"] == 0.96)
        .map(|bar| bar["x"].as_f64().unwrap())
        .collect();
    assert_eq!(bar_positions, [48.0, 768.0]);
}

#[test]
fn word_bars_read_mirror_margins_from_the_related_settings_part() {
    docx_layout::clear_measure_fonts();
    let body = format!("<w:p>{}</w:p>", revision("ins", 1, "Ann", &text("first")));
    let bytes = document_with_resources(&body, "<w:mirrorMargins/>", "custom/prefs.xml", "");
    let primitives = primitives(&bytes, Some("word"));
    let bar = primitives
        .iter()
        .find(|bar| bar["kind"] == "rect" && bar["fill"] == "#000000" && bar["w"] == 0.96)
        .unwrap();
    assert_eq!(bar["x"].as_f64(), Some(768.0));
}

#[test]
fn word_paints_one_margin_bar_for_a_paragraph_property_change() {
    docx_layout::clear_measure_fonts();
    let change = revision("pPrChange", 1, "Ann", r#"<w:pPr><w:jc w:val="right"/></w:pPr>"#);
    for direction in [None, Some("tbRl"), Some("btLr")] {
        let fixture = |change: &str| {
            let paragraph = format!(
                r#"<w:p><w:pPr><w:jc w:val="center"/>{change}</w:pPr>{}</w:p>"#,
                text("Aligned")
            );
            let body = if let Some(direction) = direction {
                format!(
                    r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="1440" w:type="dxa"/><w:textDirection w:val="{direction}"/></w:tcPr>{paragraph}</w:tc></w:tr></w:tbl>"#
                )
            } else {
                paragraph
            };
            document(&body)
        };
        let bytes = fixture(&change);
        assert_eq!(
            primitives(&bytes, Some("default")),
            primitives(&fixture(""), Some("default")),
            "{direction:?}"
        );

        let word = primitives(&bytes, Some("word"));
        let bars: Vec<_> = word
            .iter()
            .filter(|bar| bar["kind"] == "rect" && bar["fill"] == "#000000" && bar["w"] == 0.96)
            .collect();
        assert_eq!(bars.len(), 1, "{direction:?}");
        assert_eq!(bars[0]["x"].as_f64(), Some(48.0), "{direction:?}");
        assert!(bars[0]["clipGroup"].is_null(), "{direction:?}");
    }
}

#[test]
fn word_and_default_paint_the_same_marker_after_a_numbering_change() {
    docx_layout::clear_measure_fonts();
    let change = revision(
        "pPrChange",
        1,
        "Ann",
        r#"<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr>"#,
    );
    let body = format!(
        r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>{change}</w:pPr>{}</w:p>"#,
        text("renumbered")
    );
    let bytes = document(&body);
    let marker = |appearance| {
        primitives(&bytes, Some(appearance))
            .iter()
            .filter(|primitive| primitive["listMarker"] == true)
            .filter_map(|primitive| primitive["text"].as_str())
            .collect::<String>()
    };
    let default = marker("default");
    assert_eq!(default, "1.");
    assert_eq!(marker("word"), default);
}

#[test]
fn word_paint_is_opt_in_for_insertions_deletions_and_format_changes() {
    docx_layout::clear_measure_fonts();
    let body = format!(
        r#"<w:p>{}{}<w:r><w:rPr><w:b/>{}</w:rPr><w:t>bold</w:t></w:r></w:p>"#,
        revision("ins", 1, "Ann", &text("added")),
        revision("del", 2, "Bea", &deleted("removed")),
        revision("rPrChange", 3, "Ann", "<w:rPr/>"),
    );
    let bytes = document(&body);
    let default = primitives(&bytes, Some("default"));
    assert_eq!(default, primitives(&bytes, None));

    let has_bar = |primitives: &[Value]| {
        primitives.iter().any(|primitive| {
            primitive["kind"] == "rect"
                && primitive["fill"] == "#000000"
                && primitive["w"] == 0.96
        })
    };
    let has_format_cue = |primitives: &[Value]| {
        primitives.iter().any(|primitive| {
            primitive["kind"] == "decoration"
                && primitive["dotted"] == true
                && primitive["revision"]["kind"] == "format"
        })
    };
    let has_wash = |primitives: &[Value]| {
        primitives.iter().any(|primitive| {
            primitive["deco"] == "highlight"
                && primitive["color"] == "rgba(52, 168, 83, 0.08)"
        })
    };

    assert!(has_wash(&default));
    assert!(has_format_cue(&default));
    assert!(!has_bar(&default));
    let word = primitives(&bytes, Some("word"));
    assert!(!has_wash(&word));
    assert!(!has_format_cue(&word));
    assert!(has_bar(&word));
    assert_eq!(
        rules(&word, 0),
        [
            rule("underline", "#D13438", None),
            rule("strike", "#8E562E", None),
        ]
    );
}
