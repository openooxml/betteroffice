#[allow(dead_code)]
#[path = "support/page_fixture.rs"]
mod fixture;

use docx_edit::{EditCtx, EngineSession, FormatPolicy, Position, seed_from_docx};
use serde_json::{Value, json};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NUMBERING: &str = r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#;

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

fn list_item(content: &str, mark: &str) -> String {
    format!(
        r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr>{mark}</w:rPr></w:pPr>{content}</w:p>"#
    )
}

fn document(body: &str) -> Vec<u8> {
    document_with_settings(body, "", "")
}

fn document_with_settings(body: &str, settings: &str, section: &str) -> Vec<u8> {
    document_with_resources(body, settings, "settings.xml", section, "")
}

fn document_with_resources(
    body: &str,
    settings: &str,
    settings_path: &str,
    section: &str,
    styles: &str,
) -> Vec<u8> {
    let settings_part = format!("word/{settings_path}");
    let parts = [
        ("[Content_Types].xml", format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/{settings_part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>"#)),
        ("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned()),
        ("word/_rels/document.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="num" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship Id="settings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="{settings_path}"/><Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#)),
        ("word/numbering.xml", format!(r#"<w:numbering xmlns:w="{W}">{NUMBERING}</w:numbering>"#)),
        ("word/document.xml", format!(r#"<w:document xmlns:w="{W}"><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>{section}</w:sectPr></w:body></w:document>"#)),
        (settings_part.as_str(), format!(r#"<w:settings xmlns:w="{W}">{settings}</w:settings>"#)),
        ("word/styles.xml", format!(r#"<w:styles xmlns:w="{W}">{styles}</w:styles>"#)),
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
    let notes: Vec<_> = package
        .footnotes
        .iter()
        .flatten()
        .filter(|note| note.note_type.is_empty() || note.note_type == "normal")
        .map(|note| json!({"id": note.id as i64, "noteKind": "footnote", "height": 0}))
        .collect();
    let output = engine
        .layout_document_with_regions_json(
            &json!({
                "bodyStory": "body", "renderEnv": render_env,
                "regions": {"sections": [{"properties": package.document.final_section_properties}]},
                "notes": {"contents": notes},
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
fn authors_take_word_colors_in_document_order() {
    docx_layout::clear_measure_fonts();
    let body = [
        format!(
            r#"<w:p><w:pPr><w:rPr>{}</w:rPr></w:pPr>{}</w:p>"#,
            revision("ins", 1, "Mark", ""),
            text("plain")
        ),
        format!("<w:p>{}</w:p>", revision("ins", 2, "Ann", &text("ann"))),
        format!("<w:p>{}</w:p>", revision("del", 3, "Bob", &deleted("bob"))),
        format!("<w:p>{}</w:p>", revision("moveTo", 6, "Ann", &text("moved"))),
        format!("<w:p>{}</w:p>", revision("moveFrom", 7, "Ann", &deleted("old"))),
    ]
    .concat();
    let primitives = primitives(&document(&body), Some("word"));
    assert_eq!(text_color(&primitives, 1, "ann"), "#0078D4");
    assert_eq!(rules(&primitives, 1), [rule("underline", "#0078D4", None)]);
    assert_eq!(text_color(&primitives, 2, "bob"), "#5C2E91");
    assert_eq!(rules(&primitives, 2), [rule("strike", "#5C2E91", None)]);
    assert_eq!(text_color(&primitives, 3, "moved"), "#2C6234");
    assert_eq!(
        rules(&primitives, 3),
        [rule("underline", "#2C6234", Some("double"))]
    );
    assert_eq!(text_color(&primitives, 4, "old"), "#2C6234");
    assert_eq!(
        rules(&primitives, 4),
        [rule("strike", "#2C6234", Some("double"))]
    );
    let bars: Vec<&Value> = primitives
        .iter()
        .filter(|primitive| primitive["kind"] == "rect" && primitive["fill"] == "#000000")
        .collect();
    assert!(!bars.is_empty());
    assert!(bars.iter().all(|bar| bar["x"].as_f64() == Some(48.0)));
}

#[test]
fn many_authors_keep_first_seen_word_palette_order() {
    docx_layout::clear_measure_fonts();
    let paragraph = |slot: u32| {
        let run = revision("ins", slot + 1, &format!("A{}", 42 - slot), &text("x"));
        format!("<w:p>{run}</w:p>")
    };
    let mut body: String = (0..4).map(paragraph).collect();
    body.push_str(r#"<w:tbl><w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="1800"/><w:gridCol w:w="1800"/></w:tblGrid>"#);
    for row in 0..12 {
        body.push_str("<w:tr>");
        for column in 0..3 {
            body.push_str(&format!("<w:tc>{}</w:tc>", paragraph(4 + row * 3 + column)));
        }
        body.push_str("</w:tr>");
    }
    body.push_str("</w:tbl>");
    body.push_str(&paragraph(40));
    body.push_str(r#"<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>"#);
    let note = format!(
        r#"{}<w:tbl><w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
        paragraph(41),
        paragraph(42),
    );
    let bytes = fixture::with_body_and_note(&body, &note);
    let engine = EngineSession::new(75302);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    let pages = pages(&engine, &bytes, Some("word"));
    let primitives: Vec<_> = all_primitives(&pages).collect();
    let palette = [
        "#D13438", "#0078D4", "#5C2E91", "#498205", "#CC3595", "#7160E8", "#038387", "#6D5700",
        "#CF0F1F", "#4E6AED", "#B146C2", "#394146", "#0B6A0B", "#CA5010", "#750B1C", "#5D5A58",
        "#881798", "#69797E", "#005B70", "#8E562E",
    ];
    for slot in 0..43 {
        let author = format!("A{}", 42 - slot);
        assert!(
            primitives.iter().any(|primitive| {
                primitive["kind"] == "text"
                    && primitive["text"] == "x"
                    && primitive["revision"]["author"] == author.as_str()
                    && primitive["color"] == palette[slot % palette.len()]
            }),
            "{author} should paint in palette slot {slot}"
        );
    }
}

fn all_primitives(pages: &[Value]) -> impl Iterator<Item = &Value> {
    pages.iter().flat_map(|page| {
        let body = page["primitives"].as_array().into_iter().flatten();
        let notes = page["noteAreas"]
            .as_array()
            .into_iter()
            .flatten()
            .flat_map(|area| area["primitives"].as_array().into_iter().flatten());
        body.chain(notes)
    })
}

#[test]
fn word_palette_includes_paragraph_formats_shapes_and_cell_markers_in_place() {
    docx_layout::clear_measure_fonts();
    let format = revision("pPrChange", 1, "Format", r#"<w:pPr><w:jc w:val="left"/></w:pPr>"#);
    let shape = revision("ins", 2, "Shape", &text("inside"));
    let cell = revision("cellIns", 3, "Cell", "");
    let cell_text = revision("ins", 4, "Inside", &text("cell"));
    let after = revision("ins", 5, "After", &text("end"));
    let body = format!(
        r#"<w:p><w:pPr><w:jc w:val="right"/>{format}</w:pPr><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="VML" style="position:absolute;width:216pt;height:108pt"><v:textbox><w:txbxContent><w:p>{shape}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p><w:tbl><w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid><w:tr><w:tc><w:tcPr>{cell}</w:tcPr><w:p>{cell_text}</w:p></w:tc></w:tr></w:tbl><w:p>{after}</w:p>"#
    );
    let primitives = primitives(&document(&body), Some("word"));
    for (author, color) in [("Inside", "#498205"), ("After", "#CC3595")] {
        assert!(
            primitives.iter().any(|primitive| {
                primitive["kind"] == "text"
                    && primitive["revision"]["author"] == author
                    && primitive["color"] == color
            }),
            "{author} should paint in {color}"
        );
    }
}

#[test]
fn word_note_color_updates_when_body_edits_change_author_order() {
    docx_layout::clear_measure_fonts();
    let body = r#"<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>"#;
    let note = format!("<w:p>{}</w:p>", revision("ins", 1, "Notes", &text("note")));
    let bytes = fixture::with_body_and_note(body, &note);
    let engine = EngineSession::new(75302);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    let note_color = || {
        all_primitives(&pages(&engine, &bytes, Some("word")))
            .find(|primitive| primitive["kind"] == "text" && primitive["text"] == "note")
            .unwrap()["color"]
            .clone()
    };
    assert_eq!(note_color(), "#D13438");
    let ctx = EditCtx::local("Body", "2026-01-02T00:00:00Z").suggesting();
    engine
        .doc()
        .insert_text(&ctx, Position::new("body", 0), "added ", FormatPolicy::Plain)
        .unwrap();
    assert_eq!(note_color(), "#0078D4");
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
    assert_eq!(color(&after), "#0078D4");
}

#[test]
fn word_bars_use_the_outside_margin_on_mirrored_physical_pages() {
    docx_layout::clear_measure_fonts();
    let body = format!(
        "<w:p>{}</w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr>{}</w:p>",
        revision("ins", 1, "Ann", &text("first")),
        revision("ins", 2, "Ann", &text("second")),
    );
    let bytes = document_with_settings(&body, "<w:mirrorMargins/>", r#"<w:pgNumType w:start="8"/>"#);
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
    let bytes = document_with_resources(&body, "<w:mirrorMargins/>", "custom/prefs.xml", "", "");
    let primitives = primitives(&bytes, Some("word"));
    let bar = primitives
        .iter()
        .find(|bar| bar["kind"] == "rect" && bar["fill"] == "#000000" && bar["w"] == 0.96)
        .unwrap();
    assert_eq!(bar["x"].as_f64(), Some(768.0));
}

fn marker_paint(primitives: &[Value], index: usize) -> Vec<(&str, &str)> {
    in_paragraph(primitives, index)
        .into_iter()
        .filter(|primitive| primitive["listMarker"] == true)
        .filter_map(|primitive| {
            let value = primitive["text"]
                .as_str()
                .or_else(|| primitive["deco"].as_str())?;
            Some((value, primitive["color"].as_str().unwrap()))
        })
        .collect()
}

#[test]
fn removed_numbering_counts_in_the_original_word_list() {
    docx_layout::clear_measure_fonts();
    let old_numbering = revision(
        "pPrChange",
        9,
        "Ann",
        r#"<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>"#,
    );
    let body = [
        list_item(&text("one"), ""),
        format!("<w:p><w:pPr>{old_numbering}</w:pPr>{}</w:p>", text("two")),
        list_item(&text("three"), ""),
    ]
    .concat();
    let primitives = primitives(&document(&body), Some("word"));
    assert_eq!(
        marker_paint(&primitives, 1),
        [("2.", "#D13438"), ("strike", "#D13438")]
    );
    let third = in_paragraph(&primitives, 2);
    let marker: String = third
        .iter()
        .filter(|primitive| primitive["listMarker"] == true && primitive["kind"] == "text")
        .map(|primitive| primitive["text"].as_str().unwrap())
        .collect();
    assert_eq!(marker, "3.2.");
    let rules: Vec<_> = third
        .iter()
        .filter(|primitive| primitive["listMarker"] == true && primitive["kind"] == "decoration")
        .map(|primitive| primitive["deco"].as_str().unwrap())
        .collect();
    assert_eq!(rules, ["strike", "underline"]);
}

#[test]
fn word_original_numbering_follows_the_previous_paragraph_style() {
    docx_layout::clear_measure_fonts();
    let styles = r#"<w:style w:type="paragraph" w:styleId="Numbered"><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Inherited"><w:basedOn w:val="Numbered"/></w:style><w:style w:type="paragraph" w:styleId="Plain"/>"#;
    let change = revision(
        "pPrChange",
        1,
        "Ann",
        r#"<w:pPr><w:pStyle w:val="Inherited"/></w:pPr>"#,
    );
    let changed = format!(
        r#"<w:p><w:pPr><w:pStyle w:val="Plain"/>{change}</w:pPr>{}</w:p>"#,
        text("was numbered")
    );
    let body = format!("{changed}{}", list_item(&text("next"), ""));
    let bytes = document_with_resources(&body, "", "settings.xml", "", styles);
    let primitives = primitives(&bytes, Some("word"));
    assert_eq!(
        marker_paint(&primitives, 0),
        [("1.", "#D13438"), ("strike", "#D13438")]
    );
    assert_eq!(
        marker_paint(&primitives, 1),
        ["2.", "1.", "strike", "underline"].map(|value| (value, "#0078D4"))
    );
}

#[test]
fn word_alignment_and_spacing_changes_leave_list_markers_plain() {
    docx_layout::clear_measure_fonts();
    let change = revision(
        "pPrChange",
        1,
        "Ann",
        r#"<w:pPr><w:jc w:val="left"/><w:spacing w:after="120"/></w:pPr>"#,
    );
    let edited = list_item(&text("edited"), "").replace(
        "</w:pPr>",
        &format!(r#"<w:jc w:val="right"/><w:spacing w:after="0"/>{change}</w:pPr>"#),
    );
    let body = format!("{edited}{}", list_item(&text("next"), ""));
    let bytes = document(&body);
    let word = primitives(&bytes, Some("word"));
    assert_eq!(marker_paint(&word, 0), [("1.", "#000000")]);
    assert_eq!(marker_paint(&word, 1), [("2.", "#000000")]);
    let default = primitives(&bytes, None);
    assert_eq!(marker_paint(&default, 0), [("1.", "#2e7d32")]);
}

#[test]
fn word_paints_removed_numbering_on_a_deleted_paragraph_mark() {
    docx_layout::clear_measure_fonts();
    let mark = revision("del", 1, "Ann", "");
    let change = revision(
        "pPrChange",
        2,
        "Ann",
        r#"<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr>"#,
    );
    let body = format!(
        "<w:p><w:pPr><w:rPr>{mark}</w:rPr>{change}</w:pPr>{}</w:p>",
        text("text")
    );
    let primitives = primitives(&document(&body), Some("word"));
    assert_eq!(
        marker_paint(&primitives, 0),
        [("1.", "#D13438"), ("strike", "#D13438")]
    );
}

#[test]
fn word_marks_numbering_inserted_when_the_previous_num_id_was_zero() {
    docx_layout::clear_measure_fonts();
    let change = revision(
        "pPrChange",
        1,
        "Ann",
        r#"<w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr>"#,
    );
    let body = list_item(&text("numbered"), "").replace("</w:pPr>", &format!("{change}</w:pPr>"));
    let primitives = primitives(&document(&body), Some("word"));
    assert_eq!(
        marker_paint(&primitives, 0),
        [("1.", "#D13438"), ("underline", "#D13438")]
    );
}

#[test]
fn renumbered_list_items_show_original_and_final_numbers() {
    docx_layout::clear_measure_fonts();
    let deleted_mark = revision("del", 9, "Ann", "");
    let body = [
        list_item(&text("one"), ""),
        list_item(&revision("del", 10, "Ann", &deleted("two")), &deleted_mark),
        list_item(&text("three"), ""),
    ]
    .concat();
    let primitives = primitives(&document(&body), Some("word"));
    let marker = |index: usize| {
        in_paragraph(&primitives, index)
            .into_iter()
            .filter(|primitive| primitive["listMarker"] == true && primitive["kind"] == "text")
            .map(|primitive| primitive["text"].as_str().unwrap().to_owned())
            .collect::<String>()
    };
    assert_eq!(marker(0), "1.");
    assert_eq!(marker(1), "2.");
    assert_eq!(marker(2), "3.2.");
    let renumbering: Vec<(String, String)> = in_paragraph(&primitives, 2)
        .into_iter()
        .filter(|primitive| primitive["listMarker"] == true && primitive["kind"] == "decoration")
        .map(|primitive| {
            (
                primitive["deco"].as_str().unwrap().to_owned(),
                primitive["color"].as_str().unwrap().to_owned(),
            )
        })
        .collect();
    assert_eq!(
        renumbering,
        [
            ("strike".to_owned(), "#0078D4".to_owned()),
            ("underline".to_owned(), "#0078D4".to_owned()),
        ]
    );
}

#[test]
fn renumbered_right_to_left_list_items_show_original_and_final_numbers() {
    docx_layout::clear_measure_fonts();
    let right_to_left = |content: &str, mark: &str| {
        format!(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:bidi/><w:rPr>{mark}</w:rPr></w:pPr>{content}</w:p>"#
        )
    };
    let deleted_mark = revision("del", 9, "Ann", "");
    let body = [
        right_to_left(&text("one"), ""),
        right_to_left(&revision("del", 10, "Ann", &deleted("two")), &deleted_mark),
        right_to_left(&text("three"), ""),
    ]
    .concat();
    let primitives = primitives(&document(&body), Some("word"));
    let left_to_right = |kind: &str, field: &str| {
        let mut parts: Vec<(f64, String, String)> = in_paragraph(&primitives, 2)
            .into_iter()
            .filter(|primitive| primitive["listMarker"] == true && primitive["kind"] == kind)
            .map(|primitive| {
                (
                    primitive["x"].as_f64().unwrap(),
                    primitive[field].as_str().unwrap().to_owned(),
                    primitive["color"].as_str().unwrap().to_owned(),
                )
            })
            .collect();
        parts.sort_by(|a, b| a.0.total_cmp(&b.0));
        parts
            .into_iter()
            .map(|(_, value, color)| (value, color))
            .collect::<Vec<_>>()
    };
    let pair = |value: &str| (value.to_owned(), "#0078D4".to_owned());
    assert_eq!(left_to_right("text", "text"), [pair("2."), pair("3.")]);
    assert_eq!(
        left_to_right("decoration", "deco"),
        [pair("underline"), pair("strike")]
    );
}

#[test]
fn word_paint_is_opt_in_for_insertions_deletions_and_format_changes() {
    docx_layout::clear_measure_fonts();
    let body = format!(
        r#"<w:p>{}{}<w:r><w:rPr><w:b/>{}</w:rPr><w:t>bold</w:t></w:r></w:p>"#,
        revision("ins", 1, "Ann", &text("added")),
        revision("del", 2, "Bob", &deleted("removed")),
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
        [rule("underline", "#D13438", None), rule("strike", "#0078D4", None)]
    );
}
