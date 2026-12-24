use pptx_edit::{
    DeckSession, EditCtx, EditError, ShapeDraft, ShapeRect, TableInsertPosition, TextCaps,
    TextParagraphDraft, TextRunDraft, TextStyle, TextStylePatch,
};

const NS: &str = r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const EXPLICIT_DEFAULTS: &str = r#"lang="en-US" sz="1800" b="0" i="0" u="none" strike="noStrike" cap="none" baseline="0" kern="0" spc="0" dirty="0" noProof="0" normalizeH="0" kumimoji="0" err="0""#;

fn slide(paragraphs: &str) -> String {
    format!(
        r#"<p:sld {NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="4267200" cy="1371600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>{paragraphs}</p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#
    )
}

fn deck(slide: &str) -> Vec<u8> {
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="{REL}/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#)),
        ("ppt/presentation.xml", format!(r#"<p:presentation {NS}><p:sldIdLst><p:sldId id="256" r:id="slide1"/></p:sldIdLst><p:sldSz cx="6096000" cy="3429000"/></p:presentation>"#)),
        ("ppt/_rels/presentation.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="slide1" Type="{REL}/slide" Target="slides/slide1.xml"/></Relationships>"#)),
        ("ppt/slides/slide1.xml", slide.to_owned()),
    ]
    .into_iter()
    .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
    .collect::<Vec<_>>();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn slide_xml(bytes: &[u8]) -> String {
    String::from_utf8(
        ooxml_opc::unzip_parts(bytes)
            .unwrap()
            .into_iter()
            .find(|(path, _)| path == "ppt/slides/slide1.xml")
            .unwrap()
            .1,
    )
    .unwrap()
}

/// Types `text` at `index` with `style`, or with the first run's own style as
/// the roundtrip check does, and returns the source and saved slide XML.
fn type_into(
    paragraphs: &str,
    index: u32,
    text: &str,
    style: Option<TextStyle>,
) -> (String, String) {
    let source = slide(paragraphs);
    let session = DeckSession::open(&deck(&source), 7101).unwrap();
    let snapshot = session.snapshot().unwrap();
    let shapes = &snapshot.slides[0].shapes;
    let story = shapes
        .iter()
        .flat_map(|shape| &shape.text_stories)
        .next()
        .unwrap();
    let style = style.unwrap_or_else(|| story.paragraphs[0].runs[0].style.clone());
    session
        .insert_text(&EditCtx::local("typing"), &story.id, index, text, &style)
        .unwrap();
    (source, slide_xml(&session.save().unwrap()))
}

fn one_run(properties: &str) -> String {
    let run = format!("<a:r><a:rPr {properties}/><a:t>Hello</a:t></a:r>");
    format!("<a:p>{run}</a:p>")
}

fn paragraph(xml: &str) -> &str {
    xml.split_once("<a:p>")
        .and_then(|(_, rest)| rest.split_once("</a:p>"))
        .map_or(xml, |(paragraph, _)| paragraph)
}

fn runs(xml: &str) -> Vec<&str> {
    paragraph(xml)
        .split("<a:r>")
        .skip(1)
        .map(|run| run.split("</a:r>").next().unwrap())
        .collect()
}

const CHINESE_AND_HELLO: &str = concat!(
    r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r>"#,
    r#"<a:r><a:rPr><a:latin typeface="Georgia"/><a:ea typeface="MS Gothic"/></a:rPr><a:t>Hello</a:t></a:r></a:p>"#,
);

fn paragraph_draft(story: &pptx_edit::StorySnapshot) -> TextParagraphDraft {
    TextParagraphDraft {
        alignment: None,
        bullet: None,
        runs: story.paragraphs[0]
            .runs
            .iter()
            .map(|run| TextRunDraft {
                text: run.text.clone(),
                style: run.style.clone(),
            })
            .collect(),
    }
}

#[test]
fn replacing_east_asian_text_before_another_run_keeps_the_replaced_typeface() {
    let bytes = deck(&slide(CHINESE_AND_HELLO));
    let batch = DeckSession::open(&bytes, 7120).unwrap();
    let snapshot = batch.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let shape = &slide.shapes[0];
    let story = &shape.text_stories[0];
    let request: pptx_edit::EditRequest = serde_json::from_value(serde_json::json!({
        "expectVersion": batch.version(),
        "steps": [{
            "op": "replaceText",
            "target": {
                "kind": "range",
                "slideId": slide.id,
                "shapeId": shape.id,
                "storyId": story.id,
                "start": 0,
                "end": 2
            },
            "text": "日本"
        }]
    }))
    .unwrap();
    assert!(batch.apply_edits(&request).unwrap().unwrap().applied);

    let rewrite = DeckSession::open(&bytes, 7121).unwrap();
    let mut draft = paragraph_draft(story);
    draft.runs[0].text = "日本".to_owned();
    rewrite
        .set_story_paragraphs(&EditCtx::local("replace"), &story.id, &[draft])
        .unwrap();

    for (edit, session) in [("batch", batch), ("paragraph", rewrite)] {
        let saved = slide_xml(&session.save().unwrap());
        assert_eq!(
            runs(&saved),
            [
                r#"<a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>日本</a:t>"#,
                r#"<a:rPr><a:latin typeface="Georgia"/><a:ea typeface="MS Gothic"/></a:rPr><a:t>Hello</a:t>"#,
            ],
            "{edit}"
        );
    }
}

#[test]
fn changing_a_latin_segments_font_keeps_its_east_asian_face_while_bolding_chinese() {
    let session = DeckSession::open(&deck(&slide(CHINESE_AND_HELLO)), 7122).unwrap();
    let snapshot = session.snapshot().unwrap();
    let story = &snapshot.slides[0].shapes[0].text_stories[0];
    let mut draft = paragraph_draft(story);
    draft.runs[0].style.bold = Some(true);
    draft.runs[1].style.font_family = Some("Times".to_owned());
    session
        .set_story_paragraphs(&EditCtx::local("style"), &story.id, &[draft])
        .unwrap();

    let saved = slide_xml(&session.save().unwrap());
    assert_eq!(
        runs(&saved),
        [
            r#"<a:rPr b="1"><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t>"#,
            r#"<a:rPr><a:latin typeface="Times"/><a:ea typeface="MS Gothic"/></a:rPr><a:t>Hello</a:t>"#,
        ]
    );
}

#[test]
fn accepting_a_proposal_that_changes_only_the_east_asian_face_applies_it() {
    let session = DeckSession::open(&deck(&slide(CHINESE_AND_HELLO)), 7125).unwrap();
    let before = session.snapshot().unwrap();
    let story = &before.slides[0].shapes[0].text_stories[0].id;
    let propose = || {
        let request = serde_json::from_value(serde_json::json!({
            "agentId": "agent",
            "edits": [{
                "type": "formatText",
                "storyId": story,
                "start": 0,
                "end": 2,
                "patch": { "fontFamily": "Arial" }
            }]
        }))
        .unwrap();
        session.propose(request).unwrap().id
    };
    let chinese = || {
        let saved = slide_xml(&session.save().unwrap());
        runs(&saved)[0].to_owned()
    };
    let original = chinese();
    assert!(
        original.contains(r#"<a:ea typeface="SimSun"/>"#),
        "{original}"
    );

    assert!(session.accept_proposal(&propose(), false).unwrap().applied);
    assert_eq!(session.snapshot().unwrap(), before);
    let changed = chinese();
    assert!(changed.contains(r#"<a:ea typeface="Arial"/>"#), "{changed}");

    assert!(!session.accept_proposal(&propose(), false).unwrap().applied);
    assert!(session.undo());
    assert_eq!(chinese(), original);
}

#[test]
fn accepting_an_east_asian_face_for_linked_text_applies_it_and_keeps_the_link() {
    let linked = CHINESE_AND_HELLO.replacen(
        r#"<a:ea typeface="SimSun"/>"#,
        r#"<a:ea typeface="SimSun"/><a:hlinkClick r:id="link"/>"#,
        1,
    );
    let mut parts = ooxml_opc::unzip_parts(&deck(&slide(&linked))).unwrap();
    parts.push((
        "ppt/slides/_rels/slide1.xml.rels".to_owned(),
        format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="link" Type="{REL}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>"#).into_bytes(),
    ));
    let session = DeckSession::open(&ooxml_opc::rezip_parts(&parts).unwrap(), 7126).unwrap();
    let before = session.snapshot().unwrap();
    let story = &before.slides[0].shapes[0].text_stories[0].id;
    let links = || session.slide_links(&before.slides[0]).unwrap();
    let original_links = links();
    let spans = original_links.paragraph(story, 0).unwrap().spans();
    assert_eq!(
        spans
            .iter()
            .map(|(_, link)| link.is_some())
            .collect::<Vec<_>>(),
        [true, false]
    );
    let chinese = || {
        let saved = slide_xml(&session.save().unwrap());
        runs(&saved)[0].to_owned()
    };
    let original = chinese();
    let accept = || {
        let request = serde_json::from_value(serde_json::json!({
            "agentId": "agent",
            "edits": [{
                "type": "formatText",
                "storyId": story,
                "start": 0,
                "end": 2,
                "patch": { "fontFamily": "Arial" }
            }]
        }))
        .unwrap();
        let id = session.propose(request).unwrap().id;
        session.accept_proposal(&id, false).unwrap().applied
    };

    assert!(accept());
    assert_eq!(session.snapshot().unwrap(), before);
    assert_eq!(links(), original_links);
    let changed = chinese();
    assert!(changed.contains(r#"<a:ea typeface="Arial"/>"#), "{changed}");
    assert!(
        changed.contains(r#"<a:hlinkClick r:id="link"/>"#),
        "{changed}"
    );

    assert!(!accept());
    assert!(session.undo());
    assert_eq!(chinese(), original);
    assert_eq!(links(), original_links);
}

#[test]
fn deleting_a_leading_duplicate_character_writes_no_new_east_asian_face() {
    let paragraphs = concat!(
        r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中</a:t></a:r>"#,
        r#"<a:r><a:rPr><a:latin typeface="Georgia"/><a:ea typeface="MS Gothic"/></a:rPr><a:t>中文</a:t></a:r></a:p>"#,
    );
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7123).unwrap();
    let snapshot = session.snapshot().unwrap();
    let story = &snapshot.slides[0].shapes[0].text_stories[0];
    let mut draft = paragraph_draft(story);
    draft.runs.remove(0);
    draft.runs[0].style.bold = Some(true);
    session
        .set_story_paragraphs(&EditCtx::local("delete-and-bold"), &story.id, &[draft])
        .unwrap();

    let saved = slide_xml(&session.save().unwrap());
    let saved_runs = runs(&saved);
    assert_eq!(saved_runs.len(), 2, "{}", paragraph(&saved));
    for (run, text, east_asian) in [
        (&saved_runs[0], "中", "SimSun"),
        (&saved_runs[1], "文", "MS Gothic"),
    ] {
        assert!(
            run.ends_with(&format!("<a:t>{text}</a:t>"))
                && run.contains(r#"<a:latin typeface="Georgia"/>"#)
                && run.contains(&format!(r#"<a:ea typeface="{east_asian}"/>"#)),
            "{run}"
        );
    }
}

#[test]
fn consecutive_replacements_keep_the_authored_east_asian_face() {
    let session = DeckSession::open(&deck(&slide(CHINESE_AND_HELLO)), 7124).unwrap();
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let shape = &slide.shapes[0];
    let story = &shape.text_stories[0];
    for text in ["日本", "韓国"] {
        let request: pptx_edit::EditRequest = serde_json::from_value(serde_json::json!({
            "expectVersion": session.version(),
            "steps": [{
                "op": "replaceText",
                "target": {
                    "kind": "range",
                    "slideId": slide.id,
                    "shapeId": shape.id,
                    "storyId": story.id,
                    "start": 0,
                    "end": 2
                },
                "text": text
            }]
        }))
        .unwrap();
        assert!(session.apply_edits(&request).unwrap().unwrap().applied);
        let saved = slide_xml(&session.save().unwrap());
        let replaced = format!(
            r#"<a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>{text}</a:t>"#
        );
        assert_eq!(
            runs(&saved),
            [
                replaced.as_str(),
                r#"<a:rPr><a:latin typeface="Georgia"/><a:ea typeface="MS Gothic"/></a:rPr><a:t>Hello</a:t>"#,
            ]
        );
    }
}

#[test]
fn rewriting_around_a_duplicate_writes_no_new_east_asian_face() {
    let paragraphs = concat!(
        r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中</a:t></a:r>"#,
        r#"<a:r><a:rPr><a:latin typeface="Georgia"/><a:ea typeface="MS Gothic"/></a:rPr><a:t>中文</a:t></a:r></a:p>"#,
    );
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7125).unwrap();
    let snapshot = session.snapshot().unwrap();
    let story = &snapshot.slides[0].shapes[0].text_stories[0];
    let mut draft = paragraph_draft(story);
    draft.runs.remove(0);
    draft.runs[0].text.push('日');
    session
        .set_story_paragraphs(&EditCtx::local("rewrite"), &story.id, &[draft])
        .unwrap();

    let saved = slide_xml(&session.save().unwrap());
    let saved_runs = runs(&saved);
    assert_eq!(saved_runs.len(), 2, "{}", paragraph(&saved));
    assert!(
        saved_runs[0].ends_with("中</a:t>")
            && saved_runs[0].contains(r#"<a:latin typeface="Georgia"/>"#)
            && saved_runs[0].contains(r#"<a:ea typeface="SimSun"/>"#),
        "{}",
        saved_runs[0]
    );
    assert!(
        saved_runs[1].ends_with("文日</a:t>")
            && saved_runs[1].contains(r#"<a:latin typeface="Georgia"/>"#)
            && saved_runs[1].contains(r#"<a:ea typeface="MS Gothic"/>"#),
        "{}",
        saved_runs[1]
    );
}

#[test]
fn rewriting_a_bold_run_and_hello_keeps_sim_sun_on_wello() {
    let paragraphs = concat!(
        r#"<a:p><a:r><a:rPr b="1"><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r>"#,
        r#"<a:r><a:rPr><a:latin typeface="Georgia"/><a:ea typeface="SimSun"/></a:rPr><a:t>Hello</a:t></a:r></a:p>"#,
    );
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7126).unwrap();
    let snapshot = session.snapshot().unwrap();
    let story = &snapshot.slides[0].shapes[0].text_stories[0];
    let context = EditCtx::local("rewrite");
    session
        .format_text(
            &context,
            &story.id,
            0,
            2,
            &TextStylePatch {
                font_family: Some("Arial".to_owned()),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    let mut draft = paragraph_draft(story);
    draft.runs[0].text = "日本".to_owned();
    draft.runs[0].style.font_family = Some("Microsoft YaHei".to_owned());
    draft.runs[1].text = "Wello".to_owned();
    session
        .set_story_paragraphs(&context, &story.id, &[draft])
        .unwrap();

    let saved = slide_xml(&session.save().unwrap());
    assert_eq!(
        runs(&saved),
        [
            r#"<a:rPr b="1"><a:latin typeface="Microsoft YaHei"/><a:ea typeface="SimSun"/></a:rPr><a:t>日本</a:t>"#,
            r#"<a:rPr><a:latin typeface="Georgia"/><a:ea typeface="SimSun"/></a:rPr><a:t>W</a:t>"#,
            r#"<a:rPr><a:latin typeface="Georgia"/><a:ea typeface="SimSun"/></a:rPr><a:t>ello</a:t>"#,
        ]
    );
}

#[test]
fn clearing_the_latin_font_in_a_new_text_box_leaves_no_east_asian_face() {
    let session = DeckSession::open(&deck(&slide("<a:p/>")), 7127).unwrap();
    let snapshot = session.snapshot().unwrap();
    let context = EditCtx::local("text-box");
    let shape = session
        .add_text_box(
            &context,
            &snapshot.slides[0].id,
            &ShapeDraft {
                name: "Chinese".to_owned(),
                rect: ShapeRect {
                    width: 914400,
                    height: 914400,
                    ..ShapeRect::default()
                },
                text: "中文".to_owned(),
                style: TextStyle {
                    font_family: Some("Arial".to_owned()),
                    ..TextStyle::default()
                },
                text_anchor: None,
                autofit: None,
                text_insets: None,
            },
        )
        .unwrap();
    let story = session
        .story(&format!("story:{}:0", shape.shape_id))
        .unwrap();
    let mut draft = paragraph_draft(&story);
    draft.runs[0].style.font_family = None;
    session
        .set_story_paragraphs(&context, &story.id, std::slice::from_ref(&draft))
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    assert!(saved.contains("<a:t>中文</a:t>"), "{saved}");
    assert!(!saved.contains("<a:ea"), "{saved}");

    session
        .format_text(
            &context,
            &story.id,
            0,
            2,
            &TextStylePatch {
                font_family: Some("Arial".to_owned()),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    assert!(saved.contains(r#"<a:ea typeface="Arial"/>"#), "{saved}");
    session
        .set_story_paragraphs(&context, &story.id, &[draft])
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    assert!(!saved.contains("<a:ea"), "{saved}");
}

#[test]
fn text_typed_at_the_end_of_a_no_strike_run_stays_in_that_run() {
    let paragraphs = r#"<a:p><a:r><a:rPr lang="en-US" sz="1800" b="0" i="0" u="none" strike="noStrike" baseline="0" dirty="0"><a:latin typeface="Arial"/></a:rPr><a:t>Hello</a:t></a:r><a:endParaRPr lang="en-GB" dirty="0"/></a:p>"#;
    let (source, saved) = type_into(paragraphs, 5, "_X_", None);
    assert_eq!(source.matches("<a:t>Hello</a:t>").count(), 1);
    assert_eq!(
        saved,
        source.replace("<a:t>Hello</a:t>", "<a:t>Hello_X_</a:t>")
    );
}

#[test]
fn east_asian_typeface_persists_through_font_picks_and_typing() {
    let paragraphs = r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r></a:p>"#;
    let source = slide(paragraphs);
    let session = DeckSession::open(&deck(&source), 7101).unwrap();
    let snapshot = session.snapshot().unwrap();
    let story = snapshot.slides[0]
        .shapes
        .iter()
        .flat_map(|shape| &shape.text_stories)
        .next()
        .unwrap();
    let updated_ea = r#"<a:ea typeface="Microsoft YaHei"/>"#;

    session
        .format_text(
            &EditCtx::local("font-family"),
            &story.id,
            0,
            2,
            &TextStylePatch {
                font_family: Some("Microsoft YaHei".to_owned()),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    let formatted = runs(&saved);
    assert_eq!(formatted.len(), 1, "{}", paragraph(&saved));
    let (properties, text) = formatted[0].split_once("<a:t>").unwrap();
    assert_eq!(text, "中文</a:t>");
    assert!(
        properties.contains(r#"<a:latin typeface="Microsoft YaHei"/>"#),
        "{properties}"
    );
    assert!(properties.contains(updated_ea), "{properties}");

    let formatted = session.story(&story.id).unwrap();
    let style = &formatted.paragraphs[0].runs[0].style;
    session
        .insert_text(&EditCtx::local("typing"), &story.id, 2, "字", style)
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    let typed = runs(&saved)
        .into_iter()
        .find(|run| run.ends_with("字</a:t>"))
        .unwrap();
    assert!(typed.contains(updated_ea), "{typed}");

    let snapshot = session.snapshot().unwrap();
    let story = snapshot.slides[0]
        .shapes
        .iter()
        .flat_map(|shape| &shape.text_stories)
        .find(|current| current.id == story.id)
        .unwrap();
    assert_eq!(story.plain_text(), "中文字");
    for run in &story.paragraphs[0].runs {
        let style = serde_json::to_value(&run.style).unwrap();
        let mut keys = style
            .as_object()
            .unwrap()
            .keys()
            .map(String::as_str)
            .collect::<Vec<_>>();
        keys.sort_unstable();
        assert_eq!(
            keys,
            [
                "bold",
                "color",
                "fontFamily",
                "fontSizePt",
                "italic",
                "underline"
            ]
        );
    }
}

#[test]
fn non_font_edits_and_untouched_runs_preserve_east_asian_typeface() {
    let paragraphs = concat!(
        r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r></a:p>"#,
        r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="+mn-ea"/></a:rPr><a:t>保留</a:t></a:r></a:p>"#,
    );
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7102).unwrap();
    let story_id = session.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone();
    session
        .format_text(
            &EditCtx::local("bold"),
            &story_id,
            0,
            2,
            &TextStylePatch {
                bold: Some(true),
                font_size_pt: Some(24.0),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    assert!(
        saved.contains(r#"<a:rPr b="1" sz="2400"><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t>"#),
        "{saved}"
    );
    assert!(
        saved.contains(
            r#"<a:rPr><a:latin typeface="Arial"/><a:ea typeface="+mn-ea"/></a:rPr><a:t>保留</a:t>"#
        ),
        "{saved}"
    );
}

#[test]
fn bold_only_paragraph_replacement_preserves_east_asian_typefaces() {
    let paragraphs = r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r></a:p>"#;
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7111).unwrap();
    let snapshot = session.snapshot().unwrap();
    let story = &snapshot.slides[0].shapes[0].text_stories[0];
    let original = &story.paragraphs[0].runs[0];
    let context = EditCtx::local("bold");
    let mut draft = [TextParagraphDraft {
        alignment: None,
        bullet: None,
        runs: vec![TextRunDraft {
            text: original.text.clone(),
            style: TextStyle {
                bold: Some(true),
                ..original.style.clone()
            },
        }],
    }];
    session
        .set_story_paragraphs(&context, &story.id, &draft)
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    assert_eq!(
        runs(&saved),
        [
            r#"<a:rPr b="1"><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t>"#
        ]
    );

    session
        .format_text(
            &EditCtx::local("font-pick"),
            &story.id,
            0,
            1,
            &TextStylePatch {
                font_family: Some("Arial".to_owned()),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    draft[0].runs[0].style.bold = Some(false);
    session
        .set_story_paragraphs(&context, &story.id, &draft)
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    assert_eq!(
        runs(&saved),
        [
            r#"<a:rPr b="0"><a:latin typeface="Arial"/><a:ea typeface="Arial"/></a:rPr><a:t>中</a:t>"#,
            r#"<a:rPr b="0"><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>文</a:t>"#,
        ]
    );
}

#[test]
fn latin_only_selection_preserves_east_asian_typeface_while_mixed_updates_it() {
    let paragraphs = r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>Hello中文</a:t></a:r></a:p>"#;
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7103).unwrap();
    let story_id = session.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone();

    session
        .format_text(
            &EditCtx::local("latin-only"),
            &story_id,
            0,
            5,
            &TextStylePatch {
                font_family: Some("Georgia".to_owned()),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    let saved_runs = runs(&saved);
    assert_eq!(saved_runs.len(), 2, "{}", paragraph(&saved));
    assert!(
        saved_runs[0].contains(r#"<a:latin typeface="Georgia"/>"#)
            && saved_runs[0].contains(r#"<a:ea typeface="SimSun"/>"#),
        "{}",
        saved_runs[0]
    );
    assert!(
        saved_runs[1].contains(r#"<a:latin typeface="Arial"/>"#)
            && saved_runs[1].contains(r#"<a:ea typeface="SimSun"/>"#),
        "{}",
        saved_runs[1]
    );

    session
        .format_text(
            &EditCtx::local("ea-only"),
            &story_id,
            5,
            7,
            &TextStylePatch {
                font_family: Some("Microsoft YaHei".to_owned()),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    let saved_runs = runs(&saved);
    assert_eq!(saved_runs.len(), 2, "{}", paragraph(&saved));
    assert!(
        saved_runs[0].contains(r#"<a:ea typeface="SimSun"/>"#),
        "{}",
        saved_runs[0]
    );
    assert!(
        saved_runs[1].contains(r#"<a:latin typeface="Microsoft YaHei"/>"#)
            && saved_runs[1].contains(r#"<a:ea typeface="Microsoft YaHei"/>"#),
        "{}",
        saved_runs[1]
    );
}

#[test]
fn font_pick_inserts_ea_when_absent_and_replaces_theme_ea_with_metrics() {
    let paragraphs = concat!(
        r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:cs typeface="Arial"/></a:rPr><a:t>无东亚</a:t></a:r></a:p>"#,
        r#"<a:p><a:r><a:rPr><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea" panose="02010600030101010101" pitchFamily="34" charset="-122"/></a:rPr><a:t>主题字</a:t></a:r></a:p>"#,
    );
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7104).unwrap();
    let story_id = session.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone();
    session
        .format_text(
            &EditCtx::local("font-family"),
            &story_id,
            0,
            7,
            &TextStylePatch {
                font_family: Some("Microsoft YaHei".to_owned()),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    let saved_runs: Vec<&str> = saved
        .split("<a:r>")
        .skip(1)
        .map(|part| part.split("</a:r>").next().unwrap())
        .collect();
    assert_eq!(saved_runs.len(), 2, "{saved}");

    let first = &saved_runs[0];
    let latin_pos = first
        .find(r#"<a:latin typeface="Microsoft YaHei"/>"#)
        .unwrap();
    let ea_pos = first.find(r#"<a:ea typeface="Microsoft YaHei"/>"#).unwrap();
    let cs_pos = first.find(r#"<a:cs typeface="Arial"/>"#).unwrap();
    assert!(latin_pos < ea_pos && ea_pos < cs_pos, "{first}");

    let second = &saved_runs[1];
    assert!(
        second.contains(r#"<a:ea typeface="Microsoft YaHei"/>"#),
        "{second}"
    );
    assert!(!second.contains("panose="), "{second}");
    assert!(!second.contains("pitchFamily="), "{second}");
    assert!(!second.contains("charset="), "{second}");
}

#[test]
fn picking_same_latin_face_for_east_asian_text_still_updates_ea_on_save() {
    let paragraphs = r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r></a:p>"#;
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7105).unwrap();
    let story_id = session.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone();
    session
        .format_text(
            &EditCtx::local("same-latin"),
            &story_id,
            0,
            2,
            &TextStylePatch {
                font_family: Some("Arial".to_owned()),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    let saved_runs = runs(&saved);
    assert_eq!(saved_runs.len(), 1, "{}", paragraph(&saved));
    assert!(
        saved_runs[0].contains(r#"<a:latin typeface="Arial"/>"#)
            && saved_runs[0].contains(r#"<a:ea typeface="Arial"/>"#),
        "{}",
        saved_runs[0]
    );
}

#[test]
fn typing_in_unedited_east_asian_run_keeps_authored_ea_while_new_font_pick_sets_it() {
    let paragraphs = r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r></a:p>"#;
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7106).unwrap();
    let story_id = session.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone();
    let inherited = session.story(&story_id).unwrap().paragraphs[0].runs[0]
        .style
        .clone();
    session
        .insert_text(&EditCtx::local("typing"), &story_id, 2, "字", &inherited)
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    let saved_runs = runs(&saved);
    assert_eq!(saved_runs.len(), 1, "{}", paragraph(&saved));
    assert!(
        saved_runs[0].contains(r#"<a:ea typeface="SimSun"/>"#),
        "{}",
        saved_runs[0]
    );

    let new_font = TextStyle {
        font_family: Some("Microsoft YaHei".to_owned()),
        ..inherited
    };
    session
        .insert_text(&EditCtx::local("new-font"), &story_id, 3, "体", &new_font)
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    let typed = runs(&saved)
        .into_iter()
        .find(|run| run.ends_with("体</a:t>"))
        .unwrap();
    assert!(
        typed.contains(r#"<a:latin typeface="Microsoft YaHei"/>"#)
            && typed.contains(r#"<a:ea typeface="Microsoft YaHei"/>"#),
        "{typed}"
    );
}

#[test]
fn replacing_all_text_in_a_paragraph_keeps_its_authored_east_asian_typeface() {
    let paragraphs = r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r></a:p>"#;
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7114).unwrap();
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let shape = &slide.shapes[0];
    let story = &shape.text_stories[0];
    let request: pptx_edit::EditRequest = serde_json::from_value(serde_json::json!({
        "expectVersion": session.version(),
        "steps": [{
            "op": "replaceText",
            "target": {
                "kind": "range",
                "slideId": slide.id,
                "shapeId": shape.id,
                "storyId": story.id,
                "start": 0,
                "end": 2
            },
            "text": "日本"
        }]
    }))
    .unwrap();
    assert!(session.apply_edits(&request).unwrap().unwrap().applied);

    let saved = slide_xml(&session.save().unwrap());
    assert_eq!(
        runs(&saved),
        [r#"<a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>日本</a:t>"#]
    );
}

#[test]
fn changing_only_latin_texts_font_in_a_paragraph_keeps_its_authored_east_asian_typeface() {
    let paragraphs = concat!(
        r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r>"#,
        r#"<a:r><a:rPr><a:latin typeface="Georgia"/><a:ea typeface="MS Gothic"/></a:rPr><a:t>Hello</a:t></a:r></a:p>"#,
    );
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7116).unwrap();
    let story_id = session.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone();
    let context = EditCtx::local("font-pick");
    let family = Some("Microsoft YaHei".to_owned());
    session
        .format_text(
            &context,
            &story_id,
            0,
            2,
            &TextStylePatch {
                font_family: family.clone(),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    let story = session.story(&story_id).unwrap();
    let mut draft = [TextParagraphDraft {
        alignment: None,
        bullet: None,
        runs: story.paragraphs[0]
            .runs
            .iter()
            .map(|run| TextRunDraft {
                text: run.text.clone(),
                style: run.style.clone(),
            })
            .collect(),
    }];
    draft[0].runs[1].style.font_family = family;
    session
        .set_story_paragraphs(&context, &story_id, &draft)
        .unwrap();

    let saved = slide_xml(&session.save().unwrap());
    assert_eq!(
        runs(&saved),
        [
            r#"<a:rPr><a:latin typeface="Microsoft YaHei"/><a:ea typeface="Microsoft YaHei"/></a:rPr><a:t>中文</a:t>"#,
            r#"<a:rPr><a:latin typeface="Microsoft YaHei"/><a:ea typeface="MS Gothic"/></a:rPr><a:t>Hello</a:t>"#,
        ]
    );
}

#[test]
fn batch_replacing_latin_text_keeps_its_typeface_after_neighbor_font_pick() {
    let paragraphs = concat!(
        r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r>"#,
        r#"<a:r><a:rPr><a:latin typeface="Georgia"/><a:ea typeface="MS Gothic"/></a:rPr><a:t>Hello</a:t></a:r></a:p>"#,
    );
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7118).unwrap();
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let shape = &slide.shapes[0];
    let story = &shape.text_stories[0];
    session
        .format_text(
            &EditCtx::local("font-pick"),
            &story.id,
            0,
            2,
            &TextStylePatch {
                font_family: Some("Microsoft YaHei".to_owned()),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    let request: pptx_edit::EditRequest = serde_json::from_value(serde_json::json!({
        "expectVersion": session.version(),
        "steps": [{
            "op": "replaceText",
            "target": {
                "kind": "range",
                "slideId": slide.id,
                "shapeId": shape.id,
                "storyId": story.id,
                "start": 2,
                "end": 7
            },
            "text": "World"
        }]
    }))
    .unwrap();
    assert!(session.apply_edits(&request).unwrap().unwrap().applied);

    let saved = slide_xml(&session.save().unwrap());
    assert_eq!(
        runs(&saved),
        [
            r#"<a:rPr><a:latin typeface="Microsoft YaHei"/><a:ea typeface="Microsoft YaHei"/></a:rPr><a:t>中文</a:t>"#,
            r#"<a:rPr><a:latin typeface="Georgia"/><a:ea typeface="MS Gothic"/></a:rPr><a:t>World</a:t>"#,
        ]
    );
}

#[test]
fn typing_east_asian_text_at_a_run_boundary_joins_the_preceding_run() {
    let paragraphs = concat!(
        r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r>"#,
        r#"<a:r><a:rPr><a:latin typeface="Georgia"/><a:ea typeface="MS Gothic"/></a:rPr><a:t>Hello</a:t></a:r></a:p>"#,
    );
    let (_, saved) = type_into(paragraphs, 2, "字", None);
    assert_eq!(
        runs(&saved),
        [
            r#"<a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文字</a:t>"#,
            r#"<a:rPr><a:latin typeface="Georgia"/><a:ea typeface="MS Gothic"/></a:rPr><a:t>Hello</a:t>"#,
        ]
    );
}

#[test]
fn changing_a_paragraph_font_keeps_east_asian_text_and_quotes_in_one_run() {
    let paragraphs = r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文“日本”</a:t></a:r></a:p>"#;
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7119).unwrap();
    let snapshot = session.snapshot().unwrap();
    let story = &snapshot.slides[0].shapes[0].text_stories[0];
    let original = &story.paragraphs[0].runs[0];
    let draft = [TextParagraphDraft {
        alignment: None,
        bullet: None,
        runs: vec![TextRunDraft {
            text: original.text.clone(),
            style: TextStyle {
                font_family: Some("Microsoft YaHei".to_owned()),
                ..original.style.clone()
            },
        }],
    }];
    session
        .set_story_paragraphs(&EditCtx::local("font-pick"), &story.id, &draft)
        .unwrap();

    let saved = slide_xml(&session.save().unwrap());
    assert_eq!(
        runs(&saved),
        [
            r#"<a:rPr><a:latin typeface="Microsoft YaHei"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文“日本”</a:t>"#
        ]
    );
}

#[test]
fn typing_in_a_new_empty_table_cell_keeps_the_donor_east_asian_typeface() {
    let source = format!(
        r#"<p:sld {NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="300000"/></p:xfrm>
<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="2000000"/></a:tblGrid>
<a:tr h="300000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr>
</a:tbl></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>"#
    );
    let session = DeckSession::open(&deck(&source), 7117).unwrap();
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let context = EditCtx::local("new-row");
    session
        .insert_table_row(
            &context,
            &slide.id,
            &slide.shapes[0].id,
            0,
            TableInsertPosition::After,
            &[],
        )
        .unwrap();
    let snapshot = session.snapshot().unwrap();
    let story = &snapshot.slides[0].shapes[0].text_stories[1];
    assert_eq!(story.plain_text(), "");
    let style = &story.paragraphs[0].runs[0].style;
    assert_eq!(style.font_family.as_deref(), Some("Arial"));
    session
        .insert_text(&context, &story.id, 0, "日本", style)
        .unwrap();

    let saved = slide_xml(&session.save().unwrap());
    let row = saved.split("<a:tr ").nth(2).unwrap();
    assert_eq!(
        runs(row),
        [r#"<a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>日本</a:t>"#]
    );
}

#[test]
fn east_asian_font_pick_syncs_across_collaborative_peers_and_reopens() {
    let paragraphs = r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r></a:p>"#;
    let source_bytes = deck(&slide(paragraphs));
    let peer_a = DeckSession::open(&source_bytes, 7107).unwrap();
    let peer_b = DeckSession::open(&source_bytes, 7108).unwrap();
    let story_id = peer_a.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone();

    peer_a
        .format_text(
            &EditCtx::local("peer-a"),
            &story_id,
            0,
            2,
            &TextStylePatch {
                font_family: Some("Microsoft YaHei".to_owned()),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    let update = peer_a.encode_state_as_update_v1();
    peer_b.apply_update_v1(&update).unwrap();

    let saved_bytes = peer_b.save().unwrap();
    let saved = slide_xml(&saved_bytes);
    assert!(
        saved.contains(r#"<a:ea typeface="Microsoft YaHei"/>"#),
        "{saved}"
    );

    let reopened = DeckSession::open(&saved_bytes, 7109).unwrap();
    reopened
        .format_text(
            &EditCtx::local("bold-after-reopen"),
            &story_id,
            0,
            2,
            &TextStylePatch {
                bold: Some(true),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    let resaved = slide_xml(&reopened.save().unwrap());
    assert!(
        resaved.contains(r#"<a:ea typeface="Microsoft YaHei"/>"#),
        "{resaved}"
    );
}

#[test]
fn remote_east_asian_font_marks_with_invalid_xml_characters_are_rejected() {
    use yrs::types::Attrs;
    use yrs::updates::decoder::Decode;
    use yrs::{
        Any, ClientID, Doc, Map, OffsetKind, Options, ReadTxn, Text, TextRef, Transact, Update,
    };

    let paragraphs = r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r></a:p>"#;
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7112).unwrap();
    let snapshot = session.snapshot().unwrap();
    let story_id = &snapshot.slides[0].shapes[0].text_stories[0].id;
    let before = session.encode_state_as_update_v1();
    let mut options = Options::with_client_id(ClientID::new(7113));
    options.offset_kind = OffsetKind::Utf16;
    let peer = Doc::with_options(options);
    peer.transact_mut()
        .apply_update(Update::decode_v1(&before).unwrap())
        .unwrap();
    let mut txn = peer.transact_mut();
    let story = txn
        .get_map("pptx:stories")
        .unwrap()
        .get(&txn, story_id)
        .unwrap()
        .cast::<TextRef>()
        .unwrap();
    story.format(
        &mut txn,
        0,
        2,
        Attrs::from([("eastAsianFontFamily".into(), Any::from("Invalid\u{1}Font"))]),
    );
    let update = txn.encode_update_v1();
    let error = session.apply_update_v1(&update).unwrap_err();
    assert!(
        matches!(&error, EditError::InvalidText(message) if message.contains("U+0001")),
        "{error}"
    );
    assert_eq!(session.encode_state_as_update_v1(), before);
}

#[test]
fn batch_format_text_updates_east_asian_typeface_even_when_latin_matches() {
    let paragraphs = r#"<a:p><a:r><a:rPr><a:latin typeface="Arial"/><a:ea typeface="SimSun"/></a:rPr><a:t>中文</a:t></a:r></a:p>"#;
    let session = DeckSession::open(&deck(&slide(paragraphs)), 7110).unwrap();
    let snapshot = session.snapshot().unwrap();
    let slide_id = snapshot.slides[0].id.clone();
    let shape_id = snapshot.slides[0].shapes[0].id.clone();
    let story_id = snapshot.slides[0].shapes[0].text_stories[0].id.clone();
    let request: pptx_edit::EditRequest = serde_json::from_value(serde_json::json!({
        "expectVersion": session.version(),
        "steps": [
            {
                "op": "formatText",
                "target": {
                    "kind": "range",
                    "slideId": slide_id,
                    "shapeId": shape_id,
                    "storyId": story_id,
                    "start": 0,
                    "end": 2
                },
                "patch": {
                    "fontFamily": "Arial"
                }
            }
        ]
    }))
    .unwrap();
    let applied = session.apply_edits(&request).unwrap().unwrap();
    assert!(applied.applied);
    let saved = slide_xml(&session.save().unwrap());
    assert!(saved.contains(r#"<a:ea typeface="Arial"/>"#), "{saved}");
}

#[test]
fn text_typed_at_the_end_of_a_run_keeps_each_explicit_default() {
    let rows = [
        ("strike", r#"strike="noStrike""#),
        ("u", r#"u="none""#),
        ("b", r#"b="0""#),
        ("i", r#"i="0""#),
        ("cap", r#"cap="none""#),
        ("baseline", r#"baseline="0""#),
        ("kern", r#"kern="0""#),
        ("spc", r#"spc="0""#),
        ("lang", r#"lang="en-US""#),
        ("dirty", r#"dirty="0""#),
        ("noProof", r#"noProof="0""#),
        ("normalizeH", r#"normalizeH="0""#),
        ("kumimoji", r#"kumimoji="0""#),
        ("err", r#"err="0""#),
    ];
    let mut mismatches = Vec::new();
    for (name, attribute) in rows {
        let (source, saved) = type_into(&one_run(attribute), 5, "_X_", None);
        if saved != source.replace("<a:t>Hello</a:t>", "<a:t>Hello_X_</a:t>") {
            mismatches.push(format!("{name}: {}", paragraph(&saved)));
        }
    }
    assert!(mismatches.is_empty(), "{}", mismatches.join("\n"));
}

#[test]
fn text_typed_in_the_middle_of_a_run_with_explicit_defaults_stays_in_that_run() {
    let (source, saved) = type_into(&one_run(EXPLICIT_DEFAULTS), 2, "_X_", None);
    assert_eq!(
        saved,
        source.replace("<a:t>Hello</a:t>", "<a:t>He_X_llo</a:t>")
    );
}

#[test]
fn text_typed_at_the_start_of_a_run_with_explicit_defaults_stays_in_that_run() {
    let (source, saved) = type_into(&one_run(EXPLICIT_DEFAULTS), 0, "_X_", None);
    assert_eq!(
        saved,
        source.replace("<a:t>Hello</a:t>", "<a:t>_X_Hello</a:t>")
    );
}

#[test]
fn text_typed_before_a_differently_formatted_run_joins_the_run_before_the_caret() {
    let paragraphs = format!(
        r#"<a:p><a:r><a:rPr {EXPLICIT_DEFAULTS}/><a:t>Hello</a:t></a:r><a:r><a:rPr lang="en-US" b="1" dirty="0"/><a:t> World</a:t></a:r></a:p>"#
    );
    let (source, saved) = type_into(&paragraphs, 5, "_X_", None);
    assert_eq!(
        saved,
        source.replace("<a:t>Hello</a:t>", "<a:t>Hello_X_</a:t>")
    );
}

#[test]
fn text_typed_into_an_empty_paragraph_keeps_its_explicit_defaults_but_no_strike_value() {
    let end = format!("<a:endParaRPr {EXPLICIT_DEFAULTS}/>");
    let paragraphs = format!("<a:p>{end}</a:p>");
    let style = TextStyle {
        bold: Some(false),
        italic: Some(false),
        font_size_pt: Some(18.0),
        underline: Some("none".to_owned()),
        strike: Some("noStrike".to_owned()),
        spacing_pt: Some(0.0),
        baseline_pct: Some(0.0),
        kern_pt: Some(0.0),
        caps: Some(TextCaps::None),
        ..TextStyle::default()
    };
    let (_, saved) = type_into(&paragraphs, 0, "_X_", Some(style));
    let typed = runs(&saved);
    assert_eq!(typed.len(), 1, "{}", paragraph(&saved));
    let (properties, text) = typed[0].split_once("<a:t>").unwrap();
    assert_eq!(text, "_X_</a:t>");
    for attribute in [
        r#"sz="1800""#,
        r#"b="0""#,
        r#"i="0""#,
        r#"u="none""#,
        r#"cap="none""#,
        r#"baseline="0""#,
        r#"kern="0""#,
        r#"spc="0""#,
    ] {
        assert!(
            properties.contains(attribute),
            "{attribute} missing from {properties}"
        );
    }
    assert!(!properties.contains("strike="), "{properties}");
    assert!(paragraph(&saved).ends_with(&end), "{}", paragraph(&saved));
}

#[test]
fn text_typed_after_struck_text_stays_struck_unless_strike_is_turned_off() {
    let paragraphs = one_run(r#"lang="en-US" strike="sngStrike""#);
    let (source, saved) = type_into(&paragraphs, 5, "_X_", None);
    assert_eq!(
        saved,
        source.replace("<a:t>Hello</a:t>", "<a:t>Hello_X_</a:t>")
    );
    let off = TextStyle {
        strike: Some("noStrike".to_owned()),
        ..TextStyle::default()
    };
    let (_, saved) = type_into(&paragraphs, 5, "_X_", Some(off));
    let typed = runs(&saved);
    assert_eq!(typed.len(), 2, "{}", paragraph(&saved));
    assert_eq!(
        typed[0],
        r#"<a:rPr lang="en-US" strike="sngStrike"/><a:t>Hello</a:t>"#
    );
    assert!(typed[1].ends_with("<a:t>_X_</a:t>"), "{}", typed[1]);
    assert!(!typed[1].contains("strike="), "{}", typed[1]);
}

#[test]
fn text_typed_without_a_strike_of_its_own_stays_in_a_no_strike_run() {
    let paragraphs = one_run(r#"lang="en-US" u="none" strike="noStrike""#);
    let style = TextStyle {
        underline: Some("none".to_owned()),
        ..TextStyle::default()
    };
    let (source, saved) = type_into(&paragraphs, 5, "_X_", Some(style));
    assert_eq!(
        saved,
        source.replace("<a:t>Hello</a:t>", "<a:t>Hello_X_</a:t>")
    );
}
