use std::collections::BTreeMap;
use std::sync::Arc;

use docx_edit::session::{EditSessionCore, Host};
use docx_edit::{
    CellLoc, EditCtx, EditHistory, EditOperation, EditRequest, EditSource, EditStep, EditTextView,
    EditingDoc, FontFamilyPatch, FormatPolicy, InlineFormatDelta, ParaAttrDelta, ParaSelector,
    ParagraphInput, ParagraphRef, ParagraphTarget, Patch, Position, RawOp, StoryRange, StrikePatch,
    StyleResolver, TableRange, TargetEdge, TextPosition, TextRange, TextTarget, UnderlinePatch,
    UndoSession, seed_from_docx, seed_from_docx_with_generation,
};
use docx_parse::paragraph_patch::{
    Attrs, DonorV1, InsertedTextV1, ParagraphPatchV1, PatchErrorCode, SlotV1, TextEditV1, UnitV1,
    result_sha256, unit_sha256,
};
use docx_parse::serializer::{
    ParagraphPatchSource, S13SaveRequest, SerializerContext, SerializerDeterminism, element_span,
    serialize_paragraph, write_docx_s13_with_warnings,
};
use serde_json::json;
use yrs::Any;

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#
);

fn open(content: &str) -> EditingDoc {
    let doc = EditingDoc::new(71);
    seed_from_docx(&doc, &package(content)).unwrap();
    doc
}

fn package(content: &str) -> Vec<u8> {
    package_with_styles(content, None)
}

fn document_xml(content: &str) -> String {
    format!(
        r#"<w:document {NS}><w:body><w:p w14:paraId="00000001">{content}</w:p><w:sectPr><w:headerReference w:type="default" r:id="header"/></w:sectPr></w:body></w:document>"#
    )
}

fn package_with_styles(content: &str, custom_styles: Option<&str>) -> Vec<u8> {
    package_with_document(document_xml(content), custom_styles)
}

fn package_body_with_styles(paragraphs: &str, custom_styles: Option<&str>) -> Vec<u8> {
    package_with_document(
        format!(
            r#"<w:document {NS}><w:body>{paragraphs}<w:sectPr><w:headerReference w:type="default" r:id="header"/></w:sectPr></w:body></w:document>"#
        ),
        custom_styles,
    )
}

fn package_with_document(document: String, custom_styles: Option<&str>) -> Vec<u8> {
    let styles = format!(
        r#"<w:styles {NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Slant"><w:name w:val="Slant"/><w:rPr><w:i/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Strong"><w:name w:val="Strong"/><w:pPr><w:keepNext/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Right"><w:name w:val="Right"/><w:pPr><w:jc w:val="right"/></w:pPr></w:style></w:styles>"#
    );
    let styles = custom_styles.map(str::to_owned).unwrap_or(styles);
    let header = format!(
        r#"<w:hdr {NS}><w:p w14:paraId="00000002"><w:r><w:t>abc</w:t></w:r></w:p></w:hdr>"#
    );
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="main" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/_rels/document.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="header" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>"#.to_owned(),
        ),
        ("word/document.xml", document),
        ("word/styles.xml", styles),
        ("word/header1.xml", header),
    ];
    ooxml_opc::rezip_parts(
        &parts
            .into_iter()
            .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
            .collect::<Vec<_>>(),
    )
    .unwrap()
}

fn text(value: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{value}</w:t></w:r>"#)
}

fn ctx() -> EditCtx {
    EditCtx::local("", "2026-10-21T00:00:00Z")
}

#[test]
fn optional_typography_survives_editing_and_inherited_typing() {
    let properties =
        r#"<w14:ligatures w14:val="standardContextual"/><w14:cntxtAlts w14:val="false"/>"#;
    let styles = format!(
        r#"<w:styles {NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr><w14:ligatures w14:val="historical"/><w14:cntxtAlts w14:val="1"/></w:rPr></w:style></w:styles>"#
    );
    let content = format!(
        r#"<w:pPr><w:rPr>{properties}</w:rPr></w:pPr><w:r><w:rPr>{properties}</w:rPr><w:t>fi ti</w:t></w:r><w:r><w:rPr>{properties}</w:rPr><w:t>untouched</w:t></w:r>"#
    );
    let bytes = package_with_styles(&content, Some(&styles));
    let doc = EditingDoc::new(718);
    seed_from_docx(&doc, &bytes).unwrap();
    replace(&doc, 3, 4, "f");
    doc.insert_text(&ctx(), Position::new("body", 1), "i", FormatPolicy::Inherit)
        .unwrap();
    let blocks =
        docx_edit::bridge::yrs_doc_to_layout_blocks(&doc, "body", &Default::default()).unwrap();
    let docx_layout::types::LayoutBlock::Paragraph(paragraph) = &blocks[0] else {
        panic!("paragraph")
    };
    for run in &paragraph.runs {
        if let docx_layout::types::Run::Text(run) = run {
            assert_eq!(run.fmt.ligatures.as_deref(), Some("standardContextual"));
            assert_eq!(run.fmt.contextual_alternates, Some(false));
        }
    }
    let (saved, warnings) = save_paragraph_with_bytes(&doc, &bytes, |_| {});
    assert!(saved.matches(properties).count() >= 3, "{saved}");
    let limits = docx_parse::ParseLimits::default();
    let xml = docx_parse::parse_xml(
        saved.as_bytes(),
        "word/document.xml",
        &mut docx_parse::ParseBudget::new(&limits),
    )
    .unwrap();
    assert_eq!(xml.root().unwrap().text_content(), "fii fiuntouched");
    assert!(
        !warnings.iter().any(|warning| warning.contains("legacy=1")),
        "{warnings:?}"
    );
    let content = text("fi ti");
    let plain = open(&content);
    plain
        .insert_text(&ctx(), Position::new("body", 1), "i", FormatPolicy::Inherit)
        .unwrap();
    let (saved, _) = save_paragraph(&plain, &content, |_| {});
    assert!(!saved.contains("w14:ligatures"));
    assert!(!saved.contains("w14:cntxtAlts"));
}

#[test]
fn optional_typography_resolves_each_style_layer() {
    for (p_style, r_style, direct, expected) in [
        ("", "", "", "standard"),
        ("Empty", "", "", "historical"),
        ("Child", "", "", "contextual"),
        ("Child", "CharChild", "", "discretional"),
        ("Child", "CharChild", "none", "none"),
        ("Child", "CharChild", "invalid", "discretional"),
    ] {
        let styles = format!(
            r#"<w:styles {NS}><w:docDefaults><w:rPrDefault><w:rPr><w14:ligatures w14:val="historical"/><w14:cntxtAlts/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr><w14:ligatures w14:val="standard"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Empty"/><w:style w:type="paragraph" w:styleId="Base"><w:rPr><w14:ligatures w14:val="contextual"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/></w:style><w:style w:type="character" w:styleId="CharBase"><w:rPr><w14:ligatures w14:val="discretional"/><w14:cntxtAlts w14:val="0"/></w:rPr></w:style><w:style w:type="character" w:styleId="CharChild"><w:basedOn w:val="CharBase"/></w:style></w:styles>"#
        );
        let paragraph_style = if p_style.is_empty() {
            String::new()
        } else {
            format!(r#"<w:pPr><w:pStyle w:val="{p_style}"/></w:pPr>"#)
        };
        let character_style = if r_style.is_empty() {
            String::new()
        } else {
            format!(r#"<w:rStyle w:val="{r_style}"/>"#)
        };
        let direct = if direct.is_empty() {
            String::new()
        } else {
            format!(r#"<w14:ligatures w14:val="{direct}"/>"#)
        };
        let bytes = package_with_styles(
            &format!(
                r#"{paragraph_style}<w:r><w:rPr>{character_style}{direct}</w:rPr><w:t>fi ti</w:t></w:r>"#
            ),
            Some(&styles),
        );
        let doc = EditingDoc::new(719);
        seed_from_docx(&doc, &bytes).unwrap();
        let blocks =
            docx_edit::bridge::yrs_doc_to_layout_blocks(&doc, "body", &Default::default()).unwrap();
        let docx_layout::types::LayoutBlock::Paragraph(paragraph) = &blocks[0] else {
            panic!("paragraph")
        };
        let docx_layout::types::Run::Text(run) = &paragraph.runs[0] else {
            panic!("text")
        };
        assert_eq!(
            run.fmt.ligatures.as_deref(),
            Some(expected),
            "{p_style}, {r_style}"
        );
        assert_eq!(run.fmt.contextual_alternates, Some(r_style.is_empty()));
    }
}

#[test]
fn language_only_edits_patch_runs_and_marks_with_revisions_intact() {
    let properties = r#"<w:rFonts w:ascii='Arial'/><w:b/><w:sz w:val="24"/><w:lang w:val="en-US" w:eastAsia="ja-JP" w:bidi="ar-SA"/><w:rPrChange w:id="7" w:author="Editor"><w:rPr><w:i/></w:rPr></w:rPrChange>"#;
    let content = format!(
        r#"<w:pPr><w:rPr>{properties}</w:rPr></w:pPr><w:r><w:rPr>{properties}</w:rPr><w:t>abc</w:t></w:r>"#
    );
    let doc = open(&content);
    let id = doc.paragraphs("body").unwrap()[0].para_id.clone();
    doc.format_text_target(
        &docx_edit::TextTarget::Paragraph(ParagraphTarget {
            story: "body".to_owned(),
            para_id: id,
        }),
        &InlineFormatDelta {
            language: Patch::Set(docx_edit::LanguagePatch {
                latin: Patch::Set("de-DE".to_owned()),
                ..Default::default()
            }),
            ..Default::default()
        },
    )
    .unwrap()
    .unwrap();
    let plan = patch(&doc);
    assert_eq!(plan.run_edits.len(), 1);
    assert_eq!(plan.run_edits[0].deltas[0].path, vec!["language", "latin"]);
    assert_eq!(plan.para_deltas[0].path, vec!["language", "latin"]);
    let (saved, warnings) = save_paragraph(&doc, &content, |_| {});
    assert!(saved.contains(&properties.replace("en-US", "de-DE")));
    assert!(!saved.contains("en-US"));
    assert!(!warnings.iter().any(|warning| warning.contains("legacy=1")));
}

fn patch(doc: &EditingDoc) -> ParagraphPatchV1 {
    patch_from_plan(doc.paragraph_save_plan())
}

fn patch_from_plan(plan: docx_edit::ParagraphSavePlan) -> ParagraphPatchV1 {
    let part = body_plan(&plan);
    assert_eq!(part.changed, vec![0]);
    assert!(part.legacy_paragraphs.is_empty());
    assert_eq!(part.paragraph_patches.len(), 1);
    part.paragraph_patches[0].clone()
}

#[test]
fn the_list_display_attribute_leaves_an_item_holding_an_equation_planned_unchanged() {
    let math = r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#;
    let doc = open(&format!(
        r#"<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr>{}{math}"#,
        text("abc")
    ));
    let loaded = doc.paragraphs("body").unwrap()[0].clone();
    doc.set_paragraph_attr(&loaded.para_id, "listLevelIndents", Any::Bool(true))
        .unwrap();
    let mut live = doc.paragraphs("body").unwrap()[0].properties.clone();
    assert_eq!(live.remove("listLevelIndents"), Some(Any::Bool(true)));
    assert_eq!(live, loaded.properties);
    let plan = doc.paragraph_save_plan();
    let body = || {
        plan.spliced_parts
            .iter()
            .filter(|part| part.part == "word/document.xml")
    };
    let changed: Vec<u32> = body().flat_map(|part| part.changed.clone()).collect();
    assert_eq!(changed, Vec::<u32>::new());
    assert!(body().all(|part| part.legacy_paragraphs.is_empty()));
    assert!(body().all(|part| part.paragraph_patches.is_empty()));
    assert!(loaded.properties.contains_key("numPr"));
}

fn save_document(
    source: &docx_parse::S9DocumentBodyWire,
    edit_model: impl FnOnce(&mut serde_json::Value),
) -> serde_json::Value {
    let mut document = serde_json::to_value(source).unwrap();
    edit_model(&mut document);
    if let Some(sections) = &source.sections {
        let sections: Vec<_> = sections
            .iter()
            .map(|section| {
                let content = document["content"].as_array().unwrap();
                json!({
                    "id": section.id,
                    "properties": section.properties,
                    "content": &content[section.content_start..section.content_end]
                })
            })
            .collect();
        document["sections"] = json!(sections);
    }
    document
}

fn patched_parts(plan: &docx_edit::ParagraphSavePlan) -> Vec<serde_json::Value> {
    plan.patched_parts
        .iter()
        .map(|(part, para_ids)| json!({"part": part, "paraIds": para_ids}))
        .collect()
}

fn save_paragraph(
    doc: &EditingDoc,
    content: &str,
    edit_model: impl FnOnce(&mut serde_json::Value),
) -> (String, Vec<String>) {
    save_paragraph_with_bytes(doc, &package(content), edit_model)
}

fn save_paragraph_with_bytes(
    doc: &EditingDoc,
    bytes: &[u8],
    edit_model: impl FnOnce(&mut serde_json::Value),
) -> (String, Vec<String>) {
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    save_planned(&plan, Some(part), bytes, edit_model)
}

fn save_recorded_paragraph(doc: &EditingDoc, content: &str) -> (String, Vec<String>) {
    let plan = doc.paragraph_save_plan_from_records();
    save_planned(&plan, Some(body_plan(&plan)), &package(content), |_| {})
}

fn save_planned(
    plan: &docx_edit::ParagraphSavePlan,
    part: Option<&docx_edit::SplicedPart>,
    bytes: &[u8],
    edit_model: impl FnOnce(&mut serde_json::Value),
) -> (String, Vec<String>) {
    let (saved, warnings) = save_planned_bytes(plan, part, bytes, |source| {
        save_document(source, |document| edit_model(&mut document["content"][0]))
    });
    let (_, xml) = ooxml_opc::unzip_parts(&saved)
        .unwrap()
        .into_iter()
        .find(|(path, _)| path == "word/document.xml")
        .unwrap();
    (String::from_utf8(xml).unwrap(), warnings)
}

fn save_planned_bytes(
    plan: &docx_edit::ParagraphSavePlan,
    part: Option<&docx_edit::SplicedPart>,
    bytes: &[u8],
    document: impl FnOnce(&docx_parse::S9DocumentBodyWire) -> serde_json::Value,
) -> (Vec<u8>, Vec<String>) {
    let mut spliced = Vec::new();
    if let Some(part) = part {
        let paragraphs: Vec<_> = part.paragraphs.iter().map(|(ordinal, _)| ordinal).collect();
        let inserted: Vec<_> = part
            .inserted
            .iter()
            .map(|anchor| {
                let (ordinal, after) = anchor.position();
                if after {
                    json!({"after": ordinal})
                } else {
                    json!({"before": ordinal})
                }
            })
            .collect();
        spliced.push(json!({
            "part": part.part, "sha256": part.sha256,
            "paragraphs": paragraphs, "changed": part.changed,
            "inserted": inserted, "removed": part.removed,
            "paragraphPatches": part.paragraph_patches,
            "legacyParagraphs": part.legacy_paragraphs,
            "tablePatches": part.table_patches
        }));
    }
    save_with_paragraph_ids(
        bytes,
        json!({"patchedParts": patched_parts(plan), "splicedParts": spliced}),
        document,
    )
}

fn save_with_paragraph_ids(
    bytes: &[u8],
    paragraph_ids: serde_json::Value,
    document: impl FnOnce(&docx_parse::S9DocumentBodyWire) -> serde_json::Value,
) -> (Vec<u8>, Vec<String>) {
    let package = docx_parse::parse_docx_s9_wire(
        bytes,
        docx_parse::S9ParseOptions {
            source_ordinals: true,
            ..Default::default()
        },
    )
    .unwrap()
    .document
    .package;
    let document = document(&package.document);
    let request = serde_json::from_value(json!({
        "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
        "document": document,
        "headerEntries": package.header_entries.unwrap_or_default(),
        "relationshipEntries": package.relationship_entries,
        "options": {"updateModifiedDate": false},
        "paragraphIds": paragraph_ids
    }))
    .unwrap();
    let (saved, warnings) = write_docx_s13_with_warnings(request, bytes).unwrap();
    let styles = |bytes: &[u8]| {
        ooxml_opc::unzip_parts(bytes)
            .unwrap()
            .into_iter()
            .find(|(path, _)| path == "word/styles.xml")
            .unwrap()
            .1
    };
    assert_eq!(styles(&saved), styles(bytes));
    (saved, warnings)
}

fn replace(doc: &EditingDoc, from: u32, to: u32, value: &str) {
    doc.replace_range(&ctx(), StoryRange::new("body", from, to), value)
        .unwrap();
}

fn format(doc: &EditingDoc, from: u32, to: u32, delta: InlineFormatDelta) {
    doc.format_range(&ctx(), StoryRange::new("body", from, to), &delta)
        .unwrap();
}

fn target(value: &str) -> Vec<UnitV1> {
    vec![UnitV1::Text {
        text: value.to_owned(),
        attrs: Attrs::new(),
    }]
}

fn assert_text_edit(
    doc: &EditingDoc,
    from: u32,
    to: u32,
    value: &str,
    donor: u32,
    target: Vec<UnitV1>,
) {
    let patch = patch_from_plan(doc.paragraph_save_plan_from_records());
    assert_eq!(patch.text_edits.len(), 1);
    let edit = &patch.text_edits[0];
    assert_eq!((edit.from, edit.to), (from, to));
    assert_eq!(edit.donor, DonorV1::At { at: donor });
    assert_eq!(
        edit.insert
            .iter()
            .map(|run| run.text.as_str())
            .collect::<String>(),
        value
    );
    assert!(patch.run_edits.is_empty());
    assert!(patch.para_deltas.is_empty());
    let expected_seed_hash = unit_sha256(&patch.seed.units);
    let expected_hash = result_sha256(&target, &patch.seed.properties);
    assert_eq!(patch.seed.unit_sha256, expected_seed_hash);
    assert_eq!(patch.result_sha256, expected_hash);
}

#[test]
fn replace_a_word() {
    let doc = open(&text("one cat"));
    replace(&doc, 4, 7, "dog");
    assert_text_edit(&doc, 4, 7, "dog", 4, target("one dog"));
    assert_eq!(
        serde_json::to_value(patch(&doc).text_edits).unwrap(),
        json!([{
            "from": 4,
            "to": 7,
            "insert": [{ "text": "dog", "attrs": {}, "inherit": {} }],
            "donor": { "kind": "at", "at": 4 }
        }])
    );
}

#[test]
fn text_edit_keeps_paragraph_mark_formatting_in_verification_seed() {
    for (properties, expected) in [
        (r#"<w:sz w:val="32"/>"#, json!({ "fontSize": 32 })),
        (
            concat!(
                r#"<w:b/><w:sz w:val="32"/>"#,
                r#"<w:rFonts w:ascii="Serif" w:hAnsi="Keep"/>"#,
            ),
            json!({
                "bold": true, "fontSize": 32,
                "fontFamily": { "ascii": "Serif", "hAnsi": "Keep" }
            }),
        ),
    ] {
        let doc = open(&format!(
            r#"<w:pPr><w:pStyle w:val="Normal"/><w:rPr>{properties}</w:rPr></w:pPr>{}"#,
            text("abc")
        ));
        replace(&doc, 1, 2, "X");
        let patch = patch(&doc);
        assert_eq!(patch.seed.properties.get("pStyle"), Some(&json!("Normal")));
        assert_eq!(
            patch.seed.properties.get("defaultTextFormatting"),
            Some(&expected)
        );
        assert_text_edit(&doc, 1, 2, "X", 1, target("aXc"));
    }
}

#[test]
fn paragraph_mark_formatting_change_is_legacy() {
    for content in ["", "<w:r><w:t>abc</w:t></w:r>"] {
        let doc = open(&format!(
            r#"<w:pPr><w:rPr><w:sz w:val="32"/><w:b/></w:rPr></w:pPr>{content}"#
        ));
        let key = doc.paragraphs("body").unwrap()[0].para_id.clone();
        doc.set_paragraph_default_format(
            &ctx(),
            &ParaSelector::One(key),
            Some(&BTreeMap::from([
                ("fontSize".to_owned(), Any::Number(40.0)),
                ("bold".to_owned(), Any::Bool(true)),
            ])),
        )
        .unwrap();
        assert_legacy(
            &doc,
            PatchErrorCode::UnsupportedKey,
            "key:defaultTextFormatting.fontSize",
        );
    }
}

#[test]
fn insert_at_start_middle_and_end() {
    for (at, donor, result) in [(0, 0, "!abc"), (1, 0, "a!bc"), (3, 2, "abc!")] {
        let doc = open(&text("abc"));
        doc.insert_text(
            &ctx(),
            Position::new("body", at),
            "!",
            FormatPolicy::Inherit,
        )
        .unwrap();
        assert_text_edit(&doc, at, at, "!", donor, target(result));
    }
}

#[test]
fn insert_into_empty_paragraph_uses_pilcrow() {
    let doc = open("");
    doc.insert_text(&ctx(), Position::new("body", 0), "x", FormatPolicy::Inherit)
        .unwrap();
    assert_eq!(patch(&doc).text_edits[0].donor, DonorV1::Pilcrow);
}

#[test]
fn turning_off_bold_keeps_no_proof_when_saving_a_cell_border_change() {
    let style = concat!(
        r#"<w:style w:type="paragraph" w:styleId="Answer"><w:name w:val="Answer"/>"#,
        "<w:rPr><w:b/><w:bCs/></w:rPr></w:style>",
    );
    let styles = format!("<w:styles {NS}>{style}</w:styles>");
    let body = concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Answer"/>"#,
        "<w:rPr><w:noProof/><w:b/></w:rPr></w:pPr></w:p>",
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>"#,
        r#"<w:tr><w:tc><w:tcPr><w:tcBorders><w:top w:val="single" w:sz="4"/>"#,
        r#"</w:tcBorders></w:tcPr><w:p w14:paraId="00000003"><w:r><w:t>Cell</w:t></w:r>"#,
        "</w:p></w:tc></w:tr></w:tbl>",
    );
    let bytes = package_body_with_styles(body, Some(&styles));
    let doc = EditingDoc::new(71);
    seed_from_docx(&doc, &bytes).unwrap();
    let request = serde_json::from_value(json!({
        "expectVersion": doc.version().as_str(),
        "steps": [{
            "op": "insertText",
            "target": { "kind": "paragraph", "story": "body", "paraId": "00000001" },
            "at": "end",
            "runs": [{ "text": "שלום", "marks": { "bold": false } }],
        }],
    }))
    .unwrap();
    doc.apply_edits(&request, &UndoSession::new())
        .unwrap()
        .unwrap();
    let range = TableRange::cell(CellLoc::new("body", 0, 0, 0));
    let borders = json!({"top": {"style": "double", "size": 8}});
    let sides = serde_json::from_value(borders.clone()).unwrap();
    doc.set_cell_borders(&ctx(), &range, &sides).unwrap();

    let plan = doc.paragraph_save_plan();
    let part = body_plan(&plan);
    assert_eq!(part.paragraph_patches.len(), 1);
    assert_eq!(part.table_patches.len(), 1);
    let (saved, _) = save_planned_bytes(&plan, Some(part), &bytes, |source| {
        save_document(source, |document| {
            document["content"][0]["content"] = json!([{
                "type": "run", "formatting": {"bold": false},
                "content": [{"type": "text", "text": "שלום"}]
            }]);
            let cell = &mut document["content"][1]["rows"][0]["cells"][0];
            cell["formatting"]["borders"] = borders;
        })
    });
    let run = r#"<w:r><w:rPr><w:noProof/><w:b w:val="0"/></w:rPr><w:t>שלום</w:t></w:r>"#;
    let expected = saved_document_xml(&bytes)
        .replacen("</w:p>", &format!("{run}</w:p>"), 1)
        .replacen(
            r#"<w:top w:val="single" w:sz="4"/>"#,
            r#"<w:top w:val="double" w:sz="8"/>"#,
            1,
        );
    assert_eq!(saved_document_xml(&saved), expected);
}

#[test]
fn delete_a_range() {
    let doc = open(&text("abcXYZdef"));
    doc.delete_range(&ctx(), StoryRange::new("body", 3, 6))
        .unwrap();
    assert_text_edit(&doc, 3, 6, "", 3, target("abcdef"));
}

#[test]
fn replacement_spanning_runs_uses_first_text_donor() {
    let doc = open(
        r#"<w:r><w:rPr><w:b/></w:rPr><w:t>abc</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>def</w:t></w:r>"#,
    );
    replace(&doc, 1, 5, "XYZ");
    assert_text_edit(
        &doc,
        1,
        5,
        "XYZ",
        1,
        vec![
            UnitV1::Text {
                text: "aXYZ".to_owned(),
                attrs: Attrs::from([("bold".to_owned(), json!(true))]),
            },
            UnitV1::Text {
                text: "f".to_owned(),
                attrs: Attrs::from([("italic".to_owned(), json!(true))]),
            },
        ],
    );
    let patch = patch(&doc);
    assert_eq!(
        patch.text_edits[0].insert[0].attrs.get("bold"),
        Some(&json!(true))
    );
    assert!(!patch.text_edits[0].insert[0].attrs.contains_key("italic"));
}

#[test]
fn recorded_replacements_use_each_runs_properties() {
    let source = concat!(
        r#"<w:r w:rsidR="000000F1"><w:rPr><w:b/><w:bCs/><w:color w:val="0066AA"/></w:rPr><w:t xml:space="preserve">Xray yankee </w:t></w:r>"#,
        r#"<w:r w:rsidR="000000F2"><w:rPr><w:i/><w:iCs/><w:color w:val="C00000"/></w:rPr><w:t>zulu alpha.</w:t></w:r>"#,
    );
    let doc = open(source);
    replace(&doc, 12, 16, "ZULU");
    replace(&doc, 5, 11, "YANKEE");
    assert_splices(&doc, &[(5, 11, 5, "YANKEE"), (12, 16, 12, "ZULU")]);
    let (saved, warnings) = save_recorded_paragraph(&doc, source);
    assert!(warnings.is_empty(), "{warnings:?}");
    assert_eq!(saved.matches("</w:r>").count(), 2, "{saved}");
    for (run, (text, property, color)) in saved.split("</w:r>").zip([
        ("Xray YANKEE ", "<w:bCs/>", "0066AA"),
        ("ZULU alpha.", "<w:iCs/>", "C00000"),
    ]) {
        assert!(run.contains(&format!(">{text}</w:t>")), "{run}");
        assert!(run.contains(property) && run.contains(color), "{run}");
    }
}

#[test]
fn recorded_splices_remove_emptied_runs_and_preserve_surrounding_xml() {
    let run = |text: &str| format!("<w:r><w:rPr/><w:t>{text}</w:t></w:r>");
    let value =
        |text: &str| format!(r#"<w:r><w:rPr/><w:t xml:space="preserve">{text}</w:t></w:r>"#);
    let italic = |text: &str| format!("<w:r><w:rPr><w:i/></w:rPr><w:t>{text}</w:t></w:r>");
    let middle = run("MRID") + &value(" xxxxxxxx");
    let replaced = run("MRID") + &value(" 12345678");
    let empty = r#"<w:r w:rsidR="12345678"><w:rPr/><w:t/></w:r>"#;
    let tab = "<w:r><w:rPr/><w:t>]</w:t><w:tab/></w:r>";
    for (source, start, expected) in [
        (run("[") + &middle + &run("]"), 0, replaced.clone()),
        (
            value("Prefix ") + &italic("[") + &middle + &run("]"),
            7,
            value("Prefix ") + &replaced,
        ),
        (
            run("[") + &middle + &value("] suffix"),
            0,
            run("MRID")
                + r#"<w:r><w:rPr/><w:t xml:space="preserve"> 12345678</w:t><w:t xml:space="preserve"> suffix</w:t></w:r>"#,
        ),
        (
            empty.to_owned() + &run("[") + &middle + &run("]"),
            0,
            empty.to_owned() + &replaced,
        ),
        (
            run("[") + &middle + tab,
            0,
            replaced + &tab.replace("]</w:t>", "</w:t>"),
        ),
    ] {
        let source = format!("<w:pPr/>{source}");
        let doc = open(&source);
        replace(&doc, start + 14, start + 15, "");
        replace(&doc, start + 6, start + 14, "12345678");
        replace(&doc, start, start + 1, "");
        let (saved, warnings) = save_recorded_paragraph(&doc, &source);
        assert!(warnings.is_empty(), "{warnings:?}");
        assert!(
            saved.contains(&format!("<w:pPr/>{expected}</w:p>")),
            "{saved}"
        );
    }
}

#[test]
fn bold_subrange_has_target_and_inheritance() {
    let doc = open(&text("abcd"));
    format(
        &doc,
        1,
        3,
        InlineFormatDelta {
            bold: Patch::Set(true),
            ..Default::default()
        },
    );
    let patch = patch(&doc);
    assert!(patch.text_edits.is_empty());
    assert_eq!(patch.run_edits.len(), 1);
    let edit = &patch.run_edits[0];
    assert_eq!((edit.from, edit.to), (1, 3));
    assert_eq!(edit.target.get("bold"), Some(&json!(true)));
    assert!(!edit.inherit.contains_key("bold"));
    assert_eq!(edit.deltas.len(), 1);
    assert_eq!(edit.deltas[0].path, vec!["bold"]);
    assert_eq!(edit.deltas[0].before, SlotV1::Missing);
    assert_eq!(edit.deltas[0].after, SlotV1::Present { value: json!(true) });
}

#[test]
fn clearing_inherited_italic_carries_explicit_off_context() {
    let doc = open(&format!(
        r#"<w:pPr><w:pStyle w:val="Slant"/></w:pPr>{}"#,
        text("abc")
    ));
    format(
        &doc,
        0,
        3,
        InlineFormatDelta {
            italic: Patch::Clear,
            ..Default::default()
        },
    );
    let patch = patch(&doc);
    let edit = &patch.run_edits[0];
    assert_eq!(edit.inherit.get("italic"), Some(&json!(true)));
    assert!(!edit.target.contains_key("italic"));
    assert_eq!(edit.deltas[0].path, vec!["italic"]);
    assert_eq!(edit.deltas[0].after, SlotV1::Missing);
}

#[test]
fn font_change_diffs_only_one_slot() {
    let doc =
        open(r#"<w:r><w:rPr><w:rFonts w:ascii="Old" w:hAnsi="Keep"/></w:rPr><w:t>abc</w:t></w:r>"#);
    let slots = Any::Map(Arc::new(std::collections::HashMap::from([
        ("ascii".to_owned(), Any::from("New")),
        ("hAnsi".to_owned(), Any::from("Keep")),
    ])));
    format(
        &doc,
        0,
        3,
        InlineFormatDelta {
            other: BTreeMap::from([("fontFamily".to_owned(), Some(slots))]),
            ..Default::default()
        },
    );
    let patch = patch(&doc);
    assert_eq!(patch.run_edits[0].deltas.len(), 1);
    assert_eq!(
        patch.run_edits[0].deltas[0].path,
        vec!["fontFamily", "ascii"]
    );
}

const FONT_PICK: &str = r#"{"fontFamily":{"ascii":"Microsoft YaHei","hAnsi":"Microsoft YaHei"}}"#;

fn font_run(text: &str, latin: &str, extra: &str) -> String {
    format!(
        r#"<w:r><w:rPr><w:rFonts w:ascii="{latin}" w:hAnsi="{latin}" w:eastAsia="SimSun"{extra}/></w:rPr><w:t>{text}</w:t></w:r>"#,
    )
}

fn font_session(bytes: &[u8]) -> EditSessionCore {
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 71), Arc::new(|| 0.0));
    let session = EditSessionCore::new(71, host);
    session.open_docx(bytes, true, None, None).unwrap();
    session
}

fn set_live_east_asian_font_hint(
    session: &EditSessionCore,
    len: u32,
    mut fonts: serde_json::Value,
) {
    fonts["hint"] = json!("eastAsia");
    session
        .format_range(
            "body",
            "00000001",
            0,
            "00000001",
            len,
            &json!({"other": {"fontFamily": fonts}}).to_string(),
            None,
            None,
        )
        .unwrap();
    let segments: serde_json::Value =
        serde_json::from_str(&session.story_segments("body").unwrap()).unwrap();
    assert_eq!(segments[0]["attributes"]["fontFamily"]["hint"], "eastAsia");
}

fn save_font_pick(bytes: &[u8], ordinal: usize, from: u32, to: u32, delta: &str) -> Vec<u8> {
    let session = font_session(bytes);
    let paragraphs: serde_json::Value =
        serde_json::from_str(&session.paragraphs("body").unwrap()).unwrap();
    let id = paragraphs[ordinal]["paraId"].as_str().unwrap();
    session
        .format_range("body", id, from, id, to, delta, None, None)
        .unwrap();
    save_font_edit(&session, bytes, ordinal)
}

fn save_font_edit(session: &EditSessionCore, bytes: &[u8], ordinal: usize) -> Vec<u8> {
    let source = docx_parse::parse_docx_s9_wire(
        bytes,
        docx_parse::S9ParseOptions {
            source_ordinals: true,
            ..Default::default()
        },
    )
    .unwrap()
    .document
    .package;
    let mut plan: serde_json::Value =
        serde_json::from_str(&session.paragraph_save_plan().unwrap()).unwrap();
    let parts = plan["splicedParts"].as_array_mut().unwrap();
    let has_patch = parts.iter().any(|part| {
        part["part"] == "word/document.xml"
            && part["paragraphPatches"]
                .as_array()
                .unwrap()
                .iter()
                .any(|patch| patch["ordinal"].as_u64() == Some(ordinal as u64))
    });
    let document = save_document(&source.document, |document| {
        if has_patch {
            return;
        }
        let segments: serde_json::Value =
            serde_json::from_str(&session.story_segments("body").unwrap()).unwrap();
        let runs: Vec<_> = segments
            .as_array()
            .unwrap()
            .split(|segment| segment["kind"] == "pilcrow")
            .nth(ordinal)
            .unwrap()
            .iter()
            .map(|segment| {
                assert_eq!(segment["kind"], "text");
                json!({
                    "type": "run",
                    "content": [{"type": "text", "text": segment["text"]}],
                    "formatting": {"fontFamily": segment["attributes"]["fontFamily"]},
                })
            })
            .collect();
        document["content"][ordinal]["content"] = json!(runs);
    });
    for part in parts {
        let ordinals: Vec<_> = part["paragraphs"]
            .as_array()
            .unwrap()
            .iter()
            .map(|entry| entry[0].as_u64().unwrap())
            .collect();
        part.as_object_mut().unwrap().remove("sectionOnly");
        part["paragraphs"] = json!(ordinals);
    }
    let request = serde_json::from_value(json!({
        "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
        "document": document,
        "headerEntries": source.header_entries.unwrap_or_default(),
        "relationshipEntries": source.relationship_entries,
        "options": {"updateModifiedDate": false},
        "paragraphIds": {"patchedParts": plan["patchedParts"], "splicedParts": plan["splicedParts"]}
    }))
    .unwrap();
    docx_parse::serializer::write_docx_s13(request, bytes).unwrap()
}

fn saved_document_xml(bytes: &[u8]) -> String {
    let (_, xml) = ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .find(|(part, _)| part == "word/document.xml")
        .unwrap();
    String::from_utf8(xml).unwrap()
}

fn saved_run_fonts(bytes: &[u8], ordinal: usize) -> Vec<(String, docx_parse::xml::XmlElement)> {
    let xml = saved_document_xml(bytes);
    let limits = docx_parse::ParseLimits::default();
    let xml = docx_parse::parse_xml(
        xml.as_bytes(),
        "word/document.xml",
        &mut docx_parse::ParseBudget::new(&limits),
    )
    .unwrap();
    xml.root()
        .unwrap()
        .child("w", "body")
        .unwrap()
        .children_named("w", "p")
        .nth(ordinal)
        .unwrap()
        .children_named("w", "r")
        .map(|run| {
            let text = run.child("w", "t").unwrap().text_content();
            let fonts = run.child("w", "rPr").unwrap().child("w", "rFonts").unwrap();
            (text, fonts.clone())
        })
        .collect()
}

fn assert_font_slots(
    runs: &[(String, docx_parse::xml::XmlElement)],
    expected: &[(&str, &str, &str)],
) {
    assert_eq!(runs.len(), expected.len());
    for ((text, fonts), (expected_text, latin, east_asia)) in runs.iter().zip(expected) {
        assert_eq!(text.as_str(), *expected_text);
        assert_eq!(fonts.attribute(Some("w"), "ascii"), Some(*latin));
        assert_eq!(fonts.attribute(Some("w"), "hAnsi"), Some(*latin));
        assert_eq!(fonts.attribute(Some("w"), "eastAsia"), Some(*east_asia));
    }
}

#[test]
fn font_pick_changes_the_layout_family_of_selected_arabic_text() {
    let doc = open(
        r#"<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Noto Sans Arabic"/><w:rtl/></w:rPr><w:t>سلام</w:t></w:r>"#,
    );
    let check_layout = |expected: &str| {
        let blocks =
            docx_edit::bridge::yrs_doc_to_layout_blocks(&doc, "body", &Default::default()).unwrap();
        let docx_layout::types::LayoutBlock::Paragraph(paragraph) = &blocks[0] else {
            panic!("paragraph")
        };
        let docx_layout::types::Run::Text(run) = &paragraph.runs[0] else {
            panic!("text")
        };
        assert_eq!(run.text, "سلام");
        assert_eq!(run.fmt.font_family.as_deref(), Some(expected));
    };
    check_layout("Noto Sans Arabic");
    format(
        &doc,
        0,
        4,
        InlineFormatDelta {
            font_family: Patch::Set(FontFamilyPatch {
                ascii: "Noto Naskh Arabic".to_owned(),
                h_ansi: Some("Noto Naskh Arabic".to_owned()),
            }),
            ..Default::default()
        },
    );
    check_layout("Noto Naskh Arabic");
}

#[test]
fn batch_font_pick_across_latin_and_arabic_or_east_asian_runs() {
    let extra = r#" w:cs="Arial" w:cstheme="minorBidi""#;
    for (text, east_asia, cs, theme) in [
        ("سلام", "SimSun", "Georgia", None),
        ("中文", "Georgia", "Arial", Some("minorBidi")),
    ] {
        let bytes = package(&format!(
            "{}{}",
            font_run("abc", "Calibri", extra),
            font_run(text, "Verdana", extra),
        ));
        let session = font_session(&bytes);
        let request = json!({
            "expectVersion": session.version(),
            "steps": [{
                "op": "formatText",
                "target": {"kind": "paragraph", "story": "body", "paraId": "00000001"},
                "set": {"fontFamily": "Georgia"}
            }]
        });
        let result: serde_json::Value =
            serde_json::from_str(&session.apply_edits_json(&request.to_string()).unwrap()).unwrap();
        assert_eq!(result["applied"], true, "{result}");
        let runs = saved_run_fonts(&save_font_edit(&session, &bytes, 0), 0);
        assert_font_slots(
            &runs,
            &[("abc", "Georgia", "SimSun"), (text, "Georgia", east_asia)],
        );
        assert_eq!(runs[0].1.attribute(Some("w"), "cs"), Some("Arial"));
        assert_eq!(runs[0].1.attribute(Some("w"), "cstheme"), Some("minorBidi"));
        assert_eq!(runs[1].1.attribute(Some("w"), "cs"), Some(cs));
        assert_eq!(runs[1].1.attribute(Some("w"), "cstheme"), theme);
    }
}

#[test]
fn partial_font_pick_updates_both_selected_script_slots() {
    let bytes = package(&font_run("a中س", "Calibri", r#" w:cs="Arial""#));
    let saved = save_font_pick(&bytes, 0, 1, 3, FONT_PICK);
    let runs = saved_run_fonts(&saved, 0);
    assert_font_slots(
        &runs,
        &[
            ("a", "Calibri", "SimSun"),
            ("中س", "Microsoft YaHei", "Microsoft YaHei"),
        ],
    );
    assert_eq!(runs[0].1.attribute(Some("w"), "cs"), Some("Arial"));
    assert_eq!(
        runs[1].1.attribute(Some("w"), "cs"),
        Some("Microsoft YaHei")
    );

    let saved = save_font_pick(&bytes, 0, 0, 2, FONT_PICK);
    let runs = saved_run_fonts(&saved, 0);
    assert_font_slots(
        &runs,
        &[
            ("a中", "Microsoft YaHei", "Microsoft YaHei"),
            ("س", "Calibri", "SimSun"),
        ],
    );
    for (_, fonts) in runs {
        assert_eq!(fonts.attribute(Some("w"), "cs"), Some("Arial"));
    }
}

#[test]
fn explicit_font_updates_the_east_asian_run_font() {
    let bytes = package(&font_run("中文字体", "Calibri", r#" w:cs="Arial""#));
    let saved = save_font_pick(&bytes, 0, 0, 4, FONT_PICK);
    let runs = saved_run_fonts(&saved, 0);
    assert_font_slots(&runs, &[("中文字体", "Microsoft YaHei", "Microsoft YaHei")]);
    assert_eq!(runs[0].1.attribute(Some("w"), "cs"), Some("Arial"));
}

#[test]
fn explicit_east_asian_font_removes_the_run_theme_font() {
    let bytes = package(&font_run(
        "中文字体",
        "Calibri",
        r#" w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia""#,
    ));
    let saved = save_font_pick(&bytes, 0, 0, 4, FONT_PICK);
    let runs = saved_run_fonts(&saved, 0);
    assert_font_slots(&runs, &[("中文字体", "Microsoft YaHei", "Microsoft YaHei")]);
    for theme in ["asciiTheme", "hAnsiTheme", "eastAsiaTheme"] {
        assert_eq!(runs[0].1.attribute(Some("w"), theme), None);
    }
}

#[test]
fn latin_only_font_delta_preserves_the_east_asian_run_font() {
    let bytes = package(&font_run(
        "café",
        "Calibri",
        r#" w:eastAsiaTheme="minorEastAsia" w:cs="Arial" w:cstheme="minorBidi""#,
    ));
    let saved = save_font_pick(&bytes, 0, 0, 4, FONT_PICK);
    let runs = saved_run_fonts(&saved, 0);
    assert_font_slots(&runs, &[("café", "Microsoft YaHei", "SimSun")]);
    let fonts = &runs[0].1;
    for (slot, expected) in [
        ("eastAsiaTheme", "minorEastAsia"),
        ("cs", "Arial"),
        ("cstheme", "minorBidi"),
    ] {
        assert_eq!(fonts.attribute(Some("w"), slot), Some(expected));
    }
}

#[test]
fn latin_font_pick_keeps_the_source_font_hint() {
    let bytes = package(&font_run("abc", "Calibri", r#" w:hint="eastAsia""#));
    let saved = save_font_pick(&bytes, 0, 0, 3, FONT_PICK);
    let runs = saved_run_fonts(&saved, 0);
    assert_font_slots(&runs, &[("abc", "Microsoft YaHei", "SimSun")]);
    assert_eq!(runs[0].1.attribute(Some("w"), "hint"), Some("eastAsia"));
}

#[test]
fn batch_clear_all_then_font_pick_resets_direct_font_slots() {
    for (text, east_asia) in [("abc", None), ("é", None), ("中文", Some("Georgia"))] {
        let bytes = package(&format!(
            r#"<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="SimSun" w:eastAsiaTheme="minorEastAsia" w:cs="Arial" w:hint="eastAsia"/></w:rPr><w:t>{text}</w:t></w:r>"#
        ));
        let session = font_session(&bytes);
        set_live_east_asian_font_hint(
            &session,
            text.encode_utf16().count() as u32,
            json!({
                "ascii": "Calibri",
                "eastAsia": "SimSun",
                "eastAsiaTheme": "minorEastAsia",
                "cs": "Arial"
            }),
        );
        let request = json!({
            "expectVersion": session.version(),
            "steps": [{
                "op": "formatText",
                "target": {"kind": "paragraph", "story": "body", "paraId": "00000001"},
                "clear": "all",
                "set": {"fontFamily": "Georgia"}
            }]
        });
        let result: serde_json::Value =
            serde_json::from_str(&session.apply_edits_json(&request.to_string()).unwrap()).unwrap();
        assert_eq!(result["applied"], true, "{result}");

        let runs = saved_run_fonts(&save_font_edit(&session, &bytes, 0), 0);
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].0, text);
        let fonts = &runs[0].1;
        for (slot, expected) in [
            ("ascii", Some("Georgia")),
            ("hAnsi", Some("Georgia")),
            ("eastAsia", east_asia),
            ("eastAsiaTheme", None),
            ("cs", None),
            ("hint", None),
        ] {
            assert_eq!(fonts.attribute(Some("w"), slot), expected, "{text} {slot}");
        }
    }
}

#[test]
fn font_pick_uses_live_run_font_slot_flags() {
    for (text, complex_script, east_asia) in [
        ("café", false, "Georgia"),
        ("“Hello”", false, "Georgia"),
        ("abc", true, "SimSun"),
        ("中𠮷", true, "SimSun"),
    ] {
        let doc = open(&font_run(text, "Calibri", ""));
        let len = text.encode_utf16().count() as u32;
        let fonts = Any::Map(Arc::new(std::collections::HashMap::from([
            ("ascii".to_owned(), Any::from("Calibri")),
            ("hAnsi".to_owned(), Any::from("Calibri")),
            ("eastAsia".to_owned(), Any::from("SimSun")),
            ("hint".to_owned(), Any::from("eastAsia")),
        ])));
        format(
            &doc,
            0,
            len,
            InlineFormatDelta {
                other: BTreeMap::from([
                    ("fontFamily".to_owned(), Some(fonts)),
                    (
                        "complexScript".to_owned(),
                        complex_script.then_some(Any::Bool(true)),
                    ),
                ]),
                ..Default::default()
            },
        );
        format(
            &doc,
            0,
            len,
            InlineFormatDelta {
                font_family: Patch::Set(FontFamilyPatch {
                    ascii: "Georgia".to_owned(),
                    h_ansi: None,
                }),
                ..Default::default()
            },
        );
        let segments = doc.story_segments("body").unwrap();
        assert_eq!(segments.len(), 2);
        let segment = &segments[0];
        assert!(matches!(&segment.content, docx_edit::SegmentContent::Text(s) if s == text));
        let Some(Any::Map(fonts)) = segment.attributes.get("fontFamily") else {
            panic!("fontFamily");
        };
        assert_eq!(fonts["ascii"], Any::from("Georgia"));
        assert_eq!(fonts["eastAsia"], Any::from(east_asia));
        if complex_script {
            assert_eq!(fonts["cs"], Any::from("Georgia"));
        }
        assert_eq!(fonts["hint"], Any::from("eastAsia"));
    }
}

#[test]
fn font_pick_classifies_a_selected_combining_mark_with_its_base() {
    let bytes = package(&font_run("中\u{301}a", "Calibri", ""));
    let saved = save_font_pick(&bytes, 0, 1, 2, FONT_PICK);
    assert_font_slots(
        &saved_run_fonts(&saved, 0),
        &[
            ("中", "Calibri", "SimSun"),
            ("\u{301}", "Microsoft YaHei", "Microsoft YaHei"),
            ("a", "Calibri", "SimSun"),
        ],
    );
}

#[test]
fn font_pick_across_latin_and_east_asian_runs_updates_each_run() {
    let bytes = package(&format!(
        "{}{}",
        font_run("abc", "Calibri", ""),
        font_run("中文", "Arial", ""),
    ));
    let saved = save_font_pick(&bytes, 0, 0, 5, FONT_PICK);
    assert_font_slots(
        &saved_run_fonts(&saved, 0),
        &[
            ("abc", "Microsoft YaHei", "SimSun"),
            ("中文", "Microsoft YaHei", "Microsoft YaHei"),
        ],
    );
}

#[test]
fn font_pick_keeps_mixed_script_text_in_one_run() {
    let bytes = package(&font_run(
        "abc中文",
        "Calibri",
        r#" w:eastAsiaTheme="minorEastAsia""#,
    ));
    let saved = save_font_pick(&bytes, 0, 0, 5, FONT_PICK);
    let runs = saved_run_fonts(&saved, 0);
    assert_font_slots(&runs, &[("abc中文", "Microsoft YaHei", "Microsoft YaHei")]);
    assert_eq!(runs[0].1.attribute(Some("w"), "eastAsiaTheme"), None);
}

#[test]
fn font_pick_keeps_alternating_scripts_in_one_saved_run() {
    let text = "a中".repeat(2_000);
    let bytes = package(&font_run(&text, "Calibri", ""));
    let saved = save_font_pick(&bytes, 0, 0, 4_000, FONT_PICK);
    assert_font_slots(
        &saved_run_fonts(&saved, 0),
        &[(&text, "Microsoft YaHei", "Microsoft YaHei")],
    );
}

#[test]
fn font_pick_selects_supplementary_han_by_utf16_offsets() {
    let text = "A𠮷中B";
    let (_, slot) = ooxml_text::font_slot_characters(text, false, false)
        .nth(1)
        .unwrap();
    let bytes = package(&font_run(text, "Calibri", ""));
    let saved = save_font_pick(
        &bytes,
        0,
        1,
        3,
        r#"{"fontFamily":{"ascii":"Georgia","hAnsi":"Verdana"}}"#,
    );
    let runs = saved_run_fonts(&saved, 0);
    assert_eq!(runs.len(), 3);
    assert_font_slots(&runs[..1], &[("A", "Calibri", "SimSun")]);
    assert_font_slots(&runs[2..], &[("中B", "Calibri", "SimSun")]);
    assert_eq!(runs[1].0, "𠮷");
    let fonts = &runs[1].1;
    assert_eq!(fonts.attribute(Some("w"), "ascii"), Some("Georgia"));
    assert_eq!(fonts.attribute(Some("w"), "hAnsi"), Some("Verdana"));
    assert_eq!(
        fonts.attribute(Some("w"), "eastAsia"),
        Some(if slot == 2 { "Georgia" } else { "SimSun" }),
    );

    let saved = save_font_pick(&bytes, 0, 3, 4, FONT_PICK);
    assert_font_slots(
        &saved_run_fonts(&saved, 0),
        &[
            ("A𠮷", "Calibri", "SimSun"),
            ("中", "Microsoft YaHei", "Microsoft YaHei"),
            ("B", "Calibri", "SimSun"),
        ],
    );
}

#[test]
fn marked_insertion_uses_inherited_font_slot_flags() {
    for (text, hint, east_asia) in [
        ("abc", "", "SimSun"),
        ("中文", "", "Georgia"),
        ("é", r#" w:hint="eastAsia""#, "Georgia"),
    ] {
        let bytes = package(&font_run("x", "Calibri", hint));
        let session = font_session(&bytes);
        if !hint.is_empty() {
            set_live_east_asian_font_hint(
                &session,
                1,
                json!({"ascii": "Calibri", "hAnsi": "Calibri", "eastAsia": "SimSun"}),
            );
        }
        let request = json!({
            "expectVersion": session.version(),
            "steps": [{
                "op": "insertText",
                "target": {"kind": "paragraph", "story": "body", "paraId": "00000001"},
                "at": "end",
                "runs": [{"text": text, "marks": {"fontFamily": "Georgia"}}]
            }]
        });
        let result: serde_json::Value =
            serde_json::from_str(&session.apply_edits_json(&request.to_string()).unwrap()).unwrap();
        assert_eq!(result["applied"], true, "{result}");
        assert_font_slots(
            &saved_run_fonts(&save_font_edit(&session, &bytes, 0), 0),
            &[("x", "Calibri", "SimSun"), (text, "Georgia", east_asia)],
        );
    }
}

#[test]
fn partial_run_font_pick_uses_only_the_selected_text() {
    let bytes = package(&font_run("abc中文", "Calibri", ""));
    let saved = save_font_pick(&bytes, 0, 3, 5, FONT_PICK);
    assert_font_slots(
        &saved_run_fonts(&saved, 0),
        &[
            ("abc", "Calibri", "SimSun"),
            ("中文", "Microsoft YaHei", "Microsoft YaHei"),
        ],
    );
    let saved = save_font_pick(&bytes, 0, 0, 3, FONT_PICK);
    assert_font_slots(
        &saved_run_fonts(&saved, 0),
        &[
            ("abc", "Microsoft YaHei", "SimSun"),
            ("中文", "Calibri", "SimSun"),
        ],
    );
}

#[test]
fn east_asian_font_pick_survives_reopen_and_keeps_untouched_paragraph_bytes() {
    let body = format!(
        r#"<w:p w14:paraId='00000003'><w:r><w:t>Before</w:t></w:r></w:p><w:p w14:paraId="00000001">{}{}</w:p><w:p w14:paraId='00000004'><w:r><w:t>After</w:t></w:r></w:p>"#,
        font_run("abc", "Calibri", ""),
        font_run("中文", "Arial", ""),
    );
    let bytes = package_body_with_styles(&body, None);
    let saved = save_font_pick(&bytes, 1, 0, 5, FONT_PICK);
    let original_xml = saved_document_xml(&bytes);
    let saved_xml = saved_document_xml(&saved);
    for ordinal in [0, 2] {
        let before = element_span(&original_xml, &[0, ordinal]).unwrap();
        let after = element_span(&saved_xml, &[0, ordinal]).unwrap();
        assert_eq!(&original_xml[before], &saved_xml[after]);
    }

    let session = font_session(&saved);
    let segments: serde_json::Value =
        serde_json::from_str(&session.story_segments("body").unwrap()).unwrap();
    let runs = segments
        .as_array()
        .unwrap()
        .split(|segment| segment["kind"] == "pilcrow")
        .nth(1)
        .unwrap();
    assert_eq!(runs.len(), 2);
    for (run, (text, east_asia)) in runs
        .iter()
        .zip([("abc", "SimSun"), ("中文", "Microsoft YaHei")])
    {
        assert_eq!(run["text"], text);
        let fonts = &run["attributes"]["fontFamily"];
        assert_eq!(fonts["ascii"], "Microsoft YaHei");
        assert_eq!(fonts["hAnsi"], "Microsoft YaHei");
        assert_eq!(fonts["eastAsia"], east_asia);
    }
}

#[test]
fn font_family_delta_ignores_extra_members() {
    let bytes = package(&font_run("中文", "Calibri", ""));
    let saved = save_font_pick(&bytes, 0, 0, 2, r#"{"fontFamily":{"ascii":"Arial"}}"#);
    assert_font_slots(&saved_run_fonts(&saved, 0), &[("中文", "Arial", "Arial")]);
    let expected = saved_document_xml(&saved);
    for delta in [
        r#"{"fontFamily":{"ascii":"Arial","eastAsia":null}}"#,
        r#"{"fontFamily":{"ascii":"Arial","eastAsia":"Microsoft YaHei"}}"#,
    ] {
        assert_eq!(
            saved_document_xml(&save_font_pick(&bytes, 0, 0, 2, delta)),
            expected
        );
    }
}

#[test]
fn clearing_font_family_still_removes_all_run_font_slots() {
    let doc = open(&font_run("中文", "Calibri", r#" w:cs="Arial""#));
    format(
        &doc,
        0,
        2,
        InlineFormatDelta {
            font_family: Patch::Clear,
            ..Default::default()
        },
    );
    let segments = doc.story_segments("body").unwrap();
    assert!(
        segments[0]
            .attributes
            .get("fontFamily")
            .is_none_or(|fonts| *fonts == Any::Null)
    );
}

#[test]
fn font_slot_change_on_theme_bound_run_is_legacy() {
    for theme in ["asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"] {
        for slot in ["ascii", "hAnsi", "eastAsia", "cs"] {
            let doc = open(&format!(
                r#"<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" w:cs="Arial" w:{theme}="minorHAnsi"/></w:rPr><w:t>abc</w:t></w:r>"#
            ));
            let theme_key = if theme == "cstheme" { "csTheme" } else { theme };
            let mut slots = std::collections::HashMap::from([
                ("ascii".to_owned(), Any::from("Arial")),
                ("hAnsi".to_owned(), Any::from("Arial")),
                ("eastAsia".to_owned(), Any::from("Arial")),
                ("cs".to_owned(), Any::from("Arial")),
                (theme_key.to_owned(), Any::from("minorHAnsi")),
            ]);
            slots.insert(slot.to_owned(), Any::from("Courier New"));
            format(
                &doc,
                0,
                3,
                InlineFormatDelta {
                    other: BTreeMap::from([(
                        "fontFamily".to_owned(),
                        Some(Any::Map(Arc::new(slots))),
                    )]),
                    ..Default::default()
                },
            );
            assert_ambiguous(&doc, &format!("ambiguous: theme font {slot}"));
        }
    }
}

const THEME_FONTS: &str = concat!(
    "<w:rFonts  w:hAnsiTheme='minorHAnsi' w:asciiTheme = 'minorHAnsi' ",
    "w:eastAsiaTheme=\"minorEastAsia\" w:cstheme='minorBidi'/>"
);

fn theme_run() -> String {
    format!(
        "<w:r><w:rPr>{THEME_FONTS}</w:rPr><w:t>one cat today</w:t></w:r>{}",
        text("!")
    )
}

fn assert_theme_fonts_unchanged(output: &str) {
    assert!(output.contains(THEME_FONTS), "{output}");
    assert_eq!(
        output.matches("<w:rFonts").count(),
        output.matches(THEME_FONTS).count(),
        "{output}"
    );
}

#[test]
fn theme_run_text_correction_still_patches() {
    let content = theme_run();
    let doc = open(&content);
    replace(&doc, 4, 7, "dog");
    let patch = patch(&doc);
    assert_eq!(patch.text_edits.len(), 1);
    assert!(patch.run_edits.is_empty());
    assert_eq!(patch.text_edits[0].donor, DonorV1::At { at: 4 });
    let (output, warnings) = save_paragraph(&doc, &content, |paragraph| {
        paragraph["content"][0]["content"][0]["text"] = json!("one dog today");
    });
    assert!(warnings.is_empty(), "{warnings:?}");
    assert!(output.contains(">one dog today</w:t>"), "{output}");
    assert_theme_fonts_unchanged(&output);
}

#[test]
fn theme_run_boundary_insertion_still_patches() {
    let content = theme_run();
    let doc = open(&content);
    doc.insert_text(
        &ctx(),
        Position::new("body", 13),
        "#",
        FormatPolicy::Inherit,
    )
    .unwrap();
    let patch = patch(&doc);
    assert_eq!(patch.text_edits.len(), 1);
    assert!(patch.run_edits.is_empty());
    assert_eq!(patch.text_edits[0].donor, DonorV1::At { at: 12 });
    let UnitV1::Text { attrs, .. } = &patch.seed.units[0] else {
        panic!("missing theme run");
    };
    assert_eq!(patch.text_edits[0].insert[0].attrs, *attrs);
    let (output, warnings) = save_paragraph(&doc, &content, |paragraph| {
        paragraph["content"][0]["content"][0]["text"] = json!("one cat today#");
    });
    assert!(warnings.is_empty(), "{warnings:?}");
    assert!(output.contains(">one cat today#</w:t>"), "{output}");
    assert_theme_fonts_unchanged(&output);
}

fn assert_theme_run_format_still_patches(key: &str, delta: InlineFormatDelta) {
    let content = theme_run();
    let doc = open(&content);
    format(&doc, 4, 7, delta);
    let patch = patch(&doc);
    assert!(patch.text_edits.is_empty());
    assert_eq!(patch.run_edits.len(), 1);
    let edit = &patch.run_edits[0];
    assert_eq!((edit.from, edit.to), (4, 7));
    assert_eq!(edit.deltas.len(), 1);
    assert_eq!(edit.deltas[0].path, vec![key]);
    let (output, warnings) = save_paragraph(&doc, &content, |paragraph| {
        let run = paragraph["content"][0].clone();
        let mut before = run.clone();
        let mut phrase = run.clone();
        let mut after = run;
        before["content"][0]["text"] = json!("one ");
        phrase["content"][0]["text"] = json!("cat");
        phrase["formatting"][key] = json!(true);
        after["content"][0]["text"] = json!(" today");
        paragraph["content"] = json!([before, phrase, after, paragraph["content"][1]]);
    });
    assert!(warnings.is_empty(), "{warnings:?}");
    let tag = if key == "bold" { "b" } else { "i" };
    assert!(output.contains(&format!("<w:{tag}/>")), "{output}");
    assert!(output.contains(">cat</w:t>"), "{output}");
    assert_theme_fonts_unchanged(&output);
}

#[test]
fn theme_run_bold_phrase_still_patches() {
    assert_theme_run_format_still_patches(
        "bold",
        InlineFormatDelta {
            bold: Patch::Set(true),
            ..Default::default()
        },
    );
}

#[test]
fn theme_run_italic_phrase_still_patches() {
    assert_theme_run_format_still_patches(
        "italic",
        InlineFormatDelta {
            italic: Patch::Set(true),
            ..Default::default()
        },
    );
}

#[test]
fn bold_toggle_off_on_non_theme_run_still_patches() {
    let doc = open(r#"<w:r><w:rPr><w:b/></w:rPr><w:t>abc</w:t></w:r>"#);
    format(
        &doc,
        0,
        3,
        InlineFormatDelta {
            bold: Patch::Set(false),
            ..Default::default()
        },
    );
    let patch = patch(&doc);
    assert_eq!(patch.run_edits.len(), 1);
    assert_eq!(patch.run_edits[0].deltas[0].path, vec!["bold"]);
    assert_eq!(patch.run_edits[0].deltas[0].after, SlotV1::Missing);
}

#[test]
fn a_replica_without_the_opened_styles_saves_bold_turned_off_in_a_bold_paragraph_style() {
    let content = concat!(
        r#"<w:pPr><w:pStyle w:val="Strong"/></w:pPr>"#,
        r#"<w:r><w:rPr><w:b/></w:rPr><w:t>abc</w:t></w:r>"#,
    );
    let replica = EditingDoc::new(72);
    replica
        .apply_update_v1(&open(content).encode_state_as_update_v1())
        .unwrap();
    replica.retain_source_docx(package(content));
    format(
        &replica,
        0,
        3,
        InlineFormatDelta {
            bold: Patch::Set(false),
            ..Default::default()
        },
    );
    let (saved, warnings) = save_paragraph(&replica, content, |paragraph| {
        paragraph["content"][0]["formatting"]["bold"] = json!(false);
    });
    assert!(warnings.is_empty(), "{warnings:?}");
    assert!(
        saved.contains(r#"<w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>abc</w:t></w:r>"#),
        "{saved}"
    );
}

#[test]
fn supplementary_plane_offsets_are_utf16() {
    let doc = open(&text("a😀bc"));
    replace(&doc, 3, 4, "X");
    assert_text_edit(&doc, 3, 4, "X", 3, target("a😀Xc"));
}

#[test]
fn chunk_split_without_semantic_change_has_no_edits() {
    let doc = open(&text("abcd"));
    format(
        &doc,
        1,
        3,
        InlineFormatDelta {
            bold: Patch::Set(true),
            ..Default::default()
        },
    );
    format(
        &doc,
        1,
        3,
        InlineFormatDelta {
            bold: Patch::Clear,
            ..Default::default()
        },
    );
    let plan = doc.paragraph_save_plan();
    for part in plan.spliced_parts {
        for patch in part.paragraph_patches {
            assert!(patch.text_edits.is_empty());
            assert!(patch.run_edits.is_empty());
            assert!(patch.para_deltas.is_empty());
        }
    }
}

const RESTYLE_NEIGHBOURS: [&str; 3] = [
    "<w:p w:rsidR='11111111'><w:r><w:t>before</w:t></w:r></w:p>",
    "<w:p w:rsidR='22222222'><w:r><w:t>after</w:t></w:r></w:p>",
    "<w:p w:rsidR='33333333'><w:r><w:t>untouched</w:t></w:r></w:p>",
];

fn restyle_source(content: &str, a: &str, b: &str) -> (EditingDoc, Vec<u8>, StyleResolver) {
    restyle_source_with_defaults(content, a, b, "")
}

fn restyle_source_with_defaults(
    content: &str,
    a: &str,
    b: &str,
    defaults: &str,
) -> (EditingDoc, Vec<u8>, StyleResolver) {
    let mut parts = ooxml_opc::unzip_parts(&package(content)).unwrap();
    for (name, bytes) in &mut parts {
        if name == "word/document.xml" {
            *bytes = format!(
                "<w:document {NS}><w:body>{}<w:p w14:paraId=\"00000001\">\
                 {content}</w:p>{}{}</w:body></w:document>",
                RESTYLE_NEIGHBOURS[0], RESTYLE_NEIGHBOURS[1], RESTYLE_NEIGHBOURS[2]
            )
            .into_bytes();
        } else if name == "word/styles.xml" {
            *bytes = format!(
                "<w:styles {NS}>{defaults}<w:style w:type=\"paragraph\" w:default=\"1\" \
                 w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>\
                 <w:style w:type=\"paragraph\" w:styleId=\"A\">\
                 <w:name w:val=\"A\"/>{a}</w:style>\
                 <w:style w:type=\"paragraph\" w:styleId=\"B\">\
                 <w:name w:val=\"B\"/>{b}</w:style>\
                 <w:style w:type=\"character\" w:styleId=\"C\">\
                 <w:name w:val=\"C\"/></w:style></w:styles>"
            )
            .into_bytes();
        }
    }
    let styles = StyleResolver::from_parts(&parts).unwrap();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let doc = EditingDoc::new(71);
    seed_from_docx(&doc, &bytes).unwrap();
    (doc, bytes, styles)
}

fn seed_format_request(bytes: &[u8]) -> S13SaveRequest {
    let doc = EditingDoc::new(71);
    seed_from_docx(&doc, bytes).unwrap();
    replace(&doc, 7, 8, "y");
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    assert_eq!(part.changed, vec![1]);
    assert!(part.legacy_paragraphs.is_empty());
    assert_eq!(part.paragraph_patches.len(), 1);
    let package = docx_parse::parse_docx_s9_wire(
        bytes,
        docx_parse::S9ParseOptions {
            source_ordinals: true,
            ..Default::default()
        },
    )
    .unwrap()
    .document
    .package;
    let document = save_document(&package.document, |document| {
        document["content"][1]["content"][0]["content"][0]["text"] = json!("y");
    });
    serde_json::from_value(json!({
        "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
        "document": document,
        "headerEntries": package.header_entries.unwrap_or_default(),
        "relationshipEntries": package.relationship_entries,
        "options": {"updateModifiedDate": false},
        "paragraphIds": {"patchedParts": patched_parts(&plan), "splicedParts": [{
            "part": part.part, "sha256": part.sha256,
            "paragraphs": [0, 1, 2, 3], "changed": [1],
            "paragraphPatches": part.paragraph_patches
        }]}
    }))
    .unwrap()
}

fn assert_seed_format_replace(bytes: &[u8], inspect: impl FnOnce(&ParagraphPatchV1)) {
    let request = seed_format_request(bytes);
    let part = &request.paragraph_ids.as_ref().unwrap().spliced_parts[0];
    inspect(&part.paragraph_patches[0]);
    let (saved, warnings) = write_docx_s13_with_warnings(request, bytes).unwrap();
    assert_eq!(
        warnings,
        ["DOCX_MINIMAL_PATCH replace counts {\"ambiguous\":1}"]
    );
    let saved_parts = ooxml_opc::unzip_parts(&saved).unwrap();
    for (name, original) in ooxml_opc::unzip_parts(bytes).unwrap() {
        let output = &saved_parts
            .iter()
            .find(|(path, _)| path == &name)
            .unwrap()
            .1;
        if name == "word/document.xml" {
            let original = std::str::from_utf8(&original).unwrap();
            let output = std::str::from_utf8(output).unwrap();
            let start = original.find("<w:p w14:paraId=\"00000001\">").unwrap();
            let end = start + original[start..].find("</w:p>").unwrap() + "</w:p>".len();
            assert!(output.starts_with(&original[..start]), "{output}");
            assert!(output.ends_with(&original[end..]), "{output}");
            assert!(output.contains(">y</w:t>"), "{output}");
        } else {
            assert_eq!(output, &original, "{name}");
        }
    }
}

fn assert_seed_format_splice(bytes: &[u8], inspect: impl FnOnce(&ParagraphPatchV1)) {
    let request = seed_format_request(bytes);
    let part = &request.paragraph_ids.as_ref().unwrap().spliced_parts[0];
    inspect(&part.paragraph_patches[0]);
    let (saved, warnings) = write_docx_s13_with_warnings(request, bytes).unwrap();
    assert!(warnings.is_empty(), "{warnings:?}");
    let saved_parts = ooxml_opc::unzip_parts(&saved).unwrap();
    for (name, original) in ooxml_opc::unzip_parts(bytes).unwrap() {
        let output = &saved_parts
            .iter()
            .find(|(path, _)| path == &name)
            .unwrap()
            .1;
        if name == "word/document.xml" {
            let original = std::str::from_utf8(&original).unwrap();
            let output = std::str::from_utf8(output).unwrap();
            assert_eq!(
                output,
                original.replace("<w:t>x</w:t>", "<w:t>y</w:t>"),
                "{output}"
            );
        } else {
            assert_eq!(output, &original, "{name}");
        }
    }
}

#[test]
fn seed_format_inherited_color_with_direct_auto_splices_the_text_edit() {
    let (_, bytes, _) = restyle_source(
        concat!(
            "<w:pPr><w:pStyle w:val=\"A\"/></w:pPr>",
            "<w:r><w:rPr><w:color w:val=\"auto\"/></w:rPr><w:t>x</w:t></w:r>",
        ),
        "<w:rPr><w:color w:val=\"FF0000\"/></w:rPr>",
        "",
    );
    assert_seed_format_splice(&bytes, |patch| {
        let UnitV1::Text { attrs, .. } = &patch.seed.units[0] else {
            panic!("expected text seed");
        };
        assert_eq!(attrs["textColor"]["rgb"], json!("FF0000"));
    });
}

#[test]
fn seed_format_inherited_highlight_with_direct_shading_uses_counted_replace() {
    let (_, bytes, _) = restyle_source(
        concat!(
            "<w:pPr><w:pStyle w:val=\"A\"/></w:pPr>",
            "<w:r><w:rPr><w:shd w:val=\"clear\" w:fill=\"FF0000\"/></w:rPr>",
            "<w:t>x</w:t></w:r>",
        ),
        "<w:rPr><w:highlight w:val=\"yellow\"/></w:rPr>",
        "",
    );
    assert_seed_format_replace(&bytes, |patch| {
        let UnitV1::Text { attrs, .. } = &patch.seed.units[0] else {
            panic!("expected text seed");
        };
        assert_eq!(attrs["highlight"], json!("yellow"));
    });
}

#[test]
fn seed_format_numbering_indent_with_direct_zero_uses_counted_replace() {
    let (_, bytes, _) = restyle_source(
        concat!(
            "<w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>",
            "<w:ind w:firstLine=\"0\"/></w:pPr><w:r><w:t>x</w:t></w:r>",
        ),
        "",
        "",
    );
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    for (path, bytes) in &mut parts {
        if path == "word/_rels/document.xml.rels" {
            *bytes = std::str::from_utf8(bytes)
                .unwrap()
                .replace(
                    "</Relationships>",
                    concat!(
                        "<Relationship Id=\"numbering\" Type=\"http://schemas.openxmlformats.org/",
                        "officeDocument/2006/relationships/numbering\" Target=\"numbering.xml\"/>",
                        "</Relationships>",
                    ),
                )
                .into_bytes();
        } else if path == "[Content_Types].xml" {
            *bytes = std::str::from_utf8(bytes)
                .unwrap()
                .replace(
                    "</Types>",
                    concat!(
                        "<Override PartName=\"/word/numbering.xml\" ContentType=\"application/",
                        "vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"/>",
                        "</Types>",
                    ),
                )
                .into_bytes();
        }
    }
    let numbering = format!(
        "<w:numbering {NS}><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\">\
         <w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/>\
         <w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr></w:lvl></w:abstractNum>\
         <w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>"
    );
    parts.push(("word/numbering.xml".to_owned(), numbering.into_bytes()));
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    assert_seed_format_replace(&bytes, |patch| {
        assert_eq!(patch.seed.properties["indentFirstLine"], json!(-360));
        assert_eq!(patch.seed.properties["hangingIndent"], json!(true));
    });
}

fn assert_restyle_replace(
    doc: &EditingDoc,
    bytes: &[u8],
    edit_model: impl FnOnce(&mut serde_json::Value),
) {
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    assert_eq!(part.changed, vec![1]);
    assert!(part.paragraph_patches.is_empty());
    assert_eq!(part.legacy_paragraphs.len(), 1);
    assert_eq!(part.legacy_paragraphs[0].ordinal, 1);
    assert_eq!(
        part.legacy_paragraphs[0].code,
        PatchErrorCode::UnsupportedStructure
    );
    assert!(part.legacy_paragraphs[0].detail.starts_with("restyle:"));
    let package = docx_parse::parse_docx_s9_wire(
        bytes,
        docx_parse::S9ParseOptions {
            source_ordinals: true,
            ..Default::default()
        },
    )
    .unwrap()
    .document
    .package;
    let document = save_document(&package.document, |document| {
        edit_model(&mut document["content"][1]);
    });
    let request: S13SaveRequest = serde_json::from_value(json!({
        "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
        "document": document,
        "headerEntries": package.header_entries.unwrap_or_default(),
        "relationshipEntries": package.relationship_entries,
        "options": {"updateModifiedDate": false},
        "paragraphIds": {"patchedParts": patched_parts(&plan), "splicedParts": [{
            "part": part.part, "sha256": part.sha256,
            "paragraphs": [0, 1, 2, 3], "changed": [1],
            "paragraphPatches": part.paragraph_patches,
            "legacyParagraphs": part.legacy_paragraphs
        }]}
    }))
    .unwrap();
    let (saved, warnings) = write_docx_s13_with_warnings(request, bytes).unwrap();
    assert_eq!(
        warnings,
        ["DOCX_MINIMAL_PATCH replace counts {\"restyle\":1}"]
    );
    let saved_parts = ooxml_opc::unzip_parts(&saved).unwrap();
    for (name, original) in ooxml_opc::unzip_parts(bytes).unwrap() {
        let output = &saved_parts
            .iter()
            .find(|(path, _)| path == &name)
            .unwrap()
            .1;
        if name == "word/document.xml" {
            let output = std::str::from_utf8(output).unwrap();
            for neighbour in RESTYLE_NEIGHBOURS {
                assert!(output.contains(neighbour), "{output}");
            }
        } else {
            assert_eq!(output, &original, "{name}");
        }
    }
}

fn assert_paragraph_restyle(content: &str, a: &str, b: &str) {
    let (doc, bytes, styles) = restyle_source(content, a, b);
    let para_id = doc.paragraphs("body").unwrap()[1].para_id.clone();
    doc.restyle_paragraphs(&ctx(), &ParaSelector::One(para_id), "B", &styles)
        .unwrap();
    assert_restyle_replace(&doc, &bytes, |paragraph| {
        paragraph["formatting"]["styleId"] = json!("B");
    });
}

#[test]
fn plain_restyle_with_only_an_inherited_border_has_style_only_deltas() {
    let (doc, _, _) = restyle_source(
        "<w:pPr><w:pStyle w:val=\"A\"/></w:pPr><w:r><w:t>x</w:t></w:r>",
        "",
        "<w:pPr><w:pBdr><w:bottom w:val=\"single\" w:sz=\"8\"/></w:pBdr></w:pPr>",
    );
    doc.apply_edits(
        &EditRequest {
            expect_version: doc.version(),
            source: EditSource::Host,
            history: EditHistory::Separate,
            steps: vec![EditStep::new(EditOperation::SetParagraphStyle {
                target: ParagraphTarget {
                    story: "body".to_owned(),
                    para_id: "00000001".to_owned(),
                },
                style_id: "B".to_owned(),
            })],
        },
        &UndoSession::new(),
    )
    .unwrap()
    .unwrap();
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    assert!(part.legacy_paragraphs.is_empty());
    assert_eq!(part.paragraph_patches.len(), 1);
    let patch = &part.paragraph_patches[0];
    assert_eq!(patch.para_deltas.len(), 1);
    assert_eq!(patch.para_deltas[0].path, ["pStyle"]);
    assert!(patch.text_edits.is_empty());
    assert!(patch.run_edits.is_empty());
    assert!(!patch.seed.properties.contains_key("borders"));
    assert!(patch.para_inherit.contains_key("borders"));
}

#[test]
fn plain_restyle_with_an_unwritable_property_delta_replaces() {
    let (doc, bytes, styles) = restyle_source(
        "<w:pPr><w:pStyle w:val=\"A\"/></w:pPr><w:r><w:t>x</w:t></w:r>",
        "",
        "",
    );
    doc.restyle_paragraphs(
        &ctx(),
        &ParaSelector::One("00000001".to_owned()),
        "B",
        &styles,
    )
    .unwrap();
    doc.set_paragraph_attr(
        "00000001",
        "shading",
        serde_json::from_value(json!({"fill": {"rgb": "112233"}})).unwrap(),
    )
    .unwrap();
    assert_restyle_replace(&doc, &bytes, |paragraph| {
        paragraph["formatting"] = json!({"styleId": "B", "shading": {"fill": {"rgb": "112233"}}});
    });
}

#[test]
fn plain_restyle_saves_style_properties_as_inherited() {
    let style = concat!(
        "<w:pPr><w:keepNext/>",
        "<w:pBdr><w:bottom w:val=\"single\" w:sz=\"8\" w:color=\"112233\"/></w:pBdr>",
        "<w:spacing w:before=\"240\" w:after=\"80\" w:line=\"276\" w:lineRule=\"auto\"/>",
        "<w:ind w:left=\"720\"/></w:pPr><w:rPr><w:b/><w:sz w:val=\"32\"/></w:rPr>",
    );
    for (properties, run_properties) in [
        ("", ""),
        ("<w:pPr><w:pStyle w:val=\"A\"/></w:pPr>", ""),
        (
            concat!(
                "<w:pPr><w:pStyle w:val=\"A\"/>",
                "<w:spacing w:before=\"10\" w:after=\"160\" w:line=\"259\" w:lineRule=\"auto\"/>",
                "<w:ind w:left=\"1440\"/></w:pPr>",
            ),
            "",
        ),
        ("", "<w:rPr><w:lang w:val=\"de-DE\"/></w:rPr>"),
    ] {
        let run = format!("<w:r>{run_properties}<w:t>Other</w:t></w:r>");
        let content = format!("{properties}{run}");
        let (doc, bytes, _) = restyle_source(&content, "", style);
        doc.apply_edits(
            &EditRequest {
                expect_version: doc.version(),
                source: EditSource::Host,
                history: EditHistory::Separate,
                steps: vec![EditStep::new(EditOperation::SetParagraphStyle {
                    target: ParagraphTarget {
                        story: "body".to_owned(),
                        para_id: "00000001".to_owned(),
                    },
                    style_id: "B".to_owned(),
                })],
            },
            &UndoSession::new(),
        )
        .unwrap()
        .unwrap();
        let assert_inherited =
            |doc: &EditingDoc, color: &str, before: f64, left: f64, size: f64| {
                let paragraphs = doc.paragraphs("body").unwrap();
                let attrs = &paragraphs[1].properties;
                assert_eq!(attrs.get("spaceBefore"), Some(&Any::Number(before)));
                assert_eq!(attrs.get("spaceAfter"), Some(&Any::Number(80.0)));
                assert_eq!(attrs.get("indentLeft"), Some(&Any::Number(left)));
                let defaults =
                    serde_json::to_value(attrs.get("defaultTextFormatting").unwrap()).unwrap();
                assert_eq!(defaults["fontSize"].as_f64(), Some(size));
                let borders = serde_json::to_value(attrs.get("borders").unwrap()).unwrap();
                assert_eq!(borders["bottom"]["color"]["rgb"], json!(color));
                let Some(Any::Map(direct)) = attrs.get("_originalFormatting") else {
                    panic!("missing direct formatting");
                };
                assert_eq!(direct.get("styleId"), Some(&Any::from("B")));
                for key in [
                    "borders",
                    "spaceBefore",
                    "spaceAfter",
                    "lineSpacing",
                    "indentLeft",
                    "keepNext",
                    "runProperties",
                ] {
                    assert!(!direct.contains_key(key), "{key}");
                }
            };
        assert_inherited(&doc, "112233", 240.0, 720.0, 32.0);
        let plan = doc.paragraph_save_plan();
        let part = plan
            .spliced_parts
            .iter()
            .find(|part| part.part == "word/document.xml")
            .unwrap();
        if !properties.contains("w:spacing") && run_properties.is_empty() {
            assert!(part.legacy_paragraphs.is_empty());
            assert_eq!(part.paragraph_patches.len(), 1);
            assert_eq!(part.paragraph_patches[0].para_deltas.len(), 1);
            assert_eq!(part.paragraph_patches[0].para_deltas[0].path, ["pStyle"]);
        } else {
            assert!(part.paragraph_patches.is_empty());
            assert_eq!(part.legacy_paragraphs.len(), 1);
        }
        let package = docx_parse::parse_docx_s9_wire(
            &bytes,
            docx_parse::S9ParseOptions {
                source_ordinals: true,
                ..Default::default()
            },
        )
        .unwrap()
        .document
        .package;
        let document = save_document(&package.document, |document| {
            document["content"][1]["formatting"] = json!({"styleId": "B"});
        });
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
            "document": document,
            "headerEntries": package.header_entries.unwrap_or_default(),
            "relationshipEntries": package.relationship_entries,
            "options": {"updateModifiedDate": false},
            "paragraphIds": {"patchedParts": patched_parts(&plan), "splicedParts": [{
                "part": part.part, "sha256": part.sha256,
                "paragraphs": [0, 1, 2, 3], "changed": [1],
                "paragraphPatches": part.paragraph_patches,
                "legacyParagraphs": part.legacy_paragraphs
            }]}
        }))
        .unwrap();
        let (saved, warnings) = write_docx_s13_with_warnings(request, &bytes).unwrap();
        if !properties.contains("w:spacing") && run_properties.is_empty() {
            assert!(warnings.is_empty(), "{warnings:?}");
        }
        let mut saved_parts = ooxml_opc::unzip_parts(&saved).unwrap();
        for (name, original) in ooxml_opc::unzip_parts(&bytes).unwrap() {
            let output = &saved_parts
                .iter()
                .find(|(path, _)| path == &name)
                .unwrap()
                .1;
            if name == "word/document.xml" {
                let expected = std::str::from_utf8(&original).unwrap().replace(
                    &content,
                    &format!("<w:pPr><w:pStyle w:val=\"B\"/></w:pPr>{run}"),
                );
                assert_eq!(std::str::from_utf8(output).unwrap(), expected);
            } else {
                assert_eq!(output, &original, "{name}");
            }
        }
        let reopened = EditingDoc::new(72);
        seed_from_docx(&reopened, &saved).unwrap();
        assert_inherited(&reopened, "112233", 240.0, 720.0, 32.0);
        assert_eq!(
            reopened.paragraphs("body").unwrap()[1]
                .properties
                .get("keepNext"),
            Some(&Any::Bool(true))
        );
        let (_, styles) = saved_parts
            .iter_mut()
            .find(|(name, _)| name == "word/styles.xml")
            .unwrap();
        *styles = std::str::from_utf8(styles)
            .unwrap()
            .replace("112233", "445566")
            .replace("w:before=\"240\"", "w:before=\"480\"")
            .replace("w:left=\"720\"", "w:left=\"1440\"")
            .replace("<w:keepNext/>", "")
            .replace("<w:sz w:val=\"32\"/>", "<w:sz w:val=\"40\"/>")
            .into_bytes();
        let updated = EditingDoc::new(73);
        seed_from_docx(&updated, &ooxml_opc::rezip_parts(&saved_parts).unwrap()).unwrap();
        assert_inherited(&updated, "445566", 480.0, 1440.0, 40.0);
        assert_ne!(
            updated.paragraphs("body").unwrap()[1]
                .properties
                .get("keepNext"),
            Some(&Any::Bool(true))
        );
    }
}

#[test]
fn plain_restyle_adds_and_removes_inherited_property_objects() {
    for defaults in ["<w:docDefaults><w:pPrDefault/></w:docDefaults>", ""] {
        check_inherited_property_objects(defaults);
    }
}

fn check_inherited_property_objects(defaults: &str) {
    let bordered = concat!(
        "<w:pPr><w:keepNext/>",
        "<w:pBdr><w:top w:val=\"single\" w:sz=\"4\"/>",
        "<w:bottom w:val=\"single\" w:sz=\"8\" w:color=\"112233\"/></w:pBdr>",
        "<w:spacing w:before=\"240\" w:after=\"80\"/>",
        "<w:ind w:left=\"720\"/></w:pPr>",
        "<w:rPr><w:color w:val=\"112233\"/><w:sz w:val=\"32\"/></w:rPr>",
    );
    let top_only = "<w:pPr><w:pBdr><w:top w:val=\"single\" w:sz=\"4\"/></w:pBdr></w:pPr>";
    let content = "<w:pPr><w:pStyle w:val=\"A\"/></w:pPr><w:r><w:t>Other</w:t></w:r>";
    for (previous, next) in [
        (bordered, ""),
        ("", bordered),
        (bordered, top_only),
        (top_only, bordered),
    ] {
        let (doc, bytes, styles) = restyle_source_with_defaults(content, previous, next, defaults);
        doc.restyle_paragraphs(
            &ctx(),
            &ParaSelector::One("00000001".to_owned()),
            "B",
            &styles,
        )
        .unwrap();
        let plan = doc.paragraph_save_plan();
        let part = plan
            .spliced_parts
            .iter()
            .find(|part| part.part == "word/document.xml")
            .unwrap();
        assert!(part.legacy_paragraphs.is_empty());
        assert_eq!(part.paragraph_patches.len(), 1);
        assert_eq!(part.paragraph_patches[0].para_deltas.len(), 1);
        assert_eq!(part.paragraph_patches[0].para_deltas[0].path, ["pStyle"]);
        let package = docx_parse::parse_docx_s9_wire(
            &bytes,
            docx_parse::S9ParseOptions {
                source_ordinals: true,
                ..Default::default()
            },
        )
        .unwrap()
        .document
        .package;
        let document = save_document(&package.document, |document| {
            document["content"][1]["formatting"] = json!({"styleId": "B"});
        });
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
            "document": document,
            "headerEntries": package.header_entries.unwrap_or_default(),
            "relationshipEntries": package.relationship_entries,
            "options": {"updateModifiedDate": false},
            "paragraphIds": {"patchedParts": patched_parts(&plan), "splicedParts": [{
                "part": part.part, "sha256": part.sha256,
                "paragraphs": [0, 1, 2, 3], "changed": [1],
                "paragraphPatches": part.paragraph_patches,
                "legacyParagraphs": part.legacy_paragraphs
            }]}
        }))
        .unwrap();
        let (saved, warnings) = write_docx_s13_with_warnings(request, &bytes).unwrap();
        assert!(warnings.is_empty(), "{warnings:?}");
        let saved_parts = ooxml_opc::unzip_parts(&saved).unwrap();
        for (name, original) in ooxml_opc::unzip_parts(&bytes).unwrap() {
            let output = &saved_parts
                .iter()
                .find(|(path, _)| path == &name)
                .unwrap()
                .1;
            if name == "word/document.xml" {
                assert_eq!(
                    std::str::from_utf8(output).unwrap(),
                    std::str::from_utf8(&original)
                        .unwrap()
                        .replace("w:val=\"A\"", "w:val=\"B\"")
                );
            } else {
                assert_eq!(output, &original, "{name}");
            }
        }
        let reopened = EditingDoc::new(72);
        seed_from_docx(&reopened, &saved).unwrap();
        let paragraphs = reopened.paragraphs("body").unwrap();
        let properties = &paragraphs[1].properties;
        let original = serde_json::to_value(properties.get("_originalFormatting")).unwrap();
        assert_eq!(original, json!({"styleId": "B"}));
        if next.is_empty() {
            for key in ["borders", "spaceBefore", "indentLeft", "keepNext"] {
                assert!(!properties.contains_key(key), "{key}");
            }
            if defaults.is_empty() {
                assert_eq!(properties.get("spaceAfter"), Some(&Any::Number(160.0)));
                assert_eq!(properties.get("lineSpacing"), Some(&Any::Number(278.0)));
                assert_eq!(properties.get("lineSpacingRule"), Some(&Any::from("auto")));
            } else {
                assert!(!properties.contains_key("spaceAfter"));
            }
        } else {
            let borders = serde_json::to_value(properties.get("borders")).unwrap();
            assert_eq!(borders["top"]["size"].as_f64(), Some(4.0));
            assert_eq!(borders.get("bottom").is_some(), next == bordered);
        }
    }
}

#[test]
fn restyle_complex_script_toggles_replace() {
    for toggle in ["bCs", "iCs"] {
        assert_paragraph_restyle(
            &format!(
                "<w:pPr><w:pStyle w:val=\"A\"/></w:pPr>\
                 <w:r><w:rPr><w:{toggle}/></w:rPr><w:t>x</w:t></w:r>"
            ),
            &format!("<w:rPr><w:{toggle}/></w:rPr>"),
            &format!("<w:rPr><w:{toggle} w:val=\"0\"/></w:rPr>"),
        );
    }
}

#[test]
fn restyle_paragraph_mark_font_slots_replace() {
    assert_paragraph_restyle(
        concat!(
            "<w:pPr><w:pStyle w:val=\"A\"/><w:rPr>",
            "<w:rFonts w:ascii=\"Courier New\"/></w:rPr></w:pPr>",
        ),
        "<w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/></w:rPr>",
        concat!(
            "<w:rPr><w:rFonts w:ascii=\"Times New Roman\" ",
            "w:hAnsi=\"Times New Roman\"/></w:rPr>",
        ),
    );
}

#[test]
fn restyle_shading_under_new_highlight_replaces() {
    assert_paragraph_restyle(
        concat!(
            "<w:pPr><w:pStyle w:val=\"A\"/></w:pPr>",
            "<w:r><w:rPr><w:shd w:val=\"clear\" w:fill=\"FF0000\"/>",
            "</w:rPr><w:t>x</w:t></w:r>",
        ),
        "",
        "<w:rPr><w:highlight w:val=\"yellow\"/></w:rPr>",
    );
}

#[test]
fn restyle_unsupported_paragraph_inheritance_replaces() {
    assert_paragraph_restyle(
        "<w:pPr><w:pStyle w:val=\"A\"/></w:pPr><w:r><w:t>x</w:t></w:r>",
        "",
        "<w:pPr><w:bidi/></w:pPr>",
    );
}

#[test]
fn plain_restyle_with_unmodelled_paragraph_properties_replaces() {
    let content = "<w:pPr><w:pStyle w:val=\"A\"/></w:pPr><w:r><w:t>x</w:t></w:r>";
    for property in [
        "<w:pPr><w:bidi/></w:pPr>",
        "<w:pPr><w:textDirection w:val=\"tbRl\"/></w:pPr>",
        "<w:pPr><w:suppressAutoHyphens/></w:pPr>",
        "<w:pPr><w:framePr w:w=\"1440\" w:h=\"720\"/></w:pPr>",
        "<w:pPr><w:snapToGrid/></w:pPr>",
    ] {
        for (previous, next) in [(property, ""), ("", property), (property, property)] {
            assert_paragraph_restyle(content, previous, next);
        }
    }
}

#[test]
fn plain_restyle_with_unmodelled_inherited_style_properties_replaces() {
    let content = "<w:pPr><w:pStyle w:val=\"A\"/></w:pPr><w:r><w:t>x</w:t></w:r>";
    for defaults in [false, true] {
        let (_, bytes, _) = restyle_source(
            content,
            "",
            if defaults {
                ""
            } else {
                "<w:basedOn w:val=\"Parent\"/>"
            },
        );
        let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
        let (_, styles) = parts
            .iter_mut()
            .find(|(name, _)| name == "word/styles.xml")
            .unwrap();
        let inherited = if defaults {
            concat!(
                "<w:docDefaults><w:pPrDefault><w:pPr><w:textDirection w:val=\"tbRl\"/>",
                "</w:pPr></w:pPrDefault></w:docDefaults>",
            )
        } else {
            concat!(
                "<w:style w:type=\"paragraph\" w:styleId=\"Parent\"><w:name w:val=\"Parent\"/>",
                "<w:pPr><w:textDirection w:val=\"tbRl\"/></w:pPr></w:style>",
            )
        };
        *styles = std::str::from_utf8(styles)
            .unwrap()
            .replace("</w:styles>", &format!("{inherited}</w:styles>"))
            .into_bytes();
        let styles = StyleResolver::from_parts(&parts).unwrap();
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let doc = EditingDoc::new(71);
        seed_from_docx(&doc, &bytes).unwrap();
        doc.restyle_paragraphs(
            &ctx(),
            &ParaSelector::One("00000001".to_owned()),
            "B",
            &styles,
        )
        .unwrap();
        assert_restyle_replace(&doc, &bytes, |paragraph| {
            paragraph["formatting"]["styleId"] = json!("B");
        });
    }
}

#[test]
fn restyle_retained_single_strike_replaces() {
    assert_paragraph_restyle(
        concat!(
            "<w:pPr><w:pStyle w:val=\"A\"/></w:pPr>",
            "<w:r><w:rPr><w:dstrike w:val=\"0\"/><w:noProof/></w:rPr>",
            "<w:t>x</w:t></w:r>",
        ),
        "<w:rPr><w:dstrike/></w:rPr>",
        "<w:rPr><w:strike/></w:rPr>",
    );
}

#[test]
fn numbering_change_replaces() {
    let (doc, bytes, _) = restyle_source("<w:r><w:t>x</w:t></w:r>", "", "");
    let para_id = doc.paragraphs("body").unwrap()[1].para_id.clone();
    doc.set_paragraph_attr(
        &para_id,
        "numPr",
        Any::Map(Arc::new(std::collections::HashMap::from([
            ("numId".to_owned(), Any::Number(4.0)),
            ("ilvl".to_owned(), Any::Number(2.0)),
        ]))),
    )
    .unwrap();
    assert_restyle_replace(&doc, &bytes, |paragraph| {
        paragraph["formatting"] = json!({"numPr": {"numId": 4, "ilvl": 2}});
    });
}

#[test]
fn run_style_only_change_replaces() {
    let (doc, bytes, _) = restyle_source("<w:r><w:t>x</w:t></w:r>", "", "");
    let style = Any::Map(Arc::new(std::collections::HashMap::from([(
        "styleId".to_owned(),
        Any::from("C"),
    )])));
    format(
        &doc,
        7,
        8,
        InlineFormatDelta {
            other: BTreeMap::from([("runStyle".to_owned(), Some(style))]),
            ..Default::default()
        },
    );
    assert_restyle_replace(&doc, &bytes, |paragraph| {
        paragraph["content"][0]["formatting"] = json!({"styleId": "C"});
    });
}

#[test]
fn numbered_restyle_after_repeated_prefix_insertion_keeps_run_xml() {
    for direct in [false, true] {
        let formatting = if direct {
            r#"<w:rPr><w:rFonts w:cstheme="minorHAnsi"/><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>"#
        } else {
            ""
        };
        let content = format!(
            r#"<w:pPr><w:pStyle w:val="Normal"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr><w:rPr><w:rFonts w:cstheme="minorHAnsi"/><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:pPr><w:r w:rsidRPr="0092171E">{formatting}<w:t>Some heading</w:t></w:r>"#
        );
        let doc = open(&content);
        doc.insert_text(
            &ctx(),
            Position::new("body", 0),
            "Some ",
            FormatPolicy::Inherit,
        )
        .unwrap();
        doc.apply_edits(
            &EditRequest {
                expect_version: doc.version(),
                source: EditSource::Host,
                history: EditHistory::Separate,
                steps: vec![EditStep::new(EditOperation::SetParagraphStyle {
                    target: ParagraphTarget {
                        story: "body".to_owned(),
                        para_id: "00000001".to_owned(),
                    },
                    style_id: "Strong".to_owned(),
                })],
            },
            &UndoSession::new(),
        )
        .unwrap()
        .unwrap();
        let plan = patch(&doc);
        assert_eq!(plan.text_edits.len(), 1);
        assert_eq!((plan.text_edits[0].from, plan.text_edits[0].to), (0, 0));
        let (xml, warnings) = save_paragraph(&doc, &content, |paragraph| {
            paragraph["formatting"]["styleId"] = json!("Strong");
            paragraph["content"][0]["content"][0]["text"] = json!("Some Some heading");
        });
        assert!(warnings.is_empty(), "{warnings:?}");
        assert!(
            xml.contains(
                &content
                    .replace("Some heading", "Some Some heading")
                    .replace("w:val=\"Normal\"", "w:val=\"Strong\"")
            )
        );
    }
}

#[test]
fn paragraph_style_change_replaces() {
    // Only the model reads the unpreserved space, which does not hide the reason.
    for text in ["abc", "abc "] {
        let doc = open(&format!(
            r#"<w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>{text}</w:t></w:r>"#,
        ));
        let para_id = doc.paragraphs("body").unwrap()[0].para_id.clone();
        doc.apply_edits(
            &EditRequest {
                expect_version: doc.version(),
                source: EditSource::Host,
                history: EditHistory::Separate,
                steps: vec![EditStep::new(EditOperation::SetParagraphStyle {
                    target: ParagraphTarget {
                        story: "body".to_owned(),
                        para_id,
                    },
                    style_id: "Strong".to_owned(),
                })],
            },
            &UndoSession::new(),
        )
        .unwrap()
        .unwrap();
        assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "restyle:");
    }
}

fn assert_legacy(doc: &EditingDoc, code: PatchErrorCode, prefix: &str) {
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    assert_eq!(part.changed, vec![0]);
    assert!(part.paragraph_patches.is_empty());
    assert_eq!(part.legacy_paragraphs.len(), 1);
    assert_eq!(part.legacy_paragraphs[0].ordinal, 0);
    assert_eq!(part.legacy_paragraphs[0].code, code);
    assert!(part.legacy_paragraphs[0].detail.starts_with(prefix));
}

fn assert_ambiguous(doc: &EditingDoc, detail: &str) {
    assert_ambiguous_at(doc, 0, detail);
}

fn assert_ambiguous_at(doc: &EditingDoc, ordinal: u32, detail: &str) {
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    assert_eq!(part.changed, vec![ordinal]);
    assert!(part.paragraph_patches.is_empty());
    assert_eq!(part.legacy_paragraphs.len(), 1);
    assert_eq!(part.legacy_paragraphs[0].ordinal, ordinal);
    assert_eq!(
        part.legacy_paragraphs[0].code,
        PatchErrorCode::AmbiguousAlignment
    );
    assert_eq!(part.legacy_paragraphs[0].detail, detail);
}

#[test]
fn empty_seeded_font_family_checks_changed_leaves() {
    for (key, value) in [("hint", "cs"), ("ascii", "Serif")] {
        let doc = open(r#"<w:r><w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr><w:t>abc</w:t></w:r>"#);
        let slots = Any::Map(Arc::new(std::collections::HashMap::from([(
            key.to_owned(),
            Any::from(value),
        )])));
        format(
            &doc,
            0,
            3,
            InlineFormatDelta {
                other: BTreeMap::from([("fontFamily".to_owned(), Some(slots))]),
                ..Default::default()
            },
        );
        if key == "hint" {
            assert_legacy(&doc, PatchErrorCode::UnsupportedKey, "key:fontFamily.hint");
        } else {
            let patch = patch(&doc);
            assert_eq!(
                serde_json::to_value(&patch.run_edits).unwrap(),
                json!([{
                    "from": 0, "to": 3,
                    "deltas": [{
                        "path": ["fontFamily"],
                        "before": { "state": "present", "value": {} },
                        "after": { "state": "present", "value": { "ascii": "Serif" } }
                    }],
                    "target": { "fontFamily": { "ascii": "Serif" } }, "inherit": {}
                }])
            );
        }
    }
}

#[test]
fn unknown_other_key_is_legacy() {
    let doc = open(&text("abc"));
    format(
        &doc,
        0,
        3,
        InlineFormatDelta {
            other: BTreeMap::from([("unknown".to_owned(), Some(Any::Bool(true)))]),
            ..Default::default()
        },
    );
    assert_legacy(&doc, PatchErrorCode::UnsupportedKey, "key:unknown");
}

#[test]
fn text_replaced_before_a_simple_field_patches() {
    let content = r#"<w:r><w:t>abc</w:t></w:r><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>"#;
    let doc = open(content);
    replace(&doc, 0, 1, "X");
    let (saved, warnings) = save_paragraph(&doc, content, |_| {});
    assert!(warnings.is_empty(), "{warnings:?}");
    assert!(
        saved.contains(&content.replace(">abc<", ">Xbc<")),
        "{saved}"
    );
}

const PAGE_REFERENCE: &str = concat!(
    r#"<w:r w:rsidR="00112233"><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>"#,
    r#"<w:r><w:instrText xml:space="preserve"> PAGEREF _Toc1 \h </w:instrText></w:r>"#,
    r#"<w:r><w:rPr><w:webHidden/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>"#,
    r#"<w:r><w:rPr><w:noProof/><w:webHidden/></w:rPr><w:t>2</w:t></w:r>"#,
    r#"<w:r><w:rPr><w:webHidden/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>"#,
);

const PROJECTED_FIELD: &str = concat!(
    r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
    r#"<w:hyperlink w:anchor="top"><w:r><w:t>HYPERLINK</w:t></w:r></w:hyperlink>"#,
    r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
    r#"<w:hyperlink w:anchor="top"><w:r><w:t>link</w:t></w:r></w:hyperlink>"#,
    r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
);

fn text_around_page_reference() -> String {
    format!(
        r#"<w:r><w:rPr><w:noProof/></w:rPr><w:t>abc</w:t></w:r>{PAGE_REFERENCE}<w:r><w:rPr><w:noProof/></w:rPr><w:t>def</w:t></w:r>"#
    )
}

fn assert_typing_beside_a_field_patches(content: &str, at: u32, before: &str, after: &str) {
    let doc = open(content);
    doc.insert_text(
        &ctx(),
        Position::new("body", at),
        "X",
        FormatPolicy::Inherit,
    )
    .unwrap();
    assert_insertion_patch(&doc, at);
    let (saved, warnings) = save_paragraph(&doc, content, |_| {});
    assert!(warnings.is_empty(), "{warnings:?}");
    let expected = format!("{}</w:p>", content.replacen(before, after, 1));
    assert!(saved.contains(&expected), "{saved}");
}

#[test]
fn typing_before_a_complex_field_patches_and_keeps_the_field_bytes() {
    assert_typing_beside_a_field_patches(
        &text_around_page_reference(),
        1,
        "<w:t>abc</w:t>",
        "<w:t>aXbc</w:t>",
    );
}

#[test]
fn typing_after_a_complex_field_patches_and_keeps_the_field_bytes() {
    assert_typing_beside_a_field_patches(
        &text_around_page_reference(),
        5,
        "<w:t>def</w:t>",
        "<w:t>dXef</w:t>",
    );
}

#[test]
fn typing_at_either_edge_of_a_field_patches_and_keeps_the_field_bytes() {
    const SIMPLE: &str = r#"<w:fldSimple w:instr="PAGE"><w:r><w:rPr><w:noProof/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>"#;
    for field in [PAGE_REFERENCE, SIMPLE] {
        let content = text_around_page_reference().replace(PAGE_REFERENCE, field);
        for (at, after) in [
            (1, content.replace(">abc<", ">aXbc<")),
            (3, content.replace(">abc<", ">abcX<")),
            (
                4,
                content.replace(field, &format!("{field}<w:r><w:t>X</w:t></w:r>")),
            ),
        ] {
            assert_typing_beside_a_field_patches(&content, at, &content, &after);
        }
    }
}

#[test]
fn typing_at_a_field_that_shares_a_run_with_text_is_written_from_the_model() {
    let content = PAGE_REFERENCE.replace(
        r#"w:fldCharType="end"/>"#,
        r#"w:fldCharType="end"/><w:t>abc</w:t>"#,
    );
    let doc = open(&content);
    doc.insert_text(&ctx(), Position::new("body", 1), "X", FormatPolicy::Inherit)
        .unwrap();
    let (_, warnings) = save_paragraph(&doc, &content, |_| {});
    assert_eq!(
        warnings,
        ["DOCX_MINIMAL_PATCH replace counts {\"ambiguous\":1}"]
    );
}

#[test]
fn typing_at_a_bookmark_beside_a_complex_field_is_legacy_as_a_field() {
    let doc = open(&format!(
        r#"<w:bookmarkStart w:id="1" w:name="mark"/><w:r><w:t>abc</w:t></w:r><w:bookmarkEnd w:id="1"/><w:r><w:t>de</w:t></w:r>{PAGE_REFERENCE}"#
    ));
    doc.insert_text(&ctx(), Position::new("body", 3), "X", FormatPolicy::Inherit)
        .unwrap();
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "field:");
}

#[test]
fn an_edit_across_a_complex_field_boundary_is_legacy() {
    let doc = open(&text_around_page_reference());
    replace(&doc, 2, 5, "X");
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "field:");
}

#[test]
fn deleting_a_complex_field_is_legacy() {
    let doc = open(&text_around_page_reference());
    doc.delete_range(&ctx(), StoryRange::new("body", 3, 4))
        .unwrap();
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "field:");
}

#[test]
fn an_edit_inside_projected_field_code_is_legacy() {
    let doc = open(&format!("{}{PROJECTED_FIELD}", text("abc")));
    replace(&doc, 5, 6, "X");
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "field:");
}

#[test]
fn an_edit_inside_projected_field_result_text_is_legacy() {
    let doc = open(&format!("{}{PROJECTED_FIELD}", text("abc")));
    replace(&doc, 13, 14, "X");
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "field:");
}

#[test]
fn typing_beside_a_field_with_projected_code_is_legacy() {
    let doc = open(&format!("{}{PROJECTED_FIELD}", text("abc")));
    doc.insert_text(&ctx(), Position::new("body", 1), "X", FormatPolicy::Inherit)
        .unwrap();
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "field:");
}

#[test]
fn typing_beside_a_field_continued_in_the_next_paragraph_is_legacy() {
    let doc = open(concat!(
        r#"<w:r><w:t>abc</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
        r#"<w:r><w:instrText xml:space="preserve"> TOC \o "1-3" </w:instrText></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>entry</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="00000003"><w:r><w:t>more</w:t></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
    ));
    doc.insert_text(&ctx(), Position::new("body", 1), "X", FormatPolicy::Inherit)
        .unwrap();
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "field:");
}

fn assert_field_result_kept(saved: &str, result: &str, fields: usize) {
    assert!(saved.contains(&format!(">{result}</w:t>")), "{saved}");
    for kind in ["begin", "separate", "end"] {
        let char_type = format!(r#"w:fldCharType="{kind}""#);
        assert_eq!(saved.matches(&char_type).count(), fields, "{saved}");
    }
}

#[test]
fn typing_outside_a_nested_field_keeps_both_fields() {
    let content = concat!(
        r#"<w:r><w:t>abc</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
        r#"<w:r><w:instrText xml:space="preserve"> QUOTE </w:instrText></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
        r#"<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>def</w:t></w:r>"#,
    );
    let doc = open(content);
    doc.insert_text(&ctx(), Position::new("body", 1), "X", FormatPolicy::Inherit)
        .unwrap();
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    let planned = !part.paragraph_patches.is_empty();
    if !planned {
        assert!(part.legacy_paragraphs[0].detail.starts_with("field:"));
    }
    let (saved, warnings) = save_paragraph(&doc, content, |_| {});
    if warnings.is_empty() {
        assert!(planned);
        let expected = content.replacen("<w:t>abc</w:t>", "<w:t>aXbc</w:t>", 1);
        assert!(saved.contains(&format!("{expected}</w:p>")), "{saved}");
    } else {
        assert!(
            warnings
                .iter()
                .any(|warning| warning.contains("\"field\":1")),
            "{warnings:?}"
        );
    }
    assert_field_result_kept(&saved, "7", 2);
}

#[test]
fn reopening_after_typing_beside_a_nested_field_preserves_its_instruction_and_cached_runs() {
    let content = concat!(
        r#"<w:r><w:t>abc</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
        r#"<w:r><w:instrText xml:space="preserve"> QUOTE </w:instrText></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
        r#"<w:r><w:instrText xml:space="preserve"> REF Bookmark </w:instrText></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
        r#"<w:r><w:t xml:space="preserve">First </w:t></w:r>"#,
        r#"<w:r><w:rPr><w:b/></w:rPr><w:t>Second</w:t></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
    );
    let field_payload = |doc: &EditingDoc| {
        doc.story_segments("body")
            .unwrap()
            .into_iter()
            .find_map(|segment| match segment.content {
                docx_edit::SegmentContent::OtherEmbed { kind, payload } if kind == "field" => {
                    Some(payload)
                }
                _ => None,
            })
            .unwrap()
    };
    let nested = |payload: &BTreeMap<String, Any>| {
        let Any::String(data) = &payload["fieldData"] else {
            panic!("expected field data");
        };
        let field: serde_json::Value = serde_json::from_str(data).unwrap();
        field["structuredResult"]["inline"][0].clone()
    };
    let bytes = package(content);
    let doc = open(content);
    let before = nested(&field_payload(&doc));
    assert_eq!(before["instruction"], json!("REF Bookmark"));
    assert_eq!(before["fieldResult"].as_array().unwrap().len(), 2);
    doc.insert_text(&ctx(), Position::new("body", 1), "X", FormatPolicy::Inherit)
        .unwrap();
    assert_insertion_patch(&doc, 1);
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    let (saved, warnings) = save_planned_bytes(&plan, Some(part), &bytes, |source| {
        save_document(source, |_| {})
    });
    assert!(warnings.is_empty(), "{warnings:?}");
    let reopened = EditingDoc::new(72);
    seed_from_docx(&reopened, &saved).unwrap();
    assert!(
        reopened.paragraphs("body").unwrap()[0]
            .text
            .contains("aXbc")
    );
    let payload = field_payload(&reopened);
    assert_eq!(payload["instruction"], Any::from("QUOTE"));
    assert_eq!(payload["displayText"], Any::from("First Second"));
    let after = nested(&payload);
    for key in ["instruction", "fieldResult", "structuredResult"] {
        assert_eq!(after[key], before[key]);
    }
}

#[test]
fn repeated_text_deletes_the_recorded_unit() {
    let doc = open(&text("aaaa"));
    doc.delete_range(&ctx(), StoryRange::new("body", 1, 2))
        .unwrap();
    assert_splices(&doc, &[(1, 2, 1, "")]);
}

#[test]
fn a_deletion_beside_a_shared_prefix_removes_only_its_source_run() {
    let doc = open(concat!(
        "<w:r><w:rPr><w:i/><w:noProof/></w:rPr><w:t>a</w:t></w:r><w:r><w:t>a</w:t></w:r>",
        "<w:r><w:t xml:space=\"preserve\"> and </w:t></w:r><w:r><w:t>xx</w:t></w:r>",
    ));
    replace(&doc, 7, 9, "yy");
    doc.delete_range(&ctx(), StoryRange::new("body", 0, 1))
        .unwrap();
    assert_splices(&doc, &[(0, 1, 0, ""), (7, 9, 7, "yy")]);
}

#[test]
fn a_whole_run_anchor_in_inserted_text_keeps_the_three_recorded_spans() {
    let doc = open(concat!(
        "<w:r><w:t>qp</w:t></w:r><w:r><w:rPr><w:noProof/></w:rPr><w:t>BBBB</w:t></w:r>",
        "<w:r><w:rPr><w:bCs/></w:rPr><w:t>MMMyy</w:t></w:r>",
    ));
    replace(&doc, 9, 11, "wyBBBB");
    replace(&doc, 2, 6, "z");
    replace(&doc, 0, 1, "r");
    assert_splices(
        &doc,
        &[(0, 1, 0, "r"), (2, 6, 2, "z"), (9, 11, 9, "wyBBBB")],
    );
}

#[test]
fn one_replacement_across_a_one_character_run_uses_the_first_donor() {
    let doc = open(concat!(
        "<w:r><w:t>aaaa</w:t></w:r><w:r><w:t>-</w:t></w:r>",
        "<w:r><w:rPr><w:b/><w:noProof/></w:rPr><w:t>bbbb</w:t></w:r>",
    ));
    replace(&doc, 0, 9, "a-x");
    assert_splices(&doc, &[(0, 9, 0, "a-x")]);
}

#[test]
fn one_replacement_over_runs_with_unmodelled_properties_keeps_no_middle_donor() {
    let content = concat!(
        r#"<w:r><w:rPr><w:lang w:val="fr-FR"/></w:rPr><w:t>pq</w:t></w:r>"#,
        r#"<w:r><w:rPr><w:noProof/></w:rPr><w:t>MM</w:t></w:r>"#,
        r#"<w:r><w:rPr><w:bCs/></w:rPr><w:t>rs</w:t></w:r>"#,
    );
    let doc = open(content);
    replace(&doc, 0, 6, "r1s2MM34");
    let plan = doc.paragraph_save_plan_from_records();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    assert!(part.legacy_paragraphs.is_empty());
    assert_splices(&doc, &[(0, 6, 0, "r1s2MM34")]);
    let (saved, _) = save_planned(&plan, Some(part), &package(content), |_| {});
    assert!(!saved.contains("<w:noProof/>"), "{saved}");
    assert!(!saved.contains("<w:bCs/>"), "{saved}");
}

#[test]
fn a_shared_edge_across_unmodelled_properties_keeps_the_untouched_run() {
    let untouched = r#"<w:r><w:t xml:space="preserve"> and </w:t></w:r>"#;
    let content = format!(
        "{}{}{untouched}{}",
        r#"<w:r><w:rPr><w:bdr w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:rPr><w:t>a</w:t></w:r>"#,
        r#"<w:r><w:rPr><w:lang w:val="fr-FR"/></w:rPr><w:t>ax</w:t></w:r>"#,
        "<w:r><w:t>pp</w:t></w:r>",
    );
    let doc = open(&content);
    replace(&doc, 8, 10, "qq");
    replace(&doc, 2, 3, "y");
    doc.delete_range(&ctx(), StoryRange::new("body", 0, 1))
        .unwrap();
    let plan = doc.paragraph_save_plan_from_records();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    assert!(part.legacy_paragraphs.is_empty());
    assert_splices(&doc, &[(0, 1, 0, ""), (2, 3, 2, "y"), (8, 10, 8, "qq")]);
    let (saved, _) = save_planned(&plan, Some(part), &package(&content), |_| {});
    assert!(saved.contains(untouched), "{saved}");
    assert!(!saved.contains("<w:bdr "), "{saved}");
    assert!(
        saved.contains(r#"<w:lang w:val="fr-FR"/></w:rPr><w:t>ay</w:t>"#),
        "{saved}"
    );
}

#[test]
fn an_anchor_inside_a_replaced_run_does_not_move_inserted_text() {
    let doc = open(concat!(
        "<w:r><w:t>xxAAA</w:t></w:r><w:r><w:t>!</w:t></w:r>",
        "<w:r><w:rPr><w:noProof/></w:rPr><w:t>y</w:t></w:r>",
    ));
    replace(&doc, 6, 7, "wAAAv");
    replace(&doc, 0, 5, "xz");
    assert_splices(&doc, &[(0, 5, 0, "xz"), (6, 7, 6, "wAAAv")]);
}

#[test]
fn replacements_in_runs_with_unmodeled_source_properties_patch_each_run() {
    for properties in [
        [
            r#"<w:lang w:val="fr-FR"/>"#,
            r#"<w:lang w:val="de-DE" w:eastAsia="ja-JP"/>"#,
            "",
        ],
        [r#"<w:bCs w:val="0"/>"#, "<w:bCs/>", r#"<w:bCs w:val="0"/>"#],
        ["<w:bCs/>", "<w:bCs />", "<w:bCs/>"],
    ] {
        let content: String = ["aaaa", "bbbb", "cccc"]
            .into_iter()
            .zip(properties)
            .map(|(text, properties)| {
                let rpr = if properties.is_empty() {
                    String::new()
                } else {
                    format!("<w:rPr>{properties}</w:rPr>")
                };
                format!("<w:r>{rpr}<w:t>{text}</w:t></w:r>")
            })
            .collect();
        let doc = open(&content);
        replace(&doc, 0, 1, "A");
        replace(&doc, 11, 12, "C");
        let edits: Vec<_> = patch_from_plan(doc.paragraph_save_plan_from_records())
            .text_edits
            .iter()
            .map(|edit| (edit.from, edit.to))
            .collect();
        assert_eq!(edits, [(0, 1), (11, 12)]);
        let (saved, _) = save_recorded_paragraph(&doc, &content);
        let expected = content
            .replacen("<w:t>aaaa</w:t>", "<w:t>Aaaa</w:t>", 1)
            .replacen("<w:t>cccc</w:t>", "<w:t>cccC</w:t>", 1);
        assert!(saved.contains(&format!("{expected}</w:p>")), "{saved}");
    }
}

#[test]
fn several_replacements_keep_untouched_runs_or_take_the_whole_paragraph_path() {
    const SEED: u64 = 0x95c4_7e10_aa2b_631d;
    const CASES: usize = 300;
    let mut state = SEED;
    let random = |state: &mut u64, upper: usize| {
        *state ^= *state << 13;
        *state ^= *state >> 7;
        *state ^= *state << 17;
        (*state >> 32) as usize % upper
    };
    let random_text = |state: &mut u64| -> String {
        let alphabet = b"ab -";
        (0..1 + random(state, 6))
            .map(|_| char::from(alphabet[random(state, alphabet.len())]))
            .collect()
    };
    let properties = [
        "",
        "<w:rPr><w:i/></w:rPr>",
        "<w:rPr><w:b/></w:rPr>",
        "<w:rPr><w:noProof/></w:rPr>",
        "<w:rPr><w:i/><w:noProof/></w:rPr>",
    ];
    let mut completed = 0;
    let mut minimal = 0;
    'cases: for case in 0..CASES {
        let run_count = 3 + random(&mut state, 5);
        let mut original = String::new();
        let runs: Vec<_> = (0..run_count)
            .map(|index| {
                let value = random_text(&mut state);
                let rpr = properties[random(&mut state, properties.len())];
                let xml = format!(
                    r#"<w:r w:rsidR="{index:08X}">{rpr}<w:t xml:space="preserve">{value}</w:t></w:r>"#
                );
                let start = original.len();
                original.push_str(&value);
                (start..original.len(), xml)
            })
            .collect();
        let content: String = runs.iter().map(|(_, xml)| xml.as_str()).collect();
        let (edits, expected) = loop {
            let count = 2 + random(&mut state, (run_count - 2).min(2));
            let mut touched: Vec<_> = (0..run_count).collect();
            for index in 0..count {
                let chosen = index + random(&mut state, run_count - index);
                touched.swap(index, chosen);
            }
            touched.truncate(count);
            touched.sort_unstable();
            let mut edits = Vec::new();
            for index in touched {
                let run = &runs[index].0;
                let start = run.start + random(&mut state, run.len());
                let end = start + 1 + random(&mut state, run.end - start);
                let span = start..end;
                let mut value = random_text(&mut state);
                while value == original[span.clone()] {
                    value = random_text(&mut state);
                }
                edits.push((index, span, value));
            }
            if edits
                .windows(2)
                .any(|pair| pair[0].1.end >= pair[1].1.start)
            {
                continue;
            }
            let mut expected = original.clone();
            for (_, span, value) in edits.iter().rev() {
                expected.replace_range(span.clone(), value);
            }
            if expected != original {
                break (edits, expected);
            }
        };

        let case_info = format!("seed {SEED:#x}, case {case}, edits {edits:?}\n{content}");
        let doc = open(&content);
        for (_, span, value) in edits.iter().rev() {
            if doc
                .replace_range(
                    &ctx(),
                    StoryRange::new("body", span.start as u32, span.end as u32),
                    value,
                )
                .is_err()
            {
                continue 'cases;
            }
        }
        completed += 1;

        let plan = doc.paragraph_save_plan_from_records();
        let part = plan
            .spliced_parts
            .iter()
            .find(|part| part.part == "word/document.xml")
            .unwrap_or_else(|| panic!("missing document save plan\n{case_info}"));
        assert_eq!(part.changed, [0], "{case_info}");
        if let [legacy] = part.legacy_paragraphs.as_slice() {
            assert_eq!(legacy.ordinal, 0, "{case_info}");
            assert!(part.paragraph_patches.is_empty(), "{case_info}");
            continue;
        }
        assert!(part.legacy_paragraphs.is_empty(), "{case_info}");
        assert!(
            matches!(part.paragraph_patches.as_slice(), [patch] if patch.ordinal == 0),
            "missing paragraph patch\n{case_info}"
        );
        let patch = &part.paragraph_patches[0];
        let exact: Vec<_> = edits
            .iter()
            .map(|(_, span, value)| {
                (
                    span.start as u32,
                    span.end as u32,
                    span.start as u32,
                    value.as_str(),
                )
            })
            .collect();
        assert_recorded_or_preserving_base(patch, &content, &exact, &case_info);
        minimal += 1;

        let (saved, _) = save_planned(&plan, Some(part), &package(&content), |_| {});
        for (index, (_, xml)) in runs.iter().enumerate() {
            if edits.iter().all(|(touched, _, _)| *touched != index) {
                assert!(
                    saved.contains(xml.as_str()),
                    "untouched run {index} changed\n{case_info}\nsaved: {saved}"
                );
            }
        }
        let limits = docx_parse::ParseLimits::default();
        let xml = docx_parse::parse_xml(
            saved.as_bytes(),
            "word/document.xml",
            &mut docx_parse::ParseBudget::new(&limits),
        )
        .unwrap_or_else(|error| panic!("cannot parse saved XML: {error:?}\n{case_info}"));
        let paragraph = xml
            .root()
            .and_then(|root| root.child("w", "body"))
            .and_then(|body| body.child("w", "p"))
            .unwrap_or_else(|| panic!("missing saved paragraph\n{case_info}"));
        let saved_text: String = paragraph
            .children_named("w", "r")
            .flat_map(|run| run.children_named("w", "t"))
            .map(|text| text.text_content())
            .collect();
        assert_eq!(saved_text, expected, "{case_info}");
    }
    assert!(
        completed > CASES / 2,
        "seed {SEED:#x}, completed {completed}/{CASES}"
    );
    assert_eq!(
        minimal, completed,
        "seed {SEED:#x}, recordable cases fell back"
    );
}

#[test]
fn ambiguous_replacements_keep_identical_source_run_properties() {
    let properties = r#"<w:rPr><w:lang w:val="fr-FR"/><w:bCs/></w:rPr>"#;
    let content: String = ["aaaa", "bbbb", "cccc"]
        .into_iter()
        .map(|text| format!("<w:r>{properties}<w:t>{text}</w:t></w:r>"))
        .collect();
    let doc = open(&content);
    replace(&doc, 0, 1, "A");
    replace(&doc, 11, 12, "C");
    let patch = patch_from_plan(doc.paragraph_save_plan_from_records());
    let edits: Vec<_> = patch
        .text_edits
        .iter()
        .map(|edit| (edit.from, edit.to, edit.insert[0].text.as_str()))
        .collect();
    assert_eq!(edits, [(0, 1, "A"), (11, 12, "C")]);
}

#[test]
fn ambiguous_replacements_within_one_source_run_keep_other_run_properties() {
    let content = concat!(
        r#"<w:r><w:rPr><w:lang w:val="fr-FR"/></w:rPr><w:t xml:space="preserve">Caption </w:t></w:r>"#,
        r#"<w:r><w:rPr><w:lang w:val="de-DE"/></w:rPr><w:t>tail</w:t></w:r>"#,
    );
    let doc = open(content);
    replace(&doc, 0, 7, "Title");
    let patch = patch(&doc);
    assert_eq!(patch.text_edits.len(), 1);
    assert_eq!((patch.text_edits[0].from, patch.text_edits[0].to), (0, 7));
    assert_eq!(patch.text_edits[0].insert[0].text, "Title");
}

#[test]
fn successive_saves_keep_records_against_the_opening_seed() {
    let content = text("abc");
    let doc = open(&content);
    replace(&doc, 1, 2, "X");
    let first = patch_from_plan(doc.paragraph_save_plan_from_records());
    let (saved, warnings) = save_recorded_paragraph(&doc, &content);
    assert!(warnings.is_empty(), "{warnings:?}");
    assert!(saved.contains(">aXc</w:t>"), "{saved}");
    assert!(
        doc.record_saved_paragraph_ids(&[(first.session_key.clone(), "00000001".to_owned())])
            .is_empty()
    );
    replace(&doc, 2, 3, "Y");
    let second = patch_from_plan(doc.paragraph_save_plan_from_records());
    assert_eq!(first.seed, second.seed);
    assert!(matches!(&second.seed.units[0], UnitV1::Text { text, .. } if text == "abc"));
    assert_splices(&doc, &[(1, 2, 1, "X"), (2, 3, 2, "Y")]);
    let (saved, warnings) = save_recorded_paragraph(&doc, &content);
    assert!(warnings.is_empty(), "{warnings:?}");
    assert!(saved.contains(">aXY</w:t>"), "{saved}");
}

#[test]
fn changed_header_paragraph_gets_a_patch() {
    let doc = open(&text("body"));
    let identity = doc.paragraph_identities();
    let story = identity
        .paragraphs
        .iter()
        .find_map(|identity| match &identity.paragraph {
            ParagraphRef::Session { story, .. } if story != "body" => Some(story.clone()),
            _ => None,
        })
        .unwrap();
    doc.replace_range(&ctx(), StoryRange::new(story, 1, 2), "X")
        .unwrap();
    let plan = doc.paragraph_save_plan();
    let header = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/header1.xml")
        .unwrap();
    assert_eq!(header.changed, vec![0]);
    assert_eq!(header.paragraph_patches.len(), 1);
    assert!(header.legacy_paragraphs.is_empty());
    assert_eq!(header.paragraph_patches[0].text_edits[0].from, 1);
}

#[test]
fn deleting_all_text_keeps_an_empty_target() {
    let doc = open(&text("abc"));
    doc.delete_range(&ctx(), StoryRange::new("body", 0, 3))
        .unwrap();
    assert_text_edit(&doc, 0, 3, "", 0, Vec::new());
    assert!(patch(&doc).text_edits[0].insert.is_empty());
}

#[test]
fn unexplained_carrier_change_is_legacy() {
    let doc = open(&text("abc"));
    let key = doc.paragraphs("body").unwrap()[0].para_id.clone();
    doc.set_paragraph_attr(&key, "_unknownCarrier", Any::Bool(true))
        .unwrap();
    assert_legacy(&doc, PatchErrorCode::UnsupportedKey, "key:_unknownCarrier");
}

#[test]
fn note_atom_is_retained_between_text_edits() {
    let doc = open(
        r#"<w:r><w:t>abc</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:t>def</w:t></w:r>"#,
    );
    replace(&doc, 1, 2, "X");
    let patch = patch(&doc);
    assert_eq!(patch.text_edits[0].from, 1);
    assert!(
        patch.seed.units.iter().any(|unit| {
            matches!(unit, UnitV1::Atom { atom_kind, .. } if atom_kind == "noteRef")
        })
    );
}

#[test]
fn hyperlink_mutation_is_legacy() {
    let doc = open(&text("abc"));
    let link = Any::Map(Arc::new(std::collections::HashMap::from([(
        "href".to_owned(),
        Any::from("#target"),
    )])));
    use yrs::{Map, Out, ReadTxn, Text, Transact};

    let mut txn = doc.yrs_doc().transact_mut();
    let stories = txn.get_map("stories").unwrap();
    let Out::YText(story) = stories.get(&txn, "body").unwrap() else {
        panic!("missing body");
    };
    story.format(
        &mut txn,
        0,
        3,
        [(Arc::from("hyperlink"), link)].into_iter().collect(),
    );
    drop(txn);
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "hyperlink:");
}

#[test]
fn a_direct_toc_hyperlink_size_patches_without_losing_preserved_xml() {
    let content = concat!(
        r#"<w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:hyperlink w:anchor="entry">"#,
        r#"<w:r xmlns:foreign="urn:toc-test" foreign:flag="kept"><w:rPr>"#,
        r#"<w:rStyle w:val="Hyperlink"/><w:noProof/></w:rPr><w:t>Entry</w:t>"#,
        r#"</w:r></w:hyperlink>"#,
    );
    let mut parts = ooxml_opc::unzip_parts(&package(content)).unwrap();
    let (_, styles) = parts
        .iter_mut()
        .find(|(path, _)| path == "word/styles.xml")
        .unwrap();
    *styles = std::str::from_utf8(styles)
        .unwrap()
        .replace(
            "</w:styles>",
            concat!(
                r#"<w:style w:type="paragraph" w:styleId="TOC1">"#,
                r#"<w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style>"#,
                r#"<w:style w:type="character" w:styleId="Hyperlink">"#,
                r#"<w:rPr><w:sz w:val="28"/></w:rPr></w:style></w:styles>"#,
            ),
        )
        .into_bytes();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let doc = EditingDoc::new(71);
    seed_from_docx(&doc, &bytes).unwrap();
    format(
        &doc,
        0,
        5,
        InlineFormatDelta {
            font_size: Patch::Set(16.0),
            ..Default::default()
        },
    );
    assert_eq!(patch(&doc).run_edits.len(), 1);
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    let package = docx_parse::parse_docx_s9_wire(
        &bytes,
        docx_parse::S9ParseOptions {
            source_ordinals: true,
            ..Default::default()
        },
    )
    .unwrap()
    .document
    .package;
    let document = save_document(&package.document, |document| {
        let run = &mut document["content"][0]["content"][0]["children"][0];
        assert_eq!(run["type"], "run");
        run["formatting"]["fontSize"] = json!(32);
        run["formatting"]["fontSizeCs"] = json!(32);
    });
    let request: S13SaveRequest = serde_json::from_value(json!({
        "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
        "document": document,
        "headerEntries": package.header_entries.unwrap_or_default(),
        "relationshipEntries": package.relationship_entries,
        "options": {"updateModifiedDate": false},
        "paragraphIds": {"patchedParts": patched_parts(&plan), "splicedParts": [{
            "part": part.part, "sha256": part.sha256,
            "paragraphs": [0], "changed": part.changed,
            "paragraphPatches": part.paragraph_patches,
            "legacyParagraphs": part.legacy_paragraphs
        }]}
    }))
    .unwrap();
    let (saved, warnings) = write_docx_s13_with_warnings(request, &bytes).unwrap();
    assert!(warnings.is_empty(), "{warnings:?}");
    let (_, xml) = ooxml_opc::unzip_parts(&saved)
        .unwrap()
        .into_iter()
        .find(|(path, _)| path == "word/document.xml")
        .unwrap();
    let xml = String::from_utf8(xml).unwrap();
    assert!(xml.contains("<w:noProof/>"), "{xml}");
    assert!(xml.contains(r#"foreign:flag="kept""#), "{xml}");
    assert!(xml.contains(r#"<w:sz w:val="32"/>"#), "{xml}");
}

#[test]
fn numeric_marks_survive_the_json_transport() {
    let doc = open(&text("abc"));
    format(
        &doc,
        0,
        3,
        InlineFormatDelta {
            font_size: Patch::Set(15.0),
            ..Default::default()
        },
    );
    let patch = patch(&doc);
    let edit = &patch.run_edits[0];
    assert_eq!(
        edit.target.get("fontSize"),
        Some(&json!({ "size": 30, "sizeCs": 30 }))
    );
    assert_eq!(edit.deltas[0].after, SlotV1::Present { value: json!(30) });
}

#[test]
fn edits_strictly_between_bookmarks_keep_the_markers() {
    let source = concat!(
        r#"<w:bookmarkStart w:id="1" w:name="mark"/>"#,
        "<w:r><w:t>abc</w:t></w:r>",
        r#"<w:bookmarkEnd w:id="1"/>"#,
    );
    let doc = open(source);
    replace(&doc, 1, 2, "X");
    assert_text_edit(&doc, 1, 2, "X", 1, target("aXc"));
    let inserted = open(source);
    inserted
        .insert_text(&ctx(), Position::new("body", 1), "!", FormatPolicy::Inherit)
        .unwrap();
    assert_insertion_patch(&inserted, 1);
    let touching = open(source);
    replace(&touching, 0, 1, "X");
    let detail = "ambiguous: mutation or touch";
    assert_legacy(&touching, PatchErrorCode::UnsupportedStructure, detail);
}

#[test]
fn style_change_cannot_hide_a_direct_alignment_removal() {
    let doc = open(&format!(
        r#"<w:pPr><w:jc w:val="right"/></w:pPr>{}"#,
        text("abc")
    ));
    let para_id = doc.paragraphs("body").unwrap()[0].para_id.clone();
    doc.apply_edits(
        &EditRequest {
            expect_version: doc.version(),
            source: EditSource::Host,
            history: EditHistory::Separate,
            steps: vec![EditStep::new(EditOperation::SetParagraphStyle {
                target: ParagraphTarget {
                    story: "body".to_owned(),
                    para_id,
                },
                style_id: "Right".to_owned(),
            })],
        },
        &UndoSession::new(),
    )
    .unwrap()
    .unwrap();
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "restyle:");
}

fn assert_insertion_patch(doc: &EditingDoc, at: u32) {
    let patch = patch(doc);
    assert_eq!(patch.text_edits.len(), 1);
    assert_eq!((patch.text_edits[0].from, patch.text_edits[0].to), (at, at));
}

#[test]
fn insertion_before_bookmarks_patches_with_shifted_offsets() {
    let doc = open(concat!(
        "<w:r><w:t>a</w:t></w:r>",
        r#"<w:bookmarkStart w:id="1" w:name="mark"/>"#,
        "<w:r><w:t>bc</w:t></w:r>",
        r#"<w:bookmarkEnd w:id="1"/>"#,
        "<w:r><w:t>d</w:t></w:r>",
    ));
    doc.insert_text(&ctx(), Position::new("body", 0), "X", FormatPolicy::Inherit)
        .unwrap();
    assert_insertion_patch(&doc, 0);
}

#[test]
fn numbering_leaf_changes_replace() {
    let doc = open(&format!(
        r#"<w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="3"/></w:numPr></w:pPr>{}"#,
        text("abc")
    ));
    let key = doc.paragraphs("body").unwrap()[0].para_id.clone();
    doc.set_paragraph_attr(
        &key,
        "numPr",
        Any::Map(Arc::new(std::collections::HashMap::from([
            ("numId".to_owned(), Any::Number(4.0)),
            ("ilvl".to_owned(), Any::Number(2.0)),
        ]))),
    )
    .unwrap();
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "restyle:");
}

#[test]
fn underline_and_strike_have_exact_scripts_and_hashes() {
    for (key, delta, expected) in [
        (
            "underline",
            InlineFormatDelta {
                underline: Patch::Set(UnderlinePatch {
                    style: Some("double".to_owned()),
                    color: None,
                }),
                ..Default::default()
            },
            json!({ "path": ["underline", "style"],
                "before": { "state": "missing" },
                "after": { "state": "present", "value": "double" } }),
        ),
        (
            "strike",
            InlineFormatDelta {
                strike: Patch::Set(StrikePatch { double: true }),
                ..Default::default()
            },
            json!({ "path": ["strike", "double"],
                "before": { "state": "missing" },
                "after": { "state": "present", "value": true } }),
        ),
    ] {
        let doc = open(&text("abc"));
        format(&doc, 0, 3, delta);
        let patch = patch(&doc);
        let attrs = if key == "underline" {
            json!({ "underline": { "style": "double" } })
        } else {
            json!({ "strike": { "double": true } })
        };
        assert_eq!(
            serde_json::to_value(&patch.run_edits).unwrap(),
            json!([{
                "from": 0, "to": 3, "deltas": [expected], "target": attrs, "inherit": {}
            }])
        );
        let units = vec![UnitV1::Text {
            text: "abc".to_owned(),
            attrs: serde_json::from_value(attrs).unwrap(),
        }];
        let expected_hash = result_sha256(&units, &patch.seed.properties);
        assert_eq!(patch.result_sha256, expected_hash);
    }
}

#[test]
fn hanging_indent_kind_conversion_uses_counted_replace() {
    for (attribute, amount, flag) in [
        ("hanging", "indentFirstLine", "hangingIndent"),
        ("hangingChars", "indentFirstLineChars", "hangingIndentChars"),
    ] {
        let content = format!(
            r#"<w:pPr><w:ind w:{attribute}="100"/></w:pPr>{}"#,
            text("abc")
        );
        let doc = open(&content);
        let paragraph = &doc.paragraphs("body").unwrap()[0];
        let Any::Map(original) = &paragraph.properties["_originalFormatting"] else {
            panic!("missing original formatting");
        };
        assert_eq!(original.get(amount), Some(&Any::Number(-100.0)));
        let mut original = (**original).clone();
        original.insert(flag.to_owned(), Any::Bool(false));
        doc.set_paragraph_attrs(
            &ctx(),
            &ParaSelector::One(paragraph.para_id.clone()),
            &ParaAttrDelta {
                other: BTreeMap::from([(
                    "_originalFormatting".to_owned(),
                    Some(Any::Map(Arc::new(original))),
                )]),
                ..Default::default()
            },
        )
        .unwrap();
        assert_ambiguous(&doc, &format!("ambiguous: indent kind {flag}"));
        let mut expected = String::new();
        let (output, warnings) = save_paragraph(&doc, &content, |paragraph| {
            paragraph["formatting"][flag] = json!(false);
            let paragraph = serde_json::from_value(paragraph.clone()).unwrap();
            let mut context = SerializerContext::new(&SerializerDeterminism {
                seed: "0".repeat(64),
                now: "2000-01-01T00:00:00.000Z".to_owned(),
            })
            .unwrap();
            expected = serialize_paragraph(&paragraph, &mut context).unwrap();
        });
        assert_eq!(
            warnings,
            ["DOCX_MINIMAL_PATCH replace counts {\"ambiguous\":1}"]
        );
        let span = element_span(&output, &[0, 0]).unwrap();
        assert_eq!(&output[span], expected);
        assert!(!output.contains(&format!("w:{attribute}=")), "{output}");
    }
}

#[test]
fn first_line_indent_sign_changes_are_legacy() {
    for (attribute, key) in [
        ("firstLine", "indentFirstLine"),
        ("firstLineChars", "indentFirstLineChars"),
    ] {
        for (before, after) in [(100, -200.0), (-100, -200.0), (-100, 200.0)] {
            for carrier in [false, true] {
                let doc = open(&format!(
                    r#"<w:pPr><w:ind w:{attribute}="{before}"/></w:pPr>{}"#,
                    text("abc")
                ));
                let paragraph = &doc.paragraphs("body").unwrap()[0];
                let (delta_key, value) = if carrier {
                    let Any::Map(original) = &paragraph.properties["_originalFormatting"] else {
                        panic!("missing original formatting");
                    };
                    let mut original = (**original).clone();
                    original.insert(key.to_owned(), Any::Number(after));
                    ("_originalFormatting", Any::Map(Arc::new(original)))
                } else {
                    (key, Any::Number(after))
                };
                doc.set_paragraph_attrs(
                    &ctx(),
                    &ParaSelector::One(paragraph.para_id.clone()),
                    &ParaAttrDelta {
                        other: BTreeMap::from([(delta_key.to_owned(), Some(value))]),
                        ..Default::default()
                    },
                )
                .unwrap();
                assert_ambiguous(&doc, &format!("ambiguous: indent kind {key}"));
            }
        }
    }
}

#[test]
fn hanging_indent_flag_changes_are_legacy() {
    for (attribute, flag) in [
        ("hanging", "hangingIndent"),
        ("hangingChars", "hangingIndentChars"),
    ] {
        let doc = open(&format!(
            r#"<w:pPr><w:ind w:{attribute}="100"/></w:pPr>{}"#,
            text("abc")
        ));
        let para_id = doc.paragraphs("body").unwrap()[0].para_id.clone();
        doc.set_paragraph_attrs(
            &ctx(),
            &ParaSelector::One(para_id),
            &ParaAttrDelta {
                other: BTreeMap::from([(flag.to_owned(), Some(Any::Bool(false)))]),
                ..Default::default()
            },
        )
        .unwrap();
        assert_ambiguous(&doc, &format!("ambiguous: indent kind {flag}"));
    }
}

#[test]
fn concrete_first_line_and_hanging_value_changes_still_patch() {
    for (attribute, key, value) in [
        ("firstLine", "indentFirstLine", 200.0),
        ("firstLineChars", "indentFirstLineChars", 200.0),
        ("hanging", "indentFirstLine", -200.0),
        ("hangingChars", "indentFirstLineChars", -200.0),
    ] {
        let content = format!(
            r#"<w:pPr><w:ind w:{attribute}="100"/></w:pPr>{}"#,
            text("abc")
        );
        let doc = open(&content);
        let para_id = doc.paragraphs("body").unwrap()[0].para_id.clone();
        doc.set_paragraph_attrs(
            &ctx(),
            &ParaSelector::One(para_id),
            &ParaAttrDelta {
                other: BTreeMap::from([(key.to_owned(), Some(Any::Number(value)))]),
                ..Default::default()
            },
        )
        .unwrap();
        let patch = patch(&doc);
        assert_eq!(patch.para_deltas.len(), 1);
        assert_eq!(patch.para_deltas[0].path, vec![key]);
        let (output, warnings) = save_paragraph(&doc, &content, |paragraph| {
            paragraph["formatting"][key] = json!(value);
        });
        assert!(warnings.is_empty(), "{warnings:?}");
        assert!(
            output.contains(&format!(r#"w:{attribute}="200""#)),
            "{output}"
        );
    }
}

#[test]
fn spacing_and_indent_clears_are_legacy() {
    let doc = open(&format!(
        r#"<w:pPr><w:spacing w:before="120"/><w:ind w:left="720"/></w:pPr>{}"#,
        text("abc")
    ));
    let key = doc.paragraphs("body").unwrap()[0].para_id.clone();
    doc.set_paragraph_attrs(
        &ctx(),
        &ParaSelector::One(key),
        &ParaAttrDelta {
            space_before: Patch::Clear,
            indent_left: Patch::Clear,
            ..Default::default()
        },
    )
    .unwrap();
    assert_ambiguous(&doc, "ambiguous: paragraph property clear indentLeft");
}

#[test]
fn clearing_direct_widow_control_is_legacy() {
    let (doc, _, _) = restyle_source(
        r#"<w:pPr><w:pStyle w:val="A"/><w:widowControl w:val="0"/></w:pPr><w:r><w:t>abc</w:t></w:r>"#,
        "<w:pPr><w:widowControl/></w:pPr>",
        "",
    );
    let key = doc.paragraphs("body").unwrap()[1].para_id.clone();
    doc.set_paragraph_attrs(
        &ctx(),
        &ParaSelector::One(key),
        &ParaAttrDelta {
            other: BTreeMap::from([("widowControl".to_owned(), None)]),
            ..Default::default()
        },
    )
    .unwrap();
    assert_ambiguous_at(&doc, 1, "ambiguous: paragraph property clear widowControl");
}

#[test]
fn clearing_inherited_paragraph_properties_is_legacy() {
    for key in ["outlineLevel", "beforeAutospacing", "afterAutospacing"] {
        let (doc, _, _) = restyle_source(
            r#"<w:pPr><w:pStyle w:val="A"/></w:pPr><w:r><w:t>abc</w:t></w:r>"#,
            r#"<w:pPr><w:outlineLvl w:val="0"/><w:spacing w:beforeAutospacing="1" w:afterAutospacing="1"/></w:pPr>"#,
            "",
        );
        let para_id = doc.paragraphs("body").unwrap()[1].para_id.clone();
        doc.set_paragraph_attrs(
            &ctx(),
            &ParaSelector::One(para_id),
            &ParaAttrDelta {
                other: BTreeMap::from([(key.to_owned(), None)]),
                ..Default::default()
            },
        )
        .unwrap();
        assert_ambiguous_at(
            &doc,
            1,
            &format!("ambiguous: paragraph property clear {key}"),
        );
    }
}

#[test]
fn concrete_paragraph_property_change_still_patches() {
    let doc = open(&format!(
        r#"<w:pPr><w:jc w:val="left"/></w:pPr>{}"#,
        text("abc")
    ));
    let key = doc.paragraphs("body").unwrap()[0].para_id.clone();
    doc.set_paragraph_attrs(
        &ctx(),
        &ParaSelector::One(key),
        &ParaAttrDelta {
            alignment: Patch::Set("right".to_owned()),
            ..Default::default()
        },
    )
    .unwrap();
    let patch = patch(&doc);
    assert_eq!(patch.para_deltas.len(), 1);
    assert_eq!(patch.para_deltas[0].path, vec!["alignment"]);
    assert_eq!(
        patch.para_deltas[0].after,
        SlotV1::Present {
            value: json!("right")
        }
    );
}

fn plain_text_control(id: &str, content: &str) -> String {
    format!(
        r#"<w:sdt><w:sdtPr><w:id w:val="{id}"/><w:text/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
    )
}

fn fill_control(doc: &EditingDoc, id: &str, value: &str) {
    let request: EditRequest = serde_json::from_value(json!({"expectVersion": doc.version().as_str(), "steps": [{"op":"setContentControlText","target":{"kind":"ooxmlId","ooxmlId":id},"text":value}]})).unwrap();
    doc.apply_edits(&request, &UndoSession::new())
        .unwrap()
        .unwrap();
}

#[test]
fn text_before_an_untouched_plain_control_is_legacy() {
    let content = format!("{}{}", text("abc"), plain_text_control("1", &text("x")));
    let doc = open(&content);
    replace(&doc, 1, 2, "X");
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "sdt:");
}

#[test]
fn text_after_an_untouched_plain_control_is_legacy() {
    let content = format!("{}{}", plain_text_control("1", &text("old")), text("abc"));
    let doc = open(&content);
    replace(&doc, 2, 3, "X");
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "sdt:");
}

#[test]
fn filling_one_of_two_controls_with_text_outside_changed_is_legacy() {
    let content = format!(
        "{}{}{}",
        text("abc"),
        plain_text_control("1", &text("one")),
        plain_text_control("2", &text("two"))
    );
    let doc = open(&content);
    fill_control(&doc, "1", "new");
    replace(&doc, 1, 2, "X");
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "sdt:");
}

#[test]
fn text_outside_a_plain_control_with_two_runs_is_legacy() {
    let runs = format!("{}{}", text("x"), text("y"));
    let content = format!("{}{}", text("abc"), plain_text_control("1", &runs));
    let doc = open(&content);
    replace(&doc, 1, 2, "X");
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "sdt:");
}

#[test]
fn a_run_property_change_outside_an_untouched_plain_control_is_legacy() {
    let content = format!("{}{}", text("abc"), plain_text_control("1", &text("x")));
    let doc = open(&content);
    format(
        &doc,
        1,
        2,
        InlineFormatDelta {
            bold: Patch::Set(true),
            ..Default::default()
        },
    );
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "sdt:");
}

#[test]
fn a_pure_plain_control_fill_is_planned_with_the_control_text() {
    let content = format!("{}{}", text("abc"), plain_text_control("1", &text("old")));
    let doc = open(&content);
    fill_control(&doc, "1", "new");
    let plan = patch(&doc);
    assert_eq!(plan.control_text.as_deref(), Some("new"));
    assert!(plan.text_edits.is_empty());
}

/// The plan of the browser's save, which writes a ticked box's paragraph anew.
#[test]
fn a_ticked_checkbox_is_legacy() {
    let content = concat!(
        r#"<w:sdt><w:sdtPr><w:id w:val="1"/><w14:checkbox><w14:checked w14:val="0"/>"#,
        r#"<w14:checkedState w14:val="2612"/><w14:uncheckedState w14:val="2610"/>"#,
        r#"</w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>☐</w:t></w:r>"#,
        r#"</w:sdtContent></w:sdt>"#
    );
    for (key, value) in [
        (
            "content",
            json!([{"kind": "text", "text": "☒", "attrs": {}}]),
        ),
        ("value", json!({"kind": "checkbox", "checked": true})),
    ] {
        let doc = open(content);
        let set = RawOp::SetEmbedAttr {
            index: 0,
            key: key.to_owned(),
            value: serde_json::from_value(value).unwrap(),
        };
        doc.apply_raw_ops("body", vec![set], &ctx()).unwrap();
        assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "sdt:");
    }
}

#[test]
fn a_plain_control_fill_with_an_alignment_change_is_legacy() {
    let content = format!("{}{}", text("abc"), plain_text_control("1", &text("old")));
    let doc = open(&content);
    fill_control(&doc, "1", "new");
    let key = doc.paragraphs("body").unwrap()[0].para_id.clone();
    doc.set_paragraph_attrs(
        &ctx(),
        &ParaSelector::One(key),
        &ParaAttrDelta {
            alignment: Patch::Set("right".to_owned()),
            ..Default::default()
        },
    )
    .unwrap();
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "sdt:");
}

#[test]
fn a_plain_control_fill_with_non_plain_text_is_legacy() {
    for value in ["a\u{2011}b", "a\u{ad}b", "a\u{f0a7}b"] {
        let content = format!("{}{}", text("abc"), plain_text_control("1", &text("old")));
        let doc = open(&content);
        fill_control(&doc, "1", value);
        assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "sdt:");
    }
}

fn marked_control_doc(bookmark: bool) -> (EditingDoc, Vec<u8>, String) {
    let second = r#"<w:p w14:paraId="00000002"><w:r w:rsidR="12345678"><w:rPr><w:b/></w:rPr><w:t>keep</w:t></w:r></w:p>"#
        .to_owned();
    let first = format!(
        r#"<w:p w14:paraId="00000001">{}{}</w:p>"#,
        text("abc"),
        plain_text_control("1", &text("old"))
    );
    let bytes = package_body_with_styles(&format!("{first}{second}"), None);
    let doc = EditingDoc::new(71);
    seed_from_docx(&doc, &bytes).unwrap();
    fill_control(&doc, "1", "new");
    if bookmark {
        let mark = Any::Map(Arc::new(std::collections::HashMap::from([
            ("id".to_owned(), Any::Number(7.0)),
            ("kind".to_owned(), Any::from("start")),
            ("name".to_owned(), Any::from("Boundary")),
            ("offset".to_owned(), Any::Number(0.0)),
        ])));
        doc.apply_raw_ops(
            "body",
            vec![RawOp::SetEmbedAttr {
                index: 4,
                key: "bookmarks".to_owned(),
                value: Any::Array(vec![mark].into()),
            }],
            &ctx(),
        )
        .unwrap();
    } else {
        doc.add_comment(
            &[StoryRange::new("body", 0, 3)],
            "Ada",
            "2026-10-21T00:00:00Z",
            Any::from("note"),
        )
        .unwrap();
    }
    (doc, bytes, second)
}

fn assert_marked_fill_is_legacy_and_keeps_other_paragraphs(bookmark: bool) {
    let (doc, bytes, second) = marked_control_doc(bookmark);
    let plan = doc.paragraph_save_plan();
    let part = body_plan(&plan);
    assert_eq!(part.changed, vec![0]);
    assert!(part.paragraph_patches.is_empty());
    assert_eq!(part.legacy_paragraphs.len(), 1);
    assert_eq!(
        part.legacy_paragraphs[0].code,
        PatchErrorCode::UnsupportedStructure
    );
    assert!(part.legacy_paragraphs[0].detail.starts_with("sdt:"));
    let (saved, _) = save_planned_bytes(&plan, Some(part), &bytes, |source| {
        save_document(source, |_| {})
    });
    assert!(saved_document_xml(&saved).contains(&second));
}

#[test]
fn a_plain_control_fill_with_a_comment_added_is_legacy_and_keeps_other_paragraphs() {
    assert_marked_fill_is_legacy_and_keeps_other_paragraphs(false);
}

#[test]
fn a_plain_control_fill_with_a_bookmark_added_is_legacy_and_keeps_other_paragraphs() {
    assert_marked_fill_is_legacy_and_keeps_other_paragraphs(true);
}

#[test]
fn a_control_with_two_text_elements_saves_with_a_table_patch() {
    let control = plain_text_control("1", "<w:r><w:t>o</w:t><w:t>ld</w:t></w:r>");
    let first = format!(r#"<w:p w14:paraId="00000001">{control}</w:p>"#);
    let table = concat!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>"#,
        r#"<w:tr><w:tc><w:tcPr><w:tcBorders><w:top w:val="single" w:sz="4"/>"#,
        r#"</w:tcBorders></w:tcPr><w:p w14:paraId="00000003"><w:r><w:t>Cell</w:t></w:r>"#,
        "</w:p></w:tc></w:tr></w:tbl>",
    );
    let bytes = package_body_with_styles(&format!("{first}{table}"), None);
    let doc = EditingDoc::new(71);
    seed_from_docx(&doc, &bytes).unwrap();
    fill_control(&doc, "1", "new");
    let borders = json!({"top": {"style": "double", "size": 8}});
    let sides = serde_json::from_value(borders.clone()).unwrap();
    doc.set_cell_borders(
        &ctx(),
        &TableRange::cell(CellLoc::new("body", 0, 0, 0)),
        &sides,
    )
    .unwrap();
    let plan = doc.paragraph_save_plan();
    let part = body_plan(&plan);
    assert_eq!(part.paragraph_patches.len(), 1);
    assert_eq!(part.table_patches.len(), 1);
    let (saved, _) = save_planned_bytes(&plan, Some(part), &bytes, |source| {
        save_document(source, |document| {
            document["content"][0]["content"][0]["content"][0]["content"] =
                json!([{"type": "text", "text": "new"}]);
            document["content"][1]["rows"][0]["cells"][0]["formatting"]["borders"] =
                borders.clone();
        })
    });
    let xml = saved_document_xml(&saved);
    let (_, rest) = xml.split_once("<w:sdtContent>").unwrap();
    let (control, _) = rest.split_once("</w:sdtContent>").unwrap();
    assert!(xml.contains(r#"<w:top w:val="double" w:sz="8"/>"#), "{xml}");
    assert!(control.contains(">new<"), "{control}");
    assert!(!control.contains(">o<"), "{control}");
    assert!(!control.contains(">ld<"), "{control}");
}

#[test]
fn unsupported_source_structures_have_typed_reason_prefixes() {
    for (content, prefix) in [
        (
            r#"<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>"#,
            "sdt:",
        ),
        (
            r#"<w:sdt><w:sdtPr><w:id w:val="1"/><w:lock w:val="contentLocked"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>"#,
            "sdt:",
        ),
        (
            r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#,
            "math:",
        ),
        (
            r#"<w:ins w:id="1" w:author="editor" w:date="2026-10-21T00:00:00Z"><w:r><w:t>x</w:t></w:r></w:ins>"#,
            "tc:",
        ),
        (
            r#"<w:r><w:rPr><w:rPrChange w:id="1" w:author="editor"><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr><w:t>x</w:t></w:r>"#,
            "tc:",
        ),
    ] {
        let doc = open(&format!("{}{content}", text("abc")));
        replace(&doc, 1, 2, "X");
        assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, prefix);
    }
}

#[test]
fn text_beside_a_retained_drawing_has_a_precise_patch() {
    let drawing = r#"<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:rect style="width:20pt;height:10pt"/></w:pict></w:r>"#;
    let content = format!("{}{drawing}", text("abc"));
    let doc = open(&content);
    replace(&doc, 1, 2, "X");
    let plan = patch(&doc);
    assert!(matches!(plan.seed.units.last(), Some(UnitV1::Atom { .. })));
    let (xml, warnings) = save_paragraph(&doc, &content, |paragraph| {
        paragraph["content"][0]["content"][0]["text"] = json!("aXc");
    });
    assert!(xml.contains(drawing));
    assert!(xml.contains("aXc"));
    assert!(warnings.is_empty());
}

fn splice_summary(patch: &ParagraphPatchV1) -> Vec<(u32, u32, DonorV1, String)> {
    patch
        .text_edits
        .iter()
        .map(|edit| {
            let insert = edit.insert.iter().map(|run| run.text.as_str()).collect();
            (edit.from, edit.to, edit.donor.clone(), insert)
        })
        .collect()
}

fn owned_splices(expected: &[(u32, u32, u32, &str)]) -> Vec<(u32, u32, DonorV1, String)> {
    expected
        .iter()
        .map(|&(from, to, at, value)| (from, to, DonorV1::At { at }, value.to_owned()))
        .collect()
}

fn assert_splices(doc: &EditingDoc, expected: &[(u32, u32, u32, &str)]) {
    let patch = patch_from_plan(doc.paragraph_save_plan_from_records());
    assert_eq!(splice_summary(&patch), owned_splices(expected));
    assert!(patch.run_edits.is_empty());
}

fn assert_recorded_or_preserving_base(
    patch: &ParagraphPatchV1,
    content: &str,
    expected: &[(u32, u32, u32, &str)],
    case_info: &str,
) {
    let actual = splice_summary(patch);
    let expected_splices = owned_splices(expected);
    if actual == expected_splices && patch.run_edits.is_empty() && patch.para_deltas.is_empty() {
        return;
    }

    let mut recorded = patch.clone();
    recorded.run_edits.clear();
    recorded.para_deltas.clear();
    recorded.text_edits = expected
        .iter()
        .map(|&(from, to, at, value)| {
            let mut end = 0;
            let (index, attrs) = patch
                .seed
                .units
                .iter()
                .enumerate()
                .find_map(|(index, unit)| {
                    let UnitV1::Text { text, attrs } = unit else {
                        panic!("expected a text-only seed\n{case_info}");
                    };
                    end += text.encode_utf16().count() as u32;
                    (at < end).then_some((index, attrs))
                })
                .unwrap_or_else(|| panic!("missing seed donor at {at}\n{case_info}"));
            TextEditV1 {
                from,
                to,
                donor: DonorV1::At { at },
                insert: vec![InsertedTextV1 {
                    text: value.to_owned(),
                    attrs: attrs.clone(),
                    inherit: patch.seed.inherit.runs[index].clone(),
                }],
            }
        })
        .collect();
    let source = document_xml(content);
    let start = element_span(&source, &[0, 0]).unwrap().start;
    assert!(
        ParagraphPatchSource::new(source)
            .base_preserving_more_runs(start, patch, &recorded, 0)
            .is_some(),
        "patch {actual:?} does not preserve more runs than {expected_splices:?} with the same result\n{case_info}"
    );
}

fn body_plan(plan: &docx_edit::ParagraphSavePlan) -> &docx_edit::SplicedPart {
    plan.spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap()
}

fn provenance_state(doc: &EditingDoc) -> serde_json::Value {
    let state = doc.encode_state_as_update_v1();
    let sidecar = doc.encode_edit_provenance_for_transfer(&state, None);
    serde_json::from_slice(&sidecar[1..sidecar.len() - 32]).unwrap()
}

fn assert_recorded_replacements(doc: &EditingDoc, expected: &[(u32, u32, u32, &str)]) {
    let key = &doc.paragraphs("body").unwrap()[0].para_id;
    let state = provenance_state(doc);
    let recorded = &state["entries"][key.as_str()]["recorded"];
    let seed_clock = recorded["seed"]["first"][1].as_u64().unwrap();
    let mut actual = recorded["splices"]
        .as_array()
        .unwrap()
        .iter()
        .map(|splice| {
            let removed = &splice["removed"];
            let from = removed["first"][1].as_u64().unwrap() - seed_clock;
            let to = from + removed["len"].as_u64().unwrap();
            let donor: DonorV1 = serde_json::from_value(splice["donor"].clone()).unwrap();
            let width: u64 = splice["inserted"]
                .as_array()
                .unwrap()
                .iter()
                .map(|span| span["len"].as_u64().unwrap())
                .sum();
            (from, to, donor, width)
        })
        .collect::<Vec<_>>();
    actual.sort_unstable_by_key(|(from, ..)| *from);
    let expected: Vec<_> = expected
        .iter()
        .map(|&(from, to, at, value)| {
            (
                u64::from(from),
                u64::from(to),
                DonorV1::At { at },
                value.encode_utf16().count() as u64,
            )
        })
        .collect();
    assert_eq!(actual, expected);
}

fn assert_unproven(doc: &EditingDoc) {
    let key = &doc.paragraphs("body").unwrap()[0].para_id;
    let value = provenance_state(doc);
    let entry = value["entries"][key.as_str()].as_str();
    assert!(
        value["overflowed"] == json!(true)
            || matches!(entry, Some("unproven" | "historyReplacement")),
        "{value}"
    );
}

fn open_for_transfer(content: &str, generation: &str) -> EditingDoc {
    let doc = EditingDoc::new(71);
    seed_from_docx_with_generation(&doc, &package(content), generation).unwrap();
    doc
}

fn transfer(sender: &EditingDoc, base: &[u8]) -> (Vec<u8>, Vec<u8>) {
    let update = sender.encode_diff_v1(base).unwrap();
    let sidecar = sender.encode_edit_provenance();
    assert!(!sidecar.is_empty());
    (update, sidecar)
}

const ADJACENT_SOURCE: &str = concat!(
    r#"<w:r w:rsidR="00000001"><w:rPr><w:noProof/></w:rPr><w:t>abc</w:t></w:r>"#,
    r#"<w:r w:rsidR="00000002"><w:rPr><w:bCs/></w:rPr><w:t>def</w:t></w:r>"#,
    r#"<w:r w:rsidR="00000003"><w:t>&#x67;hi</w:t></w:r>"#,
);

#[test]
fn batched_run_rewrites_save_the_same_bytes_as_proposal_replacements() {
    let source = concat!(
        r#"<w:pPr/><w:r w:rsidR="00000002"><w:rPr><w:b/><w:lang w:val="en-US"/></w:rPr><w:t>Alpha</w:t></w:r>"#,
        r#"<w:r w:rsidRPr="00000003"><w:rPr><w:i/><w:color w:val="0066AA"/></w:rPr><w:t>Beta</w:t></w:r>"#,
        r#"<w:r w:rsidR="00000004"><w:rPr><w:b/><w:lang w:val="en-US"/></w:rPr><w:t>Gamma</w:t></w:r>"#,
        "<w:r><w:t>Plain</w:t></w:r>",
    );
    let control = open(source);
    replace(&control, 9, 14, "Γάμμα 😀");
    replace(&control, 6, 9, "");
    replace(&control, 1, 1, " longer a");
    let (expected, warnings) = save_recorded_paragraph(&control, source);
    assert!(warnings.is_empty(), "{warnings:?}");
    assert!(expected.contains("<w:t>Γάμμα 😀</w:t>"), "{expected}");

    for direct in [false, true] {
        let owner = open_for_transfer(source, "set-runs");
        let draft = open_for_transfer(source, "set-runs");
        draft.set_direct_batches(direct);
        let history = UndoSession::new();
        let para_id = draft.paragraphs("body").unwrap()[0].para_id.clone();
        for (from, to, text) in [(9, 14, "Γάμμα 😀"), (5, 9, "B"), (0, 5, "A longer alpha")]
        {
            let position = |offset| TextPosition {
                para_id: para_id.clone(),
                offset,
            };
            let request = EditRequest {
                expect_version: draft.version(),
                source: EditSource::Agent,
                history: EditHistory::None,
                steps: vec![EditStep::new(EditOperation::ReplaceText {
                    target: TextTarget::Range(TextRange {
                        story: "body".to_owned(),
                        start: position(from),
                        end: position(to),
                        view: EditTextView::Accepted,
                    }),
                    text: text.to_owned(),
                    runs: None,
                })],
            };
            assert!(
                draft
                    .apply_edits(&request, &history)
                    .unwrap()
                    .unwrap()
                    .applied
            );
        }
        assert_eq!(draft.direct_batches_applied(), if direct { 3 } else { 0 });
        let (update, sidecar) = transfer(&draft, &owner.encode_state_vector_v1());
        owner
            .apply_local_update_with_provenance(&update, &sidecar)
            .unwrap();
        assert_splices(
            &owner,
            &[
                (0, 5, 0, "A longer alpha"),
                (5, 9, 5, "B"),
                (9, 14, 9, "Γάμμα 😀"),
            ],
        );
        let (saved, warnings) = save_recorded_paragraph(&owner, source);
        assert!(warnings.is_empty(), "{warnings:?}");
        assert_eq!(saved, expected);
    }
}

#[test]
fn one_update_carries_adjacent_replacements_with_distinct_source_donors() {
    let receiver = open_for_transfer(ADJACENT_SOURCE, "adjacent");
    let sender = open_for_transfer(ADJACENT_SOURCE, "adjacent");
    let base = receiver.encode_state_vector_v1();
    replace(&sender, 3, 6, "YZ");
    replace(&sender, 0, 3, "X");
    let (update, sidecar) = transfer(&sender, &base);
    receiver
        .apply_local_update_with_provenance(&update, &sidecar)
        .unwrap();
    let expected = [(0, 3, 0, "X"), (3, 6, 3, "YZ")];
    assert_splices(&sender, &expected);
    assert_splices(&receiver, &expected);

    let (saved, warnings) = save_recorded_paragraph(&receiver, ADJACENT_SOURCE);
    assert!(warnings.is_empty(), "{warnings:?}");
    let expected = ADJACENT_SOURCE
        .replace(">abc<", ">X<")
        .replace(">def<", ">YZ<");
    assert!(saved.contains(&expected), "{saved}");
}

#[test]
fn three_adjacent_replacements_keep_their_boundaries_with_only_rsid_differences() {
    let content = concat!(
        r#"<w:r w:rsidR="00000001"><w:t>a</w:t></w:r>"#,
        r#"<w:r w:rsidR="00000002"><w:t>b</w:t></w:r>"#,
        r#"<w:r w:rsidR="00000003"><w:t>c</w:t></w:r>"#,
        r#"<w:r w:rsidR="00000004"><w:t>&#x64;</w:t></w:r>"#,
    );
    let doc = open(content);
    replace(&doc, 2, 3, "ZZ");
    replace(&doc, 1, 2, "Y");
    replace(&doc, 0, 1, "X");
    assert_splices(&doc, &[(0, 1, 0, "X"), (1, 2, 1, "Y"), (2, 3, 2, "ZZ")]);
    let (saved, warnings) = save_recorded_paragraph(&doc, content);
    assert!(warnings.is_empty(), "{warnings:?}");
    assert!(saved.contains(r#"<w:r w:rsidR="00000004"><w:t>&#x64;</w:t></w:r>"#));
}

#[test]
fn a_word_replaced_as_one_token_takes_the_replacement_formatting_through_its_unchanged_middle() {
    let content = concat!(
        "<w:r><w:t>a</w:t></w:r>",
        r#"<w:r><w:rPr><w:noProof/><w:bdr w:val="single" w:sz="4" w:color="FF0000"/></w:rPr><w:t>KEEP</w:t></w:r>"#,
        "<w:r><w:t>z</w:t></w:r>",
    );
    let doc = open(content);
    replace(&doc, 0, 6, "bKEEPy");
    assert_splices(&doc, &[(0, 6, 0, "bKEEPy")]);
    let (saved, warnings) = save_recorded_paragraph(&doc, content);
    assert!(warnings.is_empty(), "{warnings:?}");
    assert!(saved.contains("<w:r><w:t>bKEEPy</w:t></w:r>"), "{saved}");
}

#[test]
fn swapping_equal_text_keeps_each_source_donor() {
    let content = concat!(
        "<w:r><w:rPr><w:noProof/></w:rPr><w:t>echo</w:t></w:r>",
        "<w:r><w:rPr><w:bCs/></w:rPr><w:t>echo</w:t></w:r>",
    );
    let doc = open(content);
    let before = doc.paragraph_save_plan();
    replace(&doc, 4, 8, "echo");
    replace(&doc, 0, 4, "echo");
    let expected = [(0, 4, 0, "echo"), (4, 8, 4, "echo")];
    assert_recorded_replacements(&doc, &expected);
    assert_eq!(doc.paragraph_save_plan_from_records(), before);
    let (saved, warnings) = save_recorded_paragraph(&doc, content);
    assert!(warnings.is_empty(), "{warnings:?}");
    assert_eq!(saved, document_xml(content));
}

#[test]
fn undoing_a_replacement_keeps_the_source_paragraph() {
    let content = text("abc");
    let doc = open(&content);
    let mut history = doc.undo_manager();
    replace(&doc, 1, 2, "XYZ");
    assert!(history.undo());
    assert_unproven(&doc);
    let (saved, _) = save_paragraph(&doc, &content, |_| {});
    assert!(saved.contains(">abc</w:t>"), "{saved}");
}

#[test]
fn redoing_a_deletion_saves_the_updated_text() {
    let content = text("abc");
    let doc = open(&content);
    let mut history = doc.undo_manager();
    doc.delete_range(&ctx(), StoryRange::new("body", 1, 2))
        .unwrap();
    assert!(history.undo());
    assert!(history.redo());
    assert_unproven(&doc);
    let (saved, _) = save_paragraph(&doc, &content, |p| {
        p["content"][0]["content"][0]["text"] = json!("ac");
    });
    assert!(saved.contains(">ac</w:t>"), "{saved}");
}

#[test]
fn an_empty_equal_output_patch_keeps_the_unchanged_save_plan() {
    let content = text("abc");
    let doc = open(&content);
    let before = doc.paragraph_save_plan();
    let mut history = doc.undo_manager();
    replace(&doc, 1, 2, "b");
    let expected = [(1, 2, 1, "b")];
    assert_recorded_replacements(&doc, &expected);
    assert_eq!(doc.paragraph_save_plan_from_records(), before);
    let source = document_xml(&content);
    let (saved, warnings) = save_recorded_paragraph(&doc, &content);
    assert!(warnings.is_empty(), "{warnings:?}");
    assert_eq!(saved, source);

    assert!(history.undo());
    assert_unproven(&doc);
    assert_eq!(doc.paragraph_save_plan(), before);
    let (saved, warnings) = save_paragraph(&doc, &content, |_| {});
    assert!(warnings.is_empty(), "{warnings:?}");
    assert_eq!(saved, source);
}

#[test]
fn equal_output_records_beside_math_keep_source_bytes() {
    let content = concat!(
        r#"<w:r w:rsidR = '01234567'><w:rPr><w:noProof/></w:rPr><w:t>abc</w:t></w:r>"#,
        r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#,
    );
    let doc = open(content);
    let before = doc.paragraph_save_plan();
    replace(&doc, 1, 2, "b");
    let paragraphs = doc.paragraphs("body").unwrap();
    let proof = provenance_state(&doc);
    assert!(proof["entries"][paragraphs[0].para_id.as_str()]["recorded"].is_object());

    let plan = doc.paragraph_save_plan_from_records();
    assert_eq!(plan, before);
    assert!(
        plan.patched_parts
            .iter()
            .any(|(part, _)| part == "word/document.xml")
    );
    let (saved, warnings) = save_planned(&plan, Some(body_plan(&plan)), &package(content), |_| {});
    assert!(saved.contains(content), "{saved}");
    assert!(warnings.is_empty(), "{warnings:?}");
}

#[test]
fn undo_to_source_formatting_preserves_the_paragraph() {
    for pilcrow in [false, true] {
        let doc = open(&text("abc"));
        let mut history = doc.undo_manager();
        if pilcrow {
            let key = doc.paragraphs("body").unwrap()[0].para_id.clone();
            doc.set_paragraph_attr(&key, "alignment", Any::from("right"))
                .unwrap();
        } else {
            format(
                &doc,
                1,
                2,
                InlineFormatDelta {
                    bold: Patch::Set(true),
                    ..Default::default()
                },
            );
        }
        assert!(history.undo());
        let plan = doc.paragraph_save_plan();
        assert!(body_plan(&plan).changed.is_empty());
        assert!(
            plan.patched_parts
                .iter()
                .any(|(part, _)| part == "word/document.xml")
        );
    }
}

#[test]
fn undo_to_source_text_and_raw_inlines_keeps_the_source_bytes() {
    let content = r#"<w:r><w:t xml:space="preserve">abc</w:t></w:r><w:subDoc r:id="raw"/><w:r><w:t>def</w:t></w:r>"#;
    let doc = open(content);
    let mut history = doc.undo_manager();
    doc.delete_range(&ctx(), StoryRange::new("body", 1, 2))
        .unwrap();
    assert!(history.undo());
    assert!(body_plan(&doc.paragraph_save_plan()).changed.is_empty());
    let (saved, _) = save_paragraph(&doc, content, |_| {});
    assert!(saved.contains(content), "{saved}");
}

#[test]
fn inserting_or_deleting_a_complete_paragraph_does_not_mark_its_neighbor() {
    let content = format!(
        r#"{}</w:p><w:p w14:paraId="00000003">{}"#,
        text("abc"),
        text("def"),
    );
    for insert in [true, false] {
        let doc = open(&content);
        let paragraphs = doc.paragraphs("body").unwrap();
        let operation = if insert {
            EditOperation::InsertParagraphs {
                target: ParagraphTarget {
                    story: "body".to_owned(),
                    para_id: paragraphs[1].para_id.clone(),
                },
                at: TargetEdge::Start,
                paragraphs: vec![ParagraphInput {
                    text: "new".to_owned(),
                    runs: None,
                    style_id: None,
                }],
            }
        } else {
            EditOperation::DeleteParagraphs {
                story: "body".to_owned(),
                first_para_id: paragraphs[0].para_id.clone(),
                last_para_id: paragraphs[0].para_id.clone(),
            }
        };
        doc.apply_edits(
            &EditRequest {
                expect_version: doc.version(),
                source: EditSource::Host,
                history: EditHistory::Separate,
                steps: vec![EditStep::new(operation)],
            },
            &UndoSession::new(),
        )
        .unwrap()
        .unwrap();
        let plan = doc.paragraph_save_plan_from_records();
        let body = body_plan(&plan);
        assert!(body.changed.is_empty(), "{:?}", body.changed);
        assert_eq!(body.inserted.len(), insert as usize);
        assert_eq!(body.removed.len(), (!insert) as usize);

        let start = if insert { 8 } else { 0 };
        replace(&doc, start + 1, start + 2, "X");
        let plan = doc.paragraph_save_plan_from_records();
        let body = body_plan(&plan);
        assert_eq!(body.changed, [1]);
        assert!(
            body.legacy_paragraphs.is_empty(),
            "{:?}",
            body.legacy_paragraphs
        );
        assert_eq!(body.paragraph_patches[0].ordinal, 1);
    }
}

#[test]
fn deleting_a_table_row_leaves_the_body_paragraphs_unchanged() {
    let content = concat!(
        r#"<w:r><w:t>Before</w:t></w:r></w:p>"#,
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>"#,
        r#"<w:tr><w:tc><w:p w14:paraId="00000003"><w:r><w:t>One</w:t></w:r></w:p></w:tc></w:tr>"#,
        r#"<w:tr><w:tc><w:p w14:paraId="00000004"><w:r><w:t>Two</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
        r#"<w:p w14:paraId="00000005"><w:r><w:t>After</w:t></w:r>"#,
    );
    let doc = open(content);
    let row = TableRange::cell(CellLoc::new("body", 0, 0, 0));
    doc.delete_row(&ctx(), &row).unwrap();
    let plan = doc.paragraph_save_plan();
    let body = body_plan(&plan);
    assert_eq!(body.removed, [1]);
    assert!(body.changed.is_empty(), "{:?}", body.changed);
    assert!(body.legacy_paragraphs.is_empty());
}

#[test]
fn unproven_text_edits_keep_the_bookmark_fallback_reason() {
    let doc = open(&text("abc"));
    let bookmark = Any::Map(Arc::new(std::collections::HashMap::from([
        ("id".to_owned(), Any::Number(7.0)),
        ("kind".to_owned(), Any::from("start")),
        ("name".to_owned(), Any::from("Boundary")),
        ("offset".to_owned(), Any::Number(0.0)),
    ])));
    doc.apply_raw_ops(
        "body",
        vec![
            RawOp::Insert {
                index: 1,
                text: "X".to_owned(),
                attrs: Default::default(),
            },
            RawOp::SetEmbedAttr {
                index: 4,
                key: "bookmarks".to_owned(),
                value: Any::Array(vec![bookmark].into()),
            },
        ],
        &ctx(),
    )
    .unwrap();
    assert_legacy(&doc, PatchErrorCode::UnsupportedStructure, "marker:");
}

#[test]
fn watched_run_formatting_alone_still_patches() {
    let doc = open(&text("abc"));
    doc.apply_raw_ops(
        "body",
        vec![RawOp::Format {
            index: 1,
            len: 1,
            attrs: [(Arc::from("bold"), Any::Bool(true))].into_iter().collect(),
        }],
        &ctx(),
    )
    .unwrap();
    let plan = doc.paragraph_save_plan();
    let body = body_plan(&plan);
    assert_eq!(body.format_only, [0]);
    assert!(body.legacy_paragraphs.is_empty());
    assert_eq!(body.paragraph_patches[0].run_edits.len(), 1);
}

#[test]
fn a_projected_seed_without_item_ids_uses_alignment_for_local_text_edits() {
    let content = text("abc");
    let source = package(&content);
    let sender = open_for_transfer(&content, "projected");
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 0), Arc::new(|| 0.0));
    let projected = EditSessionCore::new(72, host);
    projected
        .open_docx(&source, false, Some("projected".to_owned()), None)
        .unwrap();
    projected.load(&sender.encode_state_as_update_v1()).unwrap();
    projected
        .insert_text("body", "00000001", 1, "X", None, None)
        .unwrap();

    let plan: serde_json::Value = serde_json::from_str(
        &projected
            .paragraph_save_plan_with_local_provenance(true)
            .unwrap(),
    )
    .unwrap();
    let body = plan["splicedParts"]
        .as_array()
        .unwrap()
        .iter()
        .find(|part| part["part"] == "word/document.xml")
        .unwrap();
    assert_eq!(body["changed"], json!([0]));
    assert_eq!(body["paragraphPatches"].as_array().unwrap().len(), 1);
}

#[test]
fn a_projected_sender_without_seed_identities_cannot_certify_a_transfer() {
    let source = package(ADJACENT_SOURCE);
    let receiver = open_for_transfer(ADJACENT_SOURCE, "projected");
    replace(&receiver, 3, 6, "YZ");
    assert_splices(&receiver, &[(3, 6, 3, "YZ")]);
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 0), Arc::new(|| 0.0));
    let projected = EditSessionCore::new(72, host);
    projected
        .open_docx(&source, false, Some("projected".to_owned()), None)
        .unwrap();
    projected
        .load(&receiver.encode_state_as_update_v1())
        .unwrap();
    projected
        .replace_range("body", "00000001", 0, "00000001", 3, "X", None, None)
        .unwrap();

    let base = receiver.encode_state_vector_v1();
    let update = projected.encode_diff(&base).unwrap();
    let sidecar = projected.encode_edit_provenance_for_transfer(&update, Some(&base));
    assert!(sidecar.is_empty());
    receiver
        .apply_local_update_with_provenance(&update, &sidecar)
        .unwrap();
    assert_eq!(receiver.paragraphs("body").unwrap()[0].text, "XYZghi");
    assert_unproven(&receiver);
}

#[test]
fn editor_save_positions_typing_that_content_cannot_align() {
    let source =
        package(r#"<w:r><w:rPr><w14:cntxtAlts w14:val="false"/></w:rPr><w:t>fi ti</w:t></w:r>"#);
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 0), Arc::new(|| 0.0));
    let session = EditSessionCore::new(71, host);
    session.open_docx(&source, true, None, None).unwrap();
    session
        .insert_text("body", "00000001", 1, "i", None, None)
        .unwrap();
    let editor = session
        .paragraph_save_plan_with_local_provenance(false)
        .unwrap();
    assert!(editor.contains(r#""from":1,"insert""#), "{editor}");
    assert!(!editor.contains("ambiguous"), "{editor}");
}

#[test]
fn editor_save_positions_typing_in_many_paragraphs() {
    let count = 40;
    let body: String = (1..=count)
        .map(|id| {
            let (first, second) = (text("letter "), text("aabb tail"));
            format!(r#"<w:p w14:paraId="{id:08X}">{first}{second}</w:p>"#)
        })
        .collect();
    let source = package_with_document(
        format!("<w:document {NS}><w:body>{body}<w:sectPr/></w:body></w:document>"),
        None,
    );
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 0), Arc::new(|| 0.0));
    let session = EditSessionCore::new(71, host);
    session.open_docx(&source, true, None, None).unwrap();
    for id in 1..=count {
        session
            .insert_text("body", &format!("{id:08X}"), 7 + id % 3, "a", None, None)
            .unwrap();
    }
    let plan: serde_json::Value = serde_json::from_str(
        &session
            .paragraph_save_plan_with_local_provenance(false)
            .unwrap(),
    )
    .unwrap();
    let part = &plan["splicedParts"][0];
    assert_eq!(part["legacyParagraphs"], json!([]));
    let from: Vec<_> = part["paragraphPatches"]
        .as_array()
        .unwrap()
        .iter()
        .map(|patch| patch["textEdits"][0]["from"].as_u64().unwrap() as u32)
        .collect();
    assert_eq!(from, (1..=count).map(|id| 7 + id % 3).collect::<Vec<_>>());
}

#[test]
fn recorded_splice_preserves_smart_tag_and_custom_xml_in_unchanged_paragraphs() {
    let smart_tag = r#"<w:smartTag w:uri="urn:pr1" w:element="place"><w:r><w:t>Ancient</w:t></w:r></w:smartTag>"#;
    let custom_xml = r#"<w:customXml w:uri="urn:pr1" w:element="tagged"><w:r><w:t>Tagged</w:t></w:r></w:customXml>"#;
    let document = format!(
        r#"<w:document {NS}><w:body><w:p w14:paraId="0000000A">{}{smart_tag}</w:p><w:p w14:paraId="0000000B">{custom_xml}</w:p><w:p w14:paraId="0000000D"><w:r><w:t>a</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="header"/></w:sectPr></w:body></w:document>"#,
        text("Near ")
    );
    let source = package_with_document(document, None);
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 0), Arc::new(|| 0.0));
    let session = EditSessionCore::new(71, host);
    session.open_docx(&source, true, None, None).unwrap();
    session
        .replace_range("body", "0000000D", 0, "0000000D", 1, "aaa", None, None)
        .unwrap();

    let plan: serde_json::Value = serde_json::from_str(
        &session
            .paragraph_save_plan_with_local_provenance(true)
            .unwrap(),
    )
    .unwrap();
    let part = plan["splicedParts"]
        .as_array()
        .unwrap()
        .iter()
        .find(|part| part["part"] == "word/document.xml")
        .unwrap();
    assert_eq!(part["changed"], json!([2]));
    assert_eq!(part["legacyParagraphs"], json!([]));
    assert_eq!(part["paragraphPatches"][0]["ordinal"], json!(2));
    assert!(
        plan["wholeParts"]
            .as_array()
            .unwrap()
            .iter()
            .all(|part| part["part"] != "word/document.xml")
    );

    let paragraphs: Vec<_> = part["paragraphs"]
        .as_array()
        .unwrap()
        .iter()
        .map(|entry| &entry[0])
        .collect();
    let (saved, warnings) = save_with_paragraph_ids(
        &source,
        json!({"splicedParts": [{
            "part": part["part"], "sha256": part["sha256"], "paragraphs": paragraphs,
            "changed": part["changed"], "paragraphPatches": part["paragraphPatches"]
        }]}),
        |source| {
            save_document(source, |document| {
                document["content"][2]["content"][0]["content"][0]["text"] = json!("aaa");
            })
        },
    );
    assert!(warnings.is_empty(), "{warnings:?}");
    let (_, xml) = ooxml_opc::unzip_parts(&saved)
        .unwrap()
        .into_iter()
        .find(|(path, _)| path == "word/document.xml")
        .unwrap();
    let written = std::str::from_utf8(&xml).unwrap();
    assert!(written.contains(smart_tag), "{written}");
    assert!(written.contains(custom_xml), "{written}");
    let limits = docx_parse::ParseLimits::default();
    let xml = docx_parse::parse_xml(
        &xml,
        "word/document.xml",
        &mut docx_parse::ParseBudget::new(&limits),
    )
    .unwrap();
    let edited = xml
        .root()
        .unwrap()
        .child("w", "body")
        .unwrap()
        .children_named("w", "p")
        .find(|paragraph| paragraph.attribute(Some("w14"), "paraId") == Some("0000000D"))
        .unwrap();
    assert_eq!(edited.text_content(), "aaa");
}

#[test]
fn a_pending_update_does_not_invalidate_records_in_another_paragraph() {
    let content = format!(
        r#"{}</w:p><w:p w14:paraId="00000003">{}"#,
        text("abc"),
        text("def"),
    );
    let doc = open(&content);
    let peer = EditingDoc::new(72);
    peer.apply_update_v1(&doc.encode_state_as_update_v1())
        .unwrap();
    replace(&doc, 1, 2, "X");

    peer.insert_text(&ctx(), Position::new("body", 5), "Y", FormatPolicy::Inherit)
        .unwrap();
    let base = peer.encode_state_vector_v1();
    peer.insert_text(&ctx(), Position::new("body", 6), "Z", FormatPolicy::Inherit)
        .unwrap();
    doc.apply_update_v1(&peer.encode_diff_v1(&base).unwrap())
        .unwrap();
    assert_eq!(doc.paragraphs("body").unwrap()[1].text, "def");
    assert_splices(&doc, &[(1, 2, 1, "X")]);
}

#[test]
fn split_marks_the_source_occurrence_unproven() {
    let content = text("abcd");
    let doc = open(&content);
    replace(&doc, 0, 1, "X");
    doc.split_paragraph(&ctx(), Position::new("body", 2), None)
        .unwrap();
    assert_unproven(&doc);
    let plan = doc.paragraph_save_plan();
    let part = body_plan(&plan);
    assert_eq!(part.changed, [0]);
    assert_eq!(part.inserted.len(), 1);
    let (saved, _) = save_planned_bytes(&plan, Some(part), &package(&content), |source| {
        let mut document = save_document(source, |document| {
            document["content"][0]["content"][0]["content"][0]["text"] = json!("Xb");
        });
        let mut second = document["content"][0].clone();
        let paragraph = second.as_object_mut().unwrap();
        paragraph.remove("sourceOrdinal");
        paragraph.remove("paraId");
        second["content"][0]["content"][0]["text"] = json!("cd");
        document["content"]
            .as_array_mut()
            .unwrap()
            .push(second.clone());
        if let Some(sections) = document["sections"].as_array_mut() {
            sections[0]["content"].as_array_mut().unwrap().push(second);
        }
        document
    });
    let saved = ooxml_opc::unzip_parts(&saved).unwrap();
    let (_, body) = saved
        .iter()
        .find(|(path, _)| path == "word/document.xml")
        .unwrap();
    let body = std::str::from_utf8(body).unwrap();
    assert!(body.contains(">Xb</w:t>"), "{body}");
    assert!(body.contains(">cd</w:t>"), "{body}");
}

#[test]
fn replacing_inside_a_previous_insertion_invalidates_its_record() {
    let doc = open(&text("abc"));
    replace(&doc, 1, 2, "XYZ");
    replace(&doc, 2, 3, "Q");
    assert_unproven(&doc);
}

#[test]
fn reopening_saved_bytes_starts_without_records() {
    let source = package(&text("abc"));
    let doc = EditingDoc::new(71);
    seed_from_docx(&doc, &source).unwrap();
    replace(&doc, 1, 2, "X");
    let plan = doc.paragraph_save_plan_from_records();
    let (saved, warnings) = save_planned_bytes(&plan, Some(body_plan(&plan)), &source, |source| {
        save_document(source, |_| {})
    });
    assert!(warnings.is_empty(), "{warnings:?}");

    let reopened = EditingDoc::new(71);
    seed_from_docx(&reopened, &saved).unwrap();
    reopened
        .encode_diff_v1(&reopened.encode_state_vector_v1())
        .unwrap();
    assert!(reopened.encode_edit_provenance().is_empty());
    replace(&reopened, 1, 2, "Y");
    assert_text_edit(&reopened, 1, 2, "Y", 1, target("aYc"));
}

#[test]
fn occurrence_byte_cap_only_invalidates_that_occurrence() {
    let content = format!(
        r#"{}</w:p><w:p w14:paraId="00000003">{}"#,
        text(&"a".repeat(160)),
        ADJACENT_SOURCE,
    );
    let doc = open(&content);
    for at in (0..160).rev() {
        replace(&doc, at, at + 1, "b");
    }
    replace(&doc, 164, 167, "YZ");
    replace(&doc, 161, 164, "X");
    let paragraphs = doc.paragraphs("body").unwrap();
    let proof = provenance_state(&doc);
    assert_eq!(proof["overflowed"], json!(false));
    assert_eq!(proof["entries"][paragraphs[0].para_id.as_str()], "unproven");
    assert!(proof["entries"][paragraphs[1].para_id.as_str()]["recorded"].is_object());
    let source = package(&content);
    let state = doc.encode_state_as_update_v1();
    let metadata = doc.encode_peer_metadata().unwrap();
    let sidecar = doc.encode_edit_provenance_for_transfer(&state, None);
    let part = bootstrap_body_plan(&source, &state, &metadata, &sidecar, true);
    assert_eq!(part["changed"], json!([0, 1]));
    let base = bootstrap_body_plan(&source, &state, &metadata, &sidecar, false);
    for field in ["paragraphPatches", "legacyParagraphs"] {
        let capped = |plan: &serde_json::Value| {
            plan[field]
                .as_array()
                .unwrap()
                .iter()
                .find(|entry| entry["ordinal"] == json!(0))
                .cloned()
        };
        assert_eq!(capped(&part), capped(&base));
    }
    let second = part["paragraphPatches"]
        .as_array()
        .unwrap()
        .iter()
        .find(|patch| patch["ordinal"] == json!(1))
        .unwrap();
    let patch = serde_json::from_value::<ParagraphPatchV1>(second.clone()).unwrap();
    assert_eq!(
        splice_summary(&patch),
        owned_splices(&[(0, 3, 0, "X"), (3, 6, 3, "YZ")]),
    );
}

#[test]
fn opening_byte_cap_is_sticky_for_newly_changed_occurrences() {
    const PARAGRAPHS: u32 = 48;
    const WIDTH: u32 = 54;
    let mut content = text(&"a".repeat(WIDTH as usize));
    for index in 1..=PARAGRAPHS {
        content.push_str(&format!("</w:p><w:p w14:paraId=\"{:08X}\">", index + 10));
        content.push_str(&text(&"a".repeat(WIDTH as usize)));
    }
    let doc = open(&content);
    for paragraph in 0..PARAGRAPHS {
        let start = paragraph * (WIDTH + 1);
        for at in (start..start + WIDTH).rev() {
            replace(&doc, at, at + 1, "b");
        }
    }
    let last = PARAGRAPHS * (WIDTH + 1);
    replace(&doc, last, last + 1, "x");
    let proof = provenance_state(&doc);
    assert_eq!(proof["overflowed"], json!(true));
    assert_eq!(proof["entries"], json!({}));
    let source = package(&content);
    let state = doc.encode_state_as_update_v1();
    let metadata = doc.encode_peer_metadata().unwrap();
    let sidecar = doc.encode_edit_provenance_for_transfer(&state, None);
    let part = bootstrap_body_plan(&source, &state, &metadata, &sidecar, true);
    assert_eq!(part["changed"], json!((0..=PARAGRAPHS).collect::<Vec<_>>()));
    assert_eq!(
        part,
        bootstrap_body_plan(&source, &state, &metadata, &sidecar, false)
    );
}

#[test]
fn swapped_sidecar_from_the_same_client_marks_the_update_unproven() {
    let receiver = open_for_transfer(ADJACENT_SOURCE, "swap");
    let a = open_for_transfer(ADJACENT_SOURCE, "swap");
    let b = open_for_transfer(ADJACENT_SOURCE, "swap");
    let base = receiver.encode_state_vector_v1();
    replace(&a, 3, 6, "YZ");
    replace(&a, 0, 3, "X");
    replace(&b, 3, 6, "Z");
    replace(&b, 0, 3, "XY");
    let (update, _) = transfer(&a, &base);
    let (other, swapped) = transfer(&b, &base);
    assert_ne!(update, other);
    receiver
        .apply_local_update_with_provenance(&update, &swapped)
        .unwrap();
    assert_unproven(&receiver);
}

#[test]
fn stale_garbled_missing_or_overbound_sidecars_mark_the_update_unproven() {
    for bad in [
        "generation",
        "base",
        "version",
        "garbled",
        "missing",
        "overbound",
    ] {
        let receiver = open_for_transfer(ADJACENT_SOURCE, "current");
        let sender = open_for_transfer(ADJACENT_SOURCE, "current");
        let base = receiver.encode_state_vector_v1();
        replace(&sender, 3, 6, "Z");
        let (update, mut sidecar) = transfer(&sender, &base);
        match bad {
            "generation" => {
                let stale = open_for_transfer(ADJACENT_SOURCE, "previous");
                let stale_base = stale.encode_state_vector_v1();
                replace(&stale, 3, 6, "Z");
                let (stale_update, stale_sidecar) = transfer(&stale, &stale_base);
                assert_eq!(update, stale_update);
                sidecar = stale_sidecar;
            }
            "base" => {
                let header = receiver
                    .paragraph_identities()
                    .paragraphs
                    .into_iter()
                    .find_map(|identity| match identity.paragraph {
                        ParagraphRef::Session { story, .. } if story != "body" => Some(story),
                        _ => None,
                    })
                    .unwrap();
                let other = EditingDoc::new(72);
                other
                    .apply_update_v1(&receiver.encode_state_as_update_v1())
                    .unwrap();
                other
                    .replace_range(&ctx(), StoryRange::new(header, 1, 2), "Q")
                    .unwrap();
                receiver
                    .apply_update_v1(&other.encode_diff_v1(&base).unwrap())
                    .unwrap();
                assert_ne!(receiver.encode_state_vector_v1(), base);
            }
            "version" => sidecar[0] = u8::MAX,
            "garbled" => sidecar[2] ^= 1,
            "missing" => sidecar.clear(),
            "overbound" => sidecar.resize(256 * 1024 + 1, 0),
            _ => unreachable!(),
        }
        receiver
            .apply_local_update_with_provenance(&update, &sidecar)
            .unwrap();
        assert_unproven(&receiver);
    }
}

#[test]
fn unpaired_update_touching_existing_records_invalidates_them() {
    let receiver = open_for_transfer(ADJACENT_SOURCE, "unpaired");
    let sender = open_for_transfer(ADJACENT_SOURCE, "unpaired");
    let base = receiver.encode_state_vector_v1();
    replace(&sender, 3, 6, "Z");
    let (update, sidecar) = transfer(&sender, &base);
    receiver
        .apply_local_update_with_provenance(&update, &sidecar)
        .unwrap();
    assert_splices(&receiver, &[(3, 6, 3, "Z")]);
    let base = receiver.encode_state_vector_v1();
    replace(&sender, 0, 3, "X");
    let update = sender.encode_diff_v1(&base).unwrap();
    receiver.apply_local_update_v1(&update).unwrap();
    assert_unproven(&receiver);
    let (update, sidecar) = transfer(&sender, &receiver.encode_state_vector_v1());
    receiver
        .apply_local_update_with_provenance(&update, &sidecar)
        .unwrap();
    assert_unproven(&receiver);
}

#[test]
fn delete_only_sidecar_is_bound_to_the_exact_delete_set() {
    let content = text("aaaa");
    let receiver = open_for_transfer(&content, "delete");
    let correct = open_for_transfer(&content, "delete");
    let wrong = open_for_transfer(&content, "delete");
    let base = receiver.encode_state_vector_v1();
    correct
        .delete_range(&ctx(), StoryRange::new("body", 0, 1))
        .unwrap();
    wrong
        .delete_range(&ctx(), StoryRange::new("body", 2, 3))
        .unwrap();
    for doc in [&correct, &wrong] {
        use yrs::StateVector;
        use yrs::updates::decoder::Decode;

        assert_eq!(
            StateVector::decode_v1(&doc.encode_state_vector_v1()).unwrap(),
            StateVector::decode_v1(&base).unwrap(),
        );
    }
    let (update, _) = transfer(&correct, &base);
    let (other, swapped) = transfer(&wrong, &base);
    assert_ne!(update, other);
    receiver
        .apply_local_update_with_provenance(&update, &swapped)
        .unwrap();
    assert_unproven(&receiver);
}

#[test]
fn invalid_sidecar_leaves_another_occurrences_records_intact() {
    let content = format!(
        r#"{}</w:p><w:p w14:paraId="00000003">{}"#,
        text("abc"),
        text("aaaa"),
    );
    let receiver = open_for_transfer(&content, "siblings");
    let sender = open_for_transfer(&content, "siblings");
    let base = receiver.encode_state_vector_v1();
    sender
        .delete_range(&ctx(), StoryRange::new("body", 5, 6))
        .unwrap();
    let (update, sidecar) = transfer(&sender, &base);
    receiver
        .apply_local_update_with_provenance(&update, &sidecar)
        .unwrap();
    replace(&sender, 0, 1, "X");
    let (update, mut sidecar) = transfer(&sender, &receiver.encode_state_vector_v1());
    sidecar[1] ^= 1;
    receiver
        .apply_local_update_with_provenance(&update, &sidecar)
        .unwrap();
    assert_unproven(&receiver);
    let plan = receiver.paragraph_save_plan_from_records();
    let part = body_plan(&plan);
    assert_eq!(part.changed, [0, 1]);
    assert!(part.legacy_paragraphs.is_empty());
    assert_eq!(part.paragraph_patches.len(), 2);
    assert_eq!(part.paragraph_patches[1].ordinal, 1);
    assert_eq!(
        splice_summary(&part.paragraph_patches[1]),
        owned_splices(&[(1, 2, 1, "")]),
    );
}

#[test]
fn insertion_abutting_a_deletion_keeps_the_occurrence_unproven() {
    for (from, to) in [(0, 2), (1, 3), (2, 4)] {
        let doc = open(&text("aaaa"));
        doc.delete_range(&ctx(), StoryRange::new("body", from, to))
            .unwrap();
        doc.insert_text(
            &ctx(),
            Position::new("body", from),
            "b",
            FormatPolicy::Inherit,
        )
        .unwrap();
        assert_unproven(&doc);
    }
}

#[test]
fn replacement_conflicts_with_an_abutting_insertion_donated_by_removed_text() {
    let doc = open(ADJACENT_SOURCE);
    doc.insert_text(&ctx(), Position::new("body", 3), "X", FormatPolicy::Inherit)
        .unwrap();
    assert_splices(&doc, &[(3, 3, 2, "X")]);
    replace(&doc, 0, 3, "ABC");
    assert_unproven(&doc);
    assert_eq!(doc.paragraphs("body").unwrap()[0].text, "ABCXdefghi");
}

#[test]
fn a_sender_without_source_metadata_cannot_certify_a_transfer() {
    let receiver = open_for_transfer(ADJACENT_SOURCE, "shell");
    let sender = EditingDoc::new(72);
    sender
        .apply_update_v1(&receiver.encode_state_as_update_v1())
        .unwrap();
    let base = receiver.encode_state_vector_v1();
    replace(&sender, 0, 1, "X");
    let update = sender.encode_diff_v1(&base).unwrap();
    let sidecar = sender.encode_edit_provenance_for_transfer(&update, Some(&base));
    assert!(sidecar.is_empty());
    receiver
        .apply_local_update_with_provenance(&update, &sidecar)
        .unwrap();
    assert_unproven(&receiver);
}

#[test]
fn an_unpaired_prefix_deletion_skips_marking_without_records() {
    let receiver = open_for_transfer(ADJACENT_SOURCE, "prefix");
    let sender = open_for_transfer(ADJACENT_SOURCE, "prefix");
    let base = receiver.encode_state_vector_v1();
    sender
        .delete_range(&ctx(), StoryRange::new("body", 0, 1))
        .unwrap();
    receiver
        .apply_update_v1(&sender.encode_diff_v1(&base).unwrap())
        .unwrap();
    let state = receiver.encode_state_as_update_v1();
    let sidecar = receiver.encode_edit_provenance_for_transfer(&state, None);
    let value: serde_json::Value = serde_json::from_slice(&sidecar[1..sidecar.len() - 32]).unwrap();
    assert_eq!(value["entries"], json!({}));
    replace(&receiver, 1, 2, "X");
    assert_splices(&receiver, &[(0, 1, 0, ""), (2, 3, 2, "X")]);
}

#[test]
fn supplementary_plane_identities_keep_both_units_in_the_splice() {
    let doc = open(&text("a😀bc"));
    replace(&doc, 1, 3, "😃");
    replace(&doc, 3, 4, "X");
    assert_splices(&doc, &[(1, 3, 1, "😃"), (3, 4, 3, "X")]);
}

#[test]
fn matching_sidecar_can_carry_records_for_an_already_loaded_state() {
    let content = text("aaaa");
    let receiver = open_for_transfer(&content, "loaded");
    let sender = open_for_transfer(&content, "loaded");
    replace(&sender, 1, 2, "X");
    let base = receiver.encode_state_vector_v1();
    receiver
        .apply_local_update_v1(&sender.encode_diff_v1(&base).unwrap())
        .unwrap();
    let (update, sidecar) = transfer(&sender, &receiver.encode_state_vector_v1());
    receiver
        .apply_local_update_with_provenance(&update, &sidecar)
        .unwrap();
    assert_splices(&receiver, &[(1, 2, 1, "X")]);
}

fn bootstrap_body_plan(
    source: &[u8],
    state: &[u8],
    metadata: &[u8],
    sidecar: &[u8],
    use_local_provenance: bool,
) -> serde_json::Value {
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 0), Arc::new(|| 0.0));
    let peer = EditSessionCore::new(72, host);
    peer.bootstrap_peer_with_provenance(state, metadata, Some(source.to_vec()), sidecar)
        .unwrap();
    session_body_plan_with_provenance(&peer, use_local_provenance)
}

fn session_body_plan(session: &EditSessionCore) -> serde_json::Value {
    session_body_plan_with_provenance(session, true)
}

fn session_body_plan_with_provenance(
    session: &EditSessionCore,
    enabled: bool,
) -> serde_json::Value {
    let plan: serde_json::Value = serde_json::from_str(
        &session
            .paragraph_save_plan_with_local_provenance(enabled)
            .unwrap(),
    )
    .unwrap();
    plan["splicedParts"]
        .as_array()
        .unwrap()
        .iter()
        .find(|part| part["part"] == "word/document.xml")
        .unwrap()
        .clone()
}

#[test]
fn run_rewrite_batches_transfer_new_occurrences_with_different_deletion_retention() {
    let bytes = package(&format!(
        r#"{ADJACENT_SOURCE}</w:p><w:p w14:paraId="00000003">{ADJACENT_SOURCE}"#
    ));
    let seed = EditingDoc::new(71);
    seed_from_docx_with_generation(&seed, &bytes, "run-rewrites").unwrap();
    let paragraphs = seed.paragraphs("body").unwrap();
    let state = seed.encode_state_as_update_v1();
    let metadata = seed.encode_peer_metadata().unwrap();
    let sidecar = seed.encode_edit_provenance_for_transfer(&state, None);
    let bootstrap = |client, state: &[u8], sidecar: &[u8]| {
        let host = Host::new(Arc::new(|| 0), Arc::new(|| 0), Arc::new(|| 0.0));
        let session = EditSessionCore::new(client, host);
        session
            .bootstrap_peer_with_provenance(state, &metadata, Some(bytes.clone()), sidecar)
            .unwrap();
        session
    };
    let expected = owned_splices(&[(0, 3, 0, "ABC"), (3, 6, 3, "DEF")]);
    let assert_patches = |part: &serde_json::Value, count| {
        let patches: Vec<ParagraphPatchV1> =
            serde_json::from_value(part["paragraphPatches"].clone()).unwrap();
        assert_eq!(patches.len(), count);
        for (ordinal, patch) in patches.iter().enumerate() {
            assert_eq!(patch.ordinal as usize, ordinal);
            assert_eq!(splice_summary(patch), expected);
        }
    };

    for retain_deleted in [false, true] {
        let owner = bootstrap(72, &state, &sidecar);
        owner.track_undo();
        for (index, paragraph) in paragraphs.iter().enumerate() {
            let state = owner.encode_state();
            let sidecar = owner.encode_edit_provenance_for_transfer(&state, None);
            let draft = bootstrap(73 + index as u64, &state, &sidecar);
            if retain_deleted {
                draft.track_undo();
            }
            let base = draft.encode_state_vector();
            for (from, to, old, new) in [(3, 6, "def", "DEF"), (0, 3, "abc", "ABC")] {
                let position = |offset| json!({"paraId": paragraph.para_id, "offset": offset});
                let request = json!({
                    "expectVersion": draft.version(),
                    "source": "agent",
                    "history": "none",
                    "steps": [{
                        "op": "replaceText",
                        "target": {
                            "kind": "range", "story": "body", "view": "accepted",
                            "start": position(from), "end": position(to),
                        },
                        "expect": {"text": old},
                        "text": new,
                    }],
                });
                let result: serde_json::Value =
                    serde_json::from_str(&draft.apply_edits_json(&request.to_string()).unwrap())
                        .unwrap();
                assert_eq!(result["applied"], json!(true));
            }
            assert_patches(&session_body_plan(&draft), index + 1);
            let update = draft.encode_diff(&base).unwrap();
            let sidecar = draft.encode_edit_provenance_for_transfer(&update, Some(&base));
            assert!(!sidecar.is_empty());
            owner
                .apply_local_update_with_provenance(&update, &sidecar)
                .unwrap();
            assert_eq!(owner.encode_state() == draft.encode_state(), retain_deleted);
        }
        let state = owner.encode_state();
        let sidecar = owner.encode_edit_provenance_for_transfer(&state, None);
        let saved = bootstrap(75, &state, &sidecar);
        let part = session_body_plan(&saved);
        assert_patches(&part, 2);
        assert_eq!(part["legacyParagraphs"], json!([]));
    }
}

#[test]
fn matching_bootstrap_sidecar_carries_adjacent_splice_records() {
    let source = package(ADJACENT_SOURCE);
    let sender = EditingDoc::new(71);
    seed_from_docx_with_generation(&sender, &source, "bootstrap").unwrap();
    replace(&sender, 3, 6, "YZ");
    replace(&sender, 0, 3, "X");
    let state = sender.encode_state_as_update_v1();
    let sidecar = sender.encode_edit_provenance_for_transfer(&state, None);
    let metadata = sender.encode_peer_metadata().unwrap();
    let part = bootstrap_body_plan(&source, &state, &metadata, &sidecar, true);
    let patches: Vec<ParagraphPatchV1> =
        serde_json::from_value(part["paragraphPatches"].clone()).unwrap();
    assert_eq!(part["changed"], json!([0]));
    assert_eq!(part["legacyParagraphs"], json!([]));
    assert_eq!(patches.len(), 1);
    assert_eq!(
        splice_summary(&patches[0]),
        owned_splices(&[(0, 3, 0, "X"), (3, 6, 3, "YZ")]),
    );
}

#[test]
fn editor_save_plans_agree_after_unpaired_text_updates() {
    let source = package("<w:r><w:t>Footnote text.</w:t></w:r>");
    let seed = EditingDoc::new(71);
    seed_from_docx_with_generation(&seed, &source, "editor-save").unwrap();
    let para_id = seed.paragraphs("body").unwrap()[0].para_id.clone();
    let state = seed.encode_state_as_update_v1();
    let metadata = seed.encode_peer_metadata().unwrap();
    let host = || Host::new(Arc::new(|| 0), Arc::new(|| 0), Arc::new(|| 0.0));
    let author = EditSessionCore::new(72, host());
    let peer = EditSessionCore::new(73, host());
    for session in [&author, &peer] {
        session
            .bootstrap_peer(&state, &metadata, Some(source.clone()))
            .unwrap();
    }
    for (from, to, text) in [(8, 8, "X"), (8, 9, "Y"), (4, 5, "")] {
        author
            .replace_range("body", &para_id, from, &para_id, to, text, None, None)
            .unwrap();
    }
    let update = author.encode_diff(&peer.encode_state_vector()).unwrap();
    peer.apply_update(&update).unwrap();

    let local = author
        .paragraph_save_plan_with_local_provenance(true)
        .unwrap();
    let editor = author
        .paragraph_save_plan_with_local_provenance(false)
        .unwrap();
    assert_eq!(local, editor);
    assert_eq!(
        editor,
        peer.paragraph_save_plan_with_local_provenance(true)
            .unwrap()
    );
    assert_eq!(
        editor,
        peer.paragraph_save_plan_with_local_provenance(false)
            .unwrap()
    );
}

#[test]
fn bootstrap_sidecar_rejects_state_from_another_moment_or_document() {
    let source = package(ADJACENT_SOURCE);
    let sender = EditingDoc::new(71);
    seed_from_docx_with_generation(&sender, &source, "bootstrap").unwrap();
    replace(&sender, 3, 6, "YZ");
    let earlier = sender.encode_state_as_update_v1();
    replace(&sender, 0, 3, "X");
    let state = sender.encode_state_as_update_v1();
    let sidecar = sender.encode_edit_provenance_for_transfer(&state, None);
    assert!(!sidecar.is_empty());
    assert!(
        sender
            .encode_edit_provenance_for_transfer(&earlier, None)
            .is_empty()
    );

    let other = EditingDoc::new(71);
    seed_from_docx_with_generation(&other, &source, "other").unwrap();
    replace(&other, 3, 6, "YZ");
    replace(&other, 0, 3, "X");
    let foreign = other.encode_state_as_update_v1();
    for (doc, state) in [(&sender, earlier), (&other, foreign)] {
        let metadata = doc.encode_peer_metadata().unwrap();
        let part = bootstrap_body_plan(&source, &state, &metadata, &sidecar, true);
        assert_eq!(part["changed"], json!([0]));
        assert_eq!(
            part,
            bootstrap_body_plan(&source, &state, &metadata, &sidecar, false)
        );
    }
}

#[test]
fn filling_inline_text_keeps_run_properties_and_bookmark_edges() {
    let source = concat!(
        r#"<w:bookmarkStart w:id="1" w:name="box"/><w:sdt><w:sdtPr><w:id w:val="21"/><w:tag w:val="name"/><w:text/></w:sdtPr><w:sdtContent>"#,
        r#"<w:r w:rsidR="00AA0002" w:rsidRPr="00AA0003"><w:rPr><w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" w:hAnsi="MS Gothic" w:hint="eastAsia"/><w:bCs/><w:noProof/><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/><w:lang w:val="en-AU"/></w:rPr><w:t>old</w:t></w:r>"#,
        r#"</w:sdtContent></w:sdt><w:bookmarkEnd w:id="1"/><w:proofErr w:type="spellStart"/><w:r w:rsidR="00AA0004"><w:rPr><w:noProof/></w:rPr><w:t xml:space="preserve"> Yess</w:t></w:r><w:proofErr w:type="spellEnd"/>"#
    );
    let doc = open(source);
    let request: EditRequest = serde_json::from_value(json!({"expectVersion": doc.version().as_str(), "steps": [{"op":"setContentControlText","target":{"kind":"ooxmlId","ooxmlId":"21"},"text":"new"}]})).unwrap();
    doc.apply_edits(&request, &UndoSession::new())
        .unwrap()
        .unwrap();
    let (saved, warnings) = save_recorded_paragraph(&doc, source);
    assert_eq!(
        saved,
        document_xml(source).replace(">old<", ">new<"),
        "{warnings:?}"
    );
}
