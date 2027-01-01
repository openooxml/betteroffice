use std::collections::{BTreeSet, HashMap};
use std::sync::Arc;

use docx_edit::projection::{
    ProjectionError, ProjectionFamily, ProjectionInput, ProjectionOutput, ProjectionRevisionIds,
};
use docx_edit::save::session::{SessionSaveError, Unsupported};
use docx_edit::{
    EditCtx, EditingDoc, FormatPolicy, ListKind, Position, StoryRange, seed_from_docx,
    seed_from_docx_with_generation_and_limits,
};
use docx_parse::BlockContent;
use docx_parse::inline::{InlineNode, Run, RunContent};
use docx_parse::paragraph::{Paragraph, ParagraphContent};
use yrs::Any;

const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

fn seeded(body: &str) -> EditingDoc {
    seeded_with_parts(body, "", "", &[])
}

fn seeded_with_parts(
    body: &str,
    overrides: &str,
    relationships: &str,
    extra: &[(&str, String)],
) -> EditingDoc {
    let bytes = package_with_parts(body, overrides, relationships, extra);
    let doc = EditingDoc::new(41);
    seed_from_docx(&doc, &bytes).unwrap();
    doc
}

fn package_with_parts(
    body: &str,
    overrides: &str,
    relationships: &str,
    extra: &[(&str, String)],
) -> Vec<u8> {
    let mut parts = [
        ("[Content_Types].xml", format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>{overrides}</Types>"#)),
        ("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="main" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned()),
        ("word/document.xml", format!(
            r#"<w:document xmlns:w="{WORD}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>{body}</w:body></w:document>"#
        )),
        ("word/_rels/document.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="numbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>{relationships}</Relationships>"#)),
        ("word/numbering.xml", format!(
            r#"<w:numbering xmlns:w="{WORD}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
        )),
    ].into_iter().map(|(path, xml)| (path.to_owned(), xml.into_bytes())).collect::<Vec<_>>();
    parts.extend(
        extra
            .iter()
            .map(|(path, xml)| ((*path).to_owned(), xml.as_bytes().to_vec())),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn body(projection: &ProjectionOutput) -> &[BlockContent] {
    &projection.document.package.document.content
}

fn paragraph(block: &BlockContent) -> &Paragraph {
    let BlockContent::Paragraph(paragraph) = block else {
        panic!("expected paragraph")
    };
    paragraph
}

fn run(content: &ParagraphContent) -> &Run {
    let ParagraphContent::Inline(InlineNode::Run(run)) = content else {
        panic!("expected run")
    };
    run
}

fn text(paragraph: &Paragraph) -> String {
    paragraph
        .content
        .iter()
        .flat_map(|content| &run(content).content)
        .filter_map(|content| match content {
            RunContent::Text { text, .. } => Some(text.as_str()),
            _ => None,
        })
        .collect()
}

#[test]
fn projects_plain_paragraphs_in_session_order() {
    let doc = seeded(concat!(
        r#"<w:p w14:paraId="00000011" w14:textId="00000021"><w:r><w:t>A😀</w:t></w:r><w:r><w:t>B</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="00000012"/>"#,
        r#"<w:p w14:paraId="00000013"><w:r><w:t>Last</w:t></w:r></w:p>"#,
    ));
    let output = doc.project_document(&ProjectionInput::default()).unwrap();
    let [first, empty, last] = body(&output) else {
        panic!("expected three paragraphs")
    };
    let first = paragraph(first);
    assert_eq!(first.para_id.as_deref(), Some("00000011"));
    assert_eq!(first.text_id.as_deref(), Some("00000021"));
    assert_eq!(first.source_ordinal, Some(0));
    assert_eq!(first.content.len(), 2);
    assert_eq!(text(first), "A😀B");
    assert!(paragraph(empty).content.is_empty());
    assert_eq!(text(paragraph(last)), "Last");
    assert_eq!(
        output.paragraph_session_keys,
        ["00000011", "00000012", "00000013"]
    );
    assert!(output.created_list_sites.is_empty());
    assert!(output.session_revision_placeholders.is_empty());
}

#[test]
fn projection_after_edit_matches_freshly_opened_copy() {
    let bytes = package_with_parts(
        r#"<w:p w14:paraId="00000011"><w:r><w:rPr><w:i/></w:rPr><w:t>AB</w:t></w:r></w:p>"#,
        "",
        "",
        &[],
    );
    let doc = EditingDoc::new(41);
    let fresh = EditingDoc::new(41);
    seed_from_docx(&doc, &bytes).unwrap();
    let before = doc.project_document_json("{}").unwrap();
    seed_from_docx(&fresh, &bytes).unwrap();

    let ctx = EditCtx::local("Ada", "2026-09-24T00:00:00Z");
    for copy in [&doc, &fresh] {
        copy.insert_text(&ctx, Position::new("body", 1), "!", FormatPolicy::Inherit)
            .unwrap();
    }

    let after = doc.project_document_json("{}").unwrap();
    let fresh_after = fresh.project_document_json("{}").unwrap();
    assert_ne!(after, before);
    assert_eq!(after, fresh_after);
}

#[test]
fn projects_source_and_session_revisions_as_tracked_wrappers() {
    let doc = seeded(
        r#"<w:p w14:paraId="00000031"><w:r><w:t xml:space="preserve">A </w:t></w:r><w:ins w:id="7" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>B</w:t></w:r></w:ins><w:del w:id="8" w:author="Source"><w:r><w:delText>C</w:delText></w:r></w:del></w:p>"#,
    );
    let ctx = EditCtx::local("Ada", "2026-09-24T00:00:00Z").suggesting();
    doc.insert_text(&ctx, Position::new("body", 0), "N", FormatPolicy::Inherit)
        .unwrap();
    let projection = doc.project_document(&ProjectionInput::default()).unwrap();

    let tracked: Vec<_> = paragraph(&body(&projection)[0])
        .content
        .iter()
        .filter_map(|content| match content {
            ParagraphContent::Tracked(change) => Some((
                change.node_type.as_str(),
                change.info.id,
                change.info.author.as_str(),
                change.info.date.as_deref(),
            )),
            _ => None,
        })
        .collect();
    let [session] = projection
        .session_revision_placeholders
        .iter()
        .copied()
        .collect::<Vec<_>>()[..]
    else {
        panic!("expected one session revision");
    };
    assert_eq!(
        tracked,
        [
            (
                "insertion",
                session as f64,
                "Ada",
                Some("2026-09-24T00:00:00Z")
            ),
            ("insertion", 7.0, "Source", Some("2025-01-01T00:00:00Z")),
            ("deletion", 8.0, "Source", None),
        ]
    );
    assert!(
        projection
            .deferred
            .iter()
            .all(|deferral| !matches!(deferral.kind.as_str(), "ins" | "del")),
        "{:?}",
        projection.deferred
    );
}

#[test]
fn projects_a_deletion_inside_another_reviewers_insertion() {
    docx_parse::xml::read_fields_in_changes(true);
    let doc = seeded(
        r#"<w:p w14:paraId="00000031"><w:ins w:id="12" w:author="Alice"><w:del w:id="13" w:author="Bob"><w:r><w:rPr><w:b/></w:rPr><w:delText>bold </w:delText></w:r><w:r><w:delText>struck</w:delText></w:r></w:del></w:ins></w:p>"#,
    );
    let projection = doc.project_document(&ProjectionInput::default()).unwrap();
    let [ParagraphContent::Tracked(outer)] = paragraph(&body(&projection)[0]).content.as_slice()
    else {
        panic!("expected an insertion");
    };
    let [InlineNode::Tracked(inner)] = outer.content.as_slice() else {
        panic!("expected a single nested deletion");
    };
    assert_eq!(outer.node_type, "insertion");
    assert_eq!(outer.info.author, "Alice");
    assert_eq!(inner.node_type, "deletion");
    assert_eq!(inner.info.author, "Bob");
    assert_eq!(inner.info.id, 13.0);
    assert_eq!(inner.content.len(), 2);
    let plain = seeded(
        r#"<w:p w14:paraId="00000031"><w:r><w:rPr><w:b/></w:rPr><w:t>bold </w:t></w:r><w:r><w:t>struck</w:t></w:r></w:p>"#,
    );
    let baseline = plain.project_document(&ProjectionInput::default()).unwrap();
    assert_eq!(projection.deferred, baseline.deferred);
}

const REVISION_41_1_PLACEHOLDER: u64 = 7_265_403_427_571_727;

fn suggested_insertion(body: &str) -> EditingDoc {
    let doc = seeded(body);
    suggest_insertion(&doc, "41:1");
    doc
}

fn suggest_insertion(doc: &EditingDoc, expected_revision_id: &str) {
    let ctx = EditCtx::local("Ada", "2026-09-24T00:00:00Z").suggesting();
    let receipt = doc
        .insert_text(
            &ctx,
            Position::new("body", 0),
            "New ",
            FormatPolicy::Inherit,
        )
        .unwrap();
    assert_eq!(receipt.revision_ids, [expected_revision_id]);
}

fn mapped_insertion(id: f64) -> ProjectionInput {
    ProjectionInput {
        revision_ids: [(
            "41:1".to_owned(),
            ProjectionRevisionIds {
                insertion: Some(id),
                deletion: None,
            },
        )]
        .into(),
        ..ProjectionInput::default()
    }
}

fn saved_document_xml(doc: &EditingDoc) -> String {
    let saved = doc.save_docx().unwrap();
    let (_, xml) = ooxml_opc::unzip_parts(&saved.bytes)
        .unwrap()
        .into_iter()
        .find(|(path, _)| path == "word/document.xml")
        .unwrap();
    String::from_utf8(xml).unwrap()
}

fn assert_source_insertion_refusal(doc: &EditingDoc) {
    let result = doc.save_docx();
    assert!(
        matches!(
            result,
            Err(SessionSaveError::Unsupported(Unsupported::Paragraph {
                family: ProjectionFamily::Markers,
                ref kind,
                ..
            })) if kind == "ins"
        ),
        "{result:?}"
    );
}

#[test]
fn repro_m1_projection_switches_revision_id_mappings_in_both_orders() {
    let default = ProjectionInput::default();
    let mapped = mapped_insertion(777.0);
    let project = |doc: &EditingDoc, input: &ProjectionInput| {
        let output = doc.project_document(input).unwrap();
        let ParagraphContent::Tracked(change) = &paragraph(&body(&output)[0]).content[0] else {
            panic!("expected suggested insertion")
        };
        (change.info.id, output.session_revision_placeholders)
    };
    let source = r#"<w:p w14:paraId="00000031"><w:r><w:t>Text</w:t></w:r></w:p>"#;
    let default_first = suggested_insertion(source);
    let mapped_first = suggested_insertion(source);
    let actual = [
        project(&default_first, &default),
        project(&default_first, &mapped),
        project(&mapped_first, &mapped),
        project(&mapped_first, &default),
    ];
    let placeholder = (
        REVISION_41_1_PLACEHOLDER as f64,
        BTreeSet::from([REVISION_41_1_PLACEHOLDER]),
    );
    let explicit = (777.0, BTreeSet::new());
    assert_eq!(
        actual,
        [placeholder.clone(), explicit.clone(), explicit, placeholder]
    );
}

#[test]
fn repro_m1_cached_projection_revision_ids_leak_into_save() {
    let plain = r#"<w:p w14:paraId="00000031"><w:r><w:t>Text</w:t></w:r></w:p>"#;
    let tracked = r#"<w:p w14:paraId="00000031"><w:r><w:t>Text</w:t></w:r><w:ins w:id="11" w:author="Source"><w:r><w:t>old</w:t></w:r></w:ins></w:p>"#;
    let plain = suggested_insertion(plain);
    plain.project_document(&mapped_insertion(777.0)).unwrap();
    let xml = saved_document_xml(&plain);
    assert!(xml.contains(r#"<w:ins w:id="1" w:author="Ada""#), "{xml}");
    assert_eq!(saved_document_xml(&plain), xml);

    let tracked = suggested_insertion(tracked);
    tracked.project_document(&mapped_insertion(11.0)).unwrap();
    assert_source_insertion_refusal(&tracked);
}

const READ1_BODY: &str = r#"<w:p w14:paraId="00000031"><w:r><w:t>Text</w:t></w:r></w:p>"#;
const READ1_NOTE_RELS: &str = concat!(
    r#"<Relationship Id="notes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="extra-notes.xml"/>"#,
    r#"<Relationship Id="endnotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="extra-endnotes.xml"/>"#,
);
/// The usual footnotes, and a second part of that kind, which is not read.
const READ1_TWO_NOTE_RELS: &str = concat!(
    r#"<Relationship Id="usual" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>"#,
    r#"<Relationship Id="notes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="extra-notes.xml"/>"#,
);

#[test]
fn read1_n3_reserves_ids_without_parsing_note_targets() {
    let text = "x".repeat(32_768);
    let bytes = package_with_parts(
        READ1_BODY,
        "",
        READ1_TWO_NOTE_RELS,
        &[
            (
                "word/footnotes.xml",
                format!(
                    r#"<w:footnotes xmlns:w="{WORD}"><w:footnote w:id="1"><w:p><w:ins w:id="2" w:author="Source"><w:bookmarkStart w:id="8" w:name="reserved"/><w:r><w:t>Note</w:t></w:r><w:bookmarkEnd w:id="8"/></w:ins></w:p></w:footnote></w:footnotes>"#
                ),
            ),
            (
                "word/extra-notes.xml",
                format!(
                    r#"<w:footnotes xmlns:w="{WORD}"><w:footnote w:id="10"><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:footnote></w:footnotes>"#
                ),
            ),
        ],
    );
    let doc = EditingDoc::new(41);
    let limits = docx_parse::ParseLimits {
        max_xml_text_bytes: 16_384,
        ..docx_parse::ParseLimits::default()
    };
    seed_from_docx_with_generation_and_limits(&doc, &bytes, "read1-n3", &limits, true).unwrap();
    suggest_insertion(&doc, "41:2");
    let xml = saved_document_xml(&doc);
    assert!(xml.contains(r#"<w:ins w:id="11" w:author="Ada""#), "{xml}");
}

#[test]
fn read1_n5_allows_save_with_malformed_unread_note_target() {
    let doc = seeded_with_parts(
        READ1_BODY,
        "",
        READ1_TWO_NOTE_RELS,
        &[
            (
                "word/footnotes.xml",
                format!(r#"<w:footnotes xmlns:w="{WORD}"/>"#),
            ),
            (
                "word/extra-notes.xml",
                format!(r#"<w:footnotes xmlns:w="{WORD}"><w:p></w:footnotes>"#),
            ),
        ],
    );
    suggest_insertion(&doc, "41:1");
    let xml = saved_document_xml(&doc);
    assert!(xml.contains(r#"<w:ins w:id="1" w:author="Ada""#), "{xml}");
}

#[test]
fn malformed_notes_are_refused_whatever_their_part_is_named() {
    let notes = format!(r#"<w:footnotes xmlns:w="{WORD}"><w:p></w:footnotes>"#);
    let refusal = |name: &str| {
        let rels = READ1_NOTE_RELS.replace("extra-notes.xml", name);
        let path = format!("word/{name}");
        let bytes = package_with_parts(READ1_BODY, "", &rels, &[(path.as_str(), notes.clone())]);
        let seeded = seed_from_docx(&EditingDoc::new(41), &bytes);
        seeded.map(|_| ()).unwrap_err().to_string()
    };
    let usual = refusal("footnotes.xml");
    assert!(usual.contains("malformed XML"), "{usual}");
    assert_eq!(refusal("extra-notes.xml"), usual);
}

#[test]
fn read1_u1_reserves_ids_from_all_parts_and_prefixes() {
    let doc = seeded_with_parts(
        READ1_BODY,
        "",
        READ1_NOTE_RELS,
        &[
            (
                "customXml/item1.xml",
                format!(r#"<m:ins xmlns:m="{WORD}" m:id = '999'/>"#),
            ),
            (
                "word/extra-notes.xml",
                format!(r#"<w:ins xmlns:w="{WORD}" w:id="998"/>"#),
            ),
            (
                "word/footnotes.xml",
                format!(
                    r#"<w:footnotes xmlns:w="{WORD}"><w:footnote w:id="1"><w:p><w:ins w:id="8" w:author="Source"><w:r><w:t>Note</w:t></w:r></w:ins></w:p></w:footnote></w:footnotes>"#
                ),
            ),
        ],
    );
    suggest_insertion(&doc, "41:1");
    let xml = saved_document_xml(&doc);
    assert!(
        xml.contains(r#"<w:ins w:id="1000" w:author="Ada""#),
        "{xml}"
    );
}

#[test]
fn suggested_insertion_reserves_id_from_non_default_footnotes_target() {
    let doc = seeded_with_parts(
        READ1_BODY,
        r#"<Override PartName="/word/extra-notes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>"#,
        READ1_NOTE_RELS,
        &[(
            "word/extra-notes.xml",
            format!(
                r#"<w:footnotes xmlns:w="{WORD}"><w:footnote w:id="1"><w:p/></w:footnote></w:footnotes>"#
            ),
        )],
    );
    suggest_insertion(&doc, "41:2");
    let xml = saved_document_xml(&doc);
    assert!(xml.contains(r#"<w:ins w:id="2" w:author="Ada""#), "{xml}");
}

#[test]
fn assigns_revision_ids_with_a_utf16be_part() {
    let package = package_with_parts(READ1_BODY, "", "", &[]);
    let mut parts = ooxml_opc::unzip_parts(&package).unwrap();
    let xml = format!(r#"<w:ins xmlns:w="{WORD}" w:id="1"/>"#);
    let bytes = [0xfe, 0xff]
        .into_iter()
        .chain(xml.encode_utf16().flat_map(u16::to_be_bytes))
        .collect();
    parts.push(("customXml/item1.XML".to_owned(), bytes));
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let doc = EditingDoc::new(41);
    seed_from_docx(&doc, &bytes).unwrap();
    suggest_insertion(&doc, "41:1");
    let xml = saved_document_xml(&doc);
    assert!(xml.contains(r#"<w:ins w:id="2" w:author="Ada""#), "{xml}");
}

#[test]
fn suggested_insertion_saves_with_unresolvable_footnotes_target() {
    let doc = seeded_with_parts(
        READ1_BODY,
        "",
        r#"<Relationship Id="notes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="../../footnotes.xml"/>"#,
        &[],
    );
    suggest_insertion(&doc, "41:1");
    let xml = saved_document_xml(&doc);
    assert!(xml.contains(r#"<w:ins w:id="1" w:author="Ada""#), "{xml}");
}

#[test]
fn read1_n6_cached_saves_refuse_source_rewrites_and_json_keeps_numeric_ids() {
    let doc = suggested_insertion(
        r#"<w:p w14:paraId="00000031"><w:r><w:t>Text</w:t></w:r><w:ins w:id="11" w:author="Source"><w:r><w:t>old</w:t></w:r></w:ins></w:p>"#,
    );
    assert_source_insertion_refusal(&doc);
    assert_source_insertion_refusal(&doc);

    let json: serde_json::Value =
        serde_json::from_str(&doc.project_document_json("{}").unwrap()).unwrap();
    let content = json["document"]["package"]["document"]["content"][0]["content"]
        .as_array()
        .unwrap();
    let insertion_ids: Vec<_> = content
        .iter()
        .filter(|node| node["type"] == "insertion")
        .map(|node| node["info"]["id"].as_f64())
        .collect();
    assert_eq!(
        insertion_ids,
        [Some(REVISION_41_1_PLACEHOLDER as f64), Some(11.0)]
    );
}

#[test]
fn repro_m6_refuses_edit_when_source_revision_id_matches_placeholder() {
    let doc = suggested_insertion(&format!(
        r#"<w:p w14:paraId="00000031"><w:r><w:t>Text</w:t></w:r><w:ins w:id="{REVISION_41_1_PLACEHOLDER}" w:author="Source"><w:r><w:t>old</w:t></w:r></w:ins></w:p>"#
    ));
    assert_source_insertion_refusal(&doc);
}

#[test]
fn restores_authored_run_properties_and_boundaries() {
    let doc = seeded(concat!(
        r#"<w:p><w:r><w:rPr><w:b w:val="0"/><w:i/><w:sz w:val="26"/><w:rFonts w:ascii="Arial" w:eastAsia="Yu Gothic"/><w:lang w:val="en-US" w:eastAsia="ja-JP"/></w:rPr><w:t>First</w:t></w:r>"#,
        r#"<w:r><w:rPr><w:b/></w:rPr><w:t>Second</w:t></w:r></w:p>"#,
    ));
    let output = doc.project_document(&ProjectionInput::default()).unwrap();
    let [first, second] = paragraph(&body(&output)[0]).content.as_slice() else {
        panic!("expected both runs");
    };
    let format = run(first).formatting.as_ref().unwrap();
    assert_eq!(format.bold, Some(false));
    assert_eq!(format.italic, Some(true));
    assert_eq!(format.font_size, Some(26.0));
    let fonts = format.font_family.as_ref().unwrap();
    assert_eq!(fonts.ascii.as_deref(), Some("Arial"));
    assert_eq!(fonts.east_asia.as_deref(), Some("Yu Gothic"));
    let language = format.language.as_ref().unwrap();
    assert_eq!(language.latin.as_deref(), Some("en-US"));
    assert_eq!(language.east_asia.as_deref(), Some("ja-JP"));
    assert_eq!(run(second).formatting.as_ref().unwrap().bold, Some(true));
}

#[test]
fn repro_m4_surviving_run_hint_matches_typescript() {
    let doc = seeded(concat!(
        r#"<w:p><w:r><w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr><w:t>a</w:t></w:r>"#,
        r#"<w:r><w:rPr><w:rFonts w:hint="cs"/></w:rPr><w:t>b</w:t></w:r></w:p>"#,
    ));
    let ctx = EditCtx::local("Ada", "2026-09-24T00:00:00Z");
    doc.delete_range(&ctx, StoryRange::new("body", 0, 1))
        .unwrap();
    doc.insert_text(&ctx, Position::new("body", 1), "ba", FormatPolicy::Inherit)
        .unwrap();
    let output = doc.project_document(&ProjectionInput::default()).unwrap();
    let projected = paragraph(&body(&output)[0]);
    assert_eq!(text(projected), "bba");
    let fonts = run(&projected.content[0])
        .formatting
        .as_ref()
        .and_then(|format| format.font_family.as_ref())
        .unwrap();
    assert_eq!(fonts.hint.as_deref(), Some("eastAsia"));
}

#[test]
fn projects_live_language_on_runs_of_new_paragraphs() {
    let doc = seeded("<w:p><w:r><w:t>AB</w:t></w:r></w:p>");
    let ctx = EditCtx::local("Ada", "2026-09-24T00:00:00Z");
    let split = doc
        .split_paragraph(&ctx, Position::new("body", 2), None)
        .unwrap();
    doc.insert_text(&ctx, Position::new("body", 3), "New", FormatPolicy::Inherit)
        .unwrap();
    let id = &split.second_para_id;
    assert!(
        !doc.paragraphs("body").unwrap()[1]
            .properties
            .contains_key("_originalRunBoundaries")
    );
    let original = Any::from(HashMap::from([(
        "runProperties".to_owned(),
        Any::from(HashMap::from([(
            "language".to_owned(),
            Any::from(HashMap::from([
                ("latin".to_owned(), Any::from("en-US")),
                ("eastAsia".to_owned(), Any::from("ja-JP")),
                ("bidi".to_owned(), Any::from("ar-SA")),
            ])),
        )])),
    )]));
    for (formatting, east_asia) in [(Any::Null, None), (original, Some("ja-JP"))] {
        doc.set_paragraph_attr(id, "_originalFormatting", formatting)
            .unwrap();
        doc.set_paragraph_attr(
            id,
            "language",
            Any::from(HashMap::from([
                ("latin".to_owned(), Any::from("fr-FR")),
                ("bidi".to_owned(), Any::Null),
            ])),
        )
        .unwrap();
        let output = doc.project_document(&ProjectionInput::default()).unwrap();
        let projected = paragraph(&body(&output)[1]);
        assert_eq!(projected.source_ordinal, None);
        let language = run(&projected.content[0])
            .formatting
            .as_ref()
            .and_then(|format| format.language.as_ref())
            .unwrap();
        assert_eq!(language.latin.as_deref(), Some("fr-FR"));
        assert_eq!(language.east_asia.as_deref(), east_asia);
        assert_eq!(language.bidi, None);
    }
}

#[test]
fn defers_boundary_only_breaks_and_note_number_marks() {
    let doc = seeded(concat!(
        r#"<w:p><w:r><w:br w:type="page"/><w:t>Leading</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>Note</w:t></w:r></w:p>"#,
    ));
    let output = doc.project_document(&ProjectionInput::default()).unwrap();
    for (kind, paragraph) in [("pageBreak", 0), ("noteMarks", 1)] {
        assert!(
            output.deferred.iter().any(|entry| {
                entry.family == ProjectionFamily::Fields
                    && entry.kind == kind
                    && entry.story_id == "body"
                    && entry.paragraph == Some(paragraph)
            }),
            "missing {kind} deferral"
        );
    }
}

#[test]
fn removes_cleared_source_paragraph_markers() {
    let doc = seeded(concat!(
        r#"<w:p><w:pPr><w:rPr><w:ins w:id="1" w:author="Ada"/><w:del w:id="2" w:author="Ada"/></w:rPr>"#,
        r#"<w:pPrChange w:id="3" w:author="Ada"><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange></w:pPr>"#,
        r#"<w:bookmarkStart w:id="4" w:name="keep"/><w:r><w:t>Text</w:t></w:r><w:bookmarkEnd w:id="4"/></w:p>"#,
    ));
    let input = ProjectionInput::default();
    let source = doc.project_document(&input).unwrap();
    let original = paragraph(&body(&source)[0]);
    assert!(original.p_pr_ins.is_some());
    assert!(original.p_pr_del.is_some());
    assert!(original.property_changes.is_some());
    assert!(
        original
            .content
            .iter()
            .any(|entry| entry.node_type() == "bookmarkStart")
    );

    let id = &doc.paragraphs("body").unwrap()[0].para_id;
    for kind in ["pPrIns", "pPrDel"] {
        doc.set_paragraph_attr(id, kind, Any::Null).unwrap();
    }
    for kind in ["pPrChange", "bookmarks"] {
        doc.set_paragraph_attr(id, kind, Any::Array(Arc::from([])))
            .unwrap();
    }
    let output = doc.project_document(&input).unwrap();
    let projected = paragraph(&body(&output)[0]);
    assert!(projected.p_pr_ins.is_none());
    assert!(projected.p_pr_del.is_none());
    assert!(projected.property_changes.is_none());
    assert_eq!(text(projected), "Text");
}

#[test]
fn repro_m8_defers_malformed_paragraph_insertion_mark() {
    let doc = seeded("<w:p><w:r><w:t>Text</w:t></w:r></w:p>");
    let id = &doc.paragraphs("body").unwrap()[0].para_id;
    doc.set_paragraph_attr(id, "pPrIns", Any::Bool(true))
        .unwrap();
    let output = doc.project_document(&ProjectionInput::default()).unwrap();
    assert!(output.deferred.iter().any(|entry| {
        entry.family == ProjectionFamily::Markers
            && entry.kind == "pPrIns"
            && entry.story_id == "body"
            && entry.paragraph == Some(0)
    }));
}

#[test]
fn defers_the_referenced_session_list_definition() {
    let doc = seeded("<w:p><w:r><w:t>List text</w:t></w:r></w:p>");
    let id = &doc.paragraphs("body").unwrap()[0].para_id;
    let ctx = EditCtx::local("Ada", "2026-09-24T00:00:00Z");
    let attrs = doc
        .ensure_list_definition(&ctx, "body", id, ListKind::Bullet)
        .unwrap();
    assert_eq!(doc.created_list_definitions().len(), 1);
    for (key, value) in attrs {
        doc.set_paragraph_attr(id, key, value).unwrap();
    }
    let output = doc.project_document(&ProjectionInput::default()).unwrap();
    assert!(output.deferred.iter().any(|entry| {
        entry.family == ProjectionFamily::StoriesAux
            && entry.kind == "listDef"
            && entry.story_id == "body"
            && entry.paragraph == Some(0)
    }));
}

#[test]
fn projects_authored_paragraph_properties_and_numbering() {
    let doc = seeded(concat!(
        r#"<w:p><w:pPr><w:jc w:val="right"/><w:spacing w:before="120" w:after="0" w:line="320" w:lineRule="exact"/>"#,
        r#"<w:ind w:left="480" w:hanging="240"/><w:keepNext/><w:widowControl w:val="0"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Numbered</w:t></w:r></w:p>"#,
    ));
    let result = doc.project_document(&ProjectionInput::default()).unwrap();
    let format = paragraph(&body(&result)[0]).formatting.as_ref().unwrap();
    assert_eq!(format.alignment.as_deref(), Some("right"));
    assert_eq!(format.space_before, Some(120.0));
    assert_eq!(format.space_after, Some(0.0));
    assert_eq!(format.line_spacing, Some(320.0));
    assert_eq!(format.line_spacing_rule.as_deref(), Some("exact"));
    assert_eq!(format.indent_left, Some(480.0));
    assert_eq!(format.hanging_indent, Some(true));
    assert_eq!(format.keep_next, Some(true));
    assert_eq!(format.widow_control, Some(false));
    let numbering = format.num_pr.as_ref().unwrap();
    assert_eq!(numbering.num_id, Some(1.0));
    assert_eq!(numbering.ilvl, Some(0.0));
}

#[test]
fn reprojects_after_an_edit_even_when_no_roots_are_requested() {
    let doc = seeded(r#"<w:p w14:paraId="00000011"><w:r><w:t>A😀Z</w:t></w:r></w:p>"#);
    let defaults = ProjectionInput::default();
    let before = doc.project_document(&defaults).unwrap();
    doc.insert_text(
        &EditCtx::local("Ada", "2026-09-24T00:00:00Z"),
        Position::new("body", 3),
        "!",
        FormatPolicy::Inherit,
    )
    .unwrap();
    let story = doc.project_story("body", &defaults).unwrap();
    let partial = doc
        .project_document(&ProjectionInput {
            root_stories: Some(BTreeSet::new()),
            ..ProjectionInput::default()
        })
        .unwrap();
    assert_eq!(text(paragraph(&body(&partial)[0])), "A😀!Z");
    let after = doc.project_document(&defaults).unwrap();
    assert_eq!(text(paragraph(&body(&after)[0])), "A😀!Z");
    assert_eq!(story.blocks.as_slice(), body(&after));
    assert_eq!(after.paragraph_session_keys, before.paragraph_session_keys);
    assert_eq!(story.paragraph_session_keys, after.paragraph_session_keys);
}

#[test]
fn defers_tab_in_its_paragraph_and_carries_the_source_tab() {
    let doc = seeded(r#"<w:p><w:r><w:t>A</w:t><w:tab/><w:t>B</w:t></w:r></w:p>"#);
    let output = doc.project_document(&ProjectionInput::default()).unwrap();
    let tab = output
        .deferred
        .iter()
        .find(|deferred| deferred.kind == "tab")
        .unwrap();
    assert_eq!(tab.family, ProjectionFamily::Fields);
    assert_eq!(tab.story_id, "body");
    assert_eq!(tab.paragraph, Some(0));
    let content = &paragraph(&body(&output)[0]).content;
    assert!(
        content
            .iter()
            .any(|content| run(content).content.contains(&RunContent::Tab))
    );
    assert_eq!(text(paragraph(&body(&output)[0])), "AB");
}

#[test]
fn carries_a_deferred_table_without_projecting_its_paragraph_keys() {
    let doc = seeded(concat!(
        r#"<w:p w14:paraId="00000011"><w:r><w:t>First</w:t></w:r></w:p>"#,
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
        r#"<w:p w14:paraId="00000012"><w:r><w:t>Last</w:t></w:r></w:p>"#,
    ));
    let output = doc.project_document(&ProjectionInput::default()).unwrap();
    let [first, BlockContent::Table(table), last] = body(&output) else {
        panic!("expected a table between two paragraphs");
    };
    assert_eq!(text(paragraph(first)), "First");
    assert_eq!(text(paragraph(&table.rows[0].cells[0].content[0])), "Cell");
    assert_eq!(text(paragraph(last)), "Last");
    assert_eq!(output.paragraph_session_keys, ["00000011", "00000012"]);
    assert!(output.deferred.iter().any(|deferral| {
        deferral.family == ProjectionFamily::Tables
            && deferral.kind == "table"
            && deferral.story_id == "body"
            && deferral.paragraph == Some(1)
    }));
}

const TABLE_LEVELS: usize = 5;
const DEEP_MARKER: &str = "innermost-projection-depth-marker";

fn nested_tables(levels: usize) -> String {
    let open = r#"<w:tbl><w:tblGrid><w:gridCol w:w="1440"/></w:tblGrid><w:tr><w:tc>"#;
    let close = "</w:tc></w:tr></w:tbl>";
    let field = r#"<w:p><w:fldSimple w:instr="DATE"><w:r><w:t>field result</w:t></w:r></w:fldSimple></w:p>"#;
    format!(
        "{field}{}<w:p><w:r><w:t>{DEEP_MARKER}</w:t></w:r></w:p>{}<w:p/>",
        open.repeat(levels),
        close.repeat(levels),
    )
}

fn json_nesting(json: &str) -> usize {
    let (mut depth, mut maximum) = (0, 0);
    let (mut quoted, mut escaped) = (false, false);
    for byte in json.bytes() {
        if escaped {
            escaped = false;
        } else if quoted {
            escaped = byte == b'\\';
            quoted = byte != b'"';
        } else {
            match byte {
                b'"' => quoted = true,
                b'[' | b'{' => {
                    depth += 1;
                    maximum = maximum.max(depth);
                }
                b']' | b'}' => depth -= 1,
                _ => {}
            }
        }
    }
    assert_eq!(depth, 0);
    maximum
}

fn assert_nested_table_marker(mut blocks: &[BlockContent], levels: usize) {
    for level in 0..levels {
        let table = blocks
            .iter()
            .find_map(|block| match block {
                BlockContent::Table(table) => Some(table),
                _ => None,
            })
            .unwrap_or_else(|| panic!("missing table level {}", level + 1));
        blocks = &table.rows[0].cells[0].content;
    }
    let [inner] = blocks else {
        panic!("expected the innermost paragraph")
    };
    assert_eq!(text(paragraph(inner)), DEEP_MARKER);
}

#[test]
fn projects_five_nested_tables() {
    let levels = TABLE_LEVELS;
    let doc = seeded(&nested_tables(levels));
    let input = ProjectionInput::default();
    let document = doc.project_document(&input).unwrap();
    let story = doc.project_story("body", &input).unwrap();
    assert_nested_table_marker(body(&document), levels);
    assert_nested_table_marker(&story.blocks, levels);

    let document_json = doc.project_document_json("{}").unwrap();
    let story_json = doc.project_story_json("body", "{}").unwrap();
    assert!(document_json.contains(DEEP_MARKER));
    assert!(story_json.contains(DEEP_MARKER));
    assert_eq!(json_nesting(&document_json), 6 * levels + 10);
    assert_eq!(json_nesting(&story_json), 6 * levels + 7);
}

#[test]
fn reports_each_deferred_session_table_without_recursing_through_the_tables() {
    for levels in [1, TABLE_LEVELS] {
        let doc = seeded("<w:p/>");
        let ctx = EditCtx::local("Ada", "2026-09-24T00:00:00Z");
        let mut story = "body".to_owned();
        let mut owners = Vec::new();
        for _ in 0..levels {
            let receipt = doc
                .insert_table(&ctx, Position::new(&story, 0), 1, 1)
                .unwrap();
            owners.push(story);
            story = receipt.created_story_ids.into_iter().next().unwrap();
        }
        doc.insert_text(
            &ctx,
            Position::new(&story, 0),
            DEEP_MARKER,
            FormatPolicy::Inherit,
        )
        .unwrap();
        for json in [
            doc.project_document_json("{}").unwrap(),
            doc.project_story_json("body", "{}").unwrap(),
        ] {
            let wire: serde_json::Value = serde_json::from_str(&json).unwrap();
            let tables: Vec<_> = wire["deferred"]
                .as_array()
                .unwrap()
                .iter()
                .filter(|entry| entry["family"] == "tables")
                .map(|entry| {
                    assert_eq!(entry["kind"], "table");
                    assert_eq!(entry["paragraph"], 0);
                    entry["storyId"].as_str().unwrap()
                })
                .collect();
            assert!(tables.iter().copied().eq(owners.iter().map(String::as_str)));
        }
    }
}

#[test]
fn accepts_deep_projection_input() {
    let doc = seeded("<w:p/>");
    let input = deep_projection_input("0");
    assert!(json_nesting(&input) > 128);
    let document = doc.project_document_json(&input).unwrap();
    assert!(document.contains("deep-host-block"));
    doc.project_story_json("body", &input).unwrap();
}

fn deep_projection_input(leaf: &str) -> String {
    let nested = format!("{}{leaf}{}", "[".repeat(129), "]".repeat(129));
    format!(
        concat!(
            r#"{{"host":{{"comments":[{{"id":1,"author":"Ada","content":[],"blockContent":["#,
            r#"{{"type":"rawXml","xml":"<deep-host-block/>","extension":{}}}]}}]}}}}"#,
        ),
        nested,
    )
}

#[test]
fn rejects_malformed_and_over_budget_projection_input() {
    let doc = seeded("<w:p/>");
    let error = doc
        .project_story_json("body", r#"{"host":{"styles":false}}"#)
        .unwrap_err();
    assert!(matches!(error, ProjectionError::InvalidInput(_)));
    let malformed = deep_projection_input("0 0");
    for error in [
        doc.project_document_json(&malformed).unwrap_err(),
        doc.project_story_json("body", &malformed).unwrap_err(),
    ] {
        assert!(matches!(
            error,
            ProjectionError::InvalidInput(message) if message == "expected ',' or ']' in JSON"
        ));
    }
    let input = format!("{}0{}", "[".repeat(1025), "]".repeat(1025));
    let error = doc.project_document_json(&input).unwrap_err();
    assert!(error.to_string().contains("JSON nesting exceeds 1024"));
}

fn seeded_with_auxiliary_stories() -> EditingDoc {
    let parts = [
        ("header", "header1", "header1", "hdr", "", "Header"),
        ("footer", "footer1", "footer1", "ftr", "", "Footer"),
        (
            "footnotes",
            "footnotes",
            "footnotes",
            "footnotes",
            "footnote",
            "Footnote",
        ),
        (
            "endnotes", "endnotes", "endnotes", "endnotes", "endnote", "Endnote",
        ),
    ];
    let mut overrides = String::new();
    let mut relationships = String::new();
    let mut extra = Vec::new();
    let paths: Vec<_> = parts
        .iter()
        .map(|(_, file, _, _, _, _)| format!("word/{file}.xml"))
        .collect();
    for ((kind, file, rel, tag, child, text), path) in parts.into_iter().zip(&paths) {
        use std::fmt::Write;
        write!(overrides, r#"<Override PartName="/{path}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>"#).unwrap();
        write!(relationships, r#"<Relationship Id="{rel}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{file}.xml"/>"#).unwrap();
        let paragraph = format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>");
        let content = if child.is_empty() {
            paragraph
        } else {
            format!(r#"<w:{child} w:id="1">{paragraph}</w:{child}>"#)
        };
        extra.push((
            path.as_str(),
            format!(r#"<w:{tag} xmlns:w="{WORD}">{content}</w:{tag}>"#),
        ));
    }
    seeded_with_parts(
        concat!(
            r#"<w:p w14:paraId="00000011"><w:r><w:t>Body</w:t></w:r></w:p>"#,
            r#"<w:sectPr><w:headerReference w:type="default" r:id="header1"/><w:footerReference w:type="default" r:id="footer1"/></w:sectPr>"#,
        ),
        &overrides,
        &relationships,
        &extra,
    )
}

#[test]
fn projects_each_root_as_the_matching_part_of_the_document() {
    let doc = seeded_with_auxiliary_stories();
    let input = ProjectionInput::default();
    let document = doc.project_document(&input).unwrap();
    let package = &document.document.package;
    let body = &package.document.content;
    let header = &package.header_entries.as_ref().unwrap()[0].1.content;
    let footer = &package.footer_entries.as_ref().unwrap()[0].1.content;
    let footnote = &package.footnotes.as_ref().unwrap()[0].content;
    let endnote = &package.endnotes.as_ref().unwrap()[0].content;
    let mut keys = Vec::new();
    let mut placeholders = BTreeSet::new();
    let mut sites = Vec::new();
    let mut deferred = Vec::new();
    for (id, blocks) in [
        ("body", body),
        ("en:1", endnote),
        ("fn:1", footnote),
        ("hf:footer1", footer),
        ("hf:header1", header),
    ] {
        let story = doc.project_story(id, &input).unwrap();
        assert_eq!(story.story_id, id);
        assert_eq!(&story.blocks, blocks);
        let offset = keys.len();
        keys.extend(story.paragraph_session_keys);
        placeholders.extend(story.session_revision_placeholders);
        sites.extend(story.created_list_sites.into_iter().map(|mut site| {
            site.paragraph += offset;
            site
        }));
        deferred.extend(story.deferred);
    }
    assert_eq!(document.paragraph_session_keys, keys);
    assert_eq!(document.session_revision_placeholders, placeholders);
    assert_eq!(document.created_list_sites, sites);
    assert_eq!(document.deferred, deferred);
}

#[cfg(debug_assertions)]
#[test]
fn projecting_a_header_does_not_visit_the_body() {
    let doc = seeded_with_auxiliary_stories();
    let header = doc
        .project_story("hf:header1", &ProjectionInput::default())
        .unwrap();
    assert_eq!(text(paragraph(&header.blocks[0])), "Header");
    assert!(doc.projection_has_visited_source_story("hf:header1"));
    assert!(!doc.projection_has_visited_source_story("body"));
}

#[test]
fn requires_a_retained_source() {
    let doc = EditingDoc::new(41);
    assert!(matches!(
        doc.project_document(&ProjectionInput::default()),
        Err(ProjectionError::MissingSource)
    ));
}
