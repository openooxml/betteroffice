use docx_edit::projection::ProjectionFamily;
use docx_edit::save::session::{SessionSaveError, SessionSaveOptions, Unsupported};
use docx_edit::{
    EditCtx, EditingDoc, FormatPolicy, ListKind, Position, StoryRange, seed_from_docx,
};
use docx_parse::serializer::escape_xml;
use docx_parse::xml::{ParseBudget, ParseLimits, XmlNode, parse_xml, reads_as_written};
use docx_parse::{S13SourceParagraph, S13SourceParagraphs};
use sha2::{Digest, Sha256};
use yrs::Any;

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use fixture::{Package, para, run};

include!("support/bookmark_cases.rs");

const PART: &str = "word/document.xml";

fn xml(bytes: &[u8]) -> String {
    let (_, part) = ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .find(|(path, _)| path == PART)
        .unwrap();
    String::from_utf8(part).unwrap()
}

fn refused(error: SessionSaveError, paragraph: usize) {
    assert_refusal(error, paragraph, "");
}

fn assert_text(xml: &str, expected: &str) {
    assert!(reads_as_written(xml.as_bytes()));
    let limits = ParseLimits::default();
    let document = parse_xml(xml.as_bytes(), PART, &mut ParseBudget::new(&limits)).unwrap();
    let body = document.root().unwrap().child("w", "body").unwrap();
    let p = body.child("w", "p").unwrap();
    assert_eq!(p.children_named("w", "r").count(), 1);
    let run = p.child("w", "r").unwrap();
    let mut children = run.child_elements().skip_while(|node| node.name == "w:rPr");
    let t = children.next().unwrap();
    assert!(children.next().is_none());
    assert_eq!(t.name, "w:t");
    assert!(
        t.children
            .iter()
            .all(|node| matches!(node, XmlNode::Text(_)))
    );
    assert_eq!(t.text_content(), expected);
}

fn check_reopen(doc: &EditingDoc, saved: &[u8], collapsed: bool) {
    let live = doc.paragraphs("body").unwrap().remove(0);
    let fresh = open(saved).paragraphs("body").unwrap().remove(0);
    assert_eq!(fresh.text, live.text);
    assert_eq!(fresh.properties["bookmarks"], live.properties["bookmarks"]);
    let Any::Array(pair) = &live.properties["bookmarks"] else {
        panic!("no bookmarks")
    };
    let [Any::Map(start), Any::Map(end)] = pair.as_ref() else {
        panic!("missing bookmark pair")
    };
    let width = live.text.encode_utf16().count() as u32;
    assert_eq!(start["offset"], Any::from(0u32));
    assert_eq!(end["offset"], Any::from(if collapsed { 0 } else { width }));
}

#[test]
fn characters_at_bookmark_boundaries_match_ordinary_saves() {
    for_each_case(|edit, text, allowed, [ordinary, enclosing, collapsed]| {
        let control = edit.apply(ordinary, text).save_docx();
        for (collapsed, source) in [(false, enclosing), (true, collapsed)] {
            let doc = edit.apply(source, text);
            let result = doc.save_docx();
            assert_eq!(
                result.is_ok(),
                allowed,
                "{text:?} {edit:?} collapsed={collapsed} {:?}",
                result.as_ref().err()
            );
            let saved = match result {
                Ok(saved) => saved,
                Err(error) => {
                    assert_refusal(error, 0, text);
                    continue;
                }
            };
            let body = xml(&saved.bytes);
            let live = doc.paragraphs("body").unwrap().remove(0);
            assert_text(&body, &live.text);
            check_reopen(&doc, &saved.bytes, collapsed);
            let control = &control.as_ref().unwrap().bytes;
            let ordinary = xml(control);
            let bare = body.replace(START, "").replace(END, "");
            if edit == Edit::Delete {
                assert!(live.text.is_empty());
                assert_eq!(open(control).paragraphs("body").unwrap()[0].text, live.text);
                assert_eq!(body, xml(source).replace(">AB</w:t>", "></w:t>"));
                assert_eq!(ordinary, xml(&Package::new(&para(ID, "")).bytes()));
            } else if text == "]]" && ordinary.contains("]]>") {
                assert_eq!(ordinary.matches("]]>").count(), 1);
                assert_eq!(bare, ordinary.replace("]]>", "]]&gt;"));
            } else {
                assert_eq!(bare, ordinary, "{text:?} {edit:?} collapsed={collapsed}");
            }
        }
    });
}

fn check_batch(sources: &[Vec<u8>; 3], scalars: &[u32]) {
    let text: String = scalars
        .iter()
        .map(|&n| char::from_u32(n).unwrap())
        .collect();
    let [ordinary, enclosing, _] = sources;
    let control = Edit::Middle
        .apply(ordinary, &text)
        .save_docx()
        .map(|saved| xml(&saved.bytes));
    let mut expected = xml(ordinary);
    let index = expected.find("</w:t>").unwrap();
    let last = expected[..index].char_indices().next_back().unwrap().0;
    expected.insert_str(last, &escape_xml(&text));
    let plain = control.as_ref().is_ok_and(|body| *body == expected);
    let doc = Edit::Middle.apply(enclosing, &text);
    let result = doc.save_docx();
    if plain {
        let saved = result.unwrap_or_else(|e| panic!("U+{:04X}: {e:?}", scalars[0]));
        let body = xml(&saved.bytes);
        assert_text(&body, &doc.paragraphs("body").unwrap()[0].text);
        assert_eq!(body.replace(START, "").replace(END, ""), expected);
        return;
    }
    assert_refusal(result.unwrap_err(), 0, &text);
    if scalars.len() == 1 {
        return;
    }
    if scalars.len() <= 64
        && let Ok(body) = &control
        && body.matches("<w:sym ").count() == scalars.len()
    {
        let limits = ParseLimits::default();
        let xml = parse_xml(body.as_bytes(), PART, &mut ParseBudget::new(&limits)).unwrap();
        let p = xml
            .root()
            .unwrap()
            .child("w", "body")
            .unwrap()
            .child("w", "p")
            .unwrap();
        let symbols = p
            .children_named("w", "r")
            .flat_map(|run| run.children_named("w", "sym"))
            .map(|symbol| {
                u32::from_str_radix(symbol.attribute(Some("w"), "char").unwrap(), 16).unwrap()
            });
        assert!(symbols.eq(scalars.iter().copied()));
        return;
    }
    let (left, right) = scalars.split_at(scalars.len() / 2);
    check_batch(sources, left);
    check_batch(sources, right);
}

fn check_scalars(values: impl Iterator<Item = u32>, font: &str) {
    let scalars: Vec<_> = values.collect();
    let letters = if scalars[0] == 0 { "αβ" } else { "AB" };
    let sources = sources(&format!(
        "<w:r>{font}<w:t xml:space='preserve'>{letters}</w:t></w:r>"
    ));
    for batch in scalars.chunks(256) {
        check_batch(&sources, batch);
    }
}

#[test]
fn bmp_0000_to_20ff_follows_the_ordinary_writer() {
    check_scalars(0..0x100, "");
    check_scalars(0x100..0x2100, "");
}

#[test]
fn bmp_2100_to_7fff_follows_the_ordinary_writer() {
    check_scalars(0x2100..0x8000, "");
}

#[test]
fn bmp_8000_to_d7ff_follows_the_ordinary_writer() {
    check_scalars(0x8000..0xd800, "");
}

#[test]
fn bmp_e000_to_ffff_and_supplementary_samples_follow_the_ordinary_writer() {
    check_scalars(0xe000..0xf000, "");
    check_scalars(0xf000..0xf900, FONT);
    check_scalars(0xf900..0x10000, "");
    let samples = (1..=16).flat_map(|plane| {
        let start = plane << 16;
        let end = start + 0x10000;
        (start..start + 128)
            .chain((start + 256..end).step_by(512))
            .chain(end - 128..end)
    });
    check_scalars(samples, "");
}

fn bookmarked(next: &str) -> Vec<u8> {
    let first = para(ID, &format!("{START}{}{END}", run("AB")));
    Package::new(&format!("{first}{next}")).bytes()
}

#[test]
fn pending_peer_text_excludes_a_bookmark_save() {
    let doc = open(&bookmarked(&para("1A000002", &run("Other"))));
    insert(&doc, 1, "X");
    assert!(!doc.holds_pending_update());
    doc.save_docx().unwrap();

    let peer = EditingDoc::new(7005);
    peer.apply_update_v1(&doc.encode_state_as_update_v1())
        .unwrap();
    let before = peer.encode_state_vector_v1();
    insert(&peer, 4, "one ");
    let first = peer.encode_diff_v1(&before).unwrap();
    let known = peer.encode_state_vector_v1();
    insert(&peer, 8, "two ");
    doc.apply_update_v1(&peer.encode_diff_v1(&known).unwrap())
        .unwrap();
    assert!(doc.holds_pending_update());
    assert_eq!(doc.paragraphs("body").unwrap()[1].text, "Other");
    refused(doc.save_docx().unwrap_err(), 0);

    doc.apply_update_v1(&first).unwrap();
    assert!(!doc.holds_pending_update());
    assert_eq!(doc.paragraphs("body").unwrap()[1].text, "one two Other");
    refused(doc.save_docx().unwrap_err(), 0);
}

fn edited(next: &str) -> EditingDoc {
    let doc = open(&bookmarked(next));
    insert(&doc, 1, "X");
    doc
}

fn unsupported(doc: &EditingDoc, expected: Unsupported) {
    let error = doc.save_docx().unwrap_err();
    assert!(
        matches!(&error, SessionSaveError::Unsupported(actual) if *actual == expected),
        "{error:?}"
    );
}

#[test]
fn bookmark_state_without_a_source_cannot_save() {
    let doc = EditingDoc::new(8);
    doc.apply_update_v1(&edited("").encode_state_as_update_v1())
        .unwrap();
    assert!(matches!(doc.save_docx(), Err(SessionSaveError::NoSource)));
}

#[test]
fn bookmark_save_validates_determinism() {
    let doc = edited("");
    for options in [
        SessionSaveOptions {
            seed: Some("bad".to_owned()),
            ..Default::default()
        },
        SessionSaveOptions {
            now: "bad".to_owned(),
            ..Default::default()
        },
    ] {
        assert!(matches!(
            doc.save_docx_with_options(&options),
            Err(SessionSaveError::Write(_))
        ));
    }
}

#[test]
fn selected_paragraphs_never_use_bookmark_admission() {
    let [_, _, source] = sources(&run("AB"));
    let doc = Edit::Middle.apply(&source, "X");
    let options = SessionSaveOptions {
        source_paragraphs: Some(S13SourceParagraphs {
            part_sha256: format!("{:x}", Sha256::digest(xml(&source).as_bytes())),
            paragraphs: vec![S13SourceParagraph {
                path: vec![0, 0],
                block: 0,
            }],
        }),
        ..Default::default()
    };
    refused(doc.save_docx_with_options(&options).unwrap_err(), 0);
    doc.save_docx().unwrap();
}

#[test]
fn bookmark_save_refuses_new_comments() {
    let doc = edited("");
    doc.add_comment(
        &[StoryRange::new("body", 0, 1)],
        "Reviewer",
        "2026-01-01T00:00:00Z",
        Any::from("Note"),
    )
    .unwrap();
    unsupported(&doc, Unsupported::Comments);
}

#[test]
fn bookmark_save_refuses_new_raw_marks() {
    let doc = edited("");
    doc.apply_raw_ops(
        "body",
        vec![RawOp::SetRawMark {
            id: "body#0".to_owned(),
            at: 1,
            assoc: yrs::Assoc::After,
            ordinal: 0,
            xml: r#"<w:proofErr w:type="spellStart"/>"#.to_owned(),
        }],
        &ctx(),
    )
    .unwrap();
    unsupported(&doc, Unsupported::PackageMetadata);
}

#[test]
fn bookmark_save_refuses_section_margins() {
    let doc = edited("");
    doc.set_section_margins(&ctx(), "final", r#"{"marginLeft":2880}"#)
        .unwrap();
    unsupported(&doc, Unsupported::Sections);
}

#[test]
fn bookmark_save_refuses_part_metadata() {
    let doc = edited("");
    doc.set_part_metadata(
        &ctx(),
        r#"{"body":{"finalSectionProperties":{"marginLeft":2880}}}"#,
        &[],
    )
    .unwrap();
    unsupported(&doc, Unsupported::PackageMetadata);
}

#[test]
fn bookmark_save_refuses_document_properties() {
    let doc = edited("");
    doc.set_document_property(&ctx(), "metadata", r#"{"marginLeft":2880}"#)
        .unwrap();
    unsupported(&doc, Unsupported::PackageMetadata);
}

#[test]
fn bookmark_save_refuses_style_languages() {
    let doc = edited("");
    doc.set_style_language(&ctx(), None, r#"{"lang":"fr-FR"}"#)
        .unwrap();
    unsupported(&doc, Unsupported::StyleLanguages);
}

#[test]
fn bookmark_save_refuses_created_lists() {
    let doc = edited("");
    doc.ensure_list_definition(&ctx(), "body", ID, ListKind::Bullet)
        .unwrap();
    unsupported(&doc, Unsupported::CreatedLists);
}

#[test]
fn bookmark_save_refuses_whole_body_writes() {
    let doc = edited("");
    doc.insert_table(&ctx(), Position::new("body", 0), 1, 1)
        .unwrap();
    unsupported(
        &doc,
        Unsupported::WholePart {
            part: PART.to_owned(),
        },
    );
}

#[test]
fn bookmark_save_refuses_unseeded_stories() {
    let doc = edited("");
    doc.create_story("hf:new", "Header", "Normal", "left")
        .unwrap();
    unsupported(
        &doc,
        Unsupported::Story {
            family: ProjectionFamily::StoriesAux,
            kind: "hf:new".to_owned(),
        },
    );
}

#[test]
fn bookmark_save_refuses_removing_a_section() {
    let section = para(
        "1A000002",
        r#"<w:pPr><w:sectPr><w:type w:val="nextPage"/></w:sectPr></w:pPr><w:r><w:t>C</w:t></w:r>"#,
    );
    let doc = edited(&format!(
        "{section}{}<w:sectPr/>",
        para("1A000003", &run("D"))
    ));
    doc.apply_raw_ops("body", vec![RawOp::Delete { index: 4, len: 2 }], &ctx())
        .unwrap();
    unsupported(&doc, Unsupported::Sections);
}

#[test]
fn bookmark_save_refuses_other_story_deferrals() {
    let doc = edited(&para(
        "1A000002",
        r#"<w:moveFromRangeStart w:id="1" w:name="move"/><w:r><w:t>Old</w:t></w:r><w:moveFromRangeEnd w:id="1"/>"#,
    ));
    unsupported(
        &doc,
        Unsupported::Story {
            family: ProjectionFamily::Markers,
            kind: "revisions".to_owned(),
        },
    );
}

#[test]
fn bookmark_save_refuses_a_second_paragraph_deferral() {
    let section = r#"<w:pPr><w:sectPr><w:type w:val="nextPage"/></w:sectPr></w:pPr>"#;
    let p = para(ID, &format!("{section}{START}{}{END}", run("AB")));
    let doc = open(&Package::new(&format!("{p}<w:sectPr/>")).bytes());
    insert(&doc, 1, "X");
    refused(doc.save_docx().unwrap_err(), 0);
}

#[test]
fn bookmark_save_refuses_a_projected_spanning_field() {
    let begin = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF 1 = 1 </w:instrText></w:r>"#;
    let end = r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>yes</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    let p = para(ID, &format!("{START}{END}{}{begin}", run("AB")));
    let doc = open(&Package::new(&format!("{p}{}", para("1A000002", end))).bytes());
    insert(&doc, 1, "X");
    refused(doc.save_docx().unwrap_err(), 0);
}

#[test]
fn bookmark_save_refuses_a_spanning_source_field() {
    let begin = r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> QUOTE </w:instrText></w:r></w:p>"#;
    let p = para(ID, &format!("{START}{}{END}", run("AB")));
    let doc = open(&Package::new(&format!("{begin}{p}")).bytes());
    insert(
        &doc,
        doc.paragraph_mark_position(ID).unwrap().index - 1,
        "X",
    );
    refused(doc.save_docx().unwrap_err(), 1);
}

#[test]
fn bookmark_save_refuses_a_source_mark_revision() {
    let mark = r#"<w:pPr><w:rPr><w:rPrChange w:id="7" w:author="Ann"><w:rPr/></w:rPrChange></w:rPr></w:pPr>"#;
    let p = para(ID, &format!("{mark}{START}{}{END}", run("AB")));
    let doc = open(&Package::new(&p).bytes());
    insert(&doc, 1, "X");
    refused(doc.save_docx().unwrap_err(), 0);
}

#[test]
fn bookmark_save_refuses_a_nested_edit() {
    let cell = para("1A000002", &run("Cell"));
    let doc = edited(&format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>"#
    ));
    let at = doc.paragraph_mark_position("1A000002").unwrap();
    assert_ne!(at.story, "body");
    doc.insert_text(&ctx(), at, "Y", FormatPolicy::Inherit)
        .unwrap();
    refused(doc.save_docx().unwrap_err(), 0);
}

#[test]
fn bookmark_save_refuses_session_revisions() {
    let doc = edited("");
    let receipt = doc
        .insert_text(
            &ctx().suggesting(),
            Position::new("body", 2),
            "Y",
            FormatPolicy::Inherit,
        )
        .unwrap();
    assert_eq!(receipt.revision_ids.len(), 1);
    refused(doc.save_docx().unwrap_err(), 0);
}
