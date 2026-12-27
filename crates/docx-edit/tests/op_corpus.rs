//! Editing-operation behavior corpus.

use std::collections::BTreeMap;
use std::sync::Arc;

use docx_edit::*;
use yrs::Any;

const DATE: &str = "2026-07-13T12:00:00Z";

fn ctx() -> EditCtx {
    EditCtx::local("Ada", DATE)
}

fn sug(author: &str) -> EditCtx {
    EditCtx::local(author, DATE).suggesting()
}

fn doc_with(text: &str) -> (EditingDoc, ParagraphId) {
    let doc = EditingDoc::new(7);
    let para = doc.create_story("body", text, "Normal", "left").unwrap();
    (doc, para)
}

fn active(attrs: &BTreeMap<String, Any>, key: &str) -> bool {
    matches!(attrs.get(key), Some(value) if *value != Any::Null)
}

fn revision_id_of(attrs: &BTreeMap<String, Any>, key: &str) -> Option<String> {
    let Any::Map(revision) = attrs.get(key)? else {
        return None;
    };
    match revision.get("id") {
        Some(Any::String(id)) => Some(id.to_string()),
        _ => None,
    }
}

fn revision_author_of(attrs: &BTreeMap<String, Any>, key: &str) -> Option<String> {
    let Any::Map(revision) = attrs.get(key)? else {
        return None;
    };
    match revision.get("author") {
        Some(Any::String(author)) => Some(author.to_string()),
        _ => None,
    }
}

/// Attributes of the first text segment containing `marker`.
fn seg_attrs(doc: &EditingDoc, marker: &str) -> BTreeMap<String, Any> {
    doc.story_segments("body")
        .unwrap()
        .into_iter()
        .find_map(|segment| match segment.content {
            SegmentContent::Text(value) if value.contains(marker) => Some(segment.attributes),
            _ => None,
        })
        .unwrap_or_else(|| panic!("text segment {marker:?} not found"))
}

fn raw_text(doc: &EditingDoc) -> String {
    doc.story_segments("body")
        .unwrap()
        .into_iter()
        .filter_map(|segment| match segment.content {
            SegmentContent::Text(value) => Some(value),
            _ => None,
        })
        .collect()
}

fn map_get<'a>(value: &'a Any, key: &str) -> Option<&'a Any> {
    match value {
        Any::Map(map) => map.get(key),
        _ => None,
    }
}

// ---------------------------------------------------------------------------
// Text ops
// ---------------------------------------------------------------------------

#[test]
fn delete_range_suggesting_is_three_way() {
    let (doc, _) = doc_with("abcdef");
    // Bob's own pending insertion.
    doc.insert_text(
        &sug("Bob"),
        Position::new("body", 3),
        "XY",
        FormatPolicy::Plain,
    )
    .unwrap();
    assert_eq!(raw_text(&doc), "abcXYdef");
    // Bob suggest-deletes a range covering plain text AND his own insertion.
    let receipt = doc
        .delete_range(&sug("Bob"), StoryRange::new("body", 1, 7))
        .unwrap();
    assert_eq!(receipt.revision_ids.len(), 1);
    // Own insertion physically removed; retained text del-stamped by Bob. ("bc" and "de" stay
    // separate yrs chunks after the removal between them.)
    assert_eq!(raw_text(&doc), "abcdef");
    for marker in ["bc", "de"] {
        let stamped = seg_attrs(&doc, marker);
        assert_eq!(revision_author_of(&stamped, "del").as_deref(), Some("Bob"));
        assert_eq!(
            revision_id_of(&stamped, "del").as_ref(),
            Some(&receipt.revision_ids[0])
        );
    }
    assert!(!active(&seg_attrs(&doc, "a"), "del"));
    // Vanilla still shows the deleted text (pending until accepted).
    assert_eq!(
        doc.para_text(
            &doc.paragraphs("body").unwrap()[0].para_id,
            TextView::Vanilla
        )
        .unwrap(),
        "abcdef"
    );
}

#[test]
fn delete_range_suggesting_marks_pilcrow_ppr_del_and_keeps_other_authors_ins() {
    let (doc, first) = doc_with("onetwo");
    let split = doc
        .split_paragraph(&ctx(), Position::new("body", 3), None)
        .unwrap();
    assert_eq!(split.first_para_id, first);
    // Alice suggests an insertion; Bob suggest-deletes across it and the pilcrow.
    doc.insert_text(
        &sug("Alice"),
        Position::new("body", 2),
        "ZZ",
        FormatPolicy::Plain,
    )
    .unwrap();
    // Story: "onZZe" ¶ "two" ¶ — delete from 1 to 7 (covers Alice's ins + first pilcrow).
    doc.delete_range(&sug("Bob"), StoryRange::new("body", 1, 7))
        .unwrap();
    // Alice's pending insertion is NOT Bob's own → retained, nested ins+del.
    let nested = seg_attrs(&doc, "ZZ");
    assert_eq!(revision_author_of(&nested, "ins").as_deref(), Some("Alice"));
    assert_eq!(revision_author_of(&nested, "del").as_deref(), Some("Bob"));
    // The boundary pilcrow is retained and carries pPrDel; both paragraphs still exist.
    let paragraphs = doc.paragraphs("body").unwrap();
    assert_eq!(paragraphs.len(), 2);
    assert!(active(&paragraphs[0].properties, "pPrDel"));
    // The story's FINAL pilcrow is never stamped.
    assert!(!active(&paragraphs[1].properties, "pPrDel"));
}

#[test]
fn plain_delete_across_pilcrow_adopts_first_paragraph_identity() {
    let (doc, first) = doc_with("aaabbb");
    let split = doc
        .split_paragraph(&ctx(), Position::new("body", 3), None)
        .unwrap();
    let second = split.second_para_id.clone();
    // Give the FIRST paragraph distinctive pPr.
    doc.set_paragraph_attrs(
        &ctx(),
        &ParaSelector::One(first.clone()),
        &ParaAttrDelta {
            alignment: Patch::Set("right".into()),
            ..ParaAttrDelta::default()
        },
    )
    .unwrap();
    // Delete across the boundary pilcrow (units 2..5 cover "a", ¶, "b").
    doc.delete_range(&ctx(), StoryRange::new("body", 2, 5))
        .unwrap();
    let paragraphs = doc.paragraphs("body").unwrap();
    assert_eq!(paragraphs.len(), 1);
    assert_eq!(paragraphs[0].text, "aabb");
    // R6: the survivor adopted the FIRST affected paragraph's paraId + pPr.
    assert_eq!(paragraphs[0].para_id, first);
    assert_ne!(paragraphs[0].para_id, second);
    assert_eq!(
        paragraphs[0].properties.get("alignment"),
        Some(&Any::from("right"))
    );
}

#[test]
fn plain_delete_never_removes_final_pilcrow() {
    let (doc, first) = doc_with("abc");
    // Range covers the entire story including the final pilcrow.
    doc.delete_range(&ctx(), StoryRange::new("body", 0, 4))
        .unwrap();
    let paragraphs = doc.paragraphs("body").unwrap();
    assert_eq!(paragraphs.len(), 1);
    assert_eq!(paragraphs[0].text, "");
    assert_eq!(paragraphs[0].para_id, first);
}

#[test]
fn replace_range_suggesting_shares_one_revision_id() {
    let (doc, _) = doc_with("alpha beta gamma");
    let range = doc
        .resolve_search("body", None, "beta", TextView::Vanilla)
        .unwrap();
    let story_range = doc.locate_range(&range).unwrap();
    let receipt = doc.replace_range(&sug("Bob"), story_range, "BETA").unwrap();
    assert_eq!(receipt.revision_ids.len(), 1);
    let shared = &receipt.revision_ids[0];
    let del_attrs = seg_attrs(&doc, "beta");
    let ins_attrs = seg_attrs(&doc, "BETA");
    assert_eq!(revision_id_of(&del_attrs, "del").as_ref(), Some(shared));
    assert_eq!(revision_id_of(&ins_attrs, "ins").as_ref(), Some(shared));
    // Vanilla: pending insertion invisible, pending deletion still present.
    let para = doc.paragraphs("body").unwrap()[0].para_id.clone();
    assert_eq!(
        doc.para_text(&para, TextView::Vanilla).unwrap(),
        "alpha beta gamma"
    );
    assert_eq!(
        doc.para_text(&para, TextView::Raw).unwrap(),
        "alpha betaBETA gamma"
    );
    let inserted = receipt.range.as_ref().unwrap();
    assert_eq!(
        doc.locate_range(inserted).unwrap(),
        StoryRange::new("body", 10, 14)
    );
    assert_eq!(doc.text_between(inserted, TextView::Raw).unwrap(), "BETA");
}

#[test]
fn replace_range_suggesting_follows_retained_text_and_retracts_own_insertions() {
    for rich in [false, true] {
        for accept in [false, true] {
            let (doc, _) = doc_with("abcdef");
            doc.insert_text(
                &sug("Alice"),
                Position::new("body", 2),
                "ZZ",
                FormatPolicy::Plain,
            )
            .unwrap();
            doc.insert_text(
                &sug("Bob"),
                Position::new("body", 5),
                "XY",
                FormatPolicy::Plain,
            )
            .unwrap();
            let range = StoryRange::new("body", 1, 9);
            let receipt = if rich {
                doc.replace_range_rich(
                    &sug("Bob"),
                    range,
                    &[RichRun {
                        text: "NEW".to_owned(),
                        ..RichRun::default()
                    }],
                )
            } else {
                doc.replace_range(&sug("Bob"), range, "NEW")
            }
            .unwrap();
            assert_eq!(raw_text(&doc), "abZZcdeNEWf");
            let inserted = receipt.range.as_ref().unwrap();
            assert_eq!(
                doc.locate_range(inserted).unwrap(),
                StoryRange::new("body", 7, 10)
            );
            assert_eq!(doc.text_between(inserted, TextView::Raw).unwrap(), "NEW");
            let nested = seg_attrs(&doc, "ZZ");
            assert_eq!(revision_author_of(&nested, "ins").as_deref(), Some("Alice"));
            assert_eq!(revision_author_of(&nested, "del").as_deref(), Some("Bob"));
            let target = ChangeTarget::Revision(receipt.revision_ids[0].clone());
            if accept {
                doc.accept_change(&ctx(), &target).unwrap();
                assert_eq!(raw_text(&doc), "aNEWf");
            } else {
                doc.reject_change(&ctx(), &target).unwrap();
                assert_eq!(raw_text(&doc), "abZZcdef");
                assert!(!active(&seg_attrs(&doc, "ZZ"), "del"));
            }
        }
    }
}

#[test]
fn replace_range_suggesting_across_paragraphs_follows_the_struck_pilcrow() {
    for rich in [false, true] {
        for accept in [false, true] {
            let (doc, first) = doc_with("onetwo");
            let split = doc
                .split_paragraph(&ctx(), Position::new("body", 3), None)
                .unwrap();
            let range = StoryRange::new("body", 2, 5);
            let receipt = if rich {
                doc.replace_range_rich(
                    &sug("Bob"),
                    range,
                    &[RichRun {
                        text: "X".to_owned(),
                        ..RichRun::default()
                    }],
                )
            } else {
                doc.replace_range(&sug("Bob"), range, "X")
            }
            .unwrap();
            let paragraphs = doc.paragraphs("body").unwrap();
            assert_eq!(paragraphs[0].para_id, first);
            assert_eq!(paragraphs[0].text, "one");
            assert_eq!(paragraphs[1].text, "tXwo");
            assert!(active(&paragraphs[0].properties, "pPrDel"));
            assert_eq!(
                receipt.range,
                Some(LocRange::new(
                    Loc::new("body", split.second_para_id.clone(), 1),
                    Loc::new("body", split.second_para_id, 2),
                ))
            );
            let target = ChangeTarget::Revision(receipt.revision_ids[0].clone());
            if accept {
                doc.accept_change(&ctx(), &target).unwrap();
                let paragraphs = doc.paragraphs("body").unwrap();
                assert_eq!(paragraphs.len(), 1);
                assert_eq!(paragraphs[0].text, "onXwo");
            } else {
                doc.reject_change(&ctx(), &target).unwrap();
                let paragraphs = doc.paragraphs("body").unwrap();
                assert_eq!(paragraphs.len(), 2);
                assert_eq!(paragraphs[0].text, "one");
                assert_eq!(paragraphs[1].text, "two");
                assert!(!active(&paragraphs[0].properties, "pPrDel"));
            }
        }
    }
}

#[test]
fn replace_range_suggesting_clamps_before_the_final_pilcrow() {
    for rich in [false, true] {
        for accept in [false, true] {
            let (doc, para) = doc_with("abc");
            doc.insert_text(
                &sug("Bob"),
                Position::new("body", 3),
                "XY",
                FormatPolicy::Plain,
            )
            .unwrap();
            let range = StoryRange::new("body", 0, doc.story_len("body").unwrap());
            let receipt = if rich {
                doc.replace_range_rich(
                    &sug("Bob"),
                    range,
                    &[RichRun {
                        text: "Z".to_owned(),
                        ..RichRun::default()
                    }],
                )
            } else {
                doc.replace_range(&sug("Bob"), range, "Z")
            }
            .unwrap();
            assert_eq!(raw_text(&doc), "abcZ");
            assert_eq!(doc.story_len("body").unwrap(), 5);
            assert_eq!(
                receipt.range,
                Some(LocRange::new(
                    Loc::new("body", para.clone(), 3),
                    Loc::new("body", para.clone(), 4),
                ))
            );
            let paragraphs = doc.paragraphs("body").unwrap();
            assert_eq!(paragraphs.len(), 1);
            assert_eq!(paragraphs[0].para_id, para);
            assert!(!active(&paragraphs[0].properties, "pPrDel"));
            let segments = doc.story_segments("body").unwrap();
            assert!(!active(&segments.last().unwrap().attributes, "del"));
            let target = ChangeTarget::Revision(receipt.revision_ids[0].clone());
            if accept {
                doc.accept_change(&ctx(), &target).unwrap();
                assert_eq!(raw_text(&doc), "Z");
            } else {
                doc.reject_change(&ctx(), &target).unwrap();
                assert_eq!(raw_text(&doc), "abc");
            }
        }
    }
}

#[test]
fn replace_range_suggesting_collapsed_inserts_at_the_caret() {
    for rich in [false, true] {
        let (doc, _) = doc_with("abc");
        let range = StoryRange::new("body", 1, 1);
        let receipt = if rich {
            doc.replace_range_rich(
                &sug("Bob"),
                range,
                &[RichRun {
                    text: "X".to_owned(),
                    ..RichRun::default()
                }],
            )
        } else {
            doc.replace_range(&sug("Bob"), range, "X")
        }
        .unwrap();
        assert_eq!(raw_text(&doc), "aXbc");
        assert_eq!(
            doc.locate_range(receipt.range.as_ref().unwrap()).unwrap(),
            StoryRange::new("body", 1, 2)
        );
        assert_eq!(
            revision_author_of(&seg_attrs(&doc, "X"), "ins").as_deref(),
            Some("Bob")
        );
        assert!(!active(&seg_attrs(&doc, "a"), "del"));
        assert!(!active(&seg_attrs(&doc, "bc"), "del"));
    }
}

#[test]
fn same_author_typing_and_splits_coalesce_to_one_revision_id() {
    let (doc, _) = doc_with("");
    let first = doc
        .insert_text(
            &sug("Ada"),
            Position::new("body", 0),
            "abc",
            FormatPolicy::Inherit,
        )
        .unwrap()
        .revision_ids[0]
        .clone();
    let split = doc
        .split_paragraph(&sug("Ada"), Position::new("body", 3), None)
        .unwrap();
    assert_eq!(split.revision_ids, vec![first.clone()]);
    let second = doc
        .insert_text(
            &sug("Ada"),
            Position::new("body", 4),
            "def",
            FormatPolicy::Inherit,
        )
        .unwrap();
    assert_eq!(second.revision_ids, vec![first.clone()]);
    let second_split = doc
        .split_paragraph(&sug("Ada"), Position::new("body", 7), None)
        .unwrap();
    assert_eq!(second_split.revision_ids, vec![first.clone()]);
    let third = doc
        .insert_text(
            &sug("Ada"),
            Position::new("body", 8),
            "ghi",
            FormatPolicy::Inherit,
        )
        .unwrap();
    assert_eq!(third.revision_ids, vec![first.clone()]);

    let ids: std::collections::HashSet<_> = doc
        .list_changes("body")
        .unwrap()
        .into_iter()
        .map(|change| change.revision_id)
        .collect();
    assert_eq!(ids, std::collections::HashSet::from([first]));
}

#[test]
fn backspace_over_own_pending_split_retracts_the_paragraph_mark() {
    let (doc, _) = doc_with("abc");
    let split = doc
        .split_paragraph(&sug("Ada"), Position::new("body", 3), None)
        .unwrap();
    doc.merge_paragraphs(&sug("Ada"), &split.second_para_id, MergeDirection::Backward)
        .unwrap();

    let paragraphs = doc.paragraphs("body").unwrap();
    assert_eq!(paragraphs.len(), 1);
    assert_eq!(paragraphs[0].text, "abc");
    assert!(doc.list_changes("body").unwrap().is_empty());
}

#[test]
fn paragraph_properties_coalesce_with_same_author_inserted_text() {
    let (doc, para_id) = doc_with("");
    let revision_id = doc
        .insert_text(
            &sug("Ada"),
            Position::new("body", 0),
            "item",
            FormatPolicy::Inherit,
        )
        .unwrap()
        .revision_ids[0]
        .clone();
    let mut delta = ParaAttrDelta::default();
    delta.other.insert(
        "numPr".to_owned(),
        Some(Any::Map(Arc::new(std::collections::HashMap::from([
            ("numId".to_owned(), Any::Number(2.0)),
            ("ilvl".to_owned(), Any::Number(0.0)),
        ])))),
    );
    let formatting = doc
        .set_paragraph_attrs(&sug("Ada"), &ParaSelector::One(para_id), &delta)
        .unwrap();
    assert_eq!(formatting.revision_ids, vec![revision_id.clone()]);
    let ids: std::collections::HashSet<_> = doc
        .list_changes("body")
        .unwrap()
        .into_iter()
        .map(|change| change.revision_id)
        .collect();
    assert_eq!(ids, std::collections::HashSet::from([revision_id]));
}

#[test]
fn same_author_typing_reuses_a_pending_paragraph_property_revision() {
    let (doc, para_id) = doc_with("");
    let mut delta = ParaAttrDelta::default();
    delta.other.insert(
        "numPr".to_owned(),
        Some(Any::Map(Arc::new(std::collections::HashMap::from([
            ("numId".to_owned(), Any::Number(2.0)),
            ("ilvl".to_owned(), Any::Number(0.0)),
        ])))),
    );
    let formatting_id = doc
        .set_paragraph_attrs(&sug("Ada"), &ParaSelector::One(para_id), &delta)
        .unwrap()
        .revision_ids[0]
        .clone();

    let typing = doc
        .insert_text(
            &sug("Ada"),
            Position::new("body", 0),
            "item",
            FormatPolicy::Inherit,
        )
        .unwrap();
    assert_eq!(typing.revision_ids, vec![formatting_id.clone()]);
    let ids: std::collections::HashSet<_> = doc
        .list_changes("body")
        .unwrap()
        .into_iter()
        .map(|change| change.revision_id)
        .collect();
    assert_eq!(ids, std::collections::HashSet::from([formatting_id]));
}

#[test]
fn replace_range_plain_keeps_first_replaced_formatting() {
    let (doc, _) = doc_with("alpha beta gamma");
    doc.format_range(
        &ctx(),
        StoryRange::new("body", 6, 10),
        &InlineFormatDelta {
            bold: Patch::Set(true),
            ..InlineFormatDelta::default()
        },
    )
    .unwrap();
    doc.replace_range(&ctx(), StoryRange::new("body", 6, 10), "BETA")
        .unwrap();
    assert_eq!(raw_text(&doc), "alpha BETA gamma");
    // Type-over keeps the replaced text's formatting.
    assert_eq!(seg_attrs(&doc, "BETA").get("bold"), Some(&Any::Bool(true)));
}

#[test]
fn insert_text_rejects_breaks_and_empty_ranges_error() {
    let (doc, _) = doc_with("abc");
    assert_eq!(
        doc.insert_text(
            &ctx(),
            Position::new("body", 1),
            "a\nb",
            FormatPolicy::Plain
        ),
        Err(OpError::TextContainsBreak)
    );
    assert_eq!(
        doc.delete_range(&ctx(), StoryRange::new("body", 1, 1)),
        Err(OpError::EmptyRange)
    );
    assert_eq!(
        doc.toggle_format(&ctx(), StoryRange::new("body", 1, 1), SimpleFormat::Bold),
        Err(OpError::EmptyRange)
    );
}

#[test]
fn insert_text_inherit_copies_formatting_but_never_tracked_changes() {
    let (doc, _) = doc_with("ab");
    doc.format_range(
        &ctx(),
        StoryRange::new("body", 0, 2),
        &InlineFormatDelta {
            bold: Patch::Set(true),
            ..InlineFormatDelta::default()
        },
    )
    .unwrap();
    // Suggest-insert (carries ins) then type after it with Inherit.
    doc.insert_text(
        &sug("Alice"),
        Position::new("body", 2),
        "X",
        FormatPolicy::Plain,
    )
    .unwrap();
    doc.insert_text(&ctx(), Position::new("body", 2), "Q", FormatPolicy::Inherit)
        .unwrap();
    let attrs = seg_attrs(&doc, "Q");
    assert_eq!(attrs.get("bold"), Some(&Any::Bool(true)));
    assert!(!active(&attrs, "ins"), "ins must not be inherited");
    // Plain policy inherits nothing.
    doc.insert_text(&ctx(), Position::new("body", 0), "P", FormatPolicy::Plain)
        .unwrap();
    assert!(!active(&seg_attrs(&doc, "P"), "bold"));
}

#[test]
fn tab_is_a_char_and_break_is_an_embed_both_invisible_in_vanilla() {
    let (doc, para) = doc_with("ab");
    doc.insert_tab(&ctx(), Position::new("body", 1)).unwrap();
    doc.insert_hard_break(&ctx(), Position::new("body", 3))
        .unwrap();
    assert_eq!(doc.para_text(&para, TextView::Raw).unwrap(), "a\tb\n");
    assert_eq!(doc.para_text(&para, TextView::Vanilla).unwrap(), "ab");
    assert_eq!(doc.story_len("body").unwrap(), 5); // a, tab, b, break, pilcrow
}

// ---------------------------------------------------------------------------
// Split / merge
// ---------------------------------------------------------------------------

#[test]
fn split_first_half_keeps_original_para_id_and_full_ppr() {
    let (doc, original) = doc_with("hello world");
    doc.set_paragraph_attr(&original, "borders", Any::from("boxed"))
        .unwrap();
    doc.set_paragraph_attrs(
        &ctx(),
        &ParaSelector::One(original.clone()),
        &ParaAttrDelta {
            alignment: Patch::Set("center".into()),
            ..ParaAttrDelta::default()
        },
    )
    .unwrap();
    let mut properties = doc.paragraphs("body").unwrap().remove(0).properties;
    let split = doc
        .split_paragraph(&ctx(), Position::new("body", 5), None)
        .unwrap();
    assert_eq!(split.first_para_id, original);
    assert_ne!(split.second_para_id, original);
    let paragraphs = doc.paragraphs("body").unwrap();
    assert_eq!(paragraphs[0].text, "hello");
    assert_eq!(paragraphs[1].text, " world");
    assert_eq!(paragraphs[0].para_id, original);
    assert_eq!(paragraphs[1].para_id, split.second_para_id);
    // First half: full pPr copy including borders.
    assert_eq!(
        paragraphs[0].properties.get("alignment"),
        Some(&Any::from("center"))
    );
    assert_eq!(
        paragraphs[0].properties.get("borders"),
        Some(&Any::from("boxed"))
    );
    // Mid-split second half keeps its pPr — except borders, ALWAYS cleared.
    assert_eq!(
        paragraphs[1].properties.get("alignment"),
        Some(&Any::from("center"))
    );
    assert_eq!(paragraphs[1].properties.get("borders"), None);
    assert_eq!(paragraphs[0].properties, properties);
    properties.remove("borders");
    assert_eq!(paragraphs[1].properties, properties);
}

/// Gives `doc` a file without marks that say who may edit.
fn with_file(doc: EditingDoc) -> EditingDoc {
    let part = |name: &str, xml: &str| (name.to_owned(), xml.as_bytes().to_vec());
    let package = ooxml_opc::rezip_parts(&[
        part(
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#,
        ),
        part(
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
        ),
        part(
            "word/document.xml",
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>"#,
        ),
    ]);
    doc.retain_source_docx(package.unwrap());
    doc
}

fn section_story() -> (EditingDoc, Vec<ParagraphId>) {
    let doc = with_file(EditingDoc::new(7));
    let ids = doc
        .seed_story(
            "body",
            &["A", "Ending", "Tail"].map(|text| SeedParagraph {
                text: text.into(),
                p_style: "Normal".into(),
                alignment: "left".into(),
            }),
        )
        .unwrap();
    doc.persist_paragraph_ids().unwrap();
    doc.set_paragraph_attr(&ids[1], "sectPr", Any::from_json("{}").unwrap())
        .unwrap();
    (doc, ids)
}

#[test]
fn enter_leaves_the_section_and_both_ids_on_the_original_end() {
    let next = ResolvedStyleProjection {
        known: true,
        style_id: "BodyText".into(),
        paragraph_attrs: BTreeMap::from([("sectPr".into(), Any::Null)]),
        ..Default::default()
    };
    for (offset, style) in [(0, None), (3, None), (6, None), (6, Some(&next))] {
        let (doc, ids) = section_story();
        doc.set_paragraph_attr(&ids[1], "sectionBreakType", Any::from("nextPage"))
            .unwrap();
        doc.set_paragraph_attr(&ids[1], "borders", Any::from("boxed"))
            .unwrap();
        doc.set_section_margins(&ctx(), &ids[1], r#"{"marginLeft":1800}"#)
            .unwrap();
        let before = doc.paragraphs("body").unwrap();
        let margins = doc.section_margins_json();
        let original = identities(&doc);
        let split = doc
            .split_paragraph(&ctx(), Position::new("body", 2 + offset), style)
            .unwrap();
        let paragraphs = doc.paragraphs("body").unwrap();
        let first = &paragraphs[1];
        let second = &paragraphs[2];
        assert_eq!(first.para_id, split.first_para_id);
        assert_eq!(second.para_id, split.second_para_id);
        assert_eq!(second.para_id, ids[1]);
        let after = identities(&doc);
        assert_eq!(after[2], original[1]);
        assert!(after[1].1.is_some() && after[1].1 != original[1].1);
        assert_eq!(first.properties["borders"], Any::from("boxed"));
        assert!(!second.properties.contains_key("borders"));
        assert_eq!(second.properties.contains_key("alignment"), offset < 6);
        for key in ["sectPr", "sectionBreakType"] {
            assert!(!first.properties.contains_key(key));
            assert_eq!(second.properties[key], before[1].properties[key]);
        }
        if let Some(style) = style {
            assert_eq!(
                second.properties["pStyle"],
                Any::from(style.style_id.as_str())
            );
        }
        doc.merge_paragraphs(&ctx(), &ids[1], MergeDirection::Backward)
            .unwrap();
        assert_eq!(doc.paragraphs("body").unwrap(), before);
        assert_eq!(identities(&doc), original);
        assert_eq!(doc.section_margins_json(), margins);
    }
}

#[test]
fn reopening_after_enter_at_a_section_end_keeps_both_paragraph_keys_reserved() {
    let (doc, id) = doc_with("Ending");
    let doc = with_file(doc);
    doc.set_paragraph_attr(&id, "sectPr", Any::from_json("{}").unwrap())
        .unwrap();
    let split = doc
        .split_paragraph(&ctx(), Position::new("body", 3), None)
        .unwrap();
    let (original, allocated) = split.first_para_id.split_once('~').unwrap();
    assert_eq!(original, id);
    let restored = EditingDoc::new(7);
    restored
        .apply_update_v1(&doc.encode_state_as_update_v1())
        .unwrap();
    for story in ["header", "footer"] {
        let next = restored.create_story(story, "", "Normal", "left").unwrap();
        assert_ne!(next, original);
        assert_ne!(next, allocated);
    }
}

#[test]
fn rejecting_a_paragraph_change_after_enter_keeps_one_section_end() {
    let centered = ParaAttrDelta {
        alignment: Patch::Set("center".into()),
        ..ParaAttrDelta::default()
    };
    for offset in [0, 3, 6] {
        let (doc, ids) = section_story();
        let change = doc
            .set_paragraph_attrs(&sug("Ada"), &ParaSelector::One(ids[1].clone()), &centered)
            .unwrap();
        doc.split_paragraph(&ctx(), Position::new("body", 2 + offset), None)
            .unwrap();
        doc.reject_change(
            &ctx(),
            &ChangeTarget::Revision(change.revision_ids[0].clone()),
        )
        .unwrap();
        let paragraphs = doc.paragraphs("body").unwrap();
        assert_eq!(paragraphs.len(), 4);
        for p in paragraphs {
            assert_eq!(active(&p.properties, "sectPr"), p.para_id == ids[1]);
            assert_ne!(p.properties.get("alignment"), Some(&Any::from("center")));
            assert!(!active(&p.properties, "pPrChange"));
        }
    }
}

#[test]
fn rejecting_a_suggested_section_change_restores_the_section() {
    let section = |json: &str| Any::from_json(json).unwrap();
    let narrow = section(r#"{"marginLeft":720}"#);
    let wide = section(r#"{"marginLeft":1440}"#);
    let page = Any::from("nextPage");
    let changes = [
        ([None, None], [Some(&narrow), Some(&page)]),
        ([Some(&narrow), Some(&page)], [None, None]),
        ([Some(&narrow), None], [Some(&wide), None]),
        ([Some(&narrow), Some(&page)], [Some(&wide), None]),
    ];
    for (before, after) in changes {
        for (enter, join) in [(false, false), (true, false), (true, true)] {
            let (doc, id) = doc_with("Ending");
            let doc = with_file(doc);
            let keys = ["sectPr", "sectionBreakType"];
            for (key, value) in keys.into_iter().zip(before) {
                if let Some(value) = value {
                    doc.set_paragraph_attr(&id, key, value.clone()).unwrap();
                }
            }
            let delta = ParaAttrDelta {
                other: keys
                    .map(String::from)
                    .into_iter()
                    .zip(after.map(Option::<&Any>::cloned))
                    .collect(),
                ..ParaAttrDelta::default()
            };
            let change = doc
                .set_paragraph_attrs(&sug("Ada"), &ParaSelector::One(id), &delta)
                .unwrap();
            if enter {
                let split = doc
                    .split_paragraph(&ctx(), Position::new("body", 6), None)
                    .unwrap();
                if join {
                    doc.merge_paragraphs(&ctx(), &split.first_para_id, MergeDirection::Forward)
                        .unwrap();
                }
            }
            let target = ChangeTarget::Revision(change.revision_ids[0].clone());
            doc.reject_change(&ctx(), &target).unwrap();
            let paragraphs = doc.paragraphs("body").unwrap();
            for (key, value) in keys.into_iter().zip(before) {
                let held: Vec<_> = paragraphs
                    .iter()
                    .filter_map(|p| p.properties.get(key).filter(|held| **held != Any::Null))
                    .collect();
                assert_eq!(
                    held,
                    Vec::from_iter(value),
                    "{before:?} {after:?} {enter} {join}"
                );
            }
        }
    }
}

#[test]
fn rejecting_a_suggested_break_type_leaves_no_break_without_its_section() {
    let (doc, id) = doc_with("Ending");
    let doc = with_file(doc);
    let section = Any::from_json(r#"{"marginLeft":720}"#).unwrap();
    doc.set_paragraph_attr(&id, "sectPr", section.clone())
        .unwrap();
    doc.set_paragraph_attr(&id, "sectionBreakType", Any::from("nextPage"))
        .unwrap();
    let delta = ParaAttrDelta {
        other: BTreeMap::from([("sectionBreakType".into(), Some(Any::from("continuous")))]),
        ..ParaAttrDelta::default()
    };
    let change = doc
        .set_paragraph_attrs(&sug("Ada"), &ParaSelector::One(id.clone()), &delta)
        .unwrap();
    doc.split_paragraph(&ctx(), Position::new("body", 3), None)
        .unwrap();
    let target = ChangeTarget::Revision(change.revision_ids[0].clone());
    doc.reject_change(&ctx(), &target).unwrap();
    for p in doc.paragraphs("body").unwrap() {
        if active(&p.properties, "sectionBreakType") {
            assert_eq!(p.properties["sectionBreakType"], Any::from("nextPage"));
            assert_eq!(p.properties.get("sectPr"), Some(&section));
        }
    }
}

#[test]
fn accepting_or_rejecting_a_suggested_split_keeps_the_same_section_end() {
    for accept in [false, true] {
        let (doc, id) = doc_with("Ending");
        let doc = with_file(doc);
        doc.set_paragraph_attr(&id, "_sectionProperties", Any::from_json("{}").unwrap())
            .unwrap();
        let split = doc
            .split_paragraph(&sug("Ada"), Position::new("body", 3), None)
            .unwrap();
        assert_eq!(split.second_para_id, id);
        let target = ChangeTarget::Revision(split.revision_ids[0].clone());
        if accept {
            doc.accept_change(&ctx(), &target).unwrap();
        } else {
            doc.reject_change(&ctx(), &target).unwrap();
        }
        let paragraphs = doc.paragraphs("body").unwrap();
        assert_eq!(paragraphs.len(), if accept { 2 } else { 1 });
        for p in paragraphs {
            assert_eq!(active(&p.properties, "_sectionProperties"), p.para_id == id);
            assert!(!active(&p.properties, "pPrIns"));
        }
    }
}

#[test]
fn taking_back_a_suggested_split_keeps_the_section_end_and_its_revision() {
    let (doc, ids) = section_story();
    doc.merge_paragraphs(&sug("Bob"), &ids[1], MergeDirection::Forward)
        .unwrap();
    let before = doc.paragraphs("body").unwrap();
    assert!(active(&before[1].properties, "sectPr"));
    assert!(active(&before[1].properties, "pPrDel"));
    let original = identities(&doc);
    let split = doc
        .split_paragraph(&sug("Ada"), Position::new("body", 5), None)
        .unwrap();
    assert_eq!(split.second_para_id, ids[1]);
    doc.merge_paragraphs(&sug("Ada"), &ids[1], MergeDirection::Backward)
        .unwrap();
    assert_eq!(doc.paragraphs("body").unwrap(), before);
    assert_eq!(identities(&doc), original);
}

#[test]
fn concurrent_splits_and_joins_before_a_section_end_keep_one_boundary() {
    for join in [false, true] {
        let (a, ids) = section_story();
        let b = with_file(EditingDoc::new(8));
        b.apply_update_v1(&a.encode_state_as_update_v1()).unwrap();
        let original = identities(&a)[1].clone();
        a.split_paragraph(&ctx(), Position::new("body", 5), None)
            .unwrap();
        if join {
            b.merge_paragraphs(&ctx(), &ids[0], MergeDirection::Forward)
                .unwrap();
            assert_eq!(identities(&b)[0], original);
        } else {
            b.split_paragraph(&ctx(), Position::new("body", 5), None)
                .unwrap();
        }
        let from_a = a.encode_state_as_update_v1();
        a.apply_update_v1(&b.encode_state_as_update_v1()).unwrap();
        b.apply_update_v1(&from_a).unwrap();
        let paragraphs = a.paragraphs("body").unwrap();
        assert_eq!(paragraphs, b.paragraphs("body").unwrap());
        assert_eq!(identities(&a), identities(&b));
        assert_eq!(identities(&a)[paragraphs.len() - 2], original);
        for p in paragraphs {
            assert_eq!(active(&p.properties, "sectPr"), p.para_id == ids[1]);
        }
    }
}

#[test]
fn inserting_a_table_reports_the_new_paragraph_before_the_section_end() {
    let (doc, ids) = section_story();
    let receipt = doc
        .insert_table(&ctx(), Position::new("body", 5), 1, 1)
        .unwrap();
    let paragraphs = doc.paragraphs("body").unwrap();
    assert_eq!(receipt.new_para_ids[0], paragraphs[1].para_id);
    assert_ne!(receipt.new_para_ids[0], ids[1]);
    assert_eq!(paragraphs[2].para_id, ids[1]);
}

#[test]
fn split_at_end_carries_the_insertion_point_run_formatting() {
    let (doc, original) = doc_with("heading");
    doc.format_range(
        &ctx(),
        StoryRange::new("body", 0, 7),
        &InlineFormatDelta {
            bold: Patch::Set(true),
            italic: Patch::Set(true),
            underline: Patch::Set(UnderlinePatch::default()),
            color: Patch::Set(ColorPatch::Rgb("336699".into())),
            font_size: Patch::Set(24.0),
            font_family: Patch::Set(FontFamilyPatch {
                ascii: "Georgia".into(),
                h_ansi: None,
            }),
            ..InlineFormatDelta::default()
        },
    )
    .unwrap();
    doc.set_paragraph_attrs(
        &ctx(),
        &ParaSelector::One(original),
        &ParaAttrDelta {
            alignment: Patch::Set("center".into()),
            space_after: Patch::Set(240.0),
            ..ParaAttrDelta::default()
        },
    )
    .unwrap();
    doc.insert_text(
        &sug("Bea"),
        Position::new("body", 7),
        "!",
        FormatPolicy::Inherit,
    )
    .unwrap();
    doc.split_paragraph(&sug("Bea"), Position::new("body", 8), None)
        .unwrap();
    let paragraphs = doc.paragraphs("body").unwrap();
    assert_eq!(paragraphs[1].text, "");
    let second = &paragraphs[1].properties;
    assert_eq!(second.get("pStyle"), Some(&Any::from("Normal")));
    assert_eq!(second.get("spaceAfter"), Some(&Any::Number(240.0)));
    assert_eq!(second.get("alignment"), None);
    assert_eq!(
        paragraphs[0].properties.get("alignment"),
        Some(&Any::from("center"))
    );
    let dtf = second
        .get("defaultTextFormatting")
        .expect("the run formatting carries");
    assert_eq!(map_get(dtf, "bold"), Some(&Any::Bool(true)));
    assert_eq!(map_get(dtf, "italic"), Some(&Any::Bool(true)));
    assert_eq!(map_get(dtf, "fontSize"), Some(&Any::Number(48.0)));
    for key in ["ins", "del", "textColor"] {
        assert_eq!(map_get(dtf, key), None, "{key} stays off the mark");
    }
    doc.insert_text(
        &ctx(),
        Position::new("body", 9),
        "Next",
        FormatPolicy::Inherit,
    )
    .unwrap();
    let (typed, source) = (seg_attrs(&doc, "Next"), seg_attrs(&doc, "heading"));
    for key in ["bold", "italic", "underline", "fontSize", "fontFamily"] {
        assert_eq!(typed.get(key), source.get(key), "{key}");
    }
    assert_eq!(
        typed
            .get("textColor")
            .and_then(|color| map_get(color, "rgb")),
        Some(&Any::from("336699"))
    );
    assert!(!active(&typed, "ins"));
}

#[test]
fn split_at_end_after_plain_text_leaves_the_mark_only_formatting_behind() {
    for (run_bold, mark_bold) in [(false, true), (true, false)] {
        let (doc, original) = doc_with("heading");
        if run_bold {
            doc.toggle_format(&ctx(), StoryRange::new("body", 0, 7), SimpleFormat::Bold)
                .unwrap();
        }
        let dtf: BTreeMap<String, Any> =
            BTreeMap::from([("bold".to_string(), Any::Bool(mark_bold))]);
        doc.set_paragraph_default_format(&ctx(), &ParaSelector::One(original), Some(&dtf))
            .unwrap();
        // A plain-text paste over the run: the first line replaces it, the next follows a split.
        doc.replace_range(&ctx(), StoryRange::new("body", 0, 7), "One")
            .unwrap();
        doc.split_paragraph(&ctx(), Position::new("body", 3), None)
            .unwrap();
        doc.insert_text(
            &ctx(),
            Position::new("body", 4),
            "Two",
            FormatPolicy::Inherit,
        )
        .unwrap();
        for line in ["One", "Two"] {
            assert_eq!(
                active(&seg_attrs(&doc, line), "bold"),
                run_bold,
                "{line} with a bold run {run_bold} and a bold mark {mark_bold}"
            );
        }
    }
}

#[test]
fn split_at_end_of_an_empty_paragraph_keeps_only_what_typed_runs_hold() {
    let (doc, original) = doc_with("");
    let language = Any::Map(Arc::new(
        [("bidi".to_string(), Any::from("ar-SA"))]
            .into_iter()
            .collect(),
    ));
    let dtf: BTreeMap<String, Any> = [
        ("bold".to_string(), Any::Bool(true)),
        ("boldCs".to_string(), Any::Bool(true)),
        ("italicCs".to_string(), Any::Bool(true)),
        ("cs".to_string(), Any::Bool(true)),
        ("language".to_string(), language),
    ]
    .into_iter()
    .collect();
    doc.set_paragraph_default_format(&ctx(), &ParaSelector::One(original), Some(&dtf))
        .unwrap();
    doc.split_paragraph(&ctx(), Position::new("body", 0), None)
        .unwrap();
    let paragraphs = doc.paragraphs("body").unwrap();
    let carried = paragraphs[1]
        .properties
        .get("defaultTextFormatting")
        .expect("the mark formatting carries");
    assert_eq!(map_get(carried, "bold"), Some(&Any::Bool(true)));
    for key in ["boldCs", "italicCs", "cs", "language"] {
        assert_eq!(map_get(carried, key), None, "{key} has no run form");
    }
    doc.insert_text(
        &ctx(),
        Position::new("body", 1),
        "Next",
        FormatPolicy::Inherit,
    )
    .unwrap();
    assert!(active(&seg_attrs(&doc, "Next"), "bold"));
}

#[test]
fn split_at_end_leaves_the_grid_opt_out_behind() {
    let (doc, original) = doc_with("");
    let dtf: BTreeMap<String, Any> = BTreeMap::from([
        ("bold".to_string(), Any::Bool(true)),
        ("snapToGrid".to_string(), Any::Bool(false)),
    ]);
    doc.set_paragraph_default_format(&ctx(), &ParaSelector::One(original), Some(&dtf))
        .unwrap();
    doc.insert_text(
        &ctx(),
        Position::new("body", 0),
        "Grid",
        FormatPolicy::Inherit,
    )
    .unwrap();
    assert_eq!(
        seg_attrs(&doc, "Grid").get("snapToGrid"),
        Some(&Any::Bool(false))
    );
    doc.split_paragraph(&ctx(), Position::new("body", 4), None)
        .unwrap();
    let paragraphs = doc.paragraphs("body").unwrap();
    let carried = paragraphs[1]
        .properties
        .get("defaultTextFormatting")
        .expect("the run formatting carries");
    assert_eq!(map_get(carried, "bold"), Some(&Any::Bool(true)));
    assert_eq!(map_get(carried, "snapToGrid"), None);
    doc.insert_text(
        &ctx(),
        Position::new("body", 5),
        "Next",
        FormatPolicy::Inherit,
    )
    .unwrap();
    let typed = seg_attrs(&doc, "Next");
    assert!(active(&typed, "bold"));
    assert!(!active(&typed, "snapToGrid"));
}

#[test]
fn split_at_end_with_next_style_switches_the_second_half() {
    let (doc, _) = doc_with("Heading text");
    let next = ResolvedStyleProjection {
        style_id: "BodyText".into(),
        known: true,
        paragraph_attrs: [("spaceBefore".to_string(), Any::Number(120.0))]
            .into_iter()
            .collect(),
        run_marks: BTreeMap::new(),
    };
    doc.split_paragraph(&ctx(), Position::new("body", 12), Some(&next))
        .unwrap();
    let paragraphs = doc.paragraphs("body").unwrap();
    let second = &paragraphs[1].properties;
    assert_eq!(second.get("pStyle"), Some(&Any::from("BodyText")));
    assert_eq!(second.get("spaceBefore"), Some(&Any::Number(120.0)));
    assert_eq!(second.get("alignment"), None); // reset by the projection
    assert_eq!(second.get("borders"), None);
    // First half keeps the source style.
    assert_eq!(
        paragraphs[0].properties.get("pStyle"),
        Some(&Any::from("Normal"))
    );

    // An unknown next style must fail BEFORE mutating.
    let unknown = ResolvedStyleProjection {
        style_id: "Ghost".into(),
        known: false,
        ..ResolvedStyleProjection::default()
    };
    assert_eq!(
        doc.split_paragraph(&ctx(), Position::new("body", 3), Some(&unknown)),
        Err(OpError::UnknownStyle("Ghost".into()))
    );
    assert_eq!(doc.paragraphs("body").unwrap().len(), 2);
}

#[test]
fn suggesting_split_stamps_ppr_ins_on_the_first_half() {
    let (doc, original) = doc_with("onetwo");
    let split = doc
        .split_paragraph(&sug("Alice"), Position::new("body", 3), None)
        .unwrap();
    assert_eq!(split.revision_ids.len(), 1);
    let paragraphs = doc.paragraphs("body").unwrap();
    assert_eq!(paragraphs[0].para_id, original);
    assert!(active(&paragraphs[0].properties, "pPrIns"));
    assert!(!active(&paragraphs[1].properties, "pPrIns"));
    // The pilcrow embed itself carries the ins stamp.
    let segments = doc.story_segments("body").unwrap();
    let pilcrow_attrs = segments
        .iter()
        .find_map(|segment| match &segment.content {
            SegmentContent::Pilcrow(props) if props.para_id == original => {
                Some(segment.attributes.clone())
            }
            _ => None,
        })
        .unwrap();
    assert_eq!(
        revision_author_of(&pilcrow_attrs, "ins").as_deref(),
        Some("Alice")
    );
}

#[test]
fn merge_directions_adopt_the_earlier_paragraph_and_guard_edges() {
    let (doc, first) = doc_with("onetwo");
    let split = doc
        .split_paragraph(&ctx(), Position::new("body", 3), None)
        .unwrap();
    // Edges error.
    assert_eq!(
        doc.merge_paragraphs(&ctx(), &split.second_para_id, MergeDirection::Forward),
        Err(OpError::CannotMergeFinalParagraph(
            split.second_para_id.clone()
        ))
    );
    assert_eq!(
        doc.merge_paragraphs(&ctx(), &first, MergeDirection::Backward),
        Err(OpError::NoParagraphBefore(first.clone()))
    );
    // Backward on the second paragraph merges at the same boundary as Forward on the first.
    doc.set_paragraph_attrs(
        &ctx(),
        &ParaSelector::One(first.clone()),
        &ParaAttrDelta {
            alignment: Patch::Set("right".into()),
            ..ParaAttrDelta::default()
        },
    )
    .unwrap();
    doc.merge_paragraphs(&ctx(), &split.second_para_id, MergeDirection::Backward)
        .unwrap();
    let paragraphs = doc.paragraphs("body").unwrap();
    assert_eq!(paragraphs.len(), 1);
    assert_eq!(paragraphs[0].text, "onetwo");
    assert_eq!(paragraphs[0].para_id, first);
    assert_eq!(
        paragraphs[0].properties.get("alignment"),
        Some(&Any::from("right"))
    );
}

#[test]
fn suggesting_merge_retains_the_mark_with_ppr_del() {
    let (doc, first) = doc_with("onetwo");
    doc.split_paragraph(&ctx(), Position::new("body", 3), None)
        .unwrap();
    let receipt = doc
        .merge_paragraphs(&sug("Bob"), &first, MergeDirection::Forward)
        .unwrap();
    assert_eq!(receipt.revision_ids.len(), 1);
    let paragraphs = doc.paragraphs("body").unwrap();
    assert_eq!(paragraphs.len(), 2, "mark retained until accepted");
    assert!(active(&paragraphs[0].properties, "pPrDel"));
}

// ---------------------------------------------------------------------------
// Inline formatting
// ---------------------------------------------------------------------------

#[test]
fn toggle_format_sets_partial_ranges_and_clears_full_ranges() {
    let (doc, _) = doc_with("abcd");
    // Partially bold → toggle bolds the whole range.
    doc.format_range(
        &ctx(),
        StoryRange::new("body", 0, 2),
        &InlineFormatDelta {
            bold: Patch::Set(true),
            ..InlineFormatDelta::default()
        },
    )
    .unwrap();
    doc.toggle_format(&ctx(), StoryRange::new("body", 0, 4), SimpleFormat::Bold)
        .unwrap();
    assert_eq!(seg_attrs(&doc, "cd").get("bold"), Some(&Any::Bool(true)));
    // Fully bold → toggle removes it everywhere.
    doc.toggle_format(&ctx(), StoryRange::new("body", 0, 4), SimpleFormat::Bold)
        .unwrap();
    assert!(!active(&seg_attrs(&doc, "ab"), "bold"));
    // Underline toggles on with the default single style.
    doc.toggle_format(
        &ctx(),
        StoryRange::new("body", 0, 2),
        SimpleFormat::Underline,
    )
    .unwrap();
    let underline = seg_attrs(&doc, "ab");
    assert_eq!(
        map_get(underline.get("underline").unwrap(), "style"),
        Some(&Any::from("single"))
    );
    // Superscript and subscript are mutually exclusive.
    doc.toggle_format(
        &ctx(),
        StoryRange::new("body", 0, 2),
        SimpleFormat::Subscript,
    )
    .unwrap();
    doc.toggle_format(
        &ctx(),
        StoryRange::new("body", 0, 2),
        SimpleFormat::Superscript,
    )
    .unwrap();
    let attrs = seg_attrs(&doc, "ab");
    assert_eq!(attrs.get("superscript"), Some(&Any::Bool(true)));
    assert!(!active(&attrs, "subscript"));
}

#[test]
fn format_range_lowers_the_word_value_shapes() {
    let (doc, _) = doc_with("styled text");
    doc.format_range(
        &ctx(),
        StoryRange::new("body", 0, 6),
        &InlineFormatDelta {
            font_size: Patch::Set(12.0),
            font_family: Patch::Set(FontFamilyPatch {
                ascii: "Arial".into(),
                h_ansi: None,
            }),
            color: Patch::Set(ColorPatch::Rgb("FF0000".into())),
            highlight: Patch::Set("#FFFF00".into()),
            ..InlineFormatDelta::default()
        },
    )
    .unwrap();
    let attrs = seg_attrs(&doc, "styled");
    // fontSize: points → half-points, written to BOTH size and sizeCs (w:sz + w:szCs).
    let font_size = attrs.get("fontSize").unwrap();
    assert_eq!(map_get(font_size, "size"), Some(&Any::Number(24.0)));
    assert_eq!(map_get(font_size, "sizeCs"), Some(&Any::Number(24.0)));
    // fontFamily: hAnsi defaults to ascii (w:ascii + w:hAnsi).
    let family = attrs.get("fontFamily").unwrap();
    assert_eq!(map_get(family, "ascii"), Some(&Any::from("Arial")));
    assert_eq!(map_get(family, "hAnsi"), Some(&Any::from("Arial")));
    // color: rgb XOR theme.
    let color = attrs.get("textColor").unwrap();
    assert_eq!(map_get(color, "rgb"), Some(&Any::from("FF0000")));
    assert_eq!(map_get(color, "themeColor"), Some(&Any::Null));
    // highlight: hex mapped onto Word's named palette.
    assert_eq!(
        map_get(attrs.get("highlight").unwrap(), "color"),
        Some(&Any::from("yellow"))
    );

    // Theme color replaces rgb (XOR).
    doc.format_range(
        &ctx(),
        StoryRange::new("body", 0, 6),
        &InlineFormatDelta {
            color: Patch::Set(ColorPatch::Theme("accent1".into())),
            ..InlineFormatDelta::default()
        },
    )
    .unwrap();
    let color = seg_attrs(&doc, "styled");
    let color = color.get("textColor").unwrap();
    assert_eq!(map_get(color, "rgb"), Some(&Any::Null));
    assert_eq!(map_get(color, "themeColor"), Some(&Any::from("accent1")));

    // Tri-state: Keep leaves fields alone, Clear removes, Set(false) clears booleans.
    doc.format_range(
        &ctx(),
        StoryRange::new("body", 0, 6),
        &InlineFormatDelta {
            highlight: Patch::Clear,
            ..InlineFormatDelta::default()
        },
    )
    .unwrap();
    let attrs = seg_attrs(&doc, "styled");
    assert!(!active(&attrs, "highlight"));
    assert!(active(&attrs, "fontSize"), "Keep left fontSize untouched");

    // Unmapped highlight hex values pass through unchanged.
    assert_eq!(highlight_color_name("#123456"), "#123456");
    assert_eq!(highlight_color_name("00ffff"), "cyan");
}

#[test]
fn clear_formatting_keeps_hyperlinks_and_tracked_changes() {
    let (doc, _) = doc_with("read the docs now");
    let link_attrs: BTreeMap<String, Any> = [
        ("hyperlink".to_string(), Any::from("https://example.com")),
        ("bold".to_string(), Any::Bool(true)),
    ]
    .into_iter()
    .collect();
    doc.insert_text(
        &ctx(),
        Position::new("body", 9),
        "LINK",
        FormatPolicy::Explicit(link_attrs),
    )
    .unwrap();
    doc.insert_text(
        &sug("Alice"),
        Position::new("body", 0),
        "NEW ",
        FormatPolicy::Plain,
    )
    .unwrap();
    let len = doc.story_len("body").unwrap();
    doc.clear_formatting(&ctx(), StoryRange::new("body", 0, len - 1))
        .unwrap();
    let link = seg_attrs(&doc, "LINK");
    assert!(!active(&link, "bold"), "formatting stripped");
    assert_eq!(
        link.get("hyperlink"),
        Some(&Any::from("https://example.com")),
        "hyperlink retained (Word Ctrl+Space)"
    );
    let pending = seg_attrs(&doc, "NEW");
    assert_eq!(
        revision_author_of(&pending, "ins").as_deref(),
        Some("Alice"),
        "tracked-change stamps retained"
    );
}

// ---------------------------------------------------------------------------
// Paragraph attrs + style
// ---------------------------------------------------------------------------

#[test]
fn indent_wrappers_default_to_720_and_clamp_to_zero() {
    let (doc, para) = doc_with("indented");
    let selector = ParaSelector::One(para.clone());
    doc.increase_indent(&ctx(), &selector, None).unwrap();
    doc.increase_indent(&ctx(), &selector, None).unwrap();
    assert_eq!(
        doc.paragraphs("body").unwrap()[0]
            .properties
            .get("indentLeft"),
        Some(&Any::Number(1440.0))
    );
    doc.decrease_indent(&ctx(), &selector, None).unwrap();
    assert_eq!(
        doc.paragraphs("body").unwrap()[0]
            .properties
            .get("indentLeft"),
        Some(&Any::Number(720.0))
    );
    // Reaching zero clears the attribute.
    doc.decrease_indent(&ctx(), &selector, None).unwrap();
    assert_eq!(
        doc.paragraphs("body").unwrap()[0]
            .properties
            .get("indentLeft"),
        None
    );
    doc.decrease_indent(&ctx(), &selector, None).unwrap();
    assert_eq!(
        doc.paragraphs("body").unwrap()[0]
            .properties
            .get("indentLeft"),
        None
    );
}

#[test]
fn tab_stops_serialize_with_the_document_model() {
    let (doc, para) = doc_with("tabbed");
    let selector = ParaSelector::One(para);
    let legacy = Any::Map(Arc::new(std::collections::HashMap::from([
        ("pos".to_owned(), Any::Number(720.0)),
        ("val".to_owned(), Any::from("left")),
    ])));
    doc.set_paragraph_attrs(
        &ctx(),
        &selector,
        &ParaAttrDelta {
            other: BTreeMap::from([("tabs".to_owned(), Some(Any::Array(Arc::from([legacy]))))]),
            ..Default::default()
        },
    )
    .unwrap();
    doc.add_tab_stop(
        &ctx(),
        &selector,
        &TabStop {
            pos: 1440.0,
            alignment: "right".into(),
            leader: Some("dot".into()),
        },
    )
    .unwrap();
    let tabs = doc.paragraphs("body").unwrap()[0].properties["tabs"].clone();
    let stops: Vec<docx_parse::TabStop> =
        serde_json::from_value(serde_json::to_value(tabs).unwrap()).unwrap();
    assert_eq!(stops.len(), 2);
    assert_eq!(stops[0].position, 720.0);
    assert_eq!(stops[0].alignment, "left");
    assert_eq!(stops[1].position, 1440.0);
    assert_eq!(stops[1].alignment, "right");
    assert_eq!(stops[1].leader.as_deref(), Some("dot"));
    doc.remove_tab_stop(&ctx(), &selector, 720.0).unwrap();
    let tabs = doc.paragraphs("body").unwrap()[0].properties["tabs"].clone();
    let stops: Vec<docx_parse::TabStop> =
        serde_json::from_value(serde_json::to_value(tabs).unwrap()).unwrap();
    assert_eq!(stops.len(), 1);
    assert_eq!(stops[0].position, 1440.0);
}

#[test]
fn tab_stops_add_replace_and_remove() {
    let (doc, para) = doc_with("tabbed");
    let selector = ParaSelector::One(para.clone());
    doc.add_tab_stop(
        &ctx(),
        &selector,
        &TabStop {
            pos: 1440.0,
            alignment: "center".into(),
            leader: None,
        },
    )
    .unwrap();
    doc.add_tab_stop(
        &ctx(),
        &selector,
        &TabStop {
            pos: 720.0,
            alignment: "left".into(),
            leader: Some("dot".into()),
        },
    )
    .unwrap();
    let tabs = doc.paragraphs("body").unwrap()[0]
        .properties
        .get("tabs")
        .cloned()
        .unwrap();
    let Any::Array(stops) = &tabs else {
        panic!("tabs must be an array")
    };
    assert_eq!(stops.len(), 2);
    assert_eq!(map_get(&stops[0], "position"), Some(&Any::Number(720.0)));
    assert_eq!(map_get(&stops[1], "position"), Some(&Any::Number(1440.0)));
    doc.remove_tab_stop(&ctx(), &selector, 720.0).unwrap();
    doc.remove_tab_stop(&ctx(), &selector, 1440.0).unwrap();
    assert_eq!(
        doc.paragraphs("body").unwrap()[0].properties.get("tabs"),
        None,
        "empty tab list clears the attr"
    );
}

#[test]
fn apply_paragraph_style_resets_attrs_sweeps_marks_and_errs_before_mutating() {
    let (doc, para) = doc_with("styled paragraph");
    let selector = ParaSelector::One(para.clone());
    // Direct formatting that the style must reset/sweep.
    doc.set_paragraph_attrs(
        &ctx(),
        &selector,
        &ParaAttrDelta {
            alignment: Patch::Set("center".into()),
            ..ParaAttrDelta::default()
        },
    )
    .unwrap();
    doc.format_range(
        &ctx(),
        StoryRange::new("body", 0, 6),
        &InlineFormatDelta {
            italic: Patch::Set(true),
            ..InlineFormatDelta::default()
        },
    )
    .unwrap();

    // Unknown style: error BEFORE any mutation.
    let before = doc.story_segments("body").unwrap();
    let unknown = ResolvedStyleProjection {
        style_id: "Nope".into(),
        known: false,
        ..ResolvedStyleProjection::default()
    };
    assert_eq!(
        doc.apply_paragraph_style(&ctx(), &selector, &unknown),
        Err(OpError::UnknownStyle("Nope".into()))
    );
    assert_eq!(doc.story_segments("body").unwrap(), before);

    // Known style: styleId set, style-controlled attrs reset, 7 marks swept, run formats added.
    let heading = ResolvedStyleProjection {
        style_id: "Heading1".into(),
        known: true,
        paragraph_attrs: [("spaceBefore".to_string(), Any::Number(240.0))]
            .into_iter()
            .collect(),
        run_marks: [
            ("bold".to_string(), Any::Bool(true)),
            (
                "fontSize".to_string(),
                Any::Map(Arc::new(
                    [
                        ("size".to_string(), Any::Number(32.0)),
                        ("sizeCs".to_string(), Any::Number(32.0)),
                    ]
                    .into_iter()
                    .collect(),
                )),
            ),
        ]
        .into_iter()
        .collect(),
    };
    doc.apply_paragraph_style(&ctx(), &selector, &heading)
        .unwrap();
    let paragraph = &doc.paragraphs("body").unwrap()[0];
    assert_eq!(
        paragraph.properties.get("pStyle"),
        Some(&Any::from("Heading1"))
    );
    assert_eq!(
        paragraph.properties.get("spaceBefore"),
        Some(&Any::Number(240.0))
    );
    assert_eq!(
        paragraph.properties.get("alignment"),
        None,
        "style-controlled attr reset"
    );
    let attrs = seg_attrs(&doc, "styled");
    assert!(!active(&attrs, "italic"), "old style-controlled mark swept");
    assert_eq!(attrs.get("bold"), Some(&Any::Bool(true)));
    assert_eq!(
        map_get(attrs.get("fontSize").unwrap(), "size"),
        Some(&Any::Number(32.0))
    );
}

#[test]
fn apply_paragraph_style_clears_a_widow_control_off_the_new_style_does_not_author() {
    let (doc, para) = doc_with("styled paragraph");
    let selector = ParaSelector::One(para.clone());
    doc.set_paragraph_attr(&para, "widowControl", Any::Bool(false))
        .unwrap();

    // Absence encodes default-on, so a style that authors nothing must clear
    // false.
    let plain = ResolvedStyleProjection {
        style_id: "Body".into(),
        known: true,
        ..ResolvedStyleProjection::default()
    };
    doc.apply_paragraph_style(&ctx(), &selector, &plain)
        .unwrap();
    assert_eq!(
        doc.paragraphs("body").unwrap()[0]
            .properties
            .get("widowControl"),
        None
    );

    let off = ResolvedStyleProjection {
        style_id: "Tight".into(),
        known: true,
        paragraph_attrs: [("widowControl".to_string(), Any::Bool(false))]
            .into_iter()
            .collect(),
        ..ResolvedStyleProjection::default()
    };
    doc.apply_paragraph_style(&ctx(), &selector, &off).unwrap();
    assert_eq!(
        doc.paragraphs("body").unwrap()[0]
            .properties
            .get("widowControl"),
        Some(&Any::Bool(false))
    );
}

fn identities(doc: &EditingDoc) -> Vec<(ParagraphId, Option<String>)> {
    doc.paragraph_identities()
        .paragraphs
        .into_iter()
        .map(|paragraph| match paragraph.paragraph {
            ParagraphRef::Session { para_id, .. } => (para_id, paragraph.ooxml_para_id),
            ParagraphRef::Source(source) => panic!("unexpected source paragraph {source:?}"),
        })
        .collect()
}

#[test]
fn concurrent_splits_converge_on_unique_identities() {
    // Each split copies the paragraph's identity onto its new first-half mark.
    for (a_at, b_at) in [(2, 4), (3, 3)] {
        let base = EditingDoc::new(1);
        let original = base
            .create_story("body", "abcdef", "Normal", "left")
            .unwrap();
        base.persist_paragraph_ids().unwrap();
        let update = base.encode_state_as_update_v1();
        let a = EditingDoc::new(2);
        let b = EditingDoc::new(3);
        a.apply_update_v1(&update).unwrap();
        b.apply_update_v1(&update).unwrap();
        let original_id = identities(&a)[0].1.clone().unwrap();
        a.split_paragraph(&ctx(), Position::new("body", a_at), None)
            .unwrap();
        b.split_paragraph(&ctx(), Position::new("body", b_at), None)
            .unwrap();
        let from_a = a.encode_state_as_update_v1();
        let from_b = b.encode_state_as_update_v1();
        let late = EditingDoc::new(4);
        late.apply_update_v1(&update).unwrap();
        late.apply_update_v1(&from_b).unwrap();
        a.apply_update_v1(&from_b).unwrap();
        b.apply_update_v1(&from_a).unwrap();
        assert_eq!(
            identities(&a),
            identities(&b),
            "repairs agree before exchange"
        );
        late.apply_update_v1(&from_a).unwrap();
        assert_eq!(
            identities(&late),
            identities(&a),
            "delivery order is irrelevant"
        );
        let from_a = a.encode_state_as_update_v1();
        let from_b = b.encode_state_as_update_v1();
        let from_late = late.encode_state_as_update_v1();
        a.apply_update_v1(&from_b).unwrap();
        b.apply_update_v1(&from_late).unwrap();
        b.apply_update_v1(&from_a).unwrap();
        late.apply_update_v1(&from_a).unwrap();
        late.apply_update_v1(&from_b).unwrap();
        a.apply_update_v1(&from_late).unwrap();

        let converged = identities(&a);
        assert_eq!(converged, identities(&b));
        assert_eq!(converged, identities(&late));
        assert_eq!(a.encode_state_vector_v1(), b.encode_state_vector_v1());
        assert_eq!(a.encode_state_vector_v1(), late.encode_state_vector_v1());
        assert_eq!(converged.len(), 3);
        assert_eq!(converged[0], (original.clone(), Some(original_id)));
        let keys: std::collections::HashSet<_> = converged.iter().map(|(key, _)| key).collect();
        let ids: std::collections::HashSet<_> = converged
            .iter()
            .map(|(_, id)| id.clone().unwrap())
            .collect();
        assert_eq!((keys.len(), ids.len()), (3, 3));
        assert!(a.dedupe_para_ids(DATE).unwrap().is_empty());
        assert!(b.persist_paragraph_ids().unwrap().assignments.is_empty());
    }
}

// ---------------------------------------------------------------------------
// Undo
// ---------------------------------------------------------------------------

#[test]
fn undo_tracks_local_only_with_barriers() {
    let (doc, _) = doc_with("base");
    let mut undo = doc.undo_manager();
    assert!(!undo.can_undo());

    // Agent and system edits are untracked.
    let agent = EditCtx {
        author: "Agent".into(),
        origin: EditOrigin::Agent,
        suggesting: None,
        now_iso: DATE.into(),
    };
    doc.insert_text(&agent, Position::new("body", 0), "A", FormatPolicy::Plain)
        .unwrap();
    doc.insert_text(
        &EditCtx::system(DATE),
        Position::new("body", 0),
        "S",
        FormatPolicy::Plain,
    )
    .unwrap();
    assert!(
        !undo.can_undo(),
        "agent/system origins never enter local undo"
    );

    // Local edits group within the capture window; a barrier splits them.
    doc.insert_text(&ctx(), Position::new("body", 2), "x", FormatPolicy::Plain)
        .unwrap();
    undo.add_undo_barrier();
    doc.insert_text(&ctx(), Position::new("body", 3), "y", FormatPolicy::Plain)
        .unwrap();
    assert!(undo.can_undo());
    assert_eq!(undo.undo_depth(), 2);
    assert!(undo.undo());
    assert_eq!(
        raw_text(&doc),
        "SAxbase",
        "only the post-barrier edit reverted"
    );
    assert!(undo.undo());
    assert_eq!(raw_text(&doc), "SAbase");
    assert!(undo.can_redo());
    assert!(undo.redo());
    assert_eq!(raw_text(&doc), "SAxbase");
}

// ---------------------------------------------------------------------------
// Read queries
// ---------------------------------------------------------------------------

#[test]
fn vanilla_view_and_resolve_search_map_back_to_raw_offsets() {
    let (doc, para) = doc_with("abcdef");
    doc.insert_text(
        &sug("Alice"),
        Position::new("body", 2),
        "XX",
        FormatPolicy::Plain,
    )
    .unwrap();
    assert_eq!(doc.para_text(&para, TextView::Raw).unwrap(), "abXXcdef");
    assert_eq!(doc.para_text(&para, TextView::Vanilla).unwrap(), "abcdef");
    // Search in the vanilla view returns RAW paragraph offsets.
    let range = doc
        .resolve_search("body", None, "cd", TextView::Vanilla)
        .unwrap();
    assert_eq!(range.start.para, para);
    assert_eq!((range.start.offset, range.end.offset), (4, 6));
    // The mapped range drives a real op.
    let story_range = doc.locate_range(&range).unwrap();
    doc.delete_range(&ctx(), story_range).unwrap();
    assert_eq!(doc.para_text(&para, TextView::Raw).unwrap(), "abXXef");

    // Ambiguity and not-found are typed.
    assert_eq!(
        doc.resolve_search("body", None, "zz", TextView::Vanilla),
        Err(OpError::SearchNotFound("zz".into()))
    );
    let (doc2, _) = doc_with("ab ab");
    assert_eq!(
        doc2.resolve_search("body", None, "ab", TextView::Vanilla),
        Err(OpError::AmbiguousSearch {
            needle: "ab".into(),
            occurrences: 2
        })
    );
}

#[test]
fn text_between_uses_the_requested_view() {
    let (doc, para) = doc_with("hello world");
    doc.insert_text(
        &sug("Alice"),
        Position::new("body", 5),
        " INS",
        FormatPolicy::Plain,
    )
    .unwrap();
    // Raw: "hello INS world"
    let range = LocRange {
        start: Loc::new("body", para.clone(), 0),
        end: Loc::new("body", para.clone(), 15),
    };
    assert_eq!(
        doc.text_between(&range, TextView::Raw).unwrap(),
        "hello INS world"
    );
    assert_eq!(
        doc.text_between(&range, TextView::Vanilla).unwrap(),
        "hello world"
    );
}

#[test]
fn find_in_document_windows_and_skips_ambiguous_paragraphs() {
    let (doc, _) = doc_with("prefix prefix target here");
    // Second paragraph contains the needle twice → skipped entirely.
    doc.split_paragraph(&ctx(), Position::new("body", 25), None)
        .unwrap();
    let end = doc.story_len("body").unwrap() - 1;
    doc.insert_text(
        &ctx(),
        Position::new("body", end),
        "target and target again",
        FormatPolicy::Plain,
    )
    .unwrap();
    let matches = doc
        .find_in_document("body", "TARGET", FindOptions::default())
        .unwrap();
    assert_eq!(matches.len(), 1, "ambiguous paragraph skipped");
    assert_eq!(matches[0].match_text, "target", "original casing returned");
    assert_eq!(matches[0].before, "prefix prefix ");
    assert_eq!(matches[0].after, " here");
    // Case-sensitive narrows to nothing.
    let matches = doc
        .find_in_document(
            "body",
            "TARGET",
            FindOptions {
                case_sensitive: true,
                ..FindOptions::default()
            },
        )
        .unwrap();
    assert!(matches.is_empty());
}

#[test]
fn selection_info_reports_vanilla_slices_of_the_start_paragraph() {
    let (doc, para) = doc_with("hello brave world");
    let info = doc
        .selection_info(
            &Loc::new("body", para.clone(), 6),
            &Loc::new("body", para.clone(), 11),
        )
        .unwrap();
    assert_eq!(info.para_id, para);
    assert_eq!(info.before, "hello ");
    assert_eq!(info.selected_text, "brave");
    assert_eq!(info.after, " world");
    assert_eq!(info.paragraph_text, "hello brave world");
}

#[test]
fn list_changes_and_find_change_range_cover_text_and_marks() {
    let (doc, para) = doc_with("alpha beta");
    let ins_receipt = doc
        .insert_text(
            &sug("Alice"),
            Position::new("body", 5),
            " NEW",
            FormatPolicy::Plain,
        )
        .unwrap();
    let del_receipt = doc
        .delete_range(&sug("Bob"), StoryRange::new("body", 0, 2))
        .unwrap();
    let split = doc
        .split_paragraph(&sug("Carol"), Position::new("body", 9), None)
        .unwrap();
    let changes = doc.list_changes("body").unwrap();
    let kinds: Vec<ChangeKind> = changes.iter().map(|change| change.kind).collect();
    assert!(kinds.contains(&ChangeKind::Insertion));
    assert!(kinds.contains(&ChangeKind::Deletion));
    assert!(kinds.contains(&ChangeKind::ParagraphMarkInsertion));
    let ins_id = &ins_receipt.revision_ids[0];
    let ins_change = changes
        .iter()
        .find(|change| change.revision_id == *ins_id)
        .unwrap();
    assert_eq!(ins_change.author, "Alice");
    assert_eq!(ins_change.range.start.para, para);
    // find_change_range agrees with list_changes.
    let range = doc.find_change_range(ins_id).unwrap();
    assert_eq!(range, ins_change.range);
    assert!(doc.find_change_range(&del_receipt.revision_ids[0]).is_ok());
    assert!(doc.find_change_range(&split.revision_ids[0]).is_ok());
    assert_eq!(
        doc.find_change_range("999:999"),
        Err(OpError::UnknownChange("999:999".into()))
    );
}

#[test]
fn comments_list_and_range_resolution() {
    let (doc, para) = doc_with("alpha beta gamma");
    let comment_id = doc
        .add_comment(
            &[StoryRange::new("body", 6, 10)],
            "Reviewer",
            DATE,
            Any::from("nice word"),
        )
        .unwrap();
    let range = doc.find_comment_range(&comment_id).unwrap();
    assert_eq!(range.start.para, para);
    assert_eq!((range.start.offset, range.end.offset), (6, 10));
    let comments = doc.list_comments().unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].id, comment_id);
    assert_eq!(comments[0].author, "Reviewer");
    assert!(!comments[0].done);
    assert_eq!(comments[0].ranges, vec![range]);
    assert_eq!(
        doc.find_comment_range("missing"),
        Err(OpError::UnknownComment("missing".into()))
    );
}

#[test]
fn nav_boundary_walks_graphemes_words_and_paragraph_edges() {
    let (doc, para) = doc_with("a\u{1F44D}\u{1F3FD}b");
    // Grapheme: the emoji + modifier is ONE cluster of 4 UTF-16 units.
    let next = doc
        .nav_boundary(
            &Loc::new("body", para.clone(), 1),
            NavUnit::Grapheme,
            NavDirection::Next,
        )
        .unwrap();
    assert_eq!(next.offset, 5);
    let prev = doc
        .nav_boundary(
            &Loc::new("body", para.clone(), 5),
            NavUnit::Grapheme,
            NavDirection::Prev,
        )
        .unwrap();
    assert_eq!(prev.offset, 1);

    let (doc2, para2) = doc_with("foo bar");
    let split = doc2
        .split_paragraph(&ctx(), Position::new("body", 7), None)
        .unwrap();
    assert_eq!(split.first_para_id, para2);
    let next = doc2
        .nav_boundary(
            &Loc::new("body", para2.clone(), 0),
            NavUnit::Word,
            NavDirection::Next,
        )
        .unwrap();
    assert_eq!(next.offset, 3);
    // At the paragraph end, Next crosses the pilcrow into the following paragraph.
    let crossed = doc2
        .nav_boundary(
            &Loc::new("body", para2.clone(), 7),
            NavUnit::Word,
            NavDirection::Next,
        )
        .unwrap();
    assert_eq!(crossed.para, split.second_para_id);
    assert_eq!(crossed.offset, 0);
    // Prev from the second paragraph's start lands on the first paragraph's end.
    let back = doc2
        .nav_boundary(
            &Loc::new("body", split.second_para_id.clone(), 0),
            NavUnit::Word,
            NavDirection::Prev,
        )
        .unwrap();
    assert_eq!((back.para, back.offset), (para2, 7));
}

struct FakeBridge {
    pages: Vec<Vec<ParagraphId>>,
}

impl LayoutBridge for FakeBridge {
    fn page_count(&self) -> u32 {
        self.pages.len() as u32
    }

    fn paragraphs_on_page(&self, page_number: u32) -> Vec<ParagraphId> {
        self.pages[(page_number - 1) as usize].clone()
    }
}

#[test]
fn page_content_dedupes_split_paragraph_fragments() {
    let (doc, first) = doc_with("onetwo");
    let split = doc
        .split_paragraph(&ctx(), Position::new("body", 3), None)
        .unwrap();
    // The first paragraph is split across the page boundary → its id repeats.
    let bridge = FakeBridge {
        pages: vec![vec![
            first.clone(),
            first.clone(),
            split.second_para_id.clone(),
        ]],
    };
    let page = doc
        .page_content(1, &bridge, TextView::Vanilla)
        .unwrap()
        .unwrap();
    assert_eq!(page.paragraphs.len(), 2, "deduped by paraId");
    assert_eq!(page.paragraphs[0].para_id, first);
    assert_eq!(page.paragraphs[0].text, "one");
    assert_eq!(page.paragraphs[0].style_id.as_deref(), Some("Normal"));
    assert_eq!(
        page.text,
        format!("[{first}] one\n[{}] two", split.second_para_id)
    );
    assert_eq!(
        doc.page_content(2, &bridge, TextView::Vanilla).unwrap(),
        None
    );
    assert_eq!(
        doc.page_content(0, &bridge, TextView::Vanilla).unwrap(),
        None
    );
}
