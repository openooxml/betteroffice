use super::*;
use crate::op::{loc_in_bounds, loc_range_in_txn, para_bounds};
use crate::{EditCtx, EditingDoc, FormatPolicy, Position, RawOp, SeedParagraph};
use yrs::Transact;

fn mixed_doc() -> EditingDoc {
    let doc = EditingDoc::new(7);
    crate::segments::tests::seed_text_stream(&doc);
    let mut txn = doc.yrs_doc().transact_mut();
    let story = crate::story_ref(&txn, "body").unwrap();
    story.insert_embed(&mut txn, 2, true);
    story.format(
        &mut txn,
        0,
        1,
        Attrs::from([("hyperlink".into(), Any::from("https://example.org"))]),
    );
    for (index, _) in crate::pilcrows(&story, &txn) {
        story.format(
            &mut txn,
            index,
            1,
            Attrs::from([("italic".into(), Any::Bool(true))]),
        );
    }
    drop(txn);
    doc
}

fn assert_chunks_eq(actual: &[Chunk], expected: &[Chunk]) {
    assert_eq!(actual.len(), expected.len());
    for (actual, expected) in actual.iter().zip(expected) {
        assert_eq!((actual.start, actual.len), (expected.start, expected.len));
        assert_eq!(actual.attrs, expected.attrs);
        match (&actual.kind, &expected.kind) {
            (ChunkKind::Text(actual), ChunkKind::Text(expected)) => assert_eq!(actual, expected),
            (ChunkKind::Pilcrow(actual), ChunkKind::Pilcrow(expected)) => {
                assert_eq!(actual, expected)
            }
            (ChunkKind::Embed(actual), ChunkKind::Embed(expected)) => assert_eq!(actual, expected),
            _ => panic!("chunk kind differs"),
        }
    }
}

fn assert_windows(doc: &EditingDoc, story_id: &str) {
    doc.segment_index(story_id).unwrap();
    let txn = doc.yrs_doc().transact_mut();
    let story = crate::story_ref(&txn, story_id).unwrap();
    let indexed = IndexedStory::in_txn(doc, story_id, &txn).unwrap();
    let len = story.len(&txn);
    let bounds = para_bounds(&story, &txn);
    for lo in 0..=len + 1 {
        for hi in lo..=len + 1 {
            for through_embeds in [false, true] {
                let expected = snapshot_window(&story, &txn, lo, hi, through_embeds);
                let actual = indexed
                    .snapshot_window(&txn, lo, hi, through_embeds)
                    .unwrap();
                assert_chunks_eq(&actual, &expected);
            }
            let mut expected_range = StoryRange::new(story_id, lo, hi);
            let mut actual_range = expected_range.clone();
            let (expected, expected_single) =
                range_chunks_observed(&story, &txn, &mut expected_range);
            let (actual, actual_single) =
                range_chunks_observed_indexed(&story, &txn, &mut actual_range, Some(&indexed));
            assert_eq!(actual_range, expected_range);
            assert_eq!(actual_single, expected_single);
            assert_chunks_eq(&actual, &expected);
        }
        let mut expected_index = lo;
        let mut actual_index = lo;
        let expected = position_chunks(&story, &txn, &mut expected_index);
        let actual = position_chunks_indexed(&story, &txn, &mut actual_index, Some(&indexed));
        assert_eq!(actual_index, expected_index);
        assert_chunks_eq(&actual, &expected);
        assert_eq!(
            past_leading_blocks_indexed(&story, &txn, lo, Some(&indexed)),
            past_leading_blocks(&story, &txn, lo)
        );
        if let Some(actual) = indexed.bounds_at(&txn, lo) {
            assert_eq!(
                loc_in_bounds(story_id, &[actual], lo),
                loc_in_bounds(story_id, &bounds, lo)
            );
        } else {
            assert!(bounds.is_empty());
        }
    }
}

#[test]
fn indexed_windows_match_diff_at_every_position_and_range() {
    assert_windows(&mixed_doc(), "body");
    let doc = mixed_doc();
    {
        let mut txn = doc.yrs_doc().transact_mut();
        let story = crate::story_ref(&txn, "body").unwrap();
        let end = story.len(&txn);
        story.insert(&mut txn, end, "tail😀");
    }
    assert_windows(&doc, "body");
    let doc = EditingDoc::new(8);
    doc.create_story("body", "", "Normal", "left").unwrap();
    assert_windows(&doc, "body");
    {
        let mut txn = doc.yrs_doc().transact_mut();
        let story = crate::story_ref(&txn, "body").unwrap();
        story.remove_range(&mut txn, 0, 1);
    }
    assert_windows(&doc, "body");
}

#[test]
fn indexed_windows_match_diff_in_related_stories() {
    let doc = mixed_doc();
    for story in ["hf:rId1", "hf:rId2", "fn:1", "en:2"] {
        doc.seed_story(
            story,
            &["a😀é", "", "tail"].map(|text| SeedParagraph {
                text: text.into(),
                p_style: "Normal".into(),
                alignment: "left".into(),
            }),
        )
        .unwrap();
        doc.apply_raw_ops(
            story,
            vec![RawOp::InsertEmbed {
                index: 0,
                kind: "blockSdt".into(),
                payload: Vec::new(),
                attrs: Attrs::from([("italic".into(), Any::Bool(true))]),
            }],
            &EditCtx::local("", ""),
        )
        .unwrap();
        assert_windows(&doc, story);
        assert_related_story_edits(&doc, story);
    }
    let table = doc
        .insert_table(&EditCtx::local("", ""), Position::new("hf:rId1", 0), 1, 2)
        .unwrap();
    for story in table.created_story_ids {
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new(&story, 0),
            "cell😀",
            FormatPolicy::Inherit,
        )
        .unwrap();
        assert_windows(&doc, &story);
        assert_related_story_edits(&doc, &story);
    }
    assert_windows(&doc, "hf:rId1");
}

fn replica(state: &[u8], indexed: bool) -> EditingDoc {
    let doc = EditingDoc::new(91);
    doc.apply_update_v1(state).unwrap();
    if indexed {
        doc.segment_index("body").unwrap();
        assert!(IndexedStory::in_txn(&doc, "body", &doc.yrs_doc().transact_mut()).is_some());
        doc.segment_index("body").unwrap();
    }
    doc
}

fn assert_related_story_edits(doc: &EditingDoc, story: &str) {
    let state = doc.encode_state_as_update_v1();
    let len = doc.story_len(story).unwrap();
    let ctx = EditCtx::local("", "");
    for at in 0..=len {
        let actual = replica(&state, false);
        actual.segment_index(story).unwrap();
        assert!(IndexedStory::in_txn(&actual, story, &actual.yrs_doc().transact_mut()).is_some());
        actual.segment_index(story).unwrap();
        let expected = replica(&state, false);
        assert_eq!(
            actual.insert_text(&ctx, Position::new(story, at), "x", FormatPolicy::Inherit),
            expected.insert_text(&ctx, Position::new(story, at), "x", FormatPolicy::Inherit)
        );
        assert_eq!(actual.story_segments(story), expected.story_segments(story));
        if at < len {
            let actual = replica(&state, false);
            actual.segment_index(story).unwrap();
            let expected = replica(&state, false);
            assert_eq!(
                actual.delete_range(&ctx, StoryRange::new(story, at, at + 1)),
                expected.delete_range(&ctx, StoryRange::new(story, at, at + 1))
            );
            assert_eq!(actual.story_segments(story), expected.story_segments(story));
        }
    }
}

#[test]
fn indexed_text_edits_match_diff_receipts_and_formatting() {
    let doc = mixed_doc();
    for author in ["writer", "other"] {
        doc.insert_text(
            &EditCtx::local(author, "").suggesting(),
            Position::new("body", 1),
            "xy",
            FormatPolicy::Inherit,
        )
        .unwrap();
    }
    let state = doc.encode_state_as_update_v1();
    let len = doc.story_len("body").unwrap();
    for ctx in [
        EditCtx::local("writer", ""),
        EditCtx::local("writer", "").suggesting(),
    ] {
        for start in 0..=len {
            for policy in [
                FormatPolicy::Inherit,
                FormatPolicy::Plain,
                FormatPolicy::Explicit(BTreeMap::from([("italic".into(), Any::Bool(true))])),
            ] {
                for text in ["", "é😀"] {
                    let actual = replica(&state, true);
                    let expected = replica(&state, false);
                    assert_eq!(
                        actual.insert_text(
                            &ctx,
                            Position::new("body", start),
                            text,
                            policy.clone()
                        ),
                        expected.insert_text(
                            &ctx,
                            Position::new("body", start),
                            text,
                            policy.clone()
                        )
                    );
                    assert_eq!(
                        actual.story_segments("body"),
                        expected.story_segments("body")
                    );
                }
            }
            for end in start..=len {
                if end > start {
                    let actual = replica(&state, true);
                    let expected = replica(&state, false);
                    assert_eq!(
                        actual.delete_range(&ctx, StoryRange::new("body", start, end)),
                        expected.delete_range(&ctx, StoryRange::new("body", start, end))
                    );
                    assert_eq!(
                        actual.story_segments("body"),
                        expected.story_segments("body")
                    );
                }
                for text in ["", "é😀"] {
                    let actual = replica(&state, true);
                    let expected = replica(&state, false);
                    let range = StoryRange::new("body", start, end);
                    let mut txn = expected.transact_for(&ctx);
                    let unindexed = expected
                        .replace_runs_placed_in(
                            &mut txn,
                            &ctx,
                            range.clone(),
                            &[text::RunSlice::plain(text)],
                        )
                        .map(|(receipt, _)| receipt);
                    drop(txn);
                    assert_eq!(
                        actual.replace_range(&ctx, range, text),
                        unindexed,
                        "{start}..{end} {text:?}"
                    );
                    assert_eq!(
                        actual.story_segments("body"),
                        expected.story_segments("body"),
                        "{start}..{end} {text:?}"
                    );
                }
            }
        }
    }
}

#[test]
fn indexed_windows_match_diff_after_formatted_cache_advances() {
    let doc = mixed_doc();
    let ctx = EditCtx::local("", "");
    for step in 0..20 {
        doc.segment_index("body").unwrap();
        let before = doc.committed_epoch();
        let mut attrs = Attrs::new();
        doc.insert_text_observed(
            &ctx,
            Position::new("body", 1),
            if step % 2 == 0 { "é😀" } else { "x" },
            FormatPolicy::Inherit,
            |effective| attrs = effective.clone(),
        )
        .unwrap();
        doc.advance_indexes_after_formatted_text_insert(
            "body",
            before,
            doc.committed_epoch(),
            1,
            if step % 2 == 0 { "é😀" } else { "x" },
            Some(&attrs),
        );
        assert_windows(&doc, "body");
        // Typing over the unit just inserted, in one edit, advances the caches as the
        // delete and the insertion do one after the other.
        let text = if step % 2 == 0 { "x😀" } else { "é" };
        doc.replace_range_placed_observed(&ctx, StoryRange::new("body", 1, 2), text, |_| {})
            .unwrap();
        let after = doc.committed_epoch();
        assert!(
            doc.segment_indexes
                .lock()
                .unwrap()
                .get("body", after)
                .is_some_and(|index| !index.geometry_stale)
        );
        assert!(
            doc.paragraph_indexes
                .lock()
                .unwrap()
                .get("body", after)
                .is_some()
        );
        assert_windows(&doc, "body");
        let before = doc.committed_epoch();
        doc.delete_range(&ctx, StoryRange::new("body", 1, 2))
            .unwrap();
        doc.advance_indexes_after_text_delete("body", before, doc.committed_epoch(), 1, 2);
        assert_windows(&doc, "body");
    }
}

#[test]
fn indexed_reads_fall_back_for_missing_stale_and_modified_transaction_caches() {
    for missing in [
        "segments",
        "paragraphs",
        "epoch",
        "insert",
        "delete",
        "format",
        "map",
    ] {
        let doc = mixed_doc();
        doc.segment_index("body").unwrap();
        let epoch = doc.committed_epoch();
        match missing {
            "segments" => {
                doc.segment_indexes.lock().unwrap().take("body", epoch);
            }
            "paragraphs" => {
                doc.paragraph_indexes.lock().unwrap().take("body", epoch);
            }
            "epoch" => {
                doc.insert_text(
                    &EditCtx::local("", ""),
                    Position::new("body", 0),
                    "x",
                    FormatPolicy::Inherit,
                )
                .unwrap();
            }
            _ => {}
        }
        let mut txn = doc.yrs_doc().transact_mut();
        let story = crate::story_ref(&txn, "body").unwrap();
        match missing {
            "insert" => story.insert(&mut txn, 0, "x"),
            "delete" => story.remove_range(&mut txn, 0, 1),
            "format" => story.format(
                &mut txn,
                0,
                1,
                Attrs::from([("italic".into(), Any::Bool(true))]),
            ),
            "map" => {
                let (_, map) = crate::next_pilcrow(&story, &txn, 0).unwrap();
                map.insert(&mut txn, PARA_ID, "changed");
            }
            _ => {}
        }
        assert!(
            IndexedStory::in_txn(&doc, "body", &txn).is_none(),
            "{missing}"
        );
        let mut actual_index = 1;
        let actual = position_chunks_indexed(&story, &txn, &mut actual_index, None);
        let mut expected_index = 1;
        let expected = position_chunks(&story, &txn, &mut expected_index);
        assert_eq!(actual_index, expected_index);
        assert_chunks_eq(&actual, &expected);
    }
}

#[test]
fn unobserved_cache_advances_do_not_supply_insertion_formatting() {
    let doc = mixed_doc();
    doc.segment_index("body").unwrap();
    let before = doc.committed_epoch();
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 1),
        "x",
        FormatPolicy::Plain,
    )
    .unwrap();
    doc.advance_indexes_after_text_insert("body", before, doc.committed_epoch(), 1, "x");
    let txn = doc.yrs_doc().transact_mut();
    assert!(IndexedStory::in_txn(&doc, "body", &txn).is_none());
}

#[test]
fn typing_and_backspace_use_local_chunks_without_story_diffs() {
    for count in [8, 2048] {
        let doc = EditingDoc::new(71);
        doc.seed_story(
            "body",
            &vec![
                SeedParagraph {
                    text: "abcd".into(),
                    p_style: "Normal".into(),
                    alignment: "left".into()
                };
                count
            ],
        )
        .unwrap();
        doc.segment_index("body").unwrap();
        let at = (count as u32 / 2) * 5 + 2;
        crate::SNAPSHOT_DIFFS_BUILT.set(0);
        crate::PILCROW_DIFFS_BUILT.set(0);
        crate::SNAPSHOT_CHUNKS_BUILT.set(0);
        crate::STORY_INDEX_UNITS_BUILT.set(0);
        let ctx = EditCtx::local("", "");
        for _ in 0..20 {
            let before = doc.committed_epoch();
            let mut attrs = Attrs::new();
            let receipt = doc
                .insert_text_observed(
                    &ctx,
                    Position::new("body", at),
                    "x",
                    FormatPolicy::Inherit,
                    |effective| attrs = effective.clone(),
                )
                .unwrap();
            doc.advance_indexes_after_formatted_text_insert(
                "body",
                before,
                doc.committed_epoch(),
                at,
                "x",
                Some(&attrs),
            );
            let before = doc.committed_epoch();
            let deletion = doc
                .delete_range(&ctx, StoryRange::new("body", at, at + 1))
                .unwrap();
            doc.advance_indexes_after_text_delete(
                "body",
                before,
                doc.committed_epoch(),
                at,
                at + 1,
            );
            assert_eq!(receipt.range.unwrap().start, deletion.range.unwrap().start);
        }
        assert_eq!(crate::SNAPSHOT_DIFFS_BUILT.get(), 0);
        assert_eq!(crate::PILCROW_DIFFS_BUILT.get(), 0);
        assert!(crate::SNAPSHOT_CHUNKS_BUILT.get() <= 160);
        assert!(crate::STORY_INDEX_UNITS_BUILT.get() <= 160);
        let txn = doc.yrs_doc().transact();
        let story = crate::story_ref(&txn, "body").unwrap();
        let expected = loc_range_in_txn("body", &story, &txn, at, at).unwrap();
        let indexed_bounds = doc.paragraph_index("body").unwrap();
        assert_eq!(
            expected.start.offset,
            at - indexed_bounds.para_at(at).unwrap().start
        );
    }
}

#[test]
fn paragraph_edits_copy_only_the_selected_paragraphs() {
    let doc = EditingDoc::new(73);
    doc.seed_story(
        "body",
        &vec![
            SeedParagraph {
                text: "abcd".into(),
                p_style: "Normal".into(),
                alignment: "left".into()
            };
            64
        ],
    )
    .unwrap();
    let ids: Vec<String> = doc
        .paragraphs("body")
        .unwrap()
        .into_iter()
        .map(|paragraph| paragraph.para_id)
        .collect();
    let suggesting = EditCtx::local("Ann", "2026-10-21T00:00:00Z").suggesting();
    let inserted = doc
        .insert_text(
            &suggesting,
            Position::new("body", 40 * 5 + 2),
            "x",
            FormatPolicy::Inherit,
        )
        .unwrap()
        .revision_ids;
    let selected_chunks = |indexes: &[usize]| {
        let txn = doc.yrs_doc().transact();
        let story = crate::story_ref(&txn, "body").unwrap();
        let bounds = para_bounds(&story, &txn);
        indexes
            .iter()
            .map(|&index| {
                let bounds = &bounds[index];
                snapshot_range(&story, &txn, bounds.start, bounds.pilcrow + 1).len()
            })
            .sum::<usize>()
    };
    let styles = crate::seed::StyleResolver::new(None);
    let mut delta = crate::ParaAttrDelta::default();
    delta.alignment = crate::format::Patch::Set("center".to_owned());
    for (indexes, restyle) in [(vec![32], false), (vec![3, 40], false), (vec![3, 40], true)] {
        let selector = crate::ParaSelector::Many(indexes.iter().map(|&i| ids[i].clone()).collect());
        for ctx in [suggesting.clone(), EditCtx::local("", "")] {
            let expected = if restyle || ctx.is_suggesting() {
                selected_chunks(&indexes)
            } else {
                0
            };
            crate::SNAPSHOT_DIFFS_BUILT.set(0);
            crate::SNAPSHOT_CHUNKS_BUILT.set(0);
            let receipt = if restyle {
                doc.restyle_paragraphs(&ctx, &selector, "Heading1", &styles)
            } else {
                doc.set_paragraph_attrs(&ctx, &selector, &delta)
            }
            .unwrap();
            assert_eq!(crate::SNAPSHOT_CHUNKS_BUILT.get(), expected);
            assert_eq!(crate::SNAPSHOT_DIFFS_BUILT.get(), usize::from(expected > 0));
            if ctx.is_suggesting() && !restyle {
                assert_eq!(receipt.revision_ids.len(), 1);
                assert_eq!(receipt.revision_ids == inserted, indexes.contains(&40));
            }
        }
    }
}

#[test]
fn what_is_typed_behind_a_block_takes_the_look_of_its_paragraph() {
    use crate::seed::fixture::{Package, para, run};
    let look = r#"<w:r><w:rPr><w:b/></w:rPr><w:t>Title</w:t></w:r>"#;
    let page = r#"<w:r><w:br w:type="page"/></w:r>"#;
    let column = r#"<w:r><w:br w:type="column"/></w:r>"#;
    let cell = para("00000021", &run("cell"));
    let table = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>"#
    );
    let control = format!("<w:sdt><w:sdtContent>{cell}</w:sdtContent></w:sdt>");
    let title = para("00000012", look);
    for (name, body) in [
        ("a paragraph", para("00000011", &run("Head")) + &title),
        ("a page break", para("00000011", page) + &title),
        (
            "a column break",
            para("00000012", &format!("{column}{look}")),
        ),
        ("a table", table + &title),
        ("a control", control + &title),
    ] {
        for typed in ["text", "tab", "line break"] {
            let doc = EditingDoc::new(74107);
            crate::seed_from_docx(&doc, &Package::new(&body).bytes()).unwrap();
            let units = |doc: &EditingDoc| -> Vec<(String, bool)> {
                let segments = doc.story_segments("body").unwrap();
                let unit = |segment: &crate::StorySegment| match &segment.content {
                    crate::SegmentContent::Text(text) => text.chars().map(String::from).collect(),
                    crate::SegmentContent::Pilcrow(_) => vec!["mark".to_owned()],
                    crate::SegmentContent::OtherEmbed { kind, .. } => vec![kind.clone()],
                };
                segments
                    .iter()
                    .flat_map(|segment| {
                        let bold = segment.attributes.contains_key("bold");
                        unit(segment).into_iter().map(move |unit| (unit, bold))
                    })
                    .collect()
            };
            let at = units(&doc)
                .iter()
                .position(|(unit, _)| unit == "T")
                .unwrap();
            let place = Position::new("body", at as u32);
            let ctx = EditCtx::local("", "");
            let unit = match typed {
                "text" => {
                    doc.insert_text(&ctx, place, "q", FormatPolicy::Inherit)
                        .unwrap();
                    "q"
                }
                "tab" => {
                    doc.insert_tab(&ctx, place).unwrap();
                    "\t"
                }
                _ => {
                    doc.insert_hard_break(&ctx, place).unwrap();
                    crate::BREAK_KIND
                }
            };
            assert_eq!(
                units(&doc)[at],
                (unit.to_owned(), true),
                "{typed} behind {name}"
            );
        }
    }
}

#[test]
fn text_between_a_block_and_its_paragraph_takes_the_look_only() {
    use crate::seed::fixture::{Package, para, run};
    let content = r#"<w:r><w:rPr><w:b/></w:rPr><w:br/><w:t>2026</w:t></w:r>"#;
    let link = format!(r#"<w:hyperlink w:anchor="spot">{content}</w:hyperlink>"#);
    let field = [
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
        r#"<w:r><w:instrText> REF spot </w:instrText></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
        &link,
        r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
    ]
    .concat();
    let turned = format!(r#"<w:bdo w:val="rtl">{content}</w:bdo>"#);
    let hidden = content.replace("<w:b/>", "<w:b/><w:vanish/>");
    let letters = r#"<w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/><w:b/>"#;
    let pictures = content.replace("<w:b/>", letters);
    let hidden_by_style = content.replace("<w:b/>", r#"<w:rStyle w:val="Gone"/><w:b/>"#);
    let styles = format!(
        r#"<w:styles {}><w:style w:type="character" w:styleId="Gone"><w:rPr><w:vanish/></w:rPr></w:style></w:styles>"#,
        crate::seed::fixture::NS
    );
    let page = r#"<w:r><w:br w:type="page"/></w:r>"#;
    let column = r#"<w:r><w:br w:type="column"/></w:r>"#;
    let cell = para("00000021", &run("cell"));
    let table = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>"#
    );
    let control = format!("<w:sdt><w:sdtContent>{cell}</w:sdtContent></w:sdt>");
    for (key, content) in [
        ("fieldResult", field),
        ("hyperlink", link),
        ("directionScopes", turned),
        ("hidden", hidden),
        ("runStyle", hidden_by_style),
        ("fontFamily", pictures),
    ] {
        let own = para("00000012", &content);
        for (front, block, body) in [
            ("a paragraph", false, para("00000011", &run("Head")) + &own),
            ("a table", true, table.clone() + &own),
            ("a control", true, control.clone() + &own),
            ("a page break", true, para("00000011", page) + &own),
            (
                "a column break",
                true,
                para("00000012", &format!("{column}{content}")),
            ),
        ] {
            for (suggested, replaced) in [(false, 0), (false, 1), (true, 0), (true, 1)] {
                // Behind a paragraph a suggestion joins the field and is not saved: left open.
                if !block && suggested {
                    continue;
                }
                let doc = EditingDoc::new(74109);
                let bytes = Package::new(&body).styles(&styles).bytes();
                crate::seed_from_docx(&doc, &bytes).unwrap();
                let segments = doc.story_segments("body").unwrap();
                let first = segments
                    .iter()
                    .position(|segment| segment.attributes.contains_key(key))
                    .unwrap();
                let at = segments[..first]
                    .iter()
                    .map(|segment| match &segment.content {
                        crate::SegmentContent::Text(text) => text.chars().count() as u32,
                        _ => 1,
                    })
                    .sum::<u32>();
                let ctx = EditCtx::local("Ada", "");
                let ctx = if suggested { ctx.suggesting() } else { ctx };
                doc.replace_range(&ctx, StoryRange::new("body", at, at + replaced), "q")
                    .unwrap();
                let segments = doc.story_segments("body").unwrap();
                let typed = segments
                    .iter()
                    .find_map(|segment| match &segment.content {
                        crate::SegmentContent::Text(text) if text.starts_with('q') => {
                            Some(&segment.attributes)
                        }
                        _ => None,
                    })
                    .unwrap();
                let looks = !block || !matches!(key, "hidden" | "runStyle" | "fontFamily");
                let joins = !block && key != "hyperlink";
                assert_eq!(
                    [
                        typed.contains_key("bold"),
                        typed.contains_key(key),
                        typed.contains_key(INS)
                    ],
                    [looks, joins, suggested],
                    "{key} behind {front}, suggested {suggested}, replaced {replaced}"
                );
            }
        }
    }
}

/// A package with a page break in a deletion.
fn tracked_break_package() -> Vec<u8> {
    package(
        r#"<w:p><w:r><w:t>First </w:t></w:r><w:del w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>old</w:delText></w:r><w:r><w:br w:type="page"/></w:r></w:del></w:p><w:p><w:r><w:t>Last</w:t></w:r></w:p>"#,
    )
}

fn package(body: &str) -> Vec<u8> {
    let document = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#
    );
    let part = |name: &str, xml: &str| (name.to_owned(), xml.as_bytes().to_vec());
    ooxml_opc::rezip_parts(&[
        part("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#),
        part("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#),
        part("word/document.xml", &document),
    ])
    .unwrap()
}

/// [`tracked_break_package`], as one person has it open or as others can too.
fn with_tracked_break(alone: bool) -> EditingDoc {
    let bytes = tracked_break_package();
    let doc = EditingDoc::new(71);
    docx_parse::xml::with_fields_in_changes(alone, || {
        crate::seed_from_docx_with_generation(&doc, &bytes, "opening")
    })
    .unwrap();
    doc
}

type Held = Vec<(String, u32, BTreeMap<String, Any>)>;

/// Every story, by its id, without the attributes that say nothing.
fn whole(doc: &EditingDoc) -> BTreeMap<String, Held> {
    let txn = doc.yrs_doc().transact();
    let stories = txn.get_map(crate::STORIES).unwrap();
    let ids: Vec<String> = crate::live_stories(&stories, &txn)
        .map(|(id, _)| id.to_owned())
        .collect();
    drop(txn);
    ids.into_iter()
        .map(|id| {
            let mut units = held_in(doc, &id);
            for unit in &mut units {
                unit.2.retain(|_, value| *value != Any::Null);
            }
            (id, units)
        })
        .collect()
}

fn held(doc: &EditingDoc) -> Held {
    held_in(doc, "body")
}

fn held_in(doc: &EditingDoc, story: &str) -> Held {
    let txn = doc.yrs_doc().transact();
    let story = crate::story_ref(&txn, story).unwrap();
    let chunks = snapshot(&story, &txn).into_iter();
    chunks
        .map(|chunk| {
            let kind = match &chunk.kind {
                ChunkKind::Text(text) => text.to_string(),
                ChunkKind::Pilcrow(_) => "pilcrow".to_owned(),
                ChunkKind::Embed(map) => map
                    .as_ref()
                    .and_then(|map| crate::map_string(map, &txn, crate::KIND_KEY))
                    .unwrap_or_default(),
            };
            (kind, chunk.len, chunk.attrs)
        })
        .collect()
}

fn holds_break(doc: &EditingDoc) -> bool {
    held(doc).iter().any(|(kind, ..)| kind == "pageBreak")
}

#[test]
fn a_change_settled_on_a_fork_takes_its_break_along_as_in_the_document_itself() {
    let (direct, settled) = (with_tracked_break(true), with_tracked_break(true));
    assert!(holds_break(&direct));
    let change = crate::ChangeTarget::Revision("7".to_owned());
    direct.accept_change(&EditCtx::system(""), &change).unwrap();
    let history = crate::UndoSession::new();
    history.track(&settled);
    let resolved = settled.settle_revisions(&["7".to_owned()], &[], &history);
    assert_eq!(resolved.unwrap().unwrap(), ["7"]);
    assert!(!holds_break(&direct));
    assert_eq!(held(&settled), held(&direct));
}

#[test]
fn an_update_from_outside_ends_what_was_noted_at_opening() {
    let ways: [fn(&EditingDoc, &[u8]) -> crate::EditResult<()>; 4] = [
        EditingDoc::apply_update_v1,
        |doc, update| doc.apply_update_chunks_v1(&[update]),
        EditingDoc::apply_host_update_v1,
        EditingDoc::apply_local_update_v1,
    ];
    for bring in ways {
        let (alone, shared) = (with_tracked_break(true), with_tracked_break(false));
        assert_eq!(held(&alone), held(&shared));
        assert!(alone.own_layout().is_some() && shared.own_layout().is_none());
        let other = EditingDoc::new(72);
        other
            .apply_update_v1(&shared.encode_state_as_update_v1())
            .unwrap();
        let at = Position::new("body", 0);
        other
            .insert_text(&EditCtx::system(""), at, "X", FormatPolicy::default())
            .unwrap();
        let update = other.encode_state_as_update_v1();
        let change = crate::ChangeTarget::Revision("7".to_owned());
        for doc in [&alone, &shared] {
            bring(doc, &update).unwrap();
            doc.accept_change(&EditCtx::system(""), &change).unwrap();
        }
        assert!(alone.own_layout().is_none());
        assert_eq!(held(&alone), held(&shared));
    }
}

#[test]
fn a_restored_checkpoint_ends_what_was_noted_at_opening() {
    let (edited, restored) = (with_tracked_break(true), with_tracked_break(true));
    let base = crate::checkpoint::base_bytes(&edited);
    edited
        .insert_text(
            &EditCtx::system(""),
            Position::new("body", 0),
            "X",
            FormatPolicy::default(),
        )
        .unwrap();
    assert!(edited.own_layout().is_some() && restored.own_layout().is_some());
    let checkpoint = edited.checkpoint(&base).unwrap();
    restored.restore_checkpoint(&checkpoint).unwrap();
    assert_eq!(held(&restored), held(&edited));
    assert!(restored.own_layout().is_none());
}

#[test]
fn a_replica_with_the_seed_of_another_client_takes_the_source_over_with_its_notes() {
    let bytes = tracked_break_package();
    let limits = docx_parse::ParseLimits::default();
    docx_parse::xml::with_fields_in_changes(true, || {
        let seed = |doc: &EditingDoc| {
            crate::seed_from_docx_with_generation_and_limits(doc, &bytes, "opening", &limits, false)
        };
        let doc = EditingDoc::new(73);
        seed(&doc).unwrap();
        assert!(doc.own_layout().is_some() && holds_break(&doc));
        let change = crate::ChangeTarget::Revision("7".to_owned());
        doc.accept_change(&EditCtx::system(""), &change).unwrap();
        assert!(!holds_break(&doc));
        let reserved = EditingDoc::new(crate::SEED_CLIENT_START);
        let joined = EditingDoc::new(74);
        joined
            .join_seeded(&reserved, bytes.clone().into(), 5)
            .unwrap();
        assert!(joined.own_layout().is_none() && holds_break(&joined));
    });
}
fn opened(body: &str, alone: bool) -> EditingDoc {
    let doc = EditingDoc::new(76);
    docx_parse::xml::with_fields_in_changes(alone, || {
        crate::seed_from_docx_with_generation(&doc, &package(body), "opening")
    })
    .unwrap();
    doc
}

/// A bold deletion of its own, as a card shows it.
fn struck(id: usize) -> String {
    format!(
        r#"<w:del w:id="{id}" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:r><w:rPr><w:b/></w:rPr><w:delText>old{id}</w:delText></w:r></w:del>"#
    )
}

/// A page number in a deletion of its own.
fn struck_field(id: usize) -> String {
    format!(
        r#"<w:del w:id="{id}" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:delText>1</w:delText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:del>"#
    )
}

/// What each of three accepted cards in front of `fields` struck fields writes into the document.
fn written_by_three_cards(fields: usize) -> Vec<u32> {
    let behind: String = (900..900 + fields).map(struck_field).collect();
    let body = format!(
        r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Keep </w:t></w:r>{}{}{}{behind}<w:r><w:t>Last</w:t></w:r></w:p>"#,
        struck(1),
        struck(2),
        struck(3)
    );
    let doc = opened(&body, true);
    let marked = || {
        let units = held(&doc);
        let struck = |unit: &&(String, u32, BTreeMap<String, Any>)| {
            unit.2.get(DEL).is_some_and(|stamp| *stamp != Any::Null)
        };
        units.iter().filter(struck).count()
    };
    assert_eq!(marked(), fields + 3);
    let cards = [3, 2, 1].into_iter().zip([2, 1, 0]);
    let written = cards.map(|(id, left)| {
        let before = doc.own_clock();
        let change = crate::ChangeTarget::Revision(id.to_string());
        doc.accept_change(&EditCtx::system(""), &change).unwrap();
        assert_eq!(marked(), fields + left);
        doc.own_clock() - before
    });
    written.collect()
}

#[test]
fn a_card_behind_another_writes_as_little_with_many_embeds_behind_it_as_with_few() {
    let (few, many) = (written_by_three_cards(5), written_by_three_cards(50));
    assert_eq!(few[1..], many[1..], "{few:?} {many:?}");
}

#[test]
fn one_card_reads_the_same_alone_and_shared_and_undoes_exactly() {
    let cell = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell </w:t></w:r>{}</w:p></w:tc></w:tr></w:tbl>"#,
        struck(2)
    );
    let body = format!(
        r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Before </w:t></w:r>{}</w:p>{cell}<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Field </w:t></w:r>{}{}{}</w:p><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>End </w:t></w:r>{}</w:p>"#,
        struck(1),
        struck(3),
        struck_field(31),
        struck_field(32),
        struck(4)
    );
    for id in 1..=4 {
        let change = crate::ChangeTarget::Revision(id.to_string());
        let alone = opened(&body, true);
        let [shared, peer] = [(); 2].map(|()| replica(&alone.encode_state_as_update_v1(), false));
        assert!(alone.own_layout().is_some() && shared.own_layout().is_none());
        let updates = Arc::new(std::sync::Mutex::new(Vec::new()));
        let seen = Arc::clone(&updates);
        let _sent = alone
            .yrs_doc()
            .observe_update_v1(move |_, event| seen.lock().unwrap().push(event.update.clone()))
            .unwrap();
        let mut history = alone.undo_manager();
        let before = whole(&alone);
        for doc in [&alone, &shared] {
            doc.accept_change(&EditCtx::local("", ""), &change).unwrap();
        }
        let after = whole(&alone);
        assert_eq!(after, whole(&shared), "{id}");
        assert_ne!(before, after);
        assert!(history.undo());
        assert_eq!(whole(&alone), before, "{id} undone");
        assert!(history.redo());
        assert_eq!(whole(&alone), after, "{id} redone");
        for update in updates.lock().unwrap().iter() {
            peer.apply_update_v1(update).unwrap();
        }
        assert_eq!(whole(&peer), after, "{id} received");
    }
}
