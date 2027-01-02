//! Formula fields (`=SUM(ABOVE)`) in table cells.

use yrs::{Map, MapPrelim, Text};

use crate::op::{OpResult, Receipt};
use crate::ops::{After, past_leading_blocks, remove_units, snapshot_range};
use crate::{EditCtx, EditingDoc, FormatPolicy, KIND_KEY, Position, story_ref};

impl EditingDoc {
    /// Inserts a formula field at `at`, formatted as text typed there. It has no `fieldData`, so it
    /// is saved as a complex field with this instruction and result.
    pub(crate) fn insert_formula(
        &self,
        ctx: &EditCtx,
        mut at: Position,
        instruction: &str,
        result: &str,
    ) -> OpResult<Receipt> {
        self.refuse_cell_write(&at.story)?;
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut txn = self.transact_for(ctx);
        let story = story_ref(&txn, &at.story)?;
        at.index = past_leading_blocks(&story, &txn, at.index);
        let index = at.index;
        let mut attrs = None;
        // A typed character settles the formatting, and the field takes its place.
        let receipt = self.insert_text_observed_in(
            &mut txn,
            ctx,
            at,
            "0",
            FormatPolicy::Inherit,
            |applied| attrs = Some(applied.clone()),
        )?;
        let chunks = snapshot_range(&story, &txn, index.saturating_sub(1), index + 2);
        remove_units(&mut txn, &story, index, 1, &chunks, After::Changed);
        let field = story.insert_embed_with_attributes(
            &mut txn,
            index,
            MapPrelim::default(),
            attrs.unwrap_or_default(),
        );
        for (key, value) in [
            (KIND_KEY, "field"),
            ("fieldType", "UNKNOWN"),
            ("fieldKind", "complex"),
            ("displayMode", "result"),
            ("modelKind", "field"),
            ("instruction", instruction),
            ("displayText", result),
        ] {
            field.insert(&mut txn, key, value);
        }
        for (key, value) in [
            ("fldLock", false),
            ("dirty", false),
            ("hasCachedResult", true),
        ] {
            field.insert(&mut txn, key, value);
        }
        Ok(receipt)
    }
}

#[cfg(test)]
mod tests {
    use yrs::Any;

    use crate::page_numbers::FormulaUpdate;
    use crate::seed::fixture::Package;
    use crate::{EditCtx, EditingDoc, Position, SegmentContent};

    const FORMULA: &str = concat!(
        r#"<w:r><w:rPr><w:b/><w:noProof/></w:rPr><w:fldChar w:fldCharType="begin"><w:fldData>AAAA</w:fldData></w:fldChar></w:r>"#,
        r#"<w:r><w:instrText xml:space="preserve"> =SUM(ABOVE) </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
        r#"<w:r><w:rPr><w:b/><w:noProof/></w:rPr><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
    );

    fn doc(body: &str) -> EditingDoc {
        let doc = EditingDoc::new(78);
        crate::seed_from_docx(&doc, &Package::new(body).bytes()).unwrap();
        doc
    }

    /// Text, and each field as `{instruction|result}` with a `*` when its data has them too.
    fn text(doc: &EditingDoc) -> String {
        let segments = doc.story_segments("body").unwrap().into_iter();
        segments
            .map(|segment| match segment.content {
                SegmentContent::Text(text) => text,
                SegmentContent::Pilcrow(_) => "¶".to_owned(),
                SegmentContent::OtherEmbed { payload, .. } => {
                    let part = |key: &str| payload[key].to_string();
                    let kept = match payload.get("fieldData") {
                        Some(Any::String(data)) => {
                            let data: serde_json::Value = serde_json::from_str(data).unwrap();
                            assert_eq!(data["instruction"], part("instruction"));
                            let run = &data.get("fieldResult").unwrap_or(&data["content"])[0];
                            assert_eq!(run["content"][0]["text"], part("displayText"));
                            "*"
                        }
                        _ => "",
                    };
                    format!("{{{}|{}}}{kept}", part("instruction"), part("displayText"))
                }
            })
            .collect()
    }

    fn update(doc: &EditingDoc, updates: &[(u32, &str, &str)]) -> Option<usize> {
        let updates: Vec<_> = updates
            .iter()
            .map(|(index, instruction, result)| FormulaUpdate {
                at: Position::new("body", *index),
                instruction: (*instruction).to_owned(),
                result: (*result).to_owned(),
            })
            .collect();
        doc.update_formulas(&updates).ok()
    }

    #[test]
    fn a_formula_takes_the_formatting_around_it_and_leaves_the_field_after_it() {
        let run = |properties: &str, content: &str| {
            format!("<w:r><w:rPr>{properties}</w:rPr>{content}</w:r>")
        };
        let doc = doc(&format!(
            r#"<w:p>{}<w:fldSimple w:instr="PAGE">{}</w:fldSimple>{}</w:p>"#,
            run("<w:b/>", "<w:t>a</w:t>"),
            run("", "<w:t>1</w:t>"),
            run("<w:b/>", "<w:t>c</w:t>"),
        ));
        let bold = |doc: &EditingDoc| -> Vec<bool> {
            let segments = doc.story_segments("body").unwrap().into_iter();
            segments
                .map(|segment| segment.attributes.get("bold") == Some(&Any::Bool(true)))
                .collect()
        };
        assert_eq!(bold(&doc), [true, false, true, false]);
        let ctx = EditCtx::local("", "");
        doc.insert_formula(&ctx, Position::new("body", 1), "=1+1", "2")
            .unwrap();
        assert_eq!(text(&doc), "a{=1+1|2}{PAGE|1}*c¶");
        assert_eq!(bold(&doc), [true, true, false, true, false]);
    }

    #[test]
    fn an_update_is_one_step_that_undo_takes_back() {
        let doc = doc(&format!("<w:p>{FORMULA}{FORMULA}</w:p>"));
        let mut undo = doc.undo_manager();
        let sum = "=SUM(ABOVE)";
        assert_eq!(
            update(&doc, &[(0, " =SUM(ABOVE) ", "3"), (1, sum, "3")]),
            Some(0)
        );
        assert_eq!(update(&doc, &[(0, sum, "4"), (1, sum, "4")]), Some(2));
        assert_eq!(text(&doc), "{=SUM(ABOVE)|4}*{=SUM(ABOVE)|4}*¶");
        assert!(undo.undo());
        assert_eq!(text(&doc), "{=SUM(ABOVE)|3}*{=SUM(ABOVE)|3}*¶");
        assert_eq!(update(&doc, &[(1, "=1+1", "2")]), Some(1));
        assert_eq!(update(&doc, &[(1, "=1+1", "2,0")]), Some(1));
        assert_eq!(text(&doc), "{=SUM(ABOVE)|3}*{=1+1|2,0}*¶");
        assert!(undo.undo() && undo.undo());
        assert_eq!(text(&doc), "{=SUM(ABOVE)|3}*{=SUM(ABOVE)|3}*¶");
    }

    #[test]
    fn an_update_with_anything_but_formulas_changes_nothing() {
        let doc = doc(&format!(
            r#"<w:p>{FORMULA}<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:t>a</w:t></w:r></w:p>"#
        ));
        let before = text(&doc);
        for other in [1, 2, 3, 9] {
            assert_eq!(update(&doc, &[(0, "=1", "1"), (other, "=1", "1")]), None);
            assert_eq!(text(&doc), before);
        }
    }

    #[test]
    fn concurrent_changes_keep_the_code_result_and_data_of_one() {
        let source = doc(&format!("<w:p>{FORMULA}</w:p>"));
        let state = source.encode_state_as_update_v1();
        let own = [("=1+1", "2"), ("=SUM(ABOVE)", "4")];
        for (ids, undoing) in [
            ([101, 102], 0),
            ([101, 102], 1),
            ([102, 101], 0),
            ([102, 101], 1),
        ] {
            let peers = ids.map(|id| {
                let doc = EditingDoc::new(id);
                doc.load_state_v1(&state).unwrap();
                doc
            });
            let mut undo = peers[undoing].undo_manager();
            for (peer, (instruction, result)) in peers.iter().zip(own) {
                assert_eq!(update(peer, &[(0, instruction, result)]), Some(1));
            }
            let exchange = || {
                for (to, from) in [(0, 1), (1, 0)] {
                    let update = peers[from].encode_state_as_update_v1();
                    peers[to].apply_update_v1(&update).unwrap();
                }
                assert_eq!(text(&peers[0]), text(&peers[1]));
            };
            exchange();
            let winner = usize::from(ids[1] > ids[0]);
            let won = |(instruction, result)| format!("{{{instruction}|{result}}}*¶");
            assert_eq!(text(&peers[0]), won(own[winner]));
            undo.undo();
            exchange();
            let left = if undoing == winner {
                ("=SUM(ABOVE)", "3")
            } else {
                own[winner]
            };
            assert_eq!(text(&peers[0]), won(left));
        }
    }
}
