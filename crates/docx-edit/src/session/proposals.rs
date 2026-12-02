use super::EditSessionCore;
use crate::{
    EditApplication, EditRequest, Proposal, ProposalAcceptance, ProposalError, ProposalPreview,
    ProposalRequest, UndoSession,
};

impl EditSessionCore {
    /// Stages `request` on a private fork and records it as pending without changing the document.
    pub fn propose(&self, request: ProposalRequest) -> Result<Proposal, ProposalError> {
        let doc = self.engine.doc();
        let fork = doc.fork_with_source()?;
        let mut store = self.proposals.borrow().clone();
        let proposal = store.propose(doc, &fork, request, |edit| stage(&fork, edit))?;
        *self.proposals.borrow_mut() = store;
        Ok(proposal)
    }

    pub fn proposals(&self) -> Vec<Proposal> {
        self.proposals.borrow().proposals(self.engine.doc())
    }

    pub fn preview_proposal(&self, id: &str) -> Result<ProposalPreview, ProposalError> {
        let doc = self.engine.doc();
        let fork = doc.fork_with_source()?;
        self.proposals
            .borrow()
            .preview(id, doc, &fork, |edit| stage(&fork, edit))
    }

    /// Applies proposal `id` as one undo step, as tracked changes by its agent at
    /// `tracked_date` when given, and removes it. A stale proposal is refused unless `force`.
    pub fn accept_proposal(
        &self,
        id: &str,
        force: bool,
        tracked_date: Option<&str>,
    ) -> Result<ProposalAcceptance, ProposalError> {
        let doc = self.engine.doc();
        let request = self
            .proposals
            .borrow()
            .accept_request(id, doc, force, tracked_date)?;
        let application = doc
            .apply_edits(&request, &self.undo)?
            .map_err(ProposalError::Refused)?;
        self.proposals.borrow_mut().reject(id);
        Ok(ProposalAcceptance {
            proposal_id: id.to_owned(),
            tracked: tracked_date.is_some(),
            application,
        })
    }

    pub fn reject_proposal(&self, id: &str) -> bool {
        self.proposals.borrow_mut().reject(id)
    }
}

fn stage(fork: &crate::EditingDoc, edit: &EditRequest) -> Result<EditApplication, ProposalError> {
    fork.apply_edits(edit, &UndoSession::new())?
        .map_err(ProposalError::Refused)
}

#[cfg(test)]
mod tests {
    use serde_json::{Value, json};

    use super::super::{EditSessionCore, Host};
    use crate::{
        EditRequest, EditStep, EditTextView, MAX_PENDING_PROPOSALS, ParagraphTarget,
        ProposalChangeKind, ProposalError, ProposalRequest, ReadParagraphsRequest,
    };

    fn session() -> (EditSessionCore, Vec<String>) {
        let session = EditSessionCore::new(1, Host::deterministic());
        session
            .load_json(r#"[{"storyId":"body","paragraphs":[{"text":"First"},{"text":"Second"}]}]"#)
            .unwrap();
        let ids = texts(&session, EditTextView::Accepted)
            .into_iter()
            .map(|(id, _)| id)
            .collect();
        (session, ids)
    }

    fn texts(session: &EditSessionCore, view: EditTextView) -> Vec<(String, String)> {
        session
            .engine
            .doc()
            .read_paragraphs(&ReadParagraphsRequest {
                story: None,
                para_ids: None,
                view,
            })
            .unwrap()
            .paragraphs
            .into_iter()
            .map(|paragraph| (paragraph.para_id, paragraph.text))
            .collect()
    }

    fn steps(steps: Value) -> Vec<EditStep> {
        serde_json::from_value(steps).unwrap()
    }

    fn append(para_id: &str, text: &str) -> Value {
        json!({
            "op": "insertText",
            "target": { "kind": "paragraph", "story": "body", "paraId": para_id },
            "at": "end",
            "text": text,
        })
    }

    fn request(edits: Value) -> ProposalRequest {
        ProposalRequest {
            agent_id: "Agent".to_owned(),
            note: Some("tidy".to_owned()),
            edits: steps(edits),
        }
    }

    fn apply(session: &EditSessionCore, edits: Value) {
        let request = EditRequest {
            expect_version: session.engine.doc().version(),
            source: Default::default(),
            history: Default::default(),
            steps: steps(edits),
        };
        let applied = session
            .engine
            .doc()
            .apply_edits(&request, &session.undo)
            .unwrap()
            .unwrap();
        assert!(applied.applied);
    }

    #[test]
    fn a_proposal_is_listed_and_previewed_without_changing_the_document() {
        let (session, ids) = session();
        let version = session.version();
        let state = session.engine.doc().encode_state_as_update_v1();
        let proposal = session
            .propose(request(json!([append(&ids[0], " more")])))
            .unwrap();
        assert_eq!(proposal.id, "p1");
        assert_eq!(proposal.changes.len(), 1);
        let change = &proposal.changes[0];
        assert_eq!(change.kind, ProposalChangeKind::Changed);
        assert_eq!(
            (change.old_text.as_str(), change.new_text.as_str()),
            ("First", "First more")
        );
        assert_eq!(session.proposals(), vec![proposal.clone()]);
        let preview = session.preview_proposal("p1").unwrap();
        assert_eq!(preview.proposal, proposal);
        let previewed: Vec<_> = preview.paragraphs.iter().map(|p| p.text.as_str()).collect();
        assert_eq!(previewed, ["First more", "Second"]);
        assert_eq!(session.version(), version);
        assert_eq!(session.engine.doc().encode_state_as_update_v1(), state);
    }

    #[test]
    fn a_stale_proposal_is_refused_unless_forced() {
        let (session, ids) = session();
        session
            .propose(request(json!([append(&ids[0], " more")])))
            .unwrap();
        apply(&session, json!([append(&ids[1], " elsewhere")]));
        assert!(session.proposals()[0].stale_targets.is_empty());
        apply(&session, json!([append(&ids[0], " meanwhile")]));
        let target = ParagraphTarget {
            story: "body".to_owned(),
            para_id: ids[0].clone(),
        };
        assert_eq!(session.proposals()[0].stale_targets, [target.clone()]);
        let version = session.version();
        match session.accept_proposal("p1", false, None) {
            Err(ProposalError::Stale(targets)) => assert_eq!(targets, [target]),
            other => panic!("{other:?}"),
        }
        assert_eq!(session.version(), version);
        let accepted = session.accept_proposal("p1", true, None).unwrap();
        assert!(accepted.application.applied && !accepted.tracked);
        assert_ne!(session.version(), version);
        assert!(session.proposals().is_empty());
        assert_eq!(
            texts(&session, EditTextView::Accepted)[0].1,
            "First meanwhile more"
        );
    }

    fn left_margin(twips: u32) -> Value {
        json!({
            "op": "setSectionProperties", "section": "final",
            "properties": { "margins": { "left": twips } },
        })
    }

    #[test]
    fn a_changed_section_makes_its_proposal_stale() {
        let document = concat!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>"#,
            r#"<w:p w14:paraId="00000001"><w:r><w:t>Text</w:t></w:r></w:p>"#,
            r#"<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#,
        );
        let bytes = ooxml_opc::rezip_parts(&[
            (
                "[Content_Types].xml".to_owned(),
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
            ),
            (
                "_rels/.rels".to_owned(),
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
            ),
            ("word/document.xml".to_owned(), document.as_bytes().to_vec()),
        ])
        .unwrap();
        let session = EditSessionCore::new(1, Host::deterministic());
        session.open_docx(&bytes, true, None, None).unwrap();
        session
            .propose(request(json!([left_margin(1800)])))
            .unwrap();
        apply(&session, json!([left_margin(2400)]));
        let target = ParagraphTarget {
            story: "body".to_owned(),
            para_id: "final".to_owned(),
        };
        assert_eq!(session.proposals()[0].stale_targets, [target.clone()]);
        match session.accept_proposal("p1", false, None) {
            Err(ProposalError::Stale(targets)) => assert_eq!(targets, [target]),
            other => panic!("{other:?}"),
        }
        let left =
            || session.engine.doc().list_sections().unwrap()[0].authored["marginLeft"].as_f64();
        assert_eq!(left(), Some(2400.0));
        session.accept_proposal("p1", true, None).unwrap();
        assert_eq!(left(), Some(1800.0));
    }

    #[test]
    fn a_table_edit_keeps_the_following_paragraph_fresh() {
        let (session, ids) = session();
        session
            .insert_table("body", &ids[0], 5, 1, 2, None, None)
            .unwrap();
        let after = texts(&session, EditTextView::Accepted)[1].0.clone();
        session
            .propose(request(json!([append(&after, "After")])))
            .unwrap();
        session
            .set_table_width(r#"{"story":"body","tableIndex":0}"#, 4000.0)
            .unwrap();
        assert!(session.proposals()[0].stale_targets.is_empty());
        session.accept_proposal("p1", false, None).unwrap();
        assert_eq!(texts(&session, EditTextView::Accepted)[1].1, "After");
    }

    #[test]
    fn a_comment_elsewhere_keeps_a_commented_target_fresh() {
        let (session, ids) = session();
        let comment = |para_id: &str| {
            let ranges = json!([{
                "story": "body", "startPara": para_id, "startOffset": 0,
                "endPara": para_id, "endOffset": 3,
            }]);
            session
                .add_comment(&ranges.to_string(), "Reviewer", "2026-01-01", r#""Note""#)
                .unwrap();
        };
        comment(&ids[1]);
        session
            .propose(request(json!([append(&ids[1], " more")])))
            .unwrap();
        comment(&ids[0]);
        assert!(session.proposals()[0].stale_targets.is_empty());
        comment(&ids[1]);
        assert_eq!(session.proposals()[0].stale_targets.len(), 1);
    }

    #[test]
    fn a_tracked_acceptance_records_suggestions_by_the_agent() {
        let (session, ids) = session();
        session
            .propose(request(json!([append(&ids[0], " more")])))
            .unwrap();
        assert!(matches!(
            session.accept_proposal("p1", false, Some(" ")),
            Err(ProposalError::Invalid(_))
        ));
        let accepted = session
            .accept_proposal("p1", false, Some("2026-01-01T00:00:00Z"))
            .unwrap();
        assert!(accepted.tracked);
        assert_eq!(texts(&session, EditTextView::Accepted)[0].1, "First more");
        assert_eq!(texts(&session, EditTextView::Original)[0].1, "First");
        let revisions = session.engine.doc().list_revisions().unwrap();
        assert!(!revisions.is_empty());
        assert!(revisions.iter().all(|revision| {
            revision.change.author == "Agent" && revision.change.date == "2026-01-01T00:00:00Z"
        }));
    }

    #[test]
    fn rejected_invalid_and_excess_proposals() {
        let (session, ids) = session();
        assert!(matches!(
            session.propose(request(json!([append("missing", "x")]))),
            Err(ProposalError::Refused(_))
        ));
        assert!(matches!(
            session.propose(request(json!([]))),
            Err(ProposalError::Invalid(_))
        ));
        let mut anonymous = request(json!([append(&ids[0], "x")]));
        anonymous.agent_id = " ".to_owned();
        assert!(matches!(
            session.propose(anonymous),
            Err(ProposalError::Invalid(_))
        ));
        for _ in 0..MAX_PENDING_PROPOSALS {
            session
                .propose(request(json!([append(&ids[0], "x")])))
                .unwrap();
        }
        assert!(matches!(
            session.propose(request(json!([append(&ids[0], "x")]))),
            Err(ProposalError::Invalid(_))
        ));
        assert!(session.reject_proposal("p1"));
        assert!(!session.reject_proposal("p1"));
        assert!(matches!(
            session.accept_proposal("p1", false, None),
            Err(ProposalError::NotFound(_))
        ));
        assert_eq!(session.proposals().len(), MAX_PENDING_PROPOSALS - 1);
    }

    #[test]
    fn a_proposal_round_trips_through_json() {
        let (session, ids) = session();
        let mut edits = json!([append(&ids[0], " more")]);
        edits[0]["expect"] = json!({ "text": "First" });
        let proposal = session.propose(request(edits.clone())).unwrap();
        let json = serde_json::to_value(&proposal).unwrap();
        assert_eq!(json["edits"], edits);
        assert_eq!(
            serde_json::from_value::<crate::Proposal>(json).unwrap(),
            proposal
        );
    }
}
