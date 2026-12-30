//! Canaries pinning what the native DOCX save path does on the fidelity fixture today. Each
//! one names the item that flips it; a failing canary means that item landed, so update it.

mod common;

use betteroffice_docx::{Document, EditCtx, Error, SaveReport, SessionSaveError, Unsupported};
use common::{MC, W14, compare, fidelity_docx, parts_of, pinned_structure_losses};
use ooxml_fidelity::PartStatus;

const MIXED_PARAGRAPH: &str = "10000010";
const PLAIN_PARAGRAPH: &str = "10000051";

fn whole_model_write() -> (Vec<u8>, SaveReport) {
    let package = fidelity_docx();
    let mut document = Document::open(&package).unwrap();
    document.model_mut();
    (package, document.save_report().unwrap())
}

/// Flips with D (native session save) and L (honest save reports).
#[test]
fn a_whole_model_write_drops_text_fill_and_collapses_alternate_content() {
    let (before, report) = whole_model_write();
    assert!(report.whole_model_write);
    let comparison = compare(&before, &report.bytes);
    assert_eq!(
        comparison.names(PartStatus::Changed),
        [
            "[Content_Types].xml",
            "word/_rels/document.xml.rels",
            "word/commentsExtended.xml",
            "word/document.xml",
            "word/footer1.xml",
        ]
    );
    assert_eq!(
        comparison.names(PartStatus::Added),
        ["word/commentsExtensible.xml", "word/commentsIds.xml"]
    );
    assert!(comparison.names(PartStatus::Removed).is_empty());
    assert_eq!(comparison.losses, pinned_structure_losses());
    let main = String::from_utf8(
        parts_of(&report.bytes)
            .into_iter()
            .find(|(name, _)| name == "word/document.xml")
            .unwrap()
            .1,
    )
    .unwrap();
    assert!(!main.contains("textFill"), "w14:textFill {W14} survived");
    assert!(
        !main.contains("AlternateContent"),
        "mc:AlternateContent {MC} survived"
    );
    assert!(main.contains("Shape text"), "the Choice content is kept");
}

#[test]
fn a_whole_model_write_names_the_structure_and_text_effects_it_drops() {
    let (_, report) = whole_model_write();
    assert!(report.whole_model_write);
    let [dropped] = &report.structure_dropped.unwrap()[..] else {
        panic!("only the main part drops structure");
    };
    assert_eq!(dropped.part, "word/document.xml");
    assert_eq!(
        dropped.dropped,
        [
            "mc:AlternateContent",
            "mc:Fallback",
            "w14:textFill",
            "w:pict"
        ]
    );
    assert!(report.kept_unchanged.is_none());
}

/// Flips with E (version-checked batches and a suggesting mode on `Document`).
#[test]
fn a_suggesting_edit_is_refused_and_changes_nothing() {
    let package = fidelity_docx();
    let mut document = Document::open(&package).unwrap();
    let context = EditCtx::local("Agent", "2026-01-03T00:00:00.000Z").suggesting();
    let refusal = document
        .replace_paragraph_text_with(PLAIN_PARAGRAPH, "Suggested.", 1, &context)
        .unwrap_err();
    assert!(
        matches!(
            refusal,
            Error::SessionSave(SessionSaveError::Unsupported(Unsupported::Comments))
        ),
        "{refusal:?}"
    );
    assert_eq!(document.save().unwrap(), package);
}

/// Flips with E2 (text edits inside mixed paragraphs).
#[test]
fn a_mixed_paragraph_is_refused_and_changes_nothing() {
    let package = fidelity_docx();
    let mut document = Document::open(&package).unwrap();
    let index = document
        .paragraphs()
        .iter()
        .position(|paragraph| paragraph.para_id.as_deref() == Some(MIXED_PARAGRAPH))
        .unwrap();
    let refusal = document
        .replace_paragraph_text_at(index, "Read it by Thursday.")
        .unwrap_err();
    assert!(
        matches!(&refusal, Error::UnsupportedParagraphEdit(label) if *label == format!("at index {index}")),
        "{refusal:?}"
    );
    let refusal = document
        .replace_paragraph_text(MIXED_PARAGRAPH, "Read it by Thursday.")
        .unwrap_err();
    assert!(
        matches!(&refusal, Error::UnsupportedParagraphEdit(label) if label == MIXED_PARAGRAPH),
        "{refusal:?}"
    );
    assert_eq!(document.save().unwrap(), package);
    document
        .replace_paragraph_text(PLAIN_PARAGRAPH, "A plain paragraph is editable.")
        .unwrap();
}
