//! Commands, some questions and their answers as Hyperfly messages. The Rust types are the source of both
//! schemas; `command_schemas_are_current` writes what TypeScript loads.

use hyperfly_core::typed::{Bytes, Encode, Typed};

use super::{
    AddCommentArgs, AddLineArgs, AddPictureArgs, AddShapeArgs, AddTableArgs, AddTextBoxArgs,
    CommentFlavorArgs, CommentIdArgs, CommentPositionArgs, CommentStatusArgs, DeleteTextArgs,
    Document, EditProfile, EngineError, FormatTextArgs, GroupShapesArgs, HistoryProfile,
    HistoryResult, InsertSlideArgs, InsertTextArgs, MoveShapeArgs, MoveSlideArgs,
    ParagraphBreakArgs, ReplyCommentArgs, ResizeShapeArgs, SetParagraphAlignmentArgs,
    SetParagraphBulletArgs, SetShapeAdjustArgs, SetShapeFillArgs, SetShapeRectArgs,
    SetShapeRotationArgs, SetShapeStrokeArgs, SetSlideHiddenArgs, SetSlideLayoutArgs,
    SetSlideNotesArgs, SetSlideTransitionArgs, SetStoryParagraphsArgs, ShapeArgs, SlideArgs,
    StoryArgs, StoryFormattingArgs, TableArgs, TableCheckArgs, message_error,
};
use crate::deck::{ChangeHead, ChangePart, DeckMetadata};
use crate::messages::Message;
use crate::{
    CommentFlavor, CommentReceipt, CommentSnapshot, DeckSnapshot, EditError, HistoryReceipt,
    ShapeAdjustReceipt, ShapeFillReceipt, ShapeReceipt, ShapeRotationReceipt, ShapeStrokeReceipt,
    ShapeZOrderReceipt, SlideHiddenReceipt, SlideReceipt, SlideSize, SlideSizeReceipt,
    SlideTransitionReceipt, StorySnapshot, TableReceipt, TextReceipt, TransformReceipt,
    UngroupReceipt,
};

#[derive(Typed)]
#[serde(tag = "command", rename_all = "camelCase")]
enum Command {
    InsertText(InsertTextArgs),
    DeleteText(DeleteTextArgs),
    FormatText(FormatTextArgs),
    SetParagraphBullet(SetParagraphBulletArgs),
    SetParagraphAlignment(SetParagraphAlignmentArgs),
    InsertParagraphBreak(ParagraphBreakArgs),
    SetStoryParagraphs(SetStoryParagraphsArgs),
    BringShapeToFront(ShapeArgs),
    SendShapeToBack(ShapeArgs),
    BringShapeForward(ShapeArgs),
    SendShapeBackward(ShapeArgs),
    MoveShape(MoveShapeArgs),
    ResizeShape(ResizeShapeArgs),
    SetShapeRect(SetShapeRectArgs),
    SetShapeFill(SetShapeFillArgs),
    SetShapeStroke(SetShapeStrokeArgs),
    SetShapeAdjust(SetShapeAdjustArgs),
    SetShapeRotation(SetShapeRotationArgs),
    RemoveShape(ShapeArgs),
    GroupShapes(GroupShapesArgs),
    UngroupShapes(ShapeArgs),
    InsertSlide(InsertSlideArgs),
    DuplicateSlide(MoveSlideArgs),
    DeleteSlide(SlideArgs),
    MoveSlide(MoveSlideArgs),
    SetSlideLayout(SetSlideLayoutArgs),
    SetSlideNotes(SetSlideNotesArgs),
    SetSlideSize(SlideSize),
    SetSlideHidden(SetSlideHiddenArgs),
    SetSlideTransition(SetSlideTransitionArgs),
    AddComment(AddCommentArgs),
    ReplyToComment(ReplyCommentArgs),
    SetCommentPosition(CommentPositionArgs),
    SetCommentStatus(CommentStatusArgs),
    RemoveComment(CommentIdArgs),
    SetCommentFlavor(CommentFlavorArgs),
    AddTextBox(AddTextBoxArgs),
    AddShape(AddShapeArgs),
    AddLine(AddLineArgs),
    AddPicture(AddPictureArgs),
    AddTable(AddTableArgs),
    InsertTableRow(TableArgs),
    DeleteTableRow(TableArgs),
    InsertTableColumn(TableArgs),
    DeleteTableColumn(TableArgs),
    Undo,
    Redo,
    UndoReceipt,
    RedoReceipt,
    CheckTableEdit(TableCheckArgs),
    Comments,
    Story(StoryArgs),
    StoryFormatting(StoryFormattingArgs),
}

#[derive(Encode)]
#[serde(tag = "kind", content = "value", rename_all = "camelCase")]
enum Receipt {
    Text(TextReceipt),
    Story(StorySnapshot),
    Shape(ShapeReceipt),
    ShapeZOrder(ShapeZOrderReceipt),
    Transform(TransformReceipt),
    ShapeFill(ShapeFillReceipt),
    ShapeStroke(Box<ShapeStrokeReceipt>),
    ShapeAdjust(ShapeAdjustReceipt),
    ShapeRotation(ShapeRotationReceipt),
    Ungroup(UngroupReceipt),
    Slide(SlideReceipt),
    SlideSize(SlideSizeReceipt),
    SlideHidden(SlideHiddenReceipt),
    SlideTransition(SlideTransitionReceipt),
    Comment(CommentReceipt),
    CommentFlavor(CommentFlavor),
    Table(TableReceipt),
    History(History),
    HistoryStep(HistoryReceipt),
    Nothing,
    Comments(Vec<CommentSnapshot>),
}

/// What an undo or a redo did, and the deck after it as a message `deck`.
#[derive(Encode)]
struct History {
    applied: bool,
    snapshot: Bytes,
}

/// A published change: each of its parts is a message `deck`, first the deck without its slides,
/// then one deck for each changed slide.
#[derive(Encode)]
struct Change {
    head: ChangeHead,
    parts: Vec<Bytes>,
}

#[derive(Encode)]
struct Answer {
    receipt: Receipt,
    #[serde(skip_serializing_if = "Option::is_none")]
    profile: Option<EditProfile>,
    #[serde(skip_serializing_if = "Option::is_none")]
    history: Option<HistoryProfile>,
}

mod fingerprints {
    include!("messages/fingerprints.rs");
}

const COMMAND: Message<Command> = Message::new("command", fingerprints::COMMAND);
const RECEIPT: Message<Answer> = Message::new("receipt", fingerprints::RECEIPT);
const DECK: Message<DeckSnapshot> = Message::new("deck", fingerprints::DECK);
const CHANGE: Message<Change> = Message::new("change", fingerprints::CHANGE);
const METADATA: Message<DeckMetadata> = Message::new("metadata", fingerprints::METADATA);

/// The deck as a message `deck`, for an answer that holds it.
#[doc(hidden)]
pub fn deck_message(deck: &DeckSnapshot) -> Result<Vec<u8>, EngineError> {
    DECK.write(deck)
}

/// Runs one command in a function of its own. A browser compiles a function whole when it is first
/// called, and the first letter would wait for every other command. The call goes through a table:
/// a function with one caller would be folded back into it.
#[inline(never)]
fn apart<T>(one: Box<dyn FnOnce() -> T + '_>) -> T {
    one()
}

impl Document {
    /// Runs the command of a message and answers with its receipt, and when `profiled` with the
    /// time each stage took.
    pub fn command_message(&self, message: &[u8], profiled: bool) -> Result<Vec<u8>, EngineError> {
        let clock = || {
            if profiled {
                (self.host.timer_ms)()
            } else {
                0.0
            }
        };
        let started = clock();
        let command = COMMAND.read(message)?;
        if profiled && matches!(command, Command::Undo) {
            let (receipt, history) = self.undo_timed(history)?;
            return RECEIPT.write(&Answer {
                receipt,
                profile: None,
                history: Some(history),
            });
        }
        let parsed = clock();
        let mut answer = Answer {
            receipt: self.command(command)?,
            profile: None,
            history: None,
        };
        let applied = clock();
        let message = RECEIPT.write(&answer)?;
        if !profiled {
            return Ok(message);
        }
        answer.profile = Some(EditProfile {
            parse_ms: parsed - started,
            apply_ms: applied - parsed,
            serialize_ms: clock() - applied,
        });
        RECEIPT.write(&answer)
    }

    /// Applies a colleague's update and answers with the deck after it.
    pub fn apply_update_message(&self, update: &[u8]) -> Result<Vec<u8>, EngineError> {
        let write = |deck| {
            DECK.write(&deck)
                .map_err(|error| EditError::InvalidUpdate(error.message))
        };
        self.session
            .apply_update_with(update, write)
            .map_err(message_error)
    }

    pub fn snapshot_message(&self) -> Result<Vec<u8>, EngineError> {
        DECK.write(&self.session.snapshot().map_err(message_error)?)
    }

    /// The deck with only this slide and without unsaved picture texts.
    #[doc(hidden)]
    pub fn slide_snapshot_message(&self, slide_id: &str) -> Result<Vec<u8>, EngineError> {
        DECK.write(
            &self
                .session
                .slide_snapshot(slide_id)
                .map_err(message_error)?,
        )
    }

    /// The deck as a change to the one this was asked for last.
    #[doc(hidden)]
    pub fn change_message(&self) -> Result<Vec<u8>, EngineError> {
        let write = |part: ChangePart<'_>| {
            let part = match part {
                ChangePart::Deck(deck) => DECK.write(deck),
                ChangePart::Slide(slide) => DECK.write(&DeckSnapshot {
                    width_emu: 0,
                    height_emu: 0,
                    slides: vec![*slide],
                    comment_flavor: CommentFlavor::default(),
                    comments: Vec::new(),
                }),
            };
            part.map(Bytes)
                .map_err(|error| EditError::Json(error.message))
        };
        let (head, parts) = self
            .session
            .publish_change(&mut self.published.borrow_mut(), write)
            .map_err(message_error)?;
        CHANGE.write(&Change { head, parts })
    }

    pub fn session_metadata_message(&self) -> Result<Vec<u8>, EngineError> {
        METADATA.write(&self.session.session_metadata().map_err(message_error)?)
    }

    fn command(&self, command: Command) -> Result<Receipt, EngineError> {
        Ok(match command {
            Command::InsertText(args) => Receipt::Text(apart(Box::new(|| self.insert_text(args)))?),
            Command::DeleteText(args) => Receipt::Text(apart(Box::new(|| self.delete_text(args)))?),
            Command::FormatText(args) => Receipt::Text(apart(Box::new(|| self.format_text(args)))?),
            Command::SetParagraphBullet(args) => {
                Receipt::Text(apart(Box::new(|| self.set_paragraph_bullet(args)))?)
            }
            Command::SetParagraphAlignment(args) => {
                Receipt::Text(apart(Box::new(|| self.set_paragraph_alignment(args)))?)
            }
            Command::InsertParagraphBreak(args) => {
                Receipt::Text(apart(Box::new(|| self.insert_paragraph_break(args)))?)
            }
            Command::SetStoryParagraphs(args) => {
                Receipt::Story(apart(Box::new(|| self.set_story_paragraphs(args)))?)
            }
            Command::BringShapeToFront(args) => {
                Receipt::ShapeZOrder(apart(Box::new(|| self.bring_shape_to_front(args)))?)
            }
            Command::SendShapeToBack(args) => {
                Receipt::ShapeZOrder(apart(Box::new(|| self.send_shape_to_back(args)))?)
            }
            Command::BringShapeForward(args) => {
                Receipt::ShapeZOrder(apart(Box::new(|| self.bring_shape_forward(args)))?)
            }
            Command::SendShapeBackward(args) => {
                Receipt::ShapeZOrder(apart(Box::new(|| self.send_shape_backward(args)))?)
            }
            Command::MoveShape(args) => {
                Receipt::Transform(apart(Box::new(|| self.move_shape(args)))?)
            }
            Command::ResizeShape(args) => {
                Receipt::Transform(apart(Box::new(|| self.resize_shape(args)))?)
            }
            Command::SetShapeRect(args) => {
                Receipt::Transform(apart(Box::new(|| self.set_shape_rect(args)))?)
            }
            Command::SetShapeFill(args) => {
                Receipt::ShapeFill(apart(Box::new(|| self.set_shape_fill(args)))?)
            }
            Command::SetShapeStroke(args) => {
                Receipt::ShapeStroke(Box::new(apart(Box::new(|| self.set_shape_stroke(args)))?))
            }
            Command::SetShapeAdjust(args) => {
                Receipt::ShapeAdjust(apart(Box::new(|| self.set_shape_adjust(args)))?)
            }
            Command::SetShapeRotation(args) => {
                Receipt::ShapeRotation(apart(Box::new(|| self.set_shape_rotation(args)))?)
            }
            Command::RemoveShape(args) => {
                Receipt::Shape(apart(Box::new(|| self.remove_shape(args)))?)
            }
            Command::GroupShapes(args) => {
                Receipt::Shape(apart(Box::new(|| self.group_shapes(args)))?)
            }
            Command::UngroupShapes(args) => {
                Receipt::Ungroup(apart(Box::new(|| self.ungroup_shapes(args)))?)
            }
            Command::InsertSlide(args) => {
                Receipt::Slide(apart(Box::new(|| self.insert_slide(args)))?)
            }
            Command::DuplicateSlide(args) => {
                Receipt::Slide(apart(Box::new(|| self.duplicate_slide(args)))?)
            }
            Command::DeleteSlide(args) => {
                Receipt::Slide(apart(Box::new(|| self.delete_slide(args)))?)
            }
            Command::MoveSlide(args) => Receipt::Slide(apart(Box::new(|| self.move_slide(args)))?),
            Command::SetSlideLayout(args) => {
                apart(Box::new(|| self.set_slide_layout(args)))?;
                Receipt::Nothing
            }
            Command::SetSlideNotes(args) => {
                apart(Box::new(|| self.set_slide_notes(args)))?;
                Receipt::Nothing
            }
            Command::SetSlideSize(args) => {
                Receipt::SlideSize(apart(Box::new(|| self.set_slide_size(args)))?)
            }
            Command::SetSlideHidden(args) => {
                Receipt::SlideHidden(apart(Box::new(|| self.set_slide_hidden(args)))?)
            }
            Command::SetSlideTransition(args) => {
                Receipt::SlideTransition(apart(Box::new(|| self.set_slide_transition(args)))?)
            }
            Command::AddComment(args) => {
                Receipt::Comment(apart(Box::new(|| self.add_comment(args)))?)
            }
            Command::ReplyToComment(args) => {
                Receipt::Comment(apart(Box::new(|| self.reply_to_comment(args)))?)
            }
            Command::SetCommentPosition(args) => {
                Receipt::Comment(apart(Box::new(|| self.set_comment_position(args)))?)
            }
            Command::SetCommentStatus(args) => {
                Receipt::Comment(apart(Box::new(|| self.set_comment_status(args)))?)
            }
            Command::RemoveComment(args) => {
                Receipt::Comment(apart(Box::new(|| self.remove_comment(args)))?)
            }
            Command::SetCommentFlavor(args) => {
                Receipt::CommentFlavor(apart(Box::new(|| self.set_comment_flavor(args)))?)
            }
            Command::AddTextBox(args) => {
                Receipt::Shape(apart(Box::new(|| self.add_text_box(args)))?)
            }
            Command::AddShape(args) => Receipt::Shape(apart(Box::new(|| self.add_shape(args)))?),
            Command::AddLine(args) => Receipt::Shape(apart(Box::new(|| self.add_line(args)))?),
            Command::AddPicture(args) => {
                Receipt::Shape(apart(Box::new(|| self.add_picture(args)))?)
            }
            Command::AddTable(args) => Receipt::Shape(apart(Box::new(|| self.add_table(args)))?),
            Command::InsertTableRow(args) => {
                Receipt::Table(apart(Box::new(|| self.insert_table_row(args)))?)
            }
            Command::DeleteTableRow(args) => {
                Receipt::Table(apart(Box::new(|| self.delete_table_row(args)))?)
            }
            Command::InsertTableColumn(args) => {
                Receipt::Table(apart(Box::new(|| self.insert_table_column(args)))?)
            }
            Command::DeleteTableColumn(args) => {
                Receipt::Table(apart(Box::new(|| self.delete_table_column(args)))?)
            }
            Command::Undo => apart(Box::new(|| history(self.undo()?)))?,
            Command::Redo => apart(Box::new(|| history(self.redo()?)))?,
            Command::UndoReceipt => {
                Receipt::HistoryStep(apart(Box::new(|| self.history_step(false)))?)
            }
            Command::RedoReceipt => {
                Receipt::HistoryStep(apart(Box::new(|| self.history_step(true)))?)
            }
            Command::CheckTableEdit(args) => {
                apart(Box::new(|| self.check_table_edit(args)))?;
                Receipt::Nothing
            }
            Command::Comments => Receipt::Comments(apart(Box::new(|| self.comments()))?),
            Command::Story(args) => Receipt::Story(apart(Box::new(|| self.story(args)))?),
            Command::StoryFormatting(args) => {
                Receipt::Story(apart(Box::new(|| self.story_formatting(args)))?)
            }
        })
    }
}

fn history(result: HistoryResult) -> Result<Receipt, EngineError> {
    Ok(Receipt::History(History {
        applied: result.applied,
        snapshot: Bytes(DECK.write(&result.snapshot)?),
    }))
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeMap;

    use serde_json::Value;
    use yrs::{Any, Map, ReadTxn, Transact, WriteTxn};

    use super::super::{Document, Host};
    use super::{CHANGE, COMMAND, Command, DECK, METADATA, RECEIPT};
    use crate::{EditCtx, EditError, SlideSize};

    const DEMO: &[u8] = include_bytes!("../../../../apps/demo/public/betteroffice-demo.pptx");

    fn host() -> Host {
        Host {
            entropy: || 0,
            timer_ms: || 0.0,
        }
    }

    /// The demo with a group on its first slide, that slide and the group.
    fn grouped(client: f64) -> (Document, String, String) {
        let document = Document::open_collaborative(DEMO, client, host()).unwrap();
        let slide = document.session().snapshot().unwrap().slides.swap_remove(0);
        let mut pairs = slide.shapes.windows(2);
        let group = pairs.find_map(|pair| {
            let ids = [pair[0].id.clone(), pair[1].id.clone()];
            let context = EditCtx::local("test");
            let grouped = document.session().group_shapes(&context, &slide.id, &ids);
            grouped.ok().map(|receipt| receipt.shape_id)
        });
        (document, slide.id, group.unwrap())
    }

    /// What another person's engine sends that gives `group` a frame of `width`, and guides.
    fn with_frame(state: &[u8], group: &str, width: &str) -> Vec<u8> {
        let peer =
            Document::open_collaborative_from_update(state, 92.0, Some(DEMO.to_vec()), host())
                .unwrap();
        let mut txn = peer.session().doc.transact_mut();
        let shapes = txn.get_or_insert_map(crate::SHAPES);
        let entry = shapes.get(&txn, group).unwrap().cast::<yrs::MapRef>();
        let frame = format!(r#"{{"x":0,"y":0,"width":{width},"height":1}}"#);
        let entry = entry.unwrap();
        entry.insert(&mut txn, "childFrameJson", frame);
        let guides = r#"{"adj":1e16,"whole":10000000000000000}"#;
        entry.insert(&mut txn, "adjustValuesJson", guides);
        drop(txn);
        peer.encode_state_as_update()
    }

    /// The width of that frame, beside the guides, which are decimal numbers and stay as they are.
    fn width_of(snapshot: &[u8], group: &str) -> Option<i64> {
        let deck = DECK.read(snapshot).unwrap();
        let shapes = deck.slides.iter().flat_map(|slide| &slide.shapes);
        let mut frames = shapes
            .filter(|shape| shape.id == group)
            .inspect(|shape| assert!(shape.adjust_values.values().eq(&[1e16, 1e16])));
        frames
            .next()
            .and_then(|shape| shape.child_frame)
            .map(|frame| frame.width)
    }

    /// No engine of ours writes such a number.
    #[test]
    fn a_frame_that_nothing_bounds_is_shown_however_it_came() {
        for width in ["9007199254740992", "9223372036854775807"] {
            let shown = Some((1 << 53) - 1);
            let (document, slide, group) = grouped(91.0);
            let update = with_frame(&document.encode_state_as_update(), &group, width);

            let answer = document.apply_update_message(&update).unwrap();
            assert_eq!(width_of(&answer, &group), shown);

            let opened = Document::open_collaborative_from_update(
                &update,
                93.0,
                Some(DEMO.to_vec()),
                host(),
            );
            let snapshot = opened.unwrap().snapshot_message().unwrap();
            assert_eq!(width_of(&snapshot, &group), shown);

            let (joined, _, _) = grouped(91.0);
            joined
                .apply_updates(&update, &[update.len() as u32])
                .unwrap();
            assert_eq!(width_of(&joined.snapshot_message().unwrap(), &group), shown);

            let (deleted, _, _) = grouped(91.0);
            deleted.add_undo_boundary();
            let context = EditCtx::local("test");
            deleted
                .session()
                .remove_shape(&context, &slide, &group)
                .unwrap();
            let answer = deleted.apply_update_message(&update).unwrap();
            assert_eq!(width_of(&answer, &group), None);
            assert!(super::history(deleted.undo().unwrap()).is_ok());
            assert_eq!(
                width_of(&deleted.snapshot_message().unwrap(), &group),
                shown
            );
        }
    }

    /// A table says its widths twice, and two that differ are refused however large they are.
    #[test]
    fn a_table_whose_wide_columns_differ_is_refused() {
        let document = Document::open_collaborative(DEMO, 91.0, host()).unwrap();
        let session = document.session();
        let slide = session.snapshot().unwrap().slides.swap_remove(0).id;
        let context = EditCtx::local("test");
        let draft = crate::TableDraft {
            name: "Table".into(),
            rect: crate::ShapeRect {
                x: 0,
                y: 0,
                width: 914_400,
                height: 914_400,
            },
            rows: 1,
            columns: 1,
            cells: Vec::new(),
        };
        let id = session
            .add_table(&context, &slide, &draft)
            .unwrap()
            .shape_id;
        let after = crate::TableInsertPosition::After;
        let inserted = session.insert_table_row(&context, &slide, &id, 0, after, &[]);
        inserted.unwrap();
        let state = document.encode_state_as_update();

        for (client, structure, accepted) in
            [(92.0, 1_i64 << 53, true), (93.0, (1 << 53) + 1, false)]
        {
            let peer = Document::open_collaborative_from_update(
                &state,
                client,
                Some(DEMO.to_vec()),
                host(),
            )
            .unwrap();
            {
                let mut txn = peer.session().doc.transact_mut();
                let shapes = txn.get_or_insert_map(crate::SHAPES);
                let entry = shapes
                    .get(&txn, &id)
                    .unwrap()
                    .cast::<yrs::MapRef>()
                    .unwrap();
                for (key, width) in [("graphicJson", 1 << 53), ("tableStructureJson", structure)] {
                    let Some(yrs::Out::Any(Any::String(text))) = entry.get(&txn, key) else {
                        panic!("no {key}");
                    };
                    let mut stored: Value = serde_json::from_str(&text).unwrap();
                    stored["grid"][0] = width.into();
                    entry.insert(&mut txn, key, stored.to_string());
                }
            }
            let answer = document.apply_update_message(&peer.encode_state_as_update());
            assert_eq!(answer.is_ok(), accepted, "{structure}");
        }
    }

    /// The file of a deck is stored with it, and its texts may have such margins.
    /// The demo as the page gets it when its size stands in the stored package alone, which `change` changes.
    fn shown_with_package(change: impl FnOnce(&mut Value)) -> crate::DeckSnapshot {
        let (document, _, _) = grouped(91.0);
        {
            let mut txn = document.session().doc.transact_mut();
            let meta = txn.get_or_insert_map(crate::META);
            let Some(yrs::Out::Any(Any::Buffer(package))) = meta.get(&txn, "packageJson") else {
                panic!("no package");
            };
            let mut package: Value = serde_json::from_slice(&package).unwrap();
            change(&mut package);
            let package = serde_json::to_vec(&package).unwrap();
            meta.insert(&mut txn, "packageJson", Any::Buffer(package.into()));
            meta.remove(&mut txn, "widthEmu");
            meta.remove(&mut txn, "heightEmu");
        }
        let update = document.encode_state_as_update();
        let opened = Document::open_collaborative_from_update(&update, 93.0, None, host()).unwrap();
        DECK.read(&opened.snapshot_message().unwrap()).unwrap()
    }

    #[test]
    fn a_slide_size_that_nothing_bounds_is_shown() {
        let largest = (1 << 53) - 1;
        let deck = shown_with_package(|package| {
            for side in ["widthEmu", "heightEmu"] {
                assert!(package["presentation"][side].is_i64());
                package["presentation"][side] = (1_i64 << 53).into();
            }
        });
        assert_eq!((deck.width_emu, deck.height_emu), (largest, largest));

        let size = SlideSize {
            width: 1 << 53,
            height: i64::MAX,
        };
        let sent = COMMAND.write(&Command::SetSlideSize(size)).unwrap();
        let Command::SetSlideSize(size) = COMMAND.read(&sent).unwrap() else {
            panic!("another command");
        };
        assert_eq!((size.width, size.height), (largest, largest));
    }

    #[test]
    fn a_margin_that_nothing_bounds_is_shown() {
        let deck = shown_with_package(|package| assert!(widen(package) > 0));
        let shapes = deck.slides.iter().flat_map(|slide| &slide.shapes);
        let mut insets = shapes.filter_map(|shape| shape.text_insets?.left);
        assert!(insets.any(|left| left == (1 << 53) - 1));
    }

    /// Gives every text body of `value` a margin that no page can hold exactly.
    fn widen(value: &mut Value) -> usize {
        match value {
            Value::Array(items) => items.iter_mut().map(widen).sum(),
            Value::Object(fields) => {
                let body = fields.contains_key("paragraphs");
                if body {
                    fields.insert("insetLeft".into(), (1_i64 << 53).into());
                }
                usize::from(body) + fields.values_mut().map(widen).sum::<usize>()
            }
            _ => 0,
        }
    }

    #[test]
    fn a_frame_that_is_no_json_is_refused() {
        let (document, _, group) = grouped(91.0);
        let state = document.encode_state_as_update();
        for width in ["09007199254740992", "9223372036854775808", "1.5"] {
            let update = with_frame(&state, &group, width);
            assert!(document.apply_update_message(&update).is_err(), "{width}");
            assert_eq!(document.encode_state_as_update(), state);
        }
    }

    #[test]
    fn an_update_whose_answer_is_refused_changes_nothing() {
        let (document, _, group) = grouped(91.0);
        let state = document.encode_state_as_update();
        let update = with_frame(&state, &group, "1");
        let refused = document.session().apply_update_with(&update, |_| {
            Err::<(), _>(EditError::InvalidState("no".into()))
        });
        assert!(refused.is_err());
        assert_eq!(document.encode_state_as_update(), state);
        document.apply_update_message(&update).unwrap();
        assert_ne!(document.encode_state_as_update(), state);
    }

    /// `value` with `number` in the place of each number it holds, one at a time.
    fn with_number(value: &Value, number: &Value) -> Vec<Value> {
        match value {
            Value::Number(_) => vec![number.clone()],
            Value::Array(items) => {
                let places = items.iter().enumerate();
                let each = places.flat_map(|(at, item)| {
                    let changed = with_number(item, number).into_iter();
                    changed.map(move |item| {
                        let mut items = items.clone();
                        items[at] = item;
                        Value::Array(items)
                    })
                });
                each.collect()
            }
            Value::Object(fields) => {
                let each = fields.iter().flat_map(|(name, field)| {
                    let changed = with_number(field, number).into_iter();
                    changed.map(move |field| {
                        let mut fields = fields.clone();
                        fields[name] = field;
                        Value::Object(fields)
                    })
                });
                each.collect()
            }
            _ => Vec::new(),
        }
    }

    /// Whatever number another engine has stored: a deck that is taken in can be shown.
    #[test]
    fn a_deck_that_is_valid_can_be_sent() {
        let table =
            include_bytes!("../../../betteroffice-pptx/tests/fixtures/table-background-fill.pptx");
        let mut sent = 0;
        for file in [DEMO, table] {
            let document = Document::open_collaborative(file, 91.0, host()).unwrap();
            let doc = &document.session().doc;
            let package = crate::deck::validate_doc(doc).unwrap().0;
            let mut stored = BTreeMap::new();
            {
                let txn = doc.transact();
                for root in [crate::SHAPES, crate::SLIDES] {
                    let map = txn.get_map(root).unwrap();
                    for (id, entry) in map.iter(&txn) {
                        let entry = entry.cast::<yrs::MapRef>().unwrap();
                        for (key, value) in entry.iter(&txn) {
                            if let yrs::Out::Any(value) = value {
                                let length = value.to_string().len();
                                let place = (root, id.to_owned());
                                stored.insert((key.to_owned(), length), (place, value));
                            }
                        }
                    }
                }
            }
            for ((key, _), ((root, id), value)) in stored {
                let tries: Vec<Any> = match &value {
                    Any::Number(_) | Any::BigInt(_) => {
                        vec![Any::BigInt(1 << 53), Any::Number(f64::NAN)]
                    }
                    Any::String(text) => serde_json::from_str(text)
                        .map(|json| with_number(&json, &Value::from(1_i64 << 53)))
                        .unwrap_or_default()
                        .into_iter()
                        .map(|json| Any::String(json.to_string().into()))
                        .collect(),
                    _ => Vec::new(),
                };
                for attempt in tries.into_iter().chain([value]) {
                    let mut txn = doc.transact_mut();
                    let map = txn.get_map(root).unwrap();
                    let entry = map.get(&txn, &id).unwrap().cast::<yrs::MapRef>();
                    entry
                        .unwrap()
                        .insert(&mut txn, key.as_str(), attempt.clone());
                    drop(txn);
                    if let Ok(deck) = crate::deck::validated_snapshot(doc, &package) {
                        let message = DECK.write(&deck);
                        assert!(message.is_ok(), "{key}: {attempt}");
                        sent += 1;
                    }
                }
            }
        }
        assert!(sent > 200, "{sent}");
    }

    /// `WRITE_PPTX_MESSAGES=1` writes the files anew.
    #[test]
    fn command_schemas_are_current() {
        let (mut rust, commands): (Vec<_>, Vec<_>) =
            [COMMAND.schema(), RECEIPT.schema()].into_iter().unzip();
        let (deck_rust, decks): (Vec<_>, Vec<_>) =
            [DECK.schema(), CHANGE.schema(), METADATA.schema()]
                .into_iter()
                .unzip();
        rust.extend(deck_rust);
        let root = env!("CARGO_MANIFEST_DIR");
        let page = format!("{root}/../../packages/pptx/src/wasm");
        for (path, text) in [
            (
                format!("{root}/src/engine/messages/fingerprints.rs"),
                rust.concat(),
            ),
            (
                format!("{page}/editMessages.json"),
                format!("{{{}}}\n", commands.join(",")),
            ),
            (
                format!("{page}/deckMessages.json"),
                format!("{{{}}}\n", decks.join(",")),
            ),
        ] {
            if std::env::var_os("WRITE_PPTX_MESSAGES").is_some() {
                std::fs::write(&path, &text).unwrap();
            }
            assert!(
                std::fs::read_to_string(&path).is_ok_and(|now| now == text),
                "{path} is stale"
            );
        }
    }
}
