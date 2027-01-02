//! Commands and their receipts as Hyperfly messages. The Rust types are the source of both
//! schemas; `command_schemas_are_current` writes what TypeScript loads.

use hyperfly_core::typed::{Encode, Typed};

use super::{
    AddCommentArgs, AddLineArgs, AddPictureArgs, AddShapeArgs, AddTableArgs, AddTextBoxArgs,
    CommentFlavorArgs, CommentIdArgs, CommentPositionArgs, CommentStatusArgs, DeleteTextArgs,
    Document, EditProfile, EngineError, FormatTextArgs, GroupShapesArgs, InsertSlideArgs,
    InsertTextArgs, MoveShapeArgs, MoveSlideArgs, ParagraphBreakArgs, ReplyCommentArgs,
    ResizeShapeArgs, SetParagraphAlignmentArgs, SetParagraphBulletArgs, SetShapeAdjustArgs,
    SetShapeFillArgs, SetShapeRectArgs, SetShapeRotationArgs, SetShapeStrokeArgs,
    SetSlideHiddenArgs, SetSlideLayoutArgs, SetSlideNotesArgs, SetSlideTransitionArgs,
    SetStoryParagraphsArgs, ShapeArgs, SlideArgs, TableArgs,
};
use crate::messages::Message;
use crate::{
    CommentFlavor, CommentReceipt, ShapeAdjustReceipt, ShapeFillReceipt, ShapeReceipt,
    ShapeRotationReceipt, ShapeStrokeReceipt, ShapeZOrderReceipt, SlideHiddenReceipt, SlideReceipt,
    SlideSize, SlideSizeReceipt, SlideTransitionReceipt, StorySnapshot, TableReceipt, TextReceipt,
    TransformReceipt, UngroupReceipt,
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
    Nothing,
}

#[derive(Encode)]
struct Answer {
    receipt: Receipt,
    #[serde(skip_serializing_if = "Option::is_none")]
    profile: Option<EditProfile>,
}

mod fingerprints {
    include!("messages/fingerprints.rs");
}

const COMMAND: Message<Command> = Message::new("command", fingerprints::COMMAND);
const RECEIPT: Message<Answer> = Message::new("receipt", fingerprints::RECEIPT);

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
        let parsed = clock();
        let mut answer = Answer {
            receipt: self.command(command)?,
            profile: None,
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
        })
    }
}

#[cfg(test)]
mod tests {
    use super::{COMMAND, RECEIPT};

    /// `WRITE_PPTX_MESSAGES=1` writes both files anew.
    #[test]
    fn command_schemas_are_current() {
        let (rust, json): (Vec<_>, Vec<_>) =
            [COMMAND.schema(), RECEIPT.schema()].into_iter().unzip();
        let root = env!("CARGO_MANIFEST_DIR");
        for (path, text) in [
            (
                format!("{root}/src/engine/messages/fingerprints.rs"),
                rust.concat(),
            ),
            (
                format!("{root}/../../packages/pptx/src/wasm/editMessages.json"),
                format!("{{{}}}\n", json.join(",")),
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
