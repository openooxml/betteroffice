//! Commands and their receipts as Hyperfly messages. The Rust types are the source of both
//! schemas; `command_schemas_are_current` writes what TypeScript loads.

use hyperfly_core::typed::{Encode, Typed};

use super::{
    DeleteTextArgs, Document, EditProfile, EngineError, FormatTextArgs, InsertTextArgs,
    ParagraphBreakArgs, SetParagraphAlignmentArgs, SetParagraphBulletArgs, SetStoryParagraphsArgs,
};
use crate::messages::Message;
use crate::{StorySnapshot, TextReceipt};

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
}

#[derive(Encode)]
#[serde(tag = "kind", content = "value", rename_all = "camelCase")]
enum Receipt {
    Text(TextReceipt),
    Story(StorySnapshot),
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
            Command::InsertText(args) => Receipt::Text(self.insert_text(args)?),
            Command::DeleteText(args) => Receipt::Text(self.delete_text(args)?),
            Command::FormatText(args) => Receipt::Text(self.format_text(args)?),
            Command::SetParagraphBullet(args) => Receipt::Text(self.set_paragraph_bullet(args)?),
            Command::SetParagraphAlignment(args) => {
                Receipt::Text(self.set_paragraph_alignment(args)?)
            }
            Command::InsertParagraphBreak(args) => {
                Receipt::Text(self.insert_paragraph_break(args)?)
            }
            Command::SetStoryParagraphs(args) => Receipt::Story(self.set_story_paragraphs(args)?),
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
