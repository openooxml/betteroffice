use betteroffice_docx::{ParagraphTarget, TextRange};
use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(tag = "kind", rename_all = "camelCase", deny_unknown_fields)]
pub enum Anchor {
    Paragraph(ParagraphTarget),
    Range(TextRange),
}
