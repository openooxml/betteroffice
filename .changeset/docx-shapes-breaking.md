---
'@betteroffice/docx-react': minor
'@betteroffice/rust-crates': minor
---

**Breaking:** `ParagraphPatchV1` in `betteroffice-docx-parse` gains the field `atom_edits`; set it to an empty list to keep the previous result. `DocxEditorRef` implementers must add `readShape`.
