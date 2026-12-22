---
'@betteroffice/rust-crates': patch
---

Saving DOCX edits preserves comment markers in untouched paragraphs, even when a comment is missing or its ID has leading zeros. These markers no longer block edits elsewhere.
