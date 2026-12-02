---
"@betteroffice/rust-crates": minor
---

`replace_paragraph_text` now returns `Error::MixedParagraphEdit` with a reason and a pointer to `apply_edits` for paragraphs that are not plain. The native session save writes edits in paragraphs with hyperlinks or bookmarks that fit a precise patch.
