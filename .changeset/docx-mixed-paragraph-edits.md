---
'@betteroffice/rust-crates': patch
---

`Document::apply_edits` saves text edits in paragraphs with hyperlinks and bookmarks, and keeps the links, their targets and the bookmarks. The message of `Error::UnsupportedParagraphEdit` names this way to edit such a paragraph.
