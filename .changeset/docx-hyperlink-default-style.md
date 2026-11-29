---
"@betteroffice/docx": patch
"@betteroffice/docx-react": patch
"@betteroffice/rust-crates": patch
---

New links use the document’s existing `Hyperlink` character style by default while preserving custom color and character styles. Inserting a link at a bare caret with an empty label uses the URL and places the caret after it.
