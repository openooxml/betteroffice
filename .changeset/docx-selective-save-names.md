---
'@betteroffice/docx': patch
'@betteroffice/rust-crates': patch
---

`attemptSelectiveSave` now returns `null`, so that the document is written in full, when the file does not declare a name the edited paragraph needs, for example for a picture. Before, the saved file could be invalid. `compareDocx` returns `ok: false` with a `serialization-failed` diagnostic there.
