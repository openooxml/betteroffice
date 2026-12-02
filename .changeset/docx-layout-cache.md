---
'@betteroffice/rust-crates': patch
---

Caches the DOCX layout per version, so `Document::check` and `render_png` between edits lay out once. `check` on an unedited document no longer saves and re-parses it.
