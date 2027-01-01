---
'@betteroffice/rust-crates': minor
---

**Breaking:** Built for WebAssembly, the DOCX crates no longer export `parse_docx_relationships`, `parse_docx_s2` to `parse_docx_s8` and `layout_document_json`; `project_document_json`, `project_story_json` and `section_save_plan_json` need the feature `parity`. Rust keeps the parsers with the ending `_json` and `layout_document_json_str`; JavaScript reads a document with `parse_docx_s9`.
