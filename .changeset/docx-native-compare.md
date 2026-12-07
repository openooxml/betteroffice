---
"@betteroffice/rust-crates": minor
---

Adds `betteroffice_docx::compare_docx`, which compares two DOCX files into tracked changes natively and returns a `CompareResult` with the redlined bytes, changes and diagnostics. `SessionSaveOptions` gains `seed`, `revision_ids` and `source_paragraphs`.
