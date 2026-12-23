---
'@betteroffice/docx': minor
'@betteroffice/rust-crates': minor
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/docx-react': patch
'@betteroffice/agents': patch
---

DOCX files keep both changes when a table row is a tracked insertion and a tracked deletion at once; the new `TableRow.structuralDeletion` holds the deletion (Rust `TableRow` literals must set `structural_deletion`). The React editor's `onSave` also receives `structureDropped` for saves in the document worker.
