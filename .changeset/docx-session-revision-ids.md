---
'@betteroffice/rust-crates': patch
---

betteroffice-docx-edit: a save no longer gives the Word ID of one tracked change to another. A change keeps its number across the saves and checkpoints of a session; IDs you ask for still apply to that save only.
