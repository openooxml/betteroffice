---
'@betteroffice/rust-crates': patch
---

betteroffice-docx-edit: tracked changes keep their Word IDs across saves and checkpoints within a session. IDs you ask for still apply to that save only and are not given to another change.
