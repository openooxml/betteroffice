---
'@betteroffice/rust-crates': minor
---

Adds `checkpoint`, `restore` and `discard` to `Presentation`, `Workbook` and `Document`. Restore undoes only your own changes since the checkpoint and reports whether collaborators overlapped; `Document` restores whole states and refuses collaborative documents.
