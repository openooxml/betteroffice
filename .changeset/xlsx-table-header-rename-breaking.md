---
'@betteroffice/rust-crates': patch
---

**Breaking:** In `betteroffice-xlsx-ops`, add match arms for `Op::RestoreTableColumn` and `OpError::TableHeaderUnsupported` wherever you match these enums exhaustively.
