---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Handing over a workbook's state is refused once inserted or deleted rows or columns have moved a table a formula calculates with: save the file and share that. In Rust, `try_encode_state_as_update_v1` returns this error and `encode_state_as_update_v1` panics.
