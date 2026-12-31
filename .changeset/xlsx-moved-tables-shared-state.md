---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Handing over a workbook's state is refused when inserted or deleted rows or columns have moved or resized a table a formula calculates with: save the file and share that. In Rust, use `try_encode_state_as_update_v1`, which returns this error; `encode_state_as_update_v1` panics.
