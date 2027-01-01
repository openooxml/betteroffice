---
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
'@betteroffice/rust-crates': patch
---

Pictures that were turned or mirrored in Excel are drawn that way, in the editor and in PNG and PDF exports. In Rust, `PictureContent::Image` and `DrawCmd::Image` have a `turn`.
