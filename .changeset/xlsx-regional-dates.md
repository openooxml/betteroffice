---
'@betteroffice/xlsx-react': minor
'@betteroffice/xlsx': minor
'@betteroffice/rust-crates': patch
---

`XlsxEditor` now uses the optional `formatLocale` for displaying and entering dates as well as numbers. Typed dates then follow the order of that region, whatever the cell's format. The default remains en-US.
