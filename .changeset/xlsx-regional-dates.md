---
'@betteroffice/xlsx-react': minor
'@betteroffice/xlsx': minor
'@betteroffice/rust-crates': patch
---

`XlsxEditor` now uses the optional `formatLocale` for displaying and entering dates as well as numbers. The default remains en-US. With another region, typed dates follow its order, whatever the cell's format.
