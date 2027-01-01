---
'@betteroffice/rust-crates': minor
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Line, scatter, radar and area charts of a workbook show an empty cell the way the file says: as a gap, joined over, or as zero; a line passes over `#N/A`. **Breaking:** Rust's `ChartSpace`, `ChartSeries`, `PlotChart` and `PlotSeries` gain fields.
