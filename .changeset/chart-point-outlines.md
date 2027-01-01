---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/pptx': patch
'@betteroffice/pptx-native': patch
'@betteroffice/python-pptx': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
'@betteroffice/rust-crates': minor
---

Pie slices, doughnut slices and bubbles now honor hidden and solid outlines, including point overrides, and stay hollow where they have no fill. Rust callers constructing `ChartPoint` or `PlotPoint` can set the new `line` field to `None` to inherit the series outline.
