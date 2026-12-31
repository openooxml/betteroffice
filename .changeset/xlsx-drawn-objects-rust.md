---
'@betteroffice/rust-crates': minor
---

**Breaking:** `SheetPicture` holds `content` in place of `media` and `crop` and is no longer `Eq`, and `sheet_pictures` and `source_sheet_pictures` take the theme. `ChartUserShape`, `ChartShapeText` and `ChartShapeRun` gain fields: add them where you list all of them.
