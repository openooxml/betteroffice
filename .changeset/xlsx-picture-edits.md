---
'@betteroffice/rust-crates': minor
---

**Breaking:** Rust callers can insert, move, resize and remove sheet pictures with `AddPicture`, `SetPictureAnchor` and `RemovePicture`. `Op` gains these variants, `DisplayList` `pictures`, `ChartRegion` `order`, `SheetPicture` `handle` and `PictureContent::Image` three fields.
