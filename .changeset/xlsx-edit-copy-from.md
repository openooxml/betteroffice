---
"@betteroffice/xlsx": minor
"@betteroffice/rust-crates": minor
---

`setCellInputs` and `setFormulas` accept an optional `copyFrom` cell for the top-left entry of a matrix. Formulas shift by the paste offset and retain carried formula text.

**Breaking:** In `betteroffice-xlsx-calc`, add arms for `ThreeDRef`, `ExternalRef` and `Intersection` to exhaustive matches on `TokKind`.
