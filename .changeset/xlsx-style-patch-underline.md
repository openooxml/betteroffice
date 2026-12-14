---
"@betteroffice/xlsx": minor
---

Adds `underline` support to `RangeStylePatch` and `StyleProperty`, and rejects unknown fields on style and border patches instead of ignoring them silently.

**Breaking:** `StyleProperty` now includes `'underline'`, so add it to exhaustive switches and complete lookup tables.
