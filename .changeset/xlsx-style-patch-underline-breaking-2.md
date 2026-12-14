---
"@betteroffice/xlsx": minor
---

**Breaking:** Style and border patches with unknown keys are now refused instead of ignored, so send only `RangeStylePatch` and `BorderPatch` fields.
