---
'@betteroffice/rust-crates': patch
---

A DOCX collaboration state or state vector from a library version with a different starting state is now refused with a clear error; before, applying such a state could silently lose edits.
