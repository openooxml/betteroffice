---
'@betteroffice/docx': patch
'@betteroffice/rust-crates': patch
---

A batch edit, accept or reject in a paragraph whose mark holds a tracked formatting change is now refused, and saving an edit session holding such an edit fails with an error, instead of dropping that change.
