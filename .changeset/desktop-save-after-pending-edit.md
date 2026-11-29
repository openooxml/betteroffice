---
"@betteroffice/desktop": patch
---

Saving right after an edit or an undo whose acknowledgement is still pending no longer leaves the document marked Edited: the save waits for pending input before it records the saved revision.
