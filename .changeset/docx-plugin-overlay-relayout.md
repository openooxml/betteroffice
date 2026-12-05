---
'@betteroffice/docx-react': patch
---

A plugin overlay over a reservation now stays mounted through a relayout that changes no document content, such as a font finishing loading. It still drops at once when its reservation is removed, changed or moves to another page.
