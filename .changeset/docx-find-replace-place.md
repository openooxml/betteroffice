---
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
---

In the main-thread DOCX editor, Replace and Replace All no longer change the wrong letters or delete a field, picture or line break that stands before the match. A match that runs across such an item is found but not replaced.
