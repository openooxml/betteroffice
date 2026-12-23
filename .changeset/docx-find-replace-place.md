---
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
---

In the main-thread DOCX editor (`experimentalWorkerOpen={false}`), Replace and Replace All no longer change the wrong letters or delete a field, picture, line break or other item that stands before the match in the paragraph. A match that runs across such an item is found but not replaced. The default editor was not affected.
