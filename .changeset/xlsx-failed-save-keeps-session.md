---
'@betteroffice/xlsx-react': patch
---

A failed save by key, button or command no longer ends the workbook session: the changes stay and the next save can work. `onError` receives the error, also one your `onSave` throws. An engine crash still ends the session.
