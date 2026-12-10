---
'@betteroffice/xlsx-react': patch
---

On the worker route, Undo and Redo command states now refresh once queued input drains behind a host read, so Undo no longer stays enabled when the engine has nothing left to undo.
