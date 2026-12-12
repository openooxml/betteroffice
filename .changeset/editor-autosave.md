---
'@betteroffice/docx-react': minor
'@betteroffice/xlsx-react': minor
'@betteroffice/pptx-react': minor
---

Adds `autosave`, which saves through the editor's own save path after a quiet period, plus `onSaveState` for host chrome and errors, and exports the `AutosaveState`, `AutosaveInfo` and `AutosavePolicy` types. Off by default; `autosave={false}` pauses.
