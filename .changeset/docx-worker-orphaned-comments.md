---
'@betteroffice/docx-react': patch
'@betteroffice/docx': patch
---

Worker DOCX editors hide comment threads when their anchors disappear and restore them when the anchors return. Saved files retain those comments throughout.

**Breaking:** `onCommentDelete` now fires when anchors disappear, so verify permanent deletion before removing comments from external storage.
