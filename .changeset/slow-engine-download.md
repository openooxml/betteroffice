---
'@betteroffice/docx': patch
'@betteroffice/pptx': patch
'@betteroffice/xlsx': patch
---

The editor now waits up to five minutes for its engine to download instead of one, so that files also open on a slow line. If the engine does not come, the message says so and no longer blames the file.
