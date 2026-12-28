---
"@betteroffice/docx": patch
"@betteroffice/docx-native": patch
---

In files saved with `saveYrsDocx`, a page margin changed together with another edit no longer rewrites the whole body in most documents, nor does a margin alone in Strict documents. Tracked changes, comments and fields elsewhere in the body stay. The editor still rewrites it.
