---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Freezing fewer rows or columns than before, or none, no longer leaves selections of panes that are gone in the saved file. Excel reported such a file as damaged.
