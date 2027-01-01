---
'@betteroffice/pptx': patch
'@betteroffice/pptx-native': patch
'@betteroffice/python-pptx': patch
'@betteroffice/rust-crates': patch
---

Edited presentations whose parts begin with a byte order mark are saved with every other byte in place, and presentations that use another prefix than `r` for their relationships open.
