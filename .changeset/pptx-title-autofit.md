---
'@betteroffice/pptx': patch
'@betteroffice/pptx-native': patch
'@betteroffice/python-pptx': patch
'@betteroffice/rust-crates': patch
---

Editing a title that is too long for its box shrinks it to 90 % at most, as PowerPoint does. Before, it could shrink to 25 % with tighter lines.
