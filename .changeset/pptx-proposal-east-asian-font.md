---
'@betteroffice/pptx': patch
'@betteroffice/pptx-native': patch
'@betteroffice/python-pptx': patch
'@betteroffice/rust-crates': patch
---

Accepting a proposal that sets the font of Chinese, Japanese or Korean text now applies it when the text's Latin font already has that name. Before, it reported success and changed nothing.
