---
'@betteroffice/pptx': patch
'@betteroffice/pptx-native': patch
'@betteroffice/python-pptx': patch
'@betteroffice/rust-crates': patch
---

PPTX diagrams that contain themselves no longer crash: the repeated diagram, or one nested more than 128 deep, draws as a placeholder.
