---
"@betteroffice/pptx": patch
"@betteroffice/pptx-native": patch
"@betteroffice/python-pptx": patch
"@betteroffice/rust-crates": patch
---

PPTX text preserves transparency from DrawingML fallback colors and `#RRGGBBAA` colors. Lines within a hundredth of a pixel of fitting stay on one line, and fonts up to 64 MB can be registered.
