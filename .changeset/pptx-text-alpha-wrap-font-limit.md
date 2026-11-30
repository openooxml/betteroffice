---
"@betteroffice/pptx": patch
"@betteroffice/pptx-native": patch
"@betteroffice/python-pptx": patch
"@betteroffice/rust-crates": patch
---

Preserves alpha transparency in PPTX text colors, prevents spurious line wraps from sub-pixel rounding at text box edges, and raises the per-font registration limit from 32 MB to 64 MB for large CJK font files.
