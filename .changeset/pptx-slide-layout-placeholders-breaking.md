---
"@betteroffice/pptx": minor
"@betteroffice/pptx-native": minor
"@betteroffice/pptx-i18n": minor
"@betteroffice/pptx-react": minor
"@betteroffice/rust-crates": minor
---

**Breaking:** Add `toolbar.layouts` and `editor.placeholders` to complete `LocaleStrings` objects and use `insertSlide` with `instantiatePlaceholders: false` for empty slides because `PptxEditor` now creates layout placeholders by default.
