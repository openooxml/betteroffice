---
"@betteroffice/pptx": minor
"@betteroffice/pptx-i18n": minor
"@betteroffice/pptx-react": minor
---

**Breaking:** Add `toolbar.layouts` and `editor.placeholders` to complete `LocaleStrings` objects.

**Breaking:** The `PptxEditor` new-slide command now always creates layout placeholders, so for an empty slide call the handle’s `insertSlide`, which omits placeholders unless you pass `instantiatePlaceholders: true`.
