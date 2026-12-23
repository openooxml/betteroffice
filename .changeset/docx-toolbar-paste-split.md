---
'@betteroffice/docx-react': minor
'@betteroffice/docx-i18n': minor
---

`<ToolbarCommand id="paste" />` now renders a split button with Paste and Paste text only. Its `className` now lands on the wrapper around both buttons, so CSS aimed at the button must target the inner button. **Breaking:** `LocaleStrings` gains four required keys under `pasteOptions`.
