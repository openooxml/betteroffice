---
'@betteroffice/docx-react': minor
'@betteroffice/docx-i18n': minor
---

`<ToolbarCommand id="paste" />` now renders a split button with Paste and Paste text only. A `className` given to it now lands on the wrapper around both buttons, so CSS aimed at the button must target the inner button. `LocaleStrings` gains four required keys.
