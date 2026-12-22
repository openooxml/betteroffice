---
"@betteroffice/xlsx": patch
---

Worksheet pictures above 16,777,216 pixels, such as phone photos and large screenshots, are now drawn on screen and in the browser PNG export. They are decoded at a smaller size. Pictures above 134,217,728 pixels stay empty as before.
