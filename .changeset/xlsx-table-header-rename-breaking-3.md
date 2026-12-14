---
'@betteroffice/xlsx': patch
---

**Breaking:** Table headers now reject formulas and names over 255 characters including any suffix added to resolve duplicates, so use short, unique text.

**Breaking:** Table headers now store numbers and Booleans as text, so read them as strings.
