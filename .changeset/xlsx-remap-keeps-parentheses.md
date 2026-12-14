---
'@betteroffice/xlsx': patch
'@betteroffice/rust-crates': patch
---

Inserting or deleting rows and columns, moving a range, and updating defined names, links and validation formulas keep a formula's parentheses, so a grouped subtraction such as (A1-B1) keeps its exact result after the edit.
