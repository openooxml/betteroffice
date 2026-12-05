---
'@betteroffice/xlsx': patch
'@betteroffice/rust-crates': patch
---

Recalculation returns 0 when a formula's outermost addition or subtraction leaves only a rounding residue (at most 2^-50 of the larger operand), as Excel does; a formula wholly enclosed in parentheses keeps its exact result, and typed formulas match recalculation.
