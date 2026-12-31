---
'@betteroffice/xlsx-react': minor
'@betteroffice/xlsx': minor
'@betteroffice/rust-crates': minor
'@betteroffice/xlsx-native': minor
'@betteroffice/python-xlsx': minor
---

**New:** The async `XlsxEditor` accepts `formulaLocale` to type and show formulas in another language, starting with Dutch (`nl`); files keep English. `localizeFormula` and `delocalizeFormula` (Rust, Python: `localize_formula`, `delocalize_formula`) translate formulas. **Breaking:** Rust's `FormatConventions` gains `formula_locale`.
