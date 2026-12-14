---
"@betteroffice/xlsx-react": minor
---

Adds opt-in `save({ warnings: true })` to return workbook bytes and save warnings.

**Breaking:** `XlsxAsyncEditorApi` implementations must overload `save({ warnings: true })` to return `Promise<SaveResult>` and add `calculationStatus`, `setCalculationContext`, `recalculate`, `mediaBytes`, `readProposals`, `readConditionalFormats`, `readDefinedNames` and `readSheetLayout`.
