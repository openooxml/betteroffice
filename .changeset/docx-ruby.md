---
"@betteroffice/docx": patch
"@betteroffice/docx-native": patch
"@betteroffice/rust-crates": patch
---

Saving an edited DOCX paragraph keeps ruby runs and Office compatibility (`AlternateContent`) content that sit directly in the paragraph. Native session save returns its existing error for such paragraphs instead of dropping that content.
