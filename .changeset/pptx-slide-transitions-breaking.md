---
'@betteroffice/rust-crates': minor
---

**Breaking:** the variants of `SlideWrite` in the PowerPoint parser, `Slide` and `SlideSnapshot` have the new field `transition`, `EditError` has the new variant `InvalidTransition`, and `EditStep` and `ProposalEdit` have the new variant `SetSlideTransition`.
