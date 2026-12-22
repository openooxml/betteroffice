---
'@betteroffice/rust-crates': patch
---

DOCX saves now preserve tracked change IDs across saves and checkpoints so accepting or rejecting an earlier ID cannot affect a different change unless you explicitly reassign that ID.
