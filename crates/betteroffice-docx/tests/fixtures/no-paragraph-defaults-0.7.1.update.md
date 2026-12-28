`no-paragraph-defaults.docx` is a synthetic document whose styles part has no
`w:pPrDefault`. `no-paragraph-defaults-0.7.1.update.bin` is the state that the
published `betteroffice-docx` 0.7.1 stored for it: `Document::open_collaborative`
as client 7, " Old" inserted at the end of the paragraph `1A000004` ("Line 2"),
then `Document::encode_state_as_update_v1`. Later versions seed this file with
other paragraph spacing.
