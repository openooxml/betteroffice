---
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
---

In a shared document, accepting or rejecting a tracked change on its card or in the toolbar now works while somebody else is typing. Accepting or rejecting a change that somebody has just typed into is refused until the list shows the new words, and a notice says so; an app that sends these commands gets the code `target-changed`. The toolbar's next and previous change get to their change while others type.
