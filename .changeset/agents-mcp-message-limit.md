---
'@betteroffice/agents': patch
---

`betteroffice-mcp` says so on stderr and exits with code 1 when a message is over 1 MiB. Before, it stopped answering without a word, or exited with code 0.
