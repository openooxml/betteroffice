# betteroffice-agents

Read, check and change DOCX, XLSX and PPTX files from an agent in Rust, the
counterpart of the TypeScript package `@betteroffice/agents`. The crate is not
published yet: names and shapes may still change.

`open_docx`, `open_xlsx` and `open_pptx` open a file; `attach_docx`,
`attach_xlsx` and `attach_pptx` take a document that is open already.

| Step | Methods |
| --- | --- |
| Find and read | `outline`, `grep`, `read`, `read_from`, `anchor_at` |
| Look (feature `raster`) | `render_around`, `render_labeled`, `render_change`, `hit_test`, `check` |
| Try | `dry_run`: what an edit batch would change, on a private copy |
| Propose | `propose` (`propose_cells` in workbooks), `review`, `accept`, `reject`, `discard` |
| Go back | `checkpoint`, `restore`, `changes_since` |
| Save | `export`, `verify`: which parts of the original file are gone, and of which elements it has fewer |
| PowerPoint only | `compare`: the changes of another version of a deck as requests, and a list of the differences that are left; `accept_attributed`: accept with a comment on each change of a slide that stays |

Comparing two workbooks is not in yet.
