# betteroffice-agents

Read, check and change DOCX, XLSX and PPTX files from an agent in Rust, the
counterpart of the TypeScript package `@betteroffice/agents`. The crate is not
published yet: names and shapes may still change.

`open_docx`, `open_xlsx` and `open_pptx` open a file; `attach_docx`,
`attach_xlsx` and `attach_pptx` take a document that is open already.

| Step | Methods |
| --- | --- |
| Find and read | `overview`, `list`, `outline`, `grep`, `read`, `read_from`, `anchor_at` |
| Read comments | `comments`: each thread with its replies, and the words, the cell or the shape it is on |
| Look (feature `raster`) | `render_around`, `render_labeled`, `render_change`, `hit_test`, `check` |
| Comment (PowerPoint) | `add_comment`: a new thread on a slide |
| Answer comments (Excel, PowerPoint) | `reply_comment`, and `resolve_comment` to resolve a thread or open it again |
| Try | `dry_run`: what an edit batch would change, on a private copy |
| Propose | `propose` (`propose_cells` in workbooks) with the `match` or `cell` that `grep` gives, `review`, `accept`, `reject`, `discard` |
| Go back | `checkpoint`, `restore`, `changes_since` |
| Save | `export`, `verify` opens the result again, `verify_against` says which parts of a file are gone, and of which elements it has fewer |
| Compare (PowerPoint, Excel) | `compare`: the changes of another version of the file as requests, and a list of the differences that are left |
| Accept with comments (PowerPoint, Excel) | `accept_attributed`: accept with a comment of the author on each change of a slide that stays, or on each changed cell |

A comment never stands under somebody's account because the name is the same:
beside an account it gets an author entry of its own.

`docx_schemas`, `xlsx_schemas` and `pptx_schemas` hold the JSON Schema of every
request, by method, each with a small and a real example: enough to offer the
methods to a model as tools. `read_request` reads what the model sends back; its
refusals name the wrong place in `details.pointer`, such as
`/edits/3/target/range`, and so do those of an edit batch. The schemas are written
from the Rust types by a test, `UPDATE_SCHEMAS=1 cargo test -p betteroffice-agents
--test schemas`, which fails when the two differ.

`compare` for workbooks requests what was typed into cells. Formats, tables, charts
and settings that differ are only listed, and so is a formula that names something
this workbook does not have or gives an error only here. A renamed table column is
listed too: rename it first, then compare again. When only one of the two files
counts its dates from 1904, every changed number and formula is listed. Pictures,
shapes, comments, data validation, page setup, what a protected sheet still allows
and the formatting of parts of a text are not looked at.
