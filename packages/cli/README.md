# BetterOffice CLI

`betteroffice` reads, edits, verifies, and renders local DOCX, XLSX, and PPTX files. It requires Node.js 22.12 or newer.

## Install

```sh
npm install -g @betteroffice/cli
betteroffice --help
```

Or run it without installing: `npx @betteroffice/cli --help`.

The CLI uses the native engine where its platform package installs, and WebAssembly otherwise. `betteroffice engines` shows the engine and version for each format; `--engine native|wasm|auto` chooses one (default `auto`). With WebAssembly, `render` also needs `@napi-rs/canvas` installed where the CLI is installed, for example `npm install -g @napi-rs/canvas`.

## Commands

| Command | Example | Output |
| --- | --- | --- |
| `outline` | `betteroffice outline report.docx` | Indented headings, sheets, or slides |
| `text` | `betteroffice text report.docx --format txt --accepted` | Markdown by default, or plain text with `--format txt`. DOCX shows revision markup by default. `--accepted` selects the accepted view |
| `grep` | `betteroffice grep budget.xlsx 'Total' -i --max 10` | Matching lines with refs. Use `-F` for literal text |
| `read` | `betteroffice read deck.pptx slide:3` | Paragraph, table, range, or slide text. Use refs such as `p1`, `table:1`, or `'Q1!A1:D20'` |
| `cells` | `betteroffice cells budget.xlsx 'Q1!A1:D20' --csv` | Aligned cell table, or CSV with `--csv` |
| `review` | `betteroffice review contract.docx` | DOCX revisions and DOCX or PPTX comments |
| `verify` | `betteroffice verify report.docx` | `ok` or details of a round-trip failure |
| `replace` | `betteroffice replace contract.docx ACME 'Acme Ltd' --all --track --author Legal -o out.docx` | One replacement by default. `--all` replaces all matches within the edit limit. `--track` records Word revisions |
| `set` | `betteroffice set budget.xlsx 'Q1!B4' '=SUM(B1:B3)' --in-place` | Writes one value or formula |
| `edit` | `betteroffice edit report.docx --edits edits.json -o out.docx` | Applies a JSON edit batch |
| `accept` | `betteroffice accept contract.docx --all -o clean.docx` | Accepts DOCX revisions |
| `reject` | `betteroffice reject contract.docx --id 1 -o original.docx` | Rejects DOCX revisions. Copy IDs from `review` |
| `render` | `betteroffice render deck.pptx --slide 2 --scale 0.5 -o slide2.png` | Writes a PNG. Choose `--page`, `--sheet` with `--range`, or `--slide`. Scale is available for XLSX and PPTX |
| `engines` | `betteroffice engines --engine wasm` | Engine and version by format |
| `help` | `betteroffice help edit` | Command options and an example |

`edit` takes an array or an object with an `edits` array. Use the edit schema for the document format. The CLI supplies the current version. Use `--edits -` to read JSON from stdin. Edit JSON is capped at 8 MiB.

## Files and output

Write commands require `-o PATH` or `--in-place`. The input is overwritten only with `--in-place`, or with `-o` naming the input together with `--force`. Use `--force` to overwrite any other existing file. The CLI refuses symbolic links and alternate paths to the input as output destinations. Files are written through a synced temporary file in the destination directory. Paths are literal.

File extensions select the document format. Override the extension with `--format docx|xlsx|pptx`. Use `-` for a document on stdin, where the format is detected unless you specify it. Use `-o -` to pipe the resulting document or PNG to stdout. Binary stdout requires a pipe or redirection. With `render --json`, supply a PNG output path.
Place options before `--` when an operand begins with a hyphen.

Read commands return one JSON object on stdout with `--json`. Outlines, reviews, and engine listings use `items`, searches use `matches`, cell ranges use `cells`, and text uses `text`. XLSX text includes truncation diagnostics in JSON and reports truncation on stderr in plain mode. Verification returns `ok` and its checks. Write commands send summaries to stderr. Use `--quiet` to suppress summaries and engine diagnostics. Use `--no-color` or set `NO_COLOR` to disable terminal colour.

Errors go to stderr. With `--json`, errors use `code`, `message`, and `details` when available.

| Exit code | Meaning |
| --- | --- |
| `0` | Success |
| `1` | Operation failed or was refused |
| `2` | Invalid usage |
