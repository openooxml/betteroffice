# @betteroffice/cli

## 0.2.2

### Patch Changes

- 0ce845f: Saving a Word document keeps a plain text box that was not edited as the file had it, with the copy for older apps, also beside comments, footnotes, suggestions or nested tables. A repeated text box gets its own drawing number.
- 1afd085: A tracked equation from Word is in the list of changes, and accepting or rejecting it decides it.
- 158dad4: Markdown exports of a workbook show a line break inside a cell as `<br>`, like those of Word and PowerPoint, instead of a space, except at the end of a cell.
- Updated dependencies [a821a26]
- Updated dependencies [ef96210]
- Updated dependencies [06a2c0a]
- Updated dependencies [a2fe4a4]
- Updated dependencies [d9fd3e1]
- Updated dependencies [d3a0a60]
- Updated dependencies [0ce845f]
- Updated dependencies [dd85edc]
- Updated dependencies [0d28c39]
- Updated dependencies [511cd1b]
- Updated dependencies [1481092]
- Updated dependencies [431c8be]
- Updated dependencies [7e97b08]
- Updated dependencies [1f49caa]
- Updated dependencies [ad9feda]
- Updated dependencies [e9d55b3]
- Updated dependencies [aa9a613]
- Updated dependencies [b25fd0a]
- Updated dependencies [2a3c42e]
- Updated dependencies [a22cb9d]
- Updated dependencies [914fe48]
- Updated dependencies [ca47de2]
- Updated dependencies [d810ce1]
  - @betteroffice/agents@0.7.0

## 0.2.1

### Patch Changes

- 8f71aed: `betteroffice text --format txt` keeps a table row on one line when a cell has a line break in it.

## 0.2.0

### Minor Changes

- fe9f7d6: Uses the 0.8 DOCX, XLSX and PPTX packages; the CLI also uses `@betteroffice/agents` 0.6. If your project lists any of these packages itself, update them at the same time, so that only one version of each is installed.

### Patch Changes

- 13438a2: `betteroffice accept --all` and `reject --all` no longer stop in a DOCX file when one decision also settles later changes, such as those inside a deleted table row. A change left undecided is an error.
- a262733: `betteroffice text --format txt` keeps the LaTeX of an equation as written and shows an escaped dollar sign as `$`.
- 383413b: Replacing a table cell's only paragraph with simply formatted text keeps untouched content like text boxes, if nothing else in the body changed. Excluded: tables inside fields; bodies with comments, tracked changes, notes, equations, content controls, merged cells, nested tables. Rust: `SplicedPart`, `S13SplicedPart` gain `replaced`.
- e8e56db: Typed, pasted and replacement text in DOCX loses characters XML cannot hold, such as form feeds; they may stay if replaced text has some. A vertical tab still splits a paste or is refused. DOCX agent edits and CLI `replace` refuse U+FFFE and U+FFFF.
- 732c1f9: With the WebAssembly engine, saving a DOCX with a lot of text is faster. The saved file stays byte for byte the same.
- 03336c7: Word files with very many `&` or `{` characters now open in a time that grows with their length. When saving, a chart inside another drawing keeps its own placement.
- ad80b88: Opening large files no longer spends extra time on a checksum in Chromium.
- Updated dependencies [fe9f7d6]
- Updated dependencies [c642b08]
- Updated dependencies [1b57f74]
- Updated dependencies [32facce]
- Updated dependencies [03e51ab]
- Updated dependencies [383413b]
- Updated dependencies [e8e56db]
- Updated dependencies [732c1f9]
- Updated dependencies [2a35bca]
- Updated dependencies [31dd46e]
- Updated dependencies [d742167]
- Updated dependencies [4deee75]
- Updated dependencies [03336c7]
- Updated dependencies [05000e6]
- Updated dependencies [ad80b88]
- Updated dependencies [b5e0137]
- Updated dependencies [1b57f74]
- Updated dependencies [2a35bca]
- Updated dependencies [fe9f7d6]
  - @betteroffice/agents@0.6.0

## 0.1.0

### Minor Changes

- f30a042: Publish the `betteroffice` command-line tool on npm. It reads, searches, edits, verifies and renders DOCX, XLSX and PPTX files, using the native engine where it installs and WebAssembly otherwise.

### Patch Changes

- Updated dependencies [f711c55]
- Updated dependencies [1ed63f5]
- Updated dependencies [2b0bd09]
- Updated dependencies [75e9e39]
- Updated dependencies [6015bd7]
- Updated dependencies [0069752]
- Updated dependencies [8118d9a]
- Updated dependencies [ed1cf7f]
- Updated dependencies [44ff013]
- Updated dependencies [fa0b02d]
- Updated dependencies [f06f91d]
  - @betteroffice/agents@0.5.0
