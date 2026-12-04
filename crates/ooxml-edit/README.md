# betteroffice-ooxml-edit

The edit contract the BetterOffice formats share: what a host batch reports,
whatever the format.

- `DocumentVersion`: the opaque optimistic-concurrency token, with the nonce
  and token helpers DOCX and PPTX mint it with
- `EditSource`, `EditHistory`, `TargetEdge`
- `EditFailureCode`, the union of every format's failure codes; each format
  emits only its own
- `EditFailure<Target, Reason>`, `EditRefusal<Failure>`,
  `EditValidation<Preview>` and `outcome_json`, which tags a success body or a
  refusal with `ok`
- `Budget`, `ReadRange`, `ReadResult`, `Outline`, `FindQuery`, `Found` and `Location`,
  the bounded read, outline, search and locate calls of every format, with the
  page filler `read_pieces` and the `TextMatcher` they search with
- the batch and proposal limits, the `p{n}` proposal id allocator and the
  `staleProposal` error body

Targets, steps, previews, receipts and applications stay format-owned. The
format crates re-export these types at their old paths.
