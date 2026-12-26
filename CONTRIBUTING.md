# Contributing to BetterOffice

Thanks for your interest in contributing! This guide will help you get started.

## Prerequisites

- [Bun](https://bun.sh/) (v1.0+)
- [rustup](https://rustup.rs/) installs the Rust version, `rustfmt`, `clippy`, and the `wasm32-unknown-unknown` target selected by `rust-toolchain.toml` on first use.
- [`wasm-pack`](https://rustwasm.github.io/wasm-pack/) 0.15.0
  (`cargo install wasm-pack --version 0.15.0 --locked`)
- [`binaryen`](https://github.com/WebAssembly/binaryen) for `wasm-opt`
  (`brew install binaryen` / `apt-get install binaryen`)

## Development Setup

```bash
# Clone the repo
git clone https://github.com/openooxml/betteroffice.git
cd betteroffice

# Install dependencies
bun install

# Start the editor playground (builds the wasm bundles on first run)
bun run dev:demo

# Start the betteroffice.dev site (no wasm needed)
bun run dev

# Start the documentation site
bun run dev:docs
```

## Running Tests

```bash
# TypeScript (`bun run test` builds the xlsx and docx wasm itself)
bun run typecheck
bun run test

# Rust engines (fmt + clippy with -D warnings + tests)
bun run rust:check

# End-to-end scenarios on pinned corpus documents, every operation timed
# Requires the pinned corpus and locally built Python bindings.
bun e2e/python-env.ts
bun run test:e2e

# Headless Chromium: real DOCX, XLSX, and PPTX editor interactions.
bunx playwright install chromium
bun run test:e2e:browser
```

## Contributor License Agreement

Contributors are required to sign our [Contributor License Agreement](CLA.md). The CLA assistant will leave a comment on your first pull request with signing instructions — one short comment, about 30 seconds. That signature covers all of your future contributions. Contributing as part of your job? Your employer can sign the [Corporate CLA](CCLA.md) instead; the bot comment explains both paths.

## Making Changes

1. **Fork** the repository and create a branch from `main`
2. **Read the code** before modifying it — match the conventions you find
3. **Make your changes** — keep them focused and minimal
4. **Add/update tests** for your changes
5. **Verify** everything works:
   ```bash
   bun run typecheck && bun run test && bun run rust:check
   ```
6. **Submit a PR** against `main` — the CLA bot will prompt you on your first one

## Continuous integration on a pull request from a fork

In this repository, if you do not have write access, then when you open a pull request from your fork or push new commits to its branch, workflows such as `CI` and `End-to-end` wait for someone with write access to approve them before any job starts. The CLA check does not need this approval. While a run waits, GitHub shows it as awaiting approval; in the API its conclusion is `action_required`.

A run that fails while still waiting for approval executed nothing, and its failure notification is not about your change:

- GitHub marks a run that has waited for approval for more than 30 days as failed, with an annotation saying that the approval expired. We have also seen runs that were never approved fail when the pull request merges. Such a run lists no jobs and has no logs.
- A newer push does not cancel or approve earlier runs that are still waiting for approval: they stay waiting, and can later fail as described above. You may therefore get failure emails for older commits around merge time.
- While the runs of your latest commit wait, the required `Rust gate` check shows *Expected — Waiting for status to be reported* rather than failing: the pull request is waiting for approval, not failing because of your change.
- Each push creates runs that need approval, so push your commits together when the change is ready for review rather than one at a time, and comment on the pull request if your latest push has been waiting for approval long enough to hold up the review.

You cannot approve a run from your pull request. Once your latest commit's runs are approved and pass, you can ignore older runs that were never approved or that expired.

## Dependency updates

Routine dependency updates are opened by Renovate from `renovate.jsonc`, with a 14-day embargo on new releases and an exemption for security fixes. See [docs/dependency-updates.md](docs/dependency-updates.md) for the rules, the grouping and the fumadocs exception.

## Translations

Editor UI text lives in `packages/docx-i18n`, `packages/xlsx-i18n` and `packages/pptx-i18n`. `en.json` is the source; PPTX also uses `proposals/en.json` for lazy review messages. Every other locale file has the combined English keys, placeholders and the plural categories of its language. A new key needs a translation in every locale file of that package. Use the Office terms in `shared/i18n-glossary/<locale>.json`. React code never renders literal text: use `t()` (allowed exceptions go in `scripts/hardcoded-ui-strings.allowlist.json` with a reason). Check with:

```bash
bun test scripts/hardcoded-ui-strings.test.ts packages/docx-i18n packages/xlsx-i18n packages/pptx-i18n shared/i18n-glossary
```

A bare `bun test`, unlike `bun run test`, needs the fonts package built first: `bun run build:fonts`.

## Reporting Bugs

Open an issue at [github.com/openooxml/betteroffice/issues](https://github.com/openooxml/betteroffice/issues) with:

- Steps to reproduce
- Expected vs actual behavior
- Attach a repro file if relevant (remove sensitive content first)

## License

By contributing, you agree that your contributions will be licensed under the [Apache License 2.0](LICENSE).
