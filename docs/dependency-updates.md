# Dependency updates

Dependency updates are opened by [Renovate](https://docs.renovatebot.com/) from
the config in `renovate.jsonc` at the repo root. The Dependency Dashboard issue
lists everything waiting, including updates still inside the embargo.

## The 14-day embargo

A new version has to be public for **14 days** before Renovate opens a PR for
it (`minimumReleaseAge`). That is a supply-chain precaution: most malicious
packages are caught within the first days of a release, so waiting a fortnight
keeps an unreviewed release out of the lockfiles by default.

- Embargoed updates are not lost. They sit on the dashboard until the 14 days
  have passed; then a branch and a PR appear.
- `minimumReleaseAgeBehaviour: "timestamp-required"` means a release without a
  publish timestamp waits rather than sneaking through.
- **Security updates skip the embargo.** `vulnerabilityAlerts` sets
  `minimumReleaseAge: null` and `prCreation: "immediate"`, and its
  `prConcurrentLimit: 0` lets security PRs past the normal concurrency cap.
- `bunfig.toml` keeps its own 7-day `minimumReleaseAge` floor on install. It is
  deliberately shorter than the 14-day PR embargo: that floor is what security
  patches must clear, while the 14 days governs routine bumps.

## How PRs are grouped

- npm (bun) minor/patch: one grouped PR (`js-minor-patch`); exact versions are
  pinned in every workspace.
- crates minor/patch: one grouped, lockfile-only PR (`cargo-minor-patch`).
- crates major: one PR per crate, opened only after dashboard approval.
- GitHub Actions: one grouped PR, every `uses:` pinned to a commit SHA.
- Rust toolchain and bun version move together, after dashboard approval.

## The fumadocs exception

`fumadocs-core`, `fumadocs-mdx`, `fumadocs-ui` (published as
`@fumadocs/base-ui`) are held back from Renovate. `apps/docs` pins them in
lockstep against `next@16.4.1`; the MDX runtime in `fumadocs-mdx` 15 is built
for `fumadocs-core` 16, so an unattended bump breaks the docs typecheck. Bump
the set by hand, together, and run a docs build.

## Dependabot

**Version updates stay in `.github/dependabot.yml` until Renovate has run for a
week and its update list has been compared against Dependabot's.** Removing
those entries is a separate change, made once Renovate is installed on the
repository. Dependabot *alerts* (Settings → Code security) must stay enabled:
Renovate's `vulnerabilityAlerts` reads them.

`scripts/renovate-config.test.ts` pins the settings that matter — the embargo,
the security exemption, the fumadocs hold and `automerge: false` — so a later
cleanup cannot quietly drop them.
