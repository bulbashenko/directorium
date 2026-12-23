# CI: Thunderbird lint + automatic pre-releases

Date: 2026-12-23. Status: approved.

## Why

Testers (e.g. bz007 in issue #1) need a downloadable test build without the
maintainer building and attaching `.xpi` files by hand, and every build should
show up front whether it would pass review on addons.thunderbird.net (ATN).

## Goals

- Lint every push and PR, on every branch, with Thunderbird's own linter.
- Publish a pre-release automatically for test branches, for commits marked
  `[prerelease]`, and on manual run.
- One pre-release per branch with a stable download link.

## Non-goals

- Signing / uploading to ATN.
- Commenting on issues with the link.
- Reworking the NTLM Experiment API so it passes ATN (separate task).

## Anti-goals

- A lint failure must not stop a test build from being published (the NTLM
  branch fails lint with `experiment-not-allowed` but still needs a test build).
- CI never commits to the repository and never touches the "Latest" release.

## Approaches

1. **GitHub Actions + `@thunderbirdops/webext-linter`** (chosen). Checks against
   Thunderbird's annotated schemas and ATN review policies.
2. `web-ext lint` / `kewisch/action-web-ext`: rejected, both use Mozilla
   addons-linter with Firefox schemas and report Thunderbird APIs such as
   `addressBooks` as invalid permissions.

## Design

One workflow, `.github/workflows/ci.yml`.

**Job `lint`** — on every `push` and `pull_request`, `permissions: contents: read`.
`npm ci`, set the build version, `npm run pack`, run webext-linter on the built
`.xpi` with `--report-format json`. Exit 1 (errors) marks the check red but the
job still uploads the `.xpi` and the report as a workflow artifact for the
release job. Exit 2 (tool failure) fails hard.

**Job `prerelease`** — `needs: lint`, runs even if lint found errors (but not if
the tool failed), only when:

- push to a branch matching `test/**` or `beta/**`, or
- the head commit message contains `[prerelease]`, or
- `workflow_dispatch`.

`permissions: contents: write`. Deletes and recreates release + tag
`pre-<branch-slug>` (slug: branch name with `/` → `-`, lowercased, unsafe chars
stripped), marked pre-release, not latest, pointing at the pushed commit.
Assets: `directorium.xpi` (constant name → stable URL
`releases/download/pre-<slug>/directorium.xpi`) and the lint report.
Body: branch, commit, version, lint verdict (on errors: "⚠ will not pass ATN
review" plus the error list), install steps (Debug Add-ons → Load Temporary
Add-on…).

**Workflow on `delete`** of a branch: delete `pre-<slug>` release and tag if they
exist.

**Version**: the build's manifest version becomes `<manifest version>.<run_number>`
(e.g. `0.4.2.7`), edited in the runner only, never committed.

**Packaging**: `npm run pack` excludes `.gitignore`, `package.json`,
`package-lock.json`, `docs/`, `.github/` (the linter warned that `.gitignore`
ends up in the `.xpi`).

**Hygiene**: concurrency group per ref with cancel-in-progress; third-party
actions pinned by SHA; linter version pinned in `devDependencies` + lockfile.

## Left to the builder

Exact JSON fields used to summarise the lint report; slug sanitising details;
how the version is injected (small Node script or `jq`).
