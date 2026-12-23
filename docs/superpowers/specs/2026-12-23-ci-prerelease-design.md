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

**Job `build`** — on every `push` and on `pull_request` from forks (own-repo
PRs are already covered by the push run), `permissions: contents: read`.
`npm ci`, set the build version, `npm run pack`, run webext-linter on the built
`.xpi` with `--report-format json`. Exit 2 (tool failure) fails the job; exit 0
or 1 is recorded as an output and the `.xpi`, report and release notes are
uploaded as a workflow artifact.

**Job `lint`** — `needs: build`; fails (red check) when the linter found errors.

**Job `prerelease`** — `needs: build`, so it runs whether or not the linter
found errors (but not if the tool failed), only when:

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

**Packaging**: `npm run pack` excludes `package.json`, `package-lock.json`,
`docs/` and `scripts/` (repo tooling, not add-on code). Hidden files such as
`.gitignore` and `.github/` are already excluded by web-ext; the `unused-files`
warning about `.gitignore` appears only when the linter is run on the source
folder, the built `.xpi` of `master` lints clean (0 findings).

**Hygiene**: concurrency group per ref with cancel-in-progress; third-party
actions pinned by SHA; linter version pinned in `devDependencies` + lockfile.

## Left to the builder

Exact JSON fields used to summarise the lint report; slug sanitising details;
how the version is injected (small Node script or `jq`).
