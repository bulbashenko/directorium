# CI lint + automatic pre-releases — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Every push/PR is linted with Thunderbird's webext-linter; test branches, `[prerelease]` commits and manual runs get a rolling per-branch GitHub pre-release with the `.xpi`.

**Architecture:** One workflow `.github/workflows/ci.yml` with jobs `build` (version, pack, lint → artifact), `lint` (red check on lint errors), `prerelease` (rolling release), `cleanup` (on branch delete). The logic that deserves tests (version string, branch slug, release notes) lives in a dependency-free Node module `scripts/ci/ci.mjs` with a small CLI, tested with `node:test`.

**Tech Stack:** GitHub Actions, Node 24 (linter requires `>=24.15.0`), `web-ext` 8 (already a devDependency), `@thunderbirdops/webext-linter` 2.8.4, `gh` CLI on the runner.

**Spec:** `docs/superpowers/specs/2026-12-23-ci-prerelease-design.md`

## Global Constraints

- Lint triggers: every `push` to any branch and every `pull_request`.
- Pre-release triggers: push to `test/**` or `beta/**`, head commit message containing `[prerelease]`, or `workflow_dispatch`.
- Lint errors never block the pre-release; linter tool failure (exit 2) does.
- Linter exit codes: `0` clean, `1` error findings, `2` tool failure. Run on the built `.xpi` with `--report-format json`.
- Release tag `pre-<slug>`; asset names exactly `directorium.xpi` and `lint-report.json`; pre-release, never latest; recreated on every run.
- Build version `<manifest version>.<run_number>`, changed only on the runner, never committed.
- `.xpi` excludes `package.json`, `package-lock.json`, `docs/**`, `scripts/**` (hidden files/`.github` are already excluded by web-ext).
- Permissions: `contents: read` everywhere except `prerelease` and `cleanup` (`contents: write`).
- Actions pinned by SHA:
  - `actions/checkout@3d3c42e5aac5ba805825da76410c181273ba90b1 # v7.0.1`
  - `actions/setup-node@8fccf151e3ba8038c300f83b40c8fd1e94f9c5ce # v7.2.0`
  - `actions/upload-artifact@cf430e030ddbb5b0abf93d22962f4752f3646cd9 # v7.0.2`
  - `actions/download-artifact@9000827ccba6bdab643e8b6fd33ac0654aef8333 # v8.0.2`
- CI never pushes commits. Nothing is pushed to `master` directly; work goes through a PR from `ci/prerelease`.

## Review Focus

- Branch names with uppercase, `/`, `@`, spaces-like chars → slug must still be a valid tag; empty slug must fail loudly (tests in Task 1).
- A manifest that already has a 4-part version (`1.2.3.4`) → explicit error, not `1.2.3.4.7` (test in Task 1).
- Findings with `loc: null` / `hint: null` → notes still render without `null` text (test in Task 1).
- A linter crash leaves no or invalid JSON → `build` fails, no release is published (Task 2, step "lint" checks exit 2 before anything reads the report).
- Own-repo PRs would run twice (push + pull_request) → `pull_request` runs only for forks (Task 2 `if`).

---

### Task 1: `scripts/ci/ci.mjs` — version, slug, release notes

**Files:**
- Create: `scripts/ci/ci.mjs`
- Test: `scripts/ci/ci.test.mjs`
- Modify: `package.json` (scripts `test`, `pack`; devDependency)

**Interfaces:**
- Produces (exports of `scripts/ci/ci.mjs`):
  - `buildVersion(base: string, run: string|number): string`
  - `branchSlug(ref: string): string`
  - `releaseNotes(o: {report: object, lintExit: number, branch: string, sha: string, version: string, runUrl: string}): string`
- Produces (CLI, run from repo root):
  - `node scripts/ci/ci.mjs version <run>` → rewrites `manifest.json` `version` in place (2-space JSON + trailing newline), prints the new version.
  - `node scripts/ci/ci.mjs slug <ref>` → prints slug.
  - `node scripts/ci/ci.mjs notes <report.json> <lintExit> <branch> <sha> <version> <runUrl>` → prints markdown.

- [ ] **Step 1: Write failing tests** in `scripts/ci/ci.test.mjs` (`node:test` + `node:assert/strict`):
  - `buildVersion('0.4.2', 7) === '0.4.2.7'`; `buildVersion('1', '12') === '1.12'`
  - `buildVersion('1.2.3.4', 7)` throws `/already has 4 parts/`
  - `buildVersion('0.4.2-beta', 7)` throws `/invalid manifest version/`
  - `buildVersion('0.4.2', '0')`, `('0.4.2', '07')`, `('0.4.2', 'x')` throw `/invalid run number/`
  - `branchSlug('refs/heads/claude/ntlm-experimental') === 'claude-ntlm-experimental'`
  - `branchSlug('test/NTLM_Fix') === 'test-ntlm_fix'`
  - `branchSlug('beta//a@{b}..c') === 'beta-a-b-c'` (runs of disallowed chars and `..` collapse to one `-`; leading/trailing `-`/`.` trimmed)
  - `branchSlug('x'.repeat(100)).length === 60`
  - `branchSlug('refs/heads/@@@')` throws `/empty slug/`
  - `releaseNotes` with report `{summary:{error:0,warning:0}, findings:[]}`, `lintExit:0` contains `✅ Thunderbird webext-linter: no errors` and `Load Temporary Add-on`, the branch, the short sha (7 chars), the version, the run URL.
  - `releaseNotes` with the NTLM report (`summary.error: 1`, finding `{ruleId:'experiment-not-allowed', severity:'error', file:'manifest.json', loc:{line:67}, hint:'the ntlm API is not a published Thunderbird API draft'}`), `lintExit:1` contains `⚠ Will not pass addons.thunderbird.net review` and the line `- \`experiment-not-allowed\` — manifest.json:67 — the ntlm API is not a published Thunderbird API draft`.
  - finding with `loc:null, hint:null` renders as `- \`unused-files\` — .gitignore` and the output never contains `null`.
  - warnings (`summary.warning: 2`, `error: 0`) render `✅ … no errors (2 warnings)`.

- [ ] **Step 2: Run and see them fail**
  Run: `node --test scripts/ci/` — Expected: FAIL (module not found).

- [ ] **Step 3: Implement `scripts/ci/ci.mjs`**
  - Version: base must match `/^\d+(\.\d+){0,3}$/`; run must match `/^[1-9]\d{0,8}$/`.
  - Notes exact copy (markdown):

    ```
    Automatic test build of branch `<branch>` at <sha7>, version <version>.

    <verdict line>
    <error list, one line per error finding, only when lintExit is 1>

    **Install (test build, unsigned):** download `directorium.xpi`, then in Thunderbird open Tools → Developer Tools → Debug Add-ons → Load Temporary Add-on… and pick the file. It is removed when Thunderbird restarts.

    Full linter report: `lint-report.json`. Build log: <runUrl>
    ```
    Verdict lines: clean → `✅ Thunderbird webext-linter: no errors` (+ ` (N warnings)` when N > 0); errors → `⚠ Will not pass addons.thunderbird.net review: N error(s) from Thunderbird webext-linter.`
  - CLI dispatch on `process.argv[2]` guarded by `import.meta.url === pathToFileURL(process.argv[1]).href`; unknown command → stderr usage, exit 2.

- [ ] **Step 4: Tests pass**
  Run: `node --test scripts/ci/` — Expected: all pass.

- [ ] **Step 5: package.json**
  - `"test": "node --test scripts/ci/"`
  - `"pack"`: append `--ignore-files package.json package-lock.json "docs/**" "scripts/**"`
  - `npm i -D -E @thunderbirdops/webext-linter@2.8.4` (exact version, lockfile updated).
  - Leave the existing `lint` script unchanged; the workflow calls `webext-linter` directly.

- [ ] **Step 6: Verify pack + lint locally**
  Run: `npm run pack -- --filename=directorium.xpi && unzip -l dist/directorium.xpi | grep -E 'package|docs/|scripts/'` — Expected: no output.
  Run: `npx webext-linter dist/directorium.xpi --report-format json > /dev/null; echo $?` — Expected: `0`.
  Run: `node scripts/ci/ci.mjs version 7 && git diff --stat manifest.json && git checkout manifest.json` — Expected: prints `0.4.2.7`, one-line diff, then restored.

- [ ] **Step 7: Commit** `scripts/ci/`, `package.json`, `package-lock.json` — "ci: add version/slug/notes helpers and pin Thunderbird linter".

### Task 2: `.github/workflows/ci.yml`

**Files:**
- Create: `.github/workflows/ci.yml`

**Interfaces:**
- Consumes: the CLI from Task 1; `npm run pack`.

- [ ] **Step 1: Write the workflow**
  - `name: CI`; `on: push: {branches: ['**']}`, `pull_request`, `workflow_dispatch`, `delete`.
  - Top-level `permissions: contents: read`; `concurrency: {group: "ci-${{ github.event_name }}-${{ github.ref }}", cancel-in-progress: true}`.
  - **`build`** (`if: github.event_name != 'delete' && (github.event_name != 'pull_request' || github.event.pull_request.head.repo.full_name != github.repository)`), `ubuntu-latest`. Outputs `lint_exit`, `version`, `slug`. Steps: checkout; setup-node `24` with npm cache; `npm ci`; `npm test`; `version` = `node scripts/ci/ci.mjs version ${{ github.run_number }}`; `slug` = `node scripts/ci/ci.mjs slug "$GITHUB_HEAD_REF$GITHUB_REF_NAME"` (via env, never inline `${{ }}` in `run`); `npm run pack -- --filename=directorium.xpi`; lint step runs `npx --no-install webext-linter dist/directorium.xpi --report-format json > dist/lint-report.json` capturing the exit code with `set +e`, fails the step on `2` (and on any code other than 0/1), writes `lint_exit` to `$GITHUB_OUTPUT`, prints `jq .summary`; notes step writes `dist/notes.md` via `ci.mjs notes` with runUrl `$GITHUB_SERVER_URL/$GITHUB_REPOSITORY/actions/runs/$GITHUB_RUN_ID`; upload-artifact `name: build`, paths `dist/directorium.xpi`, `dist/lint-report.json`, `dist/notes.md`, `if-no-files-found: error`.
  - **`lint`** (`needs: build`): prints the error findings from the outputs/artifact summary and `exit 1` when `needs.build.outputs.lint_exit == '1'`. This is the red check.
  - **`prerelease`** (`needs: build`, `permissions: contents: write`), `if:` `github.event_name == 'workflow_dispatch' || (github.event_name == 'push' && (startsWith(github.ref, 'refs/heads/test/') || startsWith(github.ref, 'refs/heads/beta/') || contains(github.event.head_commit.message, '[prerelease]')))`. Steps: download-artifact `build` to `dist/`; with `GH_TOKEN: ${{ github.token }}`, `GH_REPO: ${{ github.repository }}`: `gh release delete "pre-$SLUG" --cleanup-tag --yes || true`, then `gh release create "pre-$SLUG" dist/directorium.xpi dist/lint-report.json --prerelease --latest=false --target "$GITHUB_SHA" --title "Test build: $BRANCH ($VERSION)" --notes-file dist/notes.md`. Write the release URL to `$GITHUB_STEP_SUMMARY`.
  - **`cleanup`** (`if: github.event_name == 'delete' && github.event.ref_type == 'branch'`, `permissions: contents: write`): checkout; `slug` from `github.event.ref` via env; `gh release delete "pre-$SLUG" --cleanup-tag --yes || true`.

- [ ] **Step 2: Static check**
  Download the actionlint release binary into the session scratchpad and run it on `.github/workflows/ci.yml` — Expected: no findings (it runs shellcheck too if present; without it, no shell findings).

- [ ] **Step 3: Commit** — "ci: lint every push and publish rolling pre-releases".

### Task 3: Verify on GitHub

- [ ] **Step 1:** Push `ci/prerelease` over HTTPS (`gh` credential helper, no remote/config change), open a PR to `master` with `Refs #1`. Expected: `build` and `lint` green; `prerelease` skipped.
- [ ] **Step 2:** Push an empty commit `ci: test pre-release [prerelease]`. Expected: release `pre-ci-prerelease` exists, pre-release, not latest, assets `directorium.xpi` and `lint-report.json`; downloaded `.xpi` has `manifest.json` version `0.4.2.<run>`.
- [ ] **Step 3:** Push another `[prerelease]` commit. Expected: still exactly one `pre-ci-prerelease` release, pointing at the new commit.
- [ ] **Step 4:** Delete the test release and tag by hand (`gh release delete pre-ci-prerelease --cleanup-tag --yes`). The `cleanup` job can only be exercised after merge (GitHub runs `delete` workflows from the default branch).
