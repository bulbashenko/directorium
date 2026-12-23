import { test } from 'node:test';
import assert from 'node:assert/strict';
import { buildVersion, branchSlug, releaseNotes, setManifestVersion } from './ci.mjs';

test('buildVersion appends the run number', () => {
  assert.equal(buildVersion('0.4.2', 7), '0.4.2.7');
  assert.equal(buildVersion('1', '12'), '1.12');
});

test('buildVersion refuses a version that already has 4 parts', () => {
  assert.throws(() => buildVersion('1.2.3.4', 7), /already has 4 parts/);
});

test('buildVersion refuses a non-numeric manifest version', () => {
  assert.throws(() => buildVersion('0.4.2-beta', 7), /invalid manifest version/);
});

test('buildVersion refuses bad run numbers', () => {
  for (const run of ['0', '07', 'x']) {
    assert.throws(() => buildVersion('0.4.2', run), /invalid run number/);
  }
});

test('setManifestVersion changes only the version line', () => {
  const text = '{\n  "manifest_version": 3,\n  "version": "0.4.2",\n  "scripts": ["a.js"]\n}\n';
  assert.equal(
    setManifestVersion(text, '0.4.2.7'),
    '{\n  "manifest_version": 3,\n  "version": "0.4.2.7",\n  "scripts": ["a.js"]\n}\n',
  );
});

test('setManifestVersion refuses a manifest without a version', () => {
  assert.throws(() => setManifestVersion('{"name": "x"}', '1.1'), /no "version"/);
});

test('branchSlug strips refs/heads and replaces slashes', () => {
  assert.equal(branchSlug('refs/heads/claude/ntlm-experimental'), 'claude-ntlm-experimental');
});

test('branchSlug lowercases and keeps underscores', () => {
  assert.equal(branchSlug('test/NTLM_Fix'), 'test-ntlm_fix');
});

test('branchSlug collapses disallowed runs and ".." into one dash', () => {
  assert.equal(branchSlug('beta//a@{b}..c'), 'beta-a-b-c');
});

test('branchSlug caps length at 60', () => {
  assert.equal(branchSlug('x'.repeat(100)).length, 60);
});

test('branchSlug falls back to a stable hash for names with no ASCII letters', () => {
  const a = branchSlug('тест/фикс');
  assert.match(a, /^b-[0-9a-f]{8}$/);
  assert.equal(branchSlug('refs/heads/тест/фикс'), a);
  assert.notEqual(branchSlug('фича'), a);
});

const base = {
  branch: 'claude/ntlm-experimental',
  sha: '0123456789abcdef0123456789abcdef01234567',
  version: '0.4.2.7',
  runUrl: 'https://github.com/o/r/actions/runs/42',
};

test('releaseNotes for a clean lint', () => {
  const notes = releaseNotes({ ...base, lintExit: 0, report: { summary: { error: 0, warning: 0 }, findings: [] } });
  assert.match(notes, /✅ Thunderbird webext-linter: no errors\n/);
  assert.match(notes, /Load Temporary Add-on/);
  assert.match(notes, /`claude\/ntlm-experimental`/);
  assert.match(notes, / 0123456,/);
  assert.doesNotMatch(notes, /0123456789/);
  assert.match(notes, /0\.4\.2\.7/);
  assert.match(notes, /https:\/\/github\.com\/o\/r\/actions\/runs\/42/);
});

test('releaseNotes for lint errors lists each error', () => {
  const report = {
    summary: { error: 1, warning: 0 },
    findings: [{
      ruleId: 'experiment-not-allowed', severity: 'error', file: 'manifest.json',
      loc: { line: 67 }, hint: 'the ntlm API is not a published Thunderbird API draft',
    }],
  };
  const notes = releaseNotes({ ...base, lintExit: 1, report });
  assert.match(notes, /⚠ Will not pass addons\.thunderbird\.net review: 1 error\(s\) from Thunderbird webext-linter\./);
  assert.ok(notes.includes('- `experiment-not-allowed` — manifest.json:67 — the ntlm API is not a published Thunderbird API draft'));
});

test('releaseNotes renders findings without loc or hint', () => {
  const report = {
    summary: { error: 1, warning: 0 },
    findings: [{ ruleId: 'unused-files', severity: 'error', file: '.gitignore', loc: null, hint: null }],
  };
  const notes = releaseNotes({ ...base, lintExit: 1, report });
  assert.ok(notes.includes('- `unused-files` — .gitignore\n'));
  assert.doesNotMatch(notes, /null/);
});

test('releaseNotes lists only error findings', () => {
  const report = {
    summary: { error: 1, warning: 1 },
    findings: [
      { ruleId: 'a-warning', severity: 'warning', file: 'x.js', loc: null, hint: null },
      { ruleId: 'an-error', severity: 'error', file: 'y.js', loc: null, hint: null },
    ],
  };
  const notes = releaseNotes({ ...base, lintExit: 1, report });
  assert.doesNotMatch(notes, /a-warning/);
  assert.match(notes, /an-error/);
});

test('releaseNotes counts warnings on a clean lint', () => {
  const notes = releaseNotes({ ...base, lintExit: 0, report: { summary: { error: 0, warning: 2 }, findings: [] } });
  assert.match(notes, /✅ Thunderbird webext-linter: no errors \(2 warnings\)/);
});

test('releaseNotes flags held findings even when the linter exits 0', () => {
  const report = {
    summary: { error: 0, hold: 1, warning: 0 },
    findings: [{ ruleId: 'needs-review', severity: 'hold', file: 'src/x.js', loc: null, hint: 'remote code' }],
  };
  const notes = releaseNotes({ ...base, lintExit: 0, report });
  assert.doesNotMatch(notes, /✅/);
  assert.match(notes, /⏸ addons\.thunderbird\.net review would be put on hold: 1 finding\(s\) from Thunderbird webext-linter\./);
  assert.ok(notes.includes('- `needs-review` — src/x.js — remote code'));
});
