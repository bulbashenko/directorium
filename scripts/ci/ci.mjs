// Helpers for .github/workflows/ci.yml: build version, release tag slug and
// pre-release notes. No dependencies; tested by ci.test.mjs (npm test).
import { readFileSync, writeFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';

export function buildVersion(base, run) {
  if (!/^\d+(\.\d+){0,3}$/.test(base)) {
    throw new Error(`invalid manifest version: ${base}`);
  }
  if (base.split('.').length === 4) {
    throw new Error(`manifest version ${base} already has 4 parts`);
  }
  if (!/^[1-9]\d{0,8}$/.test(String(run))) {
    throw new Error(`invalid run number: ${run}`);
  }
  return `${base}.${run}`;
}

// Rewrites only the top-level "version" value, keeping the file's formatting.
export function setManifestVersion(text, version) {
  const re = /^(\s*"version"\s*:\s*")[^"]*(")/m;
  if (!re.test(text)) throw new Error('manifest has no "version" field');
  return text.replace(re, `$1${version}$2`);
}

export function branchSlug(ref) {
  const slug = ref
    .replace(/^refs\/heads\//, '')
    .toLowerCase()
    .replace(/\.{2,}/g, '-')
    .replace(/[^a-z0-9._-]+/g, '-')
    .replace(/-{2,}/g, '-')
    .slice(0, 60)
    .replace(/^[-.]+|[-.]+$/g, '');
  if (!slug) throw new Error(`empty slug for ref: ${ref}`);
  return slug;
}

function findingLine(f) {
  let where = f.file ?? '';
  if (f.loc?.line) where += `:${f.loc.line}`;
  const parts = [`\`${f.ruleId}\``, where, f.hint].filter(Boolean);
  return `- ${parts.join(' — ')}`;
}

export function releaseNotes({ report, lintExit, branch, sha, version, runUrl }) {
  const { error = 0, warning = 0 } = report.summary ?? {};
  let verdict;
  if (lintExit === 1) {
    const errors = (report.findings ?? []).filter((f) => f.severity === 'error');
    verdict = `⚠ Will not pass addons.thunderbird.net review: ${error} error(s) from Thunderbird webext-linter.\n\n`
      + errors.map(findingLine).join('\n');
  } else {
    verdict = `✅ Thunderbird webext-linter: no errors${warning > 0 ? ` (${warning} warnings)` : ''}`;
  }
  return `Automatic test build of branch \`${branch}\` at ${sha.slice(0, 7)}, version ${version}.

${verdict}

**Install (test build, unsigned):** download \`directorium.xpi\`, then in Thunderbird open Tools → Developer Tools → Debug Add-ons → Load Temporary Add-on… and pick the file. It is removed when Thunderbird restarts.

Full linter report: \`lint-report.json\`. Build log: ${runUrl}
`;
}

function main([cmd, ...args]) {
  switch (cmd) {
    case 'version': {
      const text = readFileSync('manifest.json', 'utf8');
      const version = buildVersion(JSON.parse(text).version, args[0]);
      writeFileSync('manifest.json', setManifestVersion(text, version));
      return version;
    }
    case 'slug':
      return branchSlug(args[0] ?? '');
    case 'notes': {
      const [reportPath, lintExit, branch, sha, version, runUrl] = args;
      const report = JSON.parse(readFileSync(reportPath, 'utf8'));
      return releaseNotes({ report, lintExit: Number(lintExit), branch, sha, version, runUrl });
    }
    default:
      process.stderr.write('usage: ci.mjs version <run> | slug <ref> | notes <report.json> <lintExit> <branch> <sha> <version> <runUrl>\n');
      process.exit(2);
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  process.stdout.write(`${main(process.argv.slice(2))}\n`);
}
