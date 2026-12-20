#!/usr/bin/env node
import { execFileSync } from 'node:child_process';
import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ROOT_DIR = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const failures = [];

function assertGate(condition, message) {
  if (!condition) {
    failures.push(message);
  }
}

function readJson(relPath) {
  return JSON.parse(readFileSync(join(ROOT_DIR, relPath), 'utf8'));
}

function githubSlug(heading) {
  const cleaned = heading
    .replace(/\[([^\]]+)\]\([^)]+\)/g, '$1')
    .replace(/[`*_~]/g, '')
    .trim()
    .toLowerCase()
    .replace(/[^\p{L}\p{N}\s-]/gu, '')
    .replace(/ /g, '-');
  return cleaned;
}

function extractMarkdownAnchors(markdownText) {
  const anchors = new Set();
  const counts = new Map();
  let inCodeFence = false;
  for (const line of markdownText.split(/\r?\n/)) {
    if (/^\s*```/.test(line)) {
      inCodeFence = !inCodeFence;
      continue;
    }
    if (inCodeFence) continue;
    const m = /^#{1,6}\s+(.+?)\s*$/.exec(line);
    if (!m?.[1]) continue;
    const base = githubSlug(m[1]);
    const n = counts.get(base) ?? 0;
    counts.set(base, n + 1);
    anchors.add(n === 0 ? base : `${base}-${n}`);
  }
  return anchors;
}

// 1. SKILL.md <= 120 lines
const skillPath = join(ROOT_DIR, 'skills/re-ppt-master/SKILL.md');
const skillLines = readFileSync(skillPath, 'utf8').trimEnd().split(/\r?\n/).length;
assertGate(
  skillLines <= 120,
  `SKILL.md exceeds 120 lines: got ${skillLines} lines.`,
);
console.log(`[gate] SKILL.md lines: ${skillLines} / 120`);

// 2. @re-ppt-master/script-api zero external or Node dependencies
const scriptApiPkg = readJson('packages/script-api/package.json');
const scriptApiDeps = Object.keys(scriptApiPkg.dependencies ?? {});
assertGate(
  scriptApiDeps.length === 0,
  `@re-ppt-master/script-api must have zero dependencies; found: ${scriptApiDeps.join(', ')}`,
);
const scriptApiSrcDir = join(ROOT_DIR, 'packages/script-api/src');
for (const entry of readdirSync(scriptApiSrcDir)) {
  if (!entry.endsWith('.ts')) continue;
  const content = readFileSync(join(scriptApiSrcDir, entry), 'utf8');
  assertGate(
    !/from\s+['"]node:/.test(content),
    `packages/script-api/src/${entry} must not import node:* modules.`,
  );
}
console.log('[gate] @re-ppt-master/script-api zero dependencies: OK');

// 3. Four-layer unidirectional workspace dependency boundaries
const ALLOWED_WORKSPACE_DEPS = {
  'script-api': [],
  slidetree: ['@re-ppt-master/script-api'],
  'adapter-ooxml': ['@re-ppt-master/script-api', '@re-ppt-master/slidetree'],
  'compiler-svg': ['@re-ppt-master/script-api', '@re-ppt-master/adapter-ooxml'],
  'doc-index': ['@re-ppt-master/script-api'],
  runtime: [
    '@re-ppt-master/script-api',
    '@re-ppt-master/adapter-ooxml',
    '@re-ppt-master/compiler-svg',
    '@re-ppt-master/slidetree',
  ],
  cli: ['@re-ppt-master/doc-index', '@re-ppt-master/runtime', '@re-ppt-master/slidetree'],
  'mcp-server': ['@re-ppt-master/doc-index', '@re-ppt-master/runtime', '@re-ppt-master/slidetree'],
};

const rootPkg = readJson('package.json');
const expectedVersion = rootPkg.version;
assertGate(Boolean(expectedVersion), 'Root package.json missing version.');

for (const [pkgDir, allowed] of Object.entries(ALLOWED_WORKSPACE_DEPS)) {
  const pkg = readJson(`packages/${pkgDir}/package.json`);
  const wsDeps = Object.keys(pkg.dependencies ?? {}).filter((d) => d.startsWith('@re-ppt-master/'));
  for (const dep of wsDeps) {
    assertGate(
      allowed.includes(dep),
      `Layer violation in packages/${pkgDir}: disallowed workspace dependency "${dep}".`,
    );
  }
  assertGate(
    pkg.version === expectedVersion,
    `packages/${pkgDir}/package.json version "${pkg.version}" !== root "${expectedVersion}".`,
  );
  assertGate(
    Boolean(pkg.repository?.url && pkg.repository?.directory === `packages/${pkgDir}`),
    `packages/${pkgDir}/package.json missing canonical repository.directory.`,
  );
}
console.log('[gate] Four-layer dependency whitelist & package metadata: OK');

// 4. @re-ppt-master/mcp-server strictly 5 meta-tools (module + real stdio + bootstrap-run check)
const mcpMod = await import(pathToFileURL(join(ROOT_DIR, 'packages/mcp-server/dist/index.js')).href);
assertGate(
  mcpMod.MCP_META_TOOLS.length === 5,
  `MCP_META_TOOLS must have strictly 5 tools; got ${mcpMod.MCP_META_TOOLS.length}.`,
);
const mcpBin = join(ROOT_DIR, 'packages/mcp-server/dist/bin.js');
const cliBin = join(ROOT_DIR, 'packages/cli/dist/bin.js');
const bootstrapBin = join(ROOT_DIR, 'scripts/bootstrap-run.mjs');
const skillCliBin = join(ROOT_DIR, 'skills/re-ppt-master/scripts/re-ppt.mjs');
for (const [label, binPath] of [
  ['packages/cli/dist/bin.js', cliBin],
  ['packages/mcp-server/dist/bin.js', mcpBin],
  ['scripts/bootstrap-run.mjs', bootstrapBin],
  ['skills/re-ppt-master/scripts/re-ppt.mjs', skillCliBin],
]) {
  assertGate(existsSync(binPath) && (statSync(binPath).mode & 0o111) !== 0, `${label} is missing or not executable.`);
}

const mcpHandshakeInput =
  JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'initialize', params: {} }) +
  '\n' +
  JSON.stringify({ jsonrpc: '2.0', id: 2, method: 'tools/list' }) +
  '\n';

const zeroPythonEnv = {
  ...process.env,
  REPPT_PYTHON_BIN: '/nonexistent/python-disabled',
  REPPT_UPSTREAM_DIR: '/nonexistent/upstream-disabled',
};

const stdioOut = execFileSync(process.execPath, [bootstrapBin, 'mcp'], {
  input: mcpHandshakeInput,
  encoding: 'utf8',
  env: zeroPythonEnv,
});
const stdioLines = stdioOut.trim().split('\n').map((l) => JSON.parse(l));
const toolsCount = stdioLines[1]?.result?.tools?.length ?? 0;
assertGate(toolsCount === 5, `MCP stdio (via bootstrap-run.mjs) tools/list must return 5 tools; got ${toolsCount}.`);

const cliVer = execFileSync(process.execPath, [skillCliBin, '--version'], {
  encoding: 'utf8',
  env: zeroPythonEnv,
}).trim();
assertGate(cliVer === `re-ppt ${expectedVersion}`, `Skill CLI --version returned "${cliVer}", expected "re-ppt ${expectedVersion}".`);
console.log(`[gate] MCP Server strict meta-tools: ${toolsCount} via bootstrap-run.mjs (CLI ${cliVer} OK)`);

// 5. @re-ppt-master/doc-index AST freshness against packages/script-api/src
const docMod = await import(pathToFileURL(join(ROOT_DIR, 'packages/doc-index/dist/index.js')).href);
const freshness = docMod.verifyCatalogFreshness(scriptApiSrcDir);
assertGate(
  freshness.fresh === true,
  `doc-index AST catalog is stale: ${freshness.diffSummary ?? 'mismatch'}`,
);
console.log('[gate] doc-index AST freshness: OK');

// 6. Zero hardcoded local user paths in packages/*/dist
function checkNoHardcodedPaths(dir) {
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = join(dir, entry.name);
    if (entry.isDirectory()) {
      checkNoHardcodedPaths(full);
    } else if (entry.name.endsWith('.js') || entry.name.endsWith('.d.ts')) {
      const text = readFileSync(full, 'utf8');
      assertGate(
        !/\/Users\/razwu\b/.test(text),
        `Hardcoded local path found in build artifact: ${full}`,
      );
    }
  }
}
for (const pkgDir of Object.keys(ALLOWED_WORKSPACE_DEPS)) {
  checkNoHardcodedPaths(join(ROOT_DIR, 'packages', pkgDir, 'dist'));
}
console.log('[gate] Zero hardcoded local paths in dist/: OK');

// 7. Multi-platform Agent plugin manifests & visual assets (zero-npm GitHub distribution)
const pluginManifestChecks = [
  ['plugin.json', (j) => j.version],
  ['.claude-plugin/plugin.json', (j) => j.version],
  ['.claude-plugin/marketplace.json', (j) => j.plugins?.[0]?.version],
  ['.codex-plugin/plugin.json', (j) => j.version],
  ['.cursor-plugin/plugin.json', (j) => j.version],
];
for (const [relPath, getVer] of pluginManifestChecks) {
  const full = join(ROOT_DIR, relPath);
  assertGate(existsSync(full), `Missing plugin manifest: ${relPath}`);
  if (existsSync(full)) {
    const parsed = readJson(relPath);
    assertGate(
      getVer(parsed) === expectedVersion,
      `${relPath} version "${getVer(parsed)}" !== root "${expectedVersion}".`,
    );
  }
}
const requiredPluginFiles = [
  'mcp_config.json',
  '.mcp.json',
  '.codex-plugin/mcp.json',
  '.agents/plugins/marketplace.json',
  '.cursor-plugin/mcp.json',
  '.cursor-plugin/marketplace.json',
  'cordis.patch.yml',
  'locale/zh.json',
  'locale/en.json',
  'assets/logo.svg',
  'docs/assets/architecture_zh.svg',
  'docs/assets/architecture_en.svg',
  'CHANGELOG.md',
  'README_EN.md',
];
for (const relPath of requiredPluginFiles) {
  const full = join(ROOT_DIR, relPath);
  assertGate(existsSync(full), `Missing required plugin/distribution file: ${relPath}`);
  if (existsSync(full) && relPath.endsWith('.json')) {
    readJson(relPath); // throws if malformed JSON
  }
}
assertGate(
  existsSync(join(ROOT_DIR, 'packages/compiler-svg/assets/templates/brands/brands_index.json')),
  'Missing synced templates in packages/compiler-svg/assets/templates/brands/brands_index.json',
);
console.log(`[gate] Multi-platform plugin manifests (v${expectedVersion}) & SVG assets: OK`);

// 8. Optional WASM peerDependencies, CI/Release workflows & Markdown link/anchor integrity
const compilerSvgPkg = readJson('packages/compiler-svg/package.json');
for (const optionalWasmPkg of ['pathkit-wasm', 'harfbuzzjs']) {
  assertGate(
    Boolean(compilerSvgPkg.peerDependencies?.[optionalWasmPkg]),
    `packages/compiler-svg/package.json missing peerDependencies["${optionalWasmPkg}"].`,
  );
  assertGate(
    compilerSvgPkg.peerDependenciesMeta?.[optionalWasmPkg]?.optional === true,
    `packages/compiler-svg/package.json missing peerDependenciesMeta["${optionalWasmPkg}"].optional = true.`,
  );
  assertGate(
    !(optionalWasmPkg in (compilerSvgPkg.dependencies ?? {})),
    `packages/compiler-svg/package.json must not list "${optionalWasmPkg}" in dependencies (keep pure-TS zero-WASM default).`,
  );
}
for (const workflowFile of ['.github/workflows/ci.yml', '.github/workflows/release.yml']) {
  assertGate(existsSync(join(ROOT_DIR, workflowFile)), `Missing required workflow file: ${workflowFile}`);
}
const loVerifyScript = join(ROOT_DIR, 'scripts/verify-libreoffice-render.mjs');
assertGate(
  existsSync(loVerifyScript) && (statSync(loVerifyScript).mode & 0o111) !== 0,
  'scripts/verify-libreoffice-render.mjs must exist and be executable.',
);

const mdFilesToValidate = [
  'README.md',
  'README_EN.md',
  'CHANGELOG.md',
  'docs/agent-integration.md',
  'docs/architecture.md',
  'docs/development-rules-and-roadmap.md',
];
const anchorCache = new Map();
const linkRe = /(?:!?\[[^\]]*\]\(([^)]+)\)|(?:href|src)="([^"]+)")/g;
for (const relMd of mdFilesToValidate) {
  const fullMd = join(ROOT_DIR, relMd);
  assertGate(existsSync(fullMd), `Missing markdown doc: ${relMd}`);
  if (!existsSync(fullMd)) continue;
  const text = readFileSync(fullMd, 'utf8');
  anchorCache.set(fullMd, extractMarkdownAnchors(text));
}
for (const relMd of mdFilesToValidate) {
  const fullMd = join(ROOT_DIR, relMd);
  if (!existsSync(fullMd)) continue;
  const text = readFileSync(fullMd, 'utf8');
  let inCodeFence = false;
  for (const line of text.split(/\r?\n/)) {
    if (/^\s*```/.test(line)) {
      inCodeFence = !inCodeFence;
      continue;
    }
    if (inCodeFence) continue;
    for (const match of line.matchAll(linkRe)) {
      const rawTarget = (match[1] ?? match[2] ?? '').trim().split(/\s+/)[0] ?? '';
      if (!rawTarget || /^(https?:|mailto:|#?$)/.test(rawTarget)) continue;
      const hashIdx = rawTarget.indexOf('#');
      const relTarget = hashIdx >= 0 ? rawTarget.slice(0, hashIdx) : rawTarget;
      const fragment = hashIdx >= 0 ? rawTarget.slice(hashIdx + 1) : '';
      const targetPath = relTarget ? resolve(dirname(fullMd), relTarget) : fullMd;
      if (relTarget && !existsSync(targetPath)) {
        assertGate(false, `Broken relative link in ${relMd}: ${rawTarget}`);
        continue;
      }
      if (fragment && targetPath.endsWith('.md')) {
        let anchors = anchorCache.get(targetPath);
        if (!anchors) {
          anchors = extractMarkdownAnchors(readFileSync(targetPath, 'utf8'));
          anchorCache.set(targetPath, anchors);
        }
        assertGate(
          anchors.has(fragment),
          `Broken anchor in ${relMd}: ${rawTarget} (available: ${[...anchors].join(', ')})`,
        );
      }
    }
  }
}
console.log('[gate] Optional WASM peerDeps, CI/Release workflows & Markdown links/anchors: OK');

if (failures.length > 0) {
  console.error('\nCI release gates FAILED:');
  for (const f of failures) {
    console.error(`  - ${f}`);
  }
  process.exit(1);
}

console.log('\nAll CI architecture, plugin manifest & doc gates PASSED.');
