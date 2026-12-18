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
    pkg.publishConfig?.access === 'public',
    `packages/${pkgDir}/package.json missing publishConfig.access = "public".`,
  );
  assertGate(
    Boolean(pkg.repository?.url && pkg.repository?.directory === `packages/${pkgDir}`),
    `packages/${pkgDir}/package.json missing canonical repository.directory.`,
  );
}
console.log('[gate] Four-layer dependency whitelist & package metadata: OK');

// 4. @re-ppt-master/mcp-server strictly 5 meta-tools (module + real stdio check)
const mcpMod = await import(pathToFileURL(join(ROOT_DIR, 'packages/mcp-server/dist/index.js')).href);
assertGate(
  mcpMod.MCP_META_TOOLS.length === 5,
  `MCP_META_TOOLS must have strictly 5 tools; got ${mcpMod.MCP_META_TOOLS.length}.`,
);
const mcpBin = join(ROOT_DIR, 'packages/mcp-server/dist/bin.js');
const cliBin = join(ROOT_DIR, 'packages/cli/dist/bin.js');
assertGate((statSync(cliBin).mode & 0o111) !== 0, 'packages/cli/dist/bin.js is not executable.');
assertGate((statSync(mcpBin).mode & 0o111) !== 0, 'packages/mcp-server/dist/bin.js is not executable.');

const stdioOut = execFileSync(process.execPath, [mcpBin], {
  input:
    JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'initialize', params: {} }) +
    '\n' +
    JSON.stringify({ jsonrpc: '2.0', id: 2, method: 'tools/list' }) +
    '\n',
  encoding: 'utf8',
  env: {
    ...process.env,
    REPPT_PYTHON_BIN: '/nonexistent/python-disabled',
    REPPT_UPSTREAM_DIR: '/nonexistent/upstream-disabled',
  },
});
const stdioLines = stdioOut.trim().split('\n').map((l) => JSON.parse(l));
const toolsCount = stdioLines[1]?.result?.tools?.length ?? 0;
assertGate(toolsCount === 5, `MCP stdio tools/list must return 5 tools; got ${toolsCount}.`);
console.log(`[gate] MCP Server strict meta-tools: ${toolsCount} (executable bins OK)`);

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

// 7. npm pack --dry-run across all 8 packages
for (const pkgDir of Object.keys(ALLOWED_WORKSPACE_DEPS)) {
  const cwd = join(ROOT_DIR, 'packages', pkgDir);
  const rawJson = execFileSync('npm', ['pack', '--dry-run', '--json'], {
    cwd,
    encoding: 'utf8',
  });
  const parsed = JSON.parse(rawJson);
  const info = Array.isArray(parsed) ? parsed[0] : parsed;
  const files = (info?.files ?? []).map((f) => f.path);
  assertGate(
    files.some((p) => p === 'dist/index.js'),
    `npm pack --dry-run for packages/${pkgDir} missing dist/index.js`,
  );
  assertGate(
    files.includes('LICENSE'),
    `npm pack --dry-run for packages/${pkgDir} missing LICENSE`,
  );
  assertGate(
    files.includes('NOTICE'),
    `npm pack --dry-run for packages/${pkgDir} missing NOTICE`,
  );
  if (pkgDir === 'compiler-svg') {
    assertGate(
      files.some((p) => p === 'assets/templates/brands/brands_index.json'),
      'npm pack --dry-run for packages/compiler-svg missing bundled assets/templates/brands/brands_index.json',
    );
  }
  if (pkgDir === 'cli' || pkgDir === 'mcp-server') {
    assertGate(
      files.some((p) => p === 'dist/bin.js'),
      `npm pack --dry-run for packages/${pkgDir} missing dist/bin.js`,
    );
  }
  console.log(
    `[gate] npm pack --dry-run @re-ppt-master/${pkgDir}: ${files.length} files (${Math.round((info?.size ?? 0) / 1024)} KB gzip)`,
  );
}

// 8. Optional WASM peerDependencies & release/render workflow gates
const compilerPkg = readJson('packages/compiler-svg/package.json');
for (const wasmPkg of ['pathkit-wasm', 'harfbuzzjs']) {
  assertGate(
    !Object.prototype.hasOwnProperty.call(compilerPkg.dependencies ?? {}, wasmPkg),
    `packages/compiler-svg/package.json must NOT list optional ${wasmPkg} in dependencies.`,
  );
  assertGate(
    Boolean(compilerPkg.peerDependencies?.[wasmPkg]),
    `packages/compiler-svg/package.json missing peerDependencies["${wasmPkg}"].`,
  );
  assertGate(
    compilerPkg.peerDependenciesMeta?.[wasmPkg]?.optional === true,
    `packages/compiler-svg/package.json must mark peerDependenciesMeta["${wasmPkg}"].optional = true.`,
  );
}
for (const relFile of [
  '.github/workflows/ci.yml',
  '.github/workflows/release.yml',
  'scripts/verify-libreoffice-render.mjs',
]) {
  assertGate(existsSync(join(ROOT_DIR, relFile)), `Missing required CI/release file: ${relFile}`);
}
const renderScriptPath = join(ROOT_DIR, 'scripts/verify-libreoffice-render.mjs');
if (existsSync(renderScriptPath)) {
  assertGate(
    (statSync(renderScriptPath).mode & 0o111) !== 0,
    'scripts/verify-libreoffice-render.mjs is not executable.',
  );
}
console.log('[gate] Optional WASM peerDependencies & CI/release workflows: OK');

if (failures.length > 0) {
  console.error('\nCI release gates FAILED:');
  for (const f of failures) {
    console.error(`  - ${f}`);
  }
  process.exit(1);
}

console.log('\nAll CI architecture & packaging gates PASSED.');
