#!/usr/bin/env node
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, realpathSync, rmSync, statSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ROOT_DIR = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const LOCK_STALE_MS = 5 * 60 * 1000;
const LOCK_WAIT_TIMEOUT_MS = 3 * 60 * 1000;
const SLEEP_BUF = new Int32Array(new SharedArrayBuffer(4));

function sleepMs(ms) {
  Atomics.wait(SLEEP_BUF, 0, 0, ms);
}

function getTargetBin(mode) {
  if (mode === 'mcp') {
    return join(ROOT_DIR, 'packages', 'mcp-server', 'dist', 'bin.js');
  }
  if (mode === 'cli') {
    return join(ROOT_DIR, 'packages', 'cli', 'dist', 'bin.js');
  }
  throw new Error(`Unknown entry mode "${mode}". Expected "mcp" or "cli".`);
}

function isBuiltReady(mode) {
  return (
    existsSync(join(ROOT_DIR, 'node_modules')) &&
    existsSync(getTargetBin(mode)) &&
    existsSync(
      join(ROOT_DIR, 'packages', 'compiler-svg', 'assets', 'templates', 'brands', 'brands_index.json'),
    )
  );
}

function resolvePnpmCommand() {
  const win = process.platform === 'win32';
  const candidates = [
    { cmd: 'pnpm', prefix: [] },
    { cmd: 'corepack', prefix: ['pnpm'] },
    { cmd: 'npx', prefix: ['-y', 'pnpm@10'] },
  ];
  for (const candidate of candidates) {
    const res = spawnSync(candidate.cmd, [...candidate.prefix, '--version'], {
      cwd: ROOT_DIR,
      stdio: 'ignore',
      shell: win,
    });
    if (res.status === 0) {
      return candidate;
    }
  }
  throw new Error(
    'Unable to locate pnpm (tried pnpm, corepack pnpm, npx pnpm@10). Install pnpm or Node.js >= 20 with corepack enabled.',
  );
}

function acquireBootstrapLock() {
  const hash = createHash('sha256').update(ROOT_DIR).digest('hex').slice(0, 12);
  const lockDir = join(tmpdir(), `re-ppt-master-bootstrap-${hash}.lock`);
  const deadline = Date.now() + LOCK_WAIT_TIMEOUT_MS;

  while (true) {
    try {
      mkdirSync(lockDir);
      return lockDir;
    } catch (err) {
      if (err && typeof err === 'object' && 'code' in err && err.code !== 'EEXIST') {
        throw err;
      }
      try {
        const ageMs = Date.now() - statSync(lockDir).mtimeMs;
        if (ageMs > LOCK_STALE_MS) {
          rmSync(lockDir, { recursive: true, force: true });
          continue;
        }
      } catch {
        continue;
      }
      if (Date.now() >= deadline) {
        throw new Error(`Timed out waiting for bootstrap lock: ${lockDir}`);
      }
      sleepMs(200);
    }
  }
}

function ensureBuilt(mode) {
  if (isBuiltReady(mode)) return;

  const lockDir = acquireBootstrapLock();
  try {
    if (isBuiltReady(mode)) return;
    process.stderr.write('[re-ppt-master] First-run setup: installing workspace dependencies and building dist/...\n');
    const pnpm = resolvePnpmCommand();
    const win = process.platform === 'win32';

    const install = spawnSync(pnpm.cmd, [...pnpm.prefix, 'install', '--frozen-lockfile'], {
      cwd: ROOT_DIR,
      stdio: ['ignore', 'stderr', 'stderr'],
      shell: win,
    });
    if (install.status !== 0) {
      throw new Error(`pnpm install --frozen-lockfile failed (exit ${install.status ?? 'null'}).`);
    }

    const build = spawnSync(pnpm.cmd, [...pnpm.prefix, 'run', 'build'], {
      cwd: ROOT_DIR,
      stdio: ['ignore', 'stderr', 'stderr'],
      shell: win,
    });
    if (build.status !== 0) {
      throw new Error(`pnpm run build failed (exit ${build.status ?? 'null'}).`);
    }

    if (!isBuiltReady(mode)) {
      throw new Error(`Bootstrap finished, but expected entry is still missing: ${getTargetBin(mode)}`);
    }
  } finally {
    rmSync(lockDir, { recursive: true, force: true });
  }
}

export async function runPluginEntry(mode, cliArgs = []) {
  ensureBuilt(mode);
  const targetBin = getTargetBin(mode);
  if (mode === 'cli') {
    process.argv = [process.argv[0] ?? 'node', targetBin, ...cliArgs];
  }
  await import(pathToFileURL(targetBin).href);
}

const invokedPath = process.argv[1] ? realpathSync(resolve(process.argv[1])) : '';
const selfPath = realpathSync(fileURLToPath(import.meta.url));
if (invokedPath === selfPath) {
  const mode = process.argv[2] ?? 'mcp';
  const restArgs = process.argv.slice(3);
  await runPluginEntry(mode, restArgs);
}
