#!/usr/bin/env node
import { chmodSync, copyFileSync, cpSync, existsSync, readdirSync, rmSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT_DIR = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const PACKAGES_DIR = join(ROOT_DIR, 'packages');
const SOURCE_TEMPLATES_DIR = join(ROOT_DIR, 'skills/re-ppt-master/templates');
const BUNDLED_TEMPLATES_DIR = join(PACKAGES_DIR, 'compiler-svg/assets/templates');
const LEGAL_FILES = ['LICENSE', 'NOTICE'];

const BIN_FILES = [
  join(PACKAGES_DIR, 'cli/dist/bin.js'),
  join(PACKAGES_DIR, 'mcp-server/dist/bin.js'),
  join(ROOT_DIR, 'scripts/bootstrap-run.mjs'),
  join(ROOT_DIR, 'skills/re-ppt-master/scripts/re-ppt.mjs'),
];

const args = new Set(process.argv.slice(2));
const knownFlags = new Set(['--sync-templates', '--chmod-bins', '--sync-legal']);
for (const arg of args) {
  if (!knownFlags.has(arg)) {
    console.error(`Unknown flag for prepare-dist.mjs: ${arg}`);
    process.exit(1);
  }
}

const hasExplicitFlag = args.size > 0;
const syncTemplates = !hasExplicitFlag || args.has('--sync-templates');
const chmodBins = !hasExplicitFlag || args.has('--chmod-bins');
const syncLegal = !hasExplicitFlag || args.has('--sync-legal');

if (syncTemplates && existsSync(join(SOURCE_TEMPLATES_DIR, 'brands', 'brands_index.json'))) {
  rmSync(BUNDLED_TEMPLATES_DIR, { recursive: true, force: true });
  cpSync(SOURCE_TEMPLATES_DIR, BUNDLED_TEMPLATES_DIR, { recursive: true });
}

if (chmodBins) {
  for (const binFile of BIN_FILES) {
    if (existsSync(binFile)) {
      chmodSync(binFile, 0o755);
    }
  }
}

if (syncLegal) {
  const cwd = resolve(process.cwd());
  const targetDirs =
    hasExplicitFlag && dirname(cwd) === PACKAGES_DIR && existsSync(join(cwd, 'package.json'))
      ? [cwd]
      : readdirSync(PACKAGES_DIR, { withFileTypes: true })
          .filter((entry) => entry.isDirectory() && existsSync(join(PACKAGES_DIR, entry.name, 'package.json')))
          .map((entry) => join(PACKAGES_DIR, entry.name));

  for (const legalFile of LEGAL_FILES) {
    const src = join(ROOT_DIR, legalFile);
    if (!existsSync(src)) {
      throw new Error(`Missing required root legal file: ${src}`);
    }
    for (const pkgDir of targetDirs) {
      copyFileSync(src, join(pkgDir, legalFile));
    }
  }
}
