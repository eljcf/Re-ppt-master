import { existsSync, readFileSync, statSync } from 'node:fs';
import { dirname, isAbsolute, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

function collectAncestorDirs(startDir: string): string[] {
  const dirs: string[] = [];
  let current = resolve(startDir);
  while (true) {
    dirs.push(current);
    const parent = dirname(current);
    if (parent === current) {
      break;
    }
    current = parent;
  }
  return dirs;
}

/**
 * If `dir/.git` is a git-worktree pointer file (`gitdir: /path/to/main/.git/worktrees/...`),
 * resolves the owning main repository directory so `.venv/` and `upstream/ppt-master/`
 * (which are gitignored in worktrees) are discovered automatically.
 */
function resolveMainRepoFromGitWorktree(dir: string): string | undefined {
  const dotGitPath = join(dir, '.git');
  if (!existsSync(dotGitPath)) {
    return undefined;
  }
  try {
    const stat = statSync(dotGitPath);
    if (!stat.isFile()) {
      return undefined;
    }
    const content = readFileSync(dotGitPath, 'utf8').trim();
    const match = /^gitdir:\s*(.+)$/m.exec(content);
    if (!match?.[1]) {
      return undefined;
    }
    const rawGitDir = match[1].trim();
    const absGitDir = isAbsolute(rawGitDir) ? rawGitDir : resolve(dir, rawGitDir);
    // Common worktree layout: <mainRepo>/.git/worktrees/<worktreeName>
    const normalized = absGitDir.replace(/\\/g, '/');
    const markerIdx = normalized.lastIndexOf('/.git/worktrees/');
    if (markerIdx > 0) {
      return normalized.slice(0, markerIdx);
    }
    const commondirFile = join(absGitDir, 'commondir');
    if (existsSync(commondirFile)) {
      const relCommon = readFileSync(commondirFile, 'utf8').trim();
      const commonGitDir = resolve(absGitDir, relCommon);
      return dirname(commonGitDir);
    }
  } catch {
    return undefined;
  }
  return undefined;
}

/**
 * Returns the package-bundled templates directory (`packages/compiler-svg/assets/templates`)
 * resolved strictly relative to this module (works identically from `src/` or published `dist/`).
 */
export function resolveBundledTemplatesDir(): string {
  const moduleDir = dirname(fileURLToPath(import.meta.url));
  return resolve(moduleDir, '../assets/templates');
}

/**
 * Collects candidate repository root directories in deterministic priority order:
 * 1. Explicit startDir & its ancestors
 * 2. `process.cwd()` & its ancestors
 * 3. Module location (`packages/compiler-svg/src` or `dist`) & its ancestors
 * 4. Any main git repository referenced by `.git` worktree pointer files
 * 5. Optional `process.env.REPPT_MAIN_REPO_DIR`
 */
export function collectCandidateRepoRoots(startDir?: string): string[] {
  const seen = new Set<string>();
  const addDir = (candidate: string | undefined): void => {
    if (!candidate) {
      return;
    }
    const resolved = resolve(candidate);
    if (!seen.has(resolved)) {
      seen.add(resolved);
    }
  };

  const moduleDir = dirname(fileURLToPath(import.meta.url));
  const seeds = [startDir, process.cwd(), moduleDir];

  for (const seed of seeds) {
    if (!seed) {
      continue;
    }
    for (const ancestor of collectAncestorDirs(seed)) {
      addDir(ancestor);
      const worktreeMain = resolveMainRepoFromGitWorktree(ancestor);
      if (worktreeMain) {
        addDir(worktreeMain);
      }
    }
  }

  addDir(process.env.REPPT_MAIN_REPO_DIR?.trim());

  return [...seen];
}

export function resolvePythonExecutable(explicitBin?: string, startDir?: string): string {
  if (explicitBin && explicitBin.trim().length > 0) {
    return explicitBin.trim();
  }
  const envBin = process.env.REPPT_PYTHON_BIN?.trim();
  if (envBin) {
    return envBin;
  }

  const venvRelPaths =
    process.platform === 'win32'
      ? [join('.venv', 'Scripts', 'python.exe'), join('.venv', 'bin', 'python')]
      : [join('.venv', 'bin', 'python'), join('.venv', 'bin', 'python3')];

  for (const root of collectCandidateRepoRoots(startDir)) {
    for (const rel of venvRelPaths) {
      const candidate = join(root, rel);
      if (existsSync(candidate)) {
        return candidate;
      }
    }
  }

  return 'python3';
}

export function resolveUpstreamRootDir(explicitDir?: string, startDir?: string): string {
  if (explicitDir && explicitDir.trim().length > 0) {
    return resolve(explicitDir.trim());
  }
  const envUpstream = process.env.REPPT_UPSTREAM_DIR?.trim();
  if (envUpstream) {
    return resolve(envUpstream);
  }

  for (const root of collectCandidateRepoRoots(startDir)) {
    const candidate = join(root, 'upstream', 'ppt-master');
    if (existsSync(join(candidate, 'skills', 'ppt-master', 'scripts'))) {
      return candidate;
    }
  }

  return resolve(startDir ?? process.cwd(), 'upstream', 'ppt-master');
}

export function resolveTemplatesRootDir(explicitDir?: string, startDir?: string): string {
  if (explicitDir && explicitDir.trim().length > 0) {
    return resolve(explicitDir.trim());
  }
  const envTemplates = process.env.REPPT_TEMPLATES_DIR?.trim();
  if (envTemplates && existsSync(envTemplates)) {
    return resolve(envTemplates);
  }

  // 1. Prefer package-bundled templates inside `@re-ppt-master/compiler-svg/assets/templates`
  //    so standalone `npx` / npm installations work with zero repository dependency.
  const bundledTemplates = resolveBundledTemplatesDir();
  if (existsSync(join(bundledTemplates, 'brands', 'brands_index.json'))) {
    return bundledTemplates;
  }

  const roots = collectCandidateRepoRoots(startDir);

  // 2. Fall back to monorepo `<repoRoot>/skills/re-ppt-master/templates` during source dev
  for (const root of roots) {
    const localSkillTemplates = join(root, 'skills', 're-ppt-master', 'templates');
    if (existsSync(join(localSkillTemplates, 'brands', 'brands_index.json'))) {
      return localSkillTemplates;
    }
  }

  // 3. Fall back seamlessly to upstream `skills/ppt-master/templates` when present
  const upstreamRoot = resolveUpstreamRootDir(undefined, startDir);
  const upstreamTemplates = join(upstreamRoot, 'skills', 'ppt-master', 'templates');
  if (existsSync(upstreamTemplates)) {
    return upstreamTemplates;
  }

  for (const root of roots) {
    const candidate = join(root, 'upstream', 'ppt-master', 'skills', 'ppt-master', 'templates');
    if (existsSync(candidate)) {
      return candidate;
    }
  }

  return bundledTemplates;
}
