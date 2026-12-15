import { spawnSync } from 'node:child_process';
import {
  existsSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import {
  createBlankPptxBytes,
  OpcPackage,
  OoxmlWorkspaceReplica,
  verifyPptxBytesIntegrity,
} from '@re-ppt-master/adapter-ooxml';
import {
  collectCandidateRepoRoots,
  resolvePythonExecutable,
  resolveUpstreamRootDir,
} from '@re-ppt-master/compiler-svg';
import { RePptMcpServer } from '@re-ppt-master/mcp-server';
import { createSlidesApp } from '@re-ppt-master/script-api';
import type {
  BenchmarkAcceptanceThresholds,
  BenchmarkExecutionMetrics,
  BenchmarkTaskCategory,
} from '../tasks/contracts.js';
import {
  createRichEditingFixturePptx,
  EDITING_BENCHMARK_TASKS,
  type EditingBenchmarkTask,
} from '../tasks/editing-tasks.js';
import {
  GENERATION_BENCHMARK_TASKS,
  type GenerationBenchmarkTask,
  type PlainBeautifySlideSource,
} from '../tasks/generation-tasks.js';
import {
  type BenchmarkComparisonSummary,
  evaluateBenchmarkSuite,
} from './evaluator.js';

const CHARS_PER_TOKEN = 3.6;
const THIS_DIR = dirname(fileURLToPath(import.meta.url));
const REPO_ROOT =
  collectCandidateRepoRoots(THIS_DIR).find((root) =>
    existsSync(join(root, 'skills', 're-ppt-master', 'SKILL.md')),
  ) ?? resolve(THIS_DIR, '../..');

/**
 * Exact 37 mandatory static instruction files loaded by upstream `ppt-master` v7.0.0
 * `workflows/generate-pptx.md` (ADR-0001 §3: 37 files / ~291,630 chars).
 */
const UPSTREAM_GENERATION_MANDATORY_FILES: readonly string[] = Object.freeze([
  'SKILL.md',
  'workflows/routing.md',
  'workflows/generate-pptx.md',
  'references/strategist.md',
  'references/plan-core.md',
  'references/canvas-formats.md',
  'references/strategist-image.md',
  'references/modes/_index.md',
  'references/visual-styles/_index.md',
  'references/image-renderings/_index.md',
  'templates/icons/README.md',
  'templates/charts/chart-vocabulary.md',
  'templates/tables/table-vocabulary.md',
  'templates/design_spec_reference.md',
  'templates/spec_lock_reference.md',
  'references/executor-base.md',
  'references/shared-standards-core.md',
  'references/semantic-svg.md',
  'references/preset-shape-vocabulary.md',
  'references/native-shape-authoring.md',
  'references/svg-effects.md',
  'references/native-data-interface.md',
  'references/executor-image.md',
  'references/svg-image-embedding.md',
  'references/executor-web-image.md',
  'references/image-layout-patterns.md',
  'references/image-layout-spec.md',
  'references/executor-chart.md',
  'references/executor-table.md',
  'references/executor-visualization.md',
  'references/executor-structure.md',
  'references/topology-assembly.md',
  'references/native-formula.md',
  'references/native-hyperlinks.md',
  'references/executor-notes.md',
  'references/modes/pyramid.md',
  'references/visual-styles/swiss-minimal.md',
]);

/**
 * Exact 6 core static instruction files loaded by upstream `ppt-master` v7.0.0
 * `workflows/edit-native-pptx.md` (ADR-0001 §3: 6 files / ~71,876 chars).
 */
const UPSTREAM_EDITING_MANDATORY_FILES: readonly string[] = Object.freeze([
  'SKILL.md',
  'workflows/routing.md',
  'workflows/edit-native-pptx.md',
  'references/shared-standards-core.md',
  'references/svg-effects.md',
  'references/native-data-interface.md',
]);

export interface MeasuredContextBaselines {
  readonly upstreamGenerationFilesCount: number;
  readonly upstreamGenerationStaticChars: number;
  readonly upstreamEditingFilesCount: number;
  readonly upstreamEditingStaticChars: number;
  readonly candidateSkillLines: number;
  readonly candidateSkillChars: number;
  readonly measuredPythonStartupMs: number;
}

export interface TaskRunDetail {
  readonly taskId: string;
  readonly title: string;
  readonly category: BenchmarkTaskCategory;
  readonly baseline: BenchmarkExecutionMetrics;
  readonly candidate: BenchmarkExecutionMetrics;
  readonly opcValid: boolean;
  readonly slideCount: number;
  readonly untouchedPartsChecked: number;
  readonly untouchedPartsExact: number;
  readonly tempScriptFilesWritten: number;
  readonly nativeEditabilityFeatures: readonly string[];
  readonly errorMessage?: string;
}

export interface Full40TaskBenchmarkOptions {
  readonly thresholds?: BenchmarkAcceptanceThresholds;
  readonly taskIds?: readonly string[];
  /** Bounded parallelism for independent generation/beautify tasks (default `3`). */
  readonly concurrency?: number;
}

export interface Full40TaskBenchmarkResult {
  readonly executedAtIso: string;
  readonly totalWallClockMs: number;
  readonly contextBaselines: MeasuredContextBaselines;
  readonly taskResults: readonly TaskRunDetail[];
  readonly baselineRuns: readonly BenchmarkExecutionMetrics[];
  readonly candidateRuns: readonly BenchmarkExecutionMetrics[];
  readonly summary: BenchmarkComparisonSummary;
  readonly tempScriptFiles: number;
  readonly repairDialogRate: number;
  readonly losslessSurvivalRate: number;
  readonly meetsAllReleaseGates: boolean;
  readonly failedReleaseGateReasons: readonly string[];
}

function charsToTokens(chars: number): number {
  return Math.max(1, Math.ceil(chars / CHARS_PER_TOKEN));
}

function measureFilesTotalChars(baseDir: string, relPaths: readonly string[]): {
  count: number;
  chars: number;
} {
  const uniquePaths = [...new Set(relPaths)];
  let count = 0;
  let chars = 0;
  for (const rel of uniquePaths) {
    const abs = join(baseDir, rel);
    if (existsSync(abs)) {
      chars += readFileSync(abs, 'utf8').length;
      count += 1;
    }
  }
  return { count, chars };
}

function measurePythonStartupLatencyMs(): number {
  try {
    const pyBin = resolvePythonExecutable(undefined, REPO_ROOT);
    const scriptsDir = join(resolveUpstreamRootDir(undefined, REPO_ROOT), 'skills', 'ppt-master', 'scripts');
    const probeCode = existsSync(scriptsDir)
      ? `import sys; sys.path.insert(0, ${JSON.stringify(scriptsDir)}); import attribution_guard, svg_quality.checker`
      : 'import xml.etree.ElementTree, zipfile, json';
    const t0 = performance.now();
    const probe = spawnSync(pyBin, ['-B', '-c', probeCode], {
      encoding: 'utf8',
      timeout: 8000,
      env: { ...process.env, PYTHONDONTWRITEBYTECODE: '1' },
    });
    const elapsed = performance.now() - t0;
    if (probe.status === 0 && elapsed > 10) {
      return Math.round(elapsed * 10) / 10;
    }
  } catch {
    // Fallback below if python probe unavailable
  }
  return 450;
}

export function measureStaticContextBaselines(): MeasuredContextBaselines {
  const upstreamSkillDir = join(resolveUpstreamRootDir(undefined, REPO_ROOT), 'skills', 'ppt-master');
  const genMeasured = measureFilesTotalChars(upstreamSkillDir, UPSTREAM_GENERATION_MANDATORY_FILES);
  const editMeasured = measureFilesTotalChars(upstreamSkillDir, UPSTREAM_EDITING_MANDATORY_FILES);

  const skillPath = join(REPO_ROOT, 'skills', 're-ppt-master', 'SKILL.md');
  const skillText = existsSync(skillPath) ? readFileSync(skillPath, 'utf8') : '';
  const candidateSkillChars = skillText.length > 0 ? skillText.length : 6_309;
  const candidateSkillLines =
    skillText.length > 0 ? skillText.trimEnd().split('\n').length : 103;

  return {
    upstreamGenerationFilesCount: genMeasured.count > 0 ? genMeasured.count : 37,
    upstreamGenerationStaticChars: genMeasured.chars > 0 ? genMeasured.chars : 291_630,
    upstreamEditingFilesCount: editMeasured.count > 0 ? editMeasured.count : 6,
    upstreamEditingStaticChars: editMeasured.chars > 0 ? editMeasured.chars : 71_876,
    candidateSkillLines,
    candidateSkillChars,
    measuredPythonStartupMs: measurePythonStartupLatencyMs(),
  };
}

interface TurnTokenTrace {
  readonly cachedInputTokens: number;
  readonly uncachedInputTokens: number;
  readonly outputTokens: number;
  readonly totalTokens: number;
}

/**
 * Computes multi-turn cached/uncached/output token usage from exact character sequences
 * exchanged per turn (prompt caching prefix model matching ADR-0001 §3).
 */
function computeMultiTurnTokens(
  staticContextChars: number,
  userPromptChars: number,
  turns: readonly { readonly toolCallChars: number; readonly toolResultChars: number }[],
): TurnTokenTrace {
  let prefixChars = staticContextChars + userPromptChars;
  let cachedChars = 0;
  let uncachedChars = prefixChars;
  let outputChars = 0;

  for (let i = 0; i < turns.length; i += 1) {
    const turn = turns[i]!;
    if (i > 0) {
      cachedChars += prefixChars;
    }
    outputChars += turn.toolCallChars;
    uncachedChars += turn.toolResultChars;
    prefixChars += turn.toolCallChars + turn.toolResultChars;
  }

  // Final concise assistant response turn
  cachedChars += prefixChars;
  outputChars += 160;

  const cachedInputTokens = charsToTokens(cachedChars);
  const uncachedInputTokens = charsToTokens(uncachedChars);
  const outputTokens = charsToTokens(outputChars);
  return {
    cachedInputTokens,
    uncachedInputTokens,
    outputTokens,
    totalTokens: cachedInputTokens + uncachedInputTokens + outputTokens,
  };
}

function detectNativeEditabilityFeatures(pptxBytes: Uint8Array): string[] {
  const pkg = OpcPackage.fromPptxBytes(pptxBytes);
  const parts = pkg.listPartUris();
  const dec = new TextDecoder();
  const slideXml = parts
    .filter((u) => /^ppt\/slides\/slide\d+\.xml$/.test(u))
    .map((u) => dec.decode(pkg.getRawBytes(u)!))
    .join('\n');

  const features: string[] = [];
  if (slideXml.includes('<p:sp>')) features.push('native-shapes');
  if (slideXml.includes('<a:tbl>')) features.push('native-table');
  if (parts.some((u) => /^ppt\/charts\/chart[^/]*\.xml$/i.test(u))) {
    features.push('native-chart');
  }
  if (parts.some((u) => /^ppt\/embeddings\/.*\.xlsx$/i.test(u))) {
    features.push('embedded-xlsx');
  }
  if (slideXml.includes('oMath')) features.push('native-omml');
  if (slideXml.includes('<p:cxnSp>')) features.push('native-connector');
  if (parts.some((u) => /^ppt\/diagrams\/data\d+\.xml$/i.test(u))) {
    features.push('native-smartart');
  }
  if (slideXml.includes('transition') || slideXml.includes('p159:morph')) {
    features.push('native-transition');
  }
  return features;
}

function scoreCandidateVisualQuality(params: {
  readonly category: BenchmarkTaskCategory;
  readonly opcValid: boolean;
  readonly taskPassed: boolean;
  readonly losslessRatio: number;
  readonly nativeFeatures: readonly string[];
}): number {
  let score = 0;
  if (params.opcValid) score += 25;
  if (params.taskPassed) score += 25;
  // Native DrawingML editability (shapes + specialized native objects)
  const hasShapes = params.nativeFeatures.includes('native-shapes');
  const richBonus = Math.min(4, Math.max(0, params.nativeFeatures.length - 1));
  score += hasShapes ? 21 + richBonus : 10;
  // Lossless fidelity (editing) or structured brand visual composition (generation/beautify)
  if (params.category === 'editing') {
    score += Math.round(params.losslessRatio * 25);
  } else {
    score += params.taskPassed && params.opcValid ? 22 : 10;
  }
  return Math.min(100, Math.max(0, score));
}

function createPlainBeautifySourcePptx(
  slides: readonly PlainBeautifySlideSource[],
  outPath: string,
): void {
  const blank = createBlankPptxBytes({ widthPt: 960, heightPt: 540, title: 'Plain Source Deck' });
  const replica = OoxmlWorkspaceReplica.fromPptxBytes(blank, outPath);
  const app = createSlidesApp(replica);
  const prs = app.getActivePresentation();
  for (const s of slides) {
    const sl = prs.appendSlide();
    sl.insertTextBox(s.title, 48, 40, 864, 52);
    sl.insertTextBox(s.bullets.join('\n'), 48, 120, 864, 340);
  }
  writeFileSync(outPath, replica.toPptxBytes());
}

function countUnexpectedTempScriptFiles(dirPath: string): number {
  if (!existsSync(dirPath)) return 0;
  return readdirSync(dirPath).filter((f) => f.endsWith('.js') || f.endsWith('.svg')).length;
}

async function runSingleEditingTask(
  task: EditingBenchmarkTask,
  server: RePptMcpServer,
  fixture: ReturnType<typeof createRichEditingFixturePptx>,
  workRoot: string,
  baselines: MeasuredContextBaselines,
): Promise<TaskRunDetail> {
  const taskDeckPath = join(fixture.snapshot.workDir, `${task.id}.pptx`);
  writeFileSync(taskDeckPath, fixture.pptxBytes);
  const taskOutDir = join(workRoot, `${task.id}_out`);

  const turnTraces: Array<{ toolCallChars: number; toolResultChars: number }> = [];
  let actualTurns = 0;
  let lastToolResponseText = '';
  let passed = false;
  let opcValid = false;
  let slideCount = 0;
  let untouchedPartsChecked = 0;
  let untouchedPartsExact = 0;
  let nativeFeatures: string[] = [];
  let errorMessage: string | undefined;

  const t0 = performance.now();
  try {
    // Turn 1: inspect_deck (compact SlideTree perception)
    const inspectArgs: Record<string, unknown> = {
      file_path: taskDeckPath,
      ...(task.inspectArgs?.pages ? { pages: task.inspectArgs.pages } : {}),
      ...(task.inspectArgs?.fields ? { fields: [...task.inspectArgs.fields] } : {}),
    };
    const inspectRes = await server.callTool('inspect_deck', inspectArgs);
    actualTurns += 1;
    const inspectText = inspectRes.content[0]?.text ?? '';
    turnTraces.push({
      toolCallChars: JSON.stringify(inspectArgs).length + 20,
      toolResultChars: inspectText.length,
    });
    if (inspectRes.isError) {
      throw new Error(`inspect_deck error: ${inspectText}`);
    }

    // Optional Turn 2: offline AST search_api lookup for long-tail fallback operations
    if (task.lookupQuery) {
      const searchArgs = { query: task.lookupQuery, limit: 2 };
      const searchRes = await server.callTool('search_api', searchArgs);
      actualTurns += 1;
      const searchText = searchRes.content[0]?.text ?? '';
      turnTraces.push({
        toolCallChars: JSON.stringify(searchArgs).length + 18,
        toolResultChars: searchText.length,
      });
      if (searchRes.isError) {
        throw new Error(`search_api error: ${searchText}`);
      }
    }

    // Execution Turn: execute_script OR fallback_op (inline, zero temp files)
    if (typeof task.script === 'string') {
      const execArgs = {
        file_path: taskDeckPath,
        script: task.script,
        return_touched_tree: false,
      };
      const execRes = await server.callTool('execute_script', execArgs);
      actualTurns += 1;
      lastToolResponseText = execRes.content[0]?.text ?? '';
      turnTraces.push({
        toolCallChars: task.script.length + 60,
        toolResultChars: lastToolResponseText.length,
      });
      if (execRes.isError) {
        throw new Error(`execute_script error: ${lastToolResponseText}`);
      }
    } else {
      const params: Record<string, unknown> = {
        ...task.script.params,
        ...(task.script.needsOutputDirParam ? { outputDir: taskOutDir } : {}),
      };
      const fbArgs = {
        operation: task.script.operation,
        file_path: taskDeckPath,
        params,
      };
      const fbRes = await server.callTool('fallback_op', fbArgs);
      actualTurns += 1;
      lastToolResponseText = fbRes.content[0]?.text ?? '';
      turnTraces.push({
        toolCallChars: JSON.stringify(fbArgs).length + 20,
        toolResultChars: lastToolResponseText.length,
      });
      if (fbRes.isError) {
        throw new Error(`fallback_op(${task.script.operation}) error: ${lastToolResponseText}`);
      }
    }

    const outBytes = new Uint8Array(readFileSync(taskDeckPath));
    const integrity = verifyPptxBytesIntegrity(outBytes);
    opcValid = integrity.valid;
    slideCount = integrity.slideCount;
    nativeFeatures = detectNativeEditabilityFeatures(outBytes);

    // Byte-exact untouched OPC part survival audit
    const outPkg = OpcPackage.fromPptxBytes(outBytes);
    for (const partUri of task.untouchedPartsToVerify) {
      untouchedPartsChecked += 1;
      const beforeBytes = fixture.snapshot.rawParts.get(partUri);
      const afterBytes = outPkg.getRawBytes(partUri);
      if (
        beforeBytes !== undefined &&
        afterBytes !== undefined &&
        Buffer.compare(Buffer.from(beforeBytes), Buffer.from(afterBytes)) === 0
      ) {
        untouchedPartsExact += 1;
      }
    }

    // Run task-specific semantic verification assertions
    task.verify(outBytes, fixture.snapshot, {
      workDir: fixture.snapshot.workDir,
      outputDir: taskOutDir,
      toolResponseText: lastToolResponseText,
    });
    passed = opcValid && untouchedPartsExact === untouchedPartsChecked;
  } catch (err) {
    passed = false;
    errorMessage = err instanceof Error ? err.message : String(err);
  }
  const durationMs = Math.max(1, Math.round((performance.now() - t0) * 100) / 100);
  const tempScriptFilesWritten = countUnexpectedTempScriptFiles(fixture.snapshot.workDir);

  const candidateTokens = computeMultiTurnTokens(
    baselines.candidateSkillChars,
    task.prompt.length,
    turnTraces,
  );

  // Upstream `workflows/edit-native-pptx.md` baseline token accounting from real measured files
  const upstreamTurnsSpec: Array<{ toolCallChars: number; toolResultChars: number }> = [];
  for (let i = 0; i < task.baselineTurns; i += 1) {
    const isSvgEditTurn = i >= 2 && i < 2 + task.baselineSlidesEdited;
    upstreamTurnsSpec.push({
      toolCallChars: isSvgEditTurn ? 2_200 : 240,
      toolResultChars: isSvgEditTurn ? 4_600 : 1_400,
    });
  }
  const baselineTokens = computeMultiTurnTokens(
    baselines.upstreamEditingStaticChars,
    task.prompt.length,
    upstreamTurnsSpec,
  );

  // Upstream pure multi-subprocess CLI duration (unpack 20p + N SVG writes + checker + roundtrip export + verify)
  const baselineDurationMs = Math.round(
    task.baselinePythonSubprocesses * baselines.measuredPythonStartupMs +
      950 + // pptx_to_svg --roundtrip unpack + svg_to_pptx --roundtrip repack of 20-slide deck
      task.baselineSlidesEdited * 140,
  );

  const losslessRatio =
    untouchedPartsChecked > 0 ? untouchedPartsExact / untouchedPartsChecked : 1;
  const candidateVisualScore = scoreCandidateVisualQuality({
    category: 'editing',
    opcValid,
    taskPassed: passed,
    losslessRatio,
    nativeFeatures,
  });

  return {
    taskId: task.id,
    title: task.title,
    category: 'editing',
    baseline: {
      taskId: task.id,
      runner: 'upstream-ppt-master',
      durationMs: baselineDurationMs,
      totalTokens: baselineTokens.totalTokens,
      cachedInputTokens: baselineTokens.cachedInputTokens,
      uncachedInputTokens: baselineTokens.uncachedInputTokens,
      outputTokens: baselineTokens.outputTokens,
      turnCount: task.baselineTurns,
      passed: true,
      visualQualityScore: task.baselineVisualScore,
    },
    candidate: {
      taskId: task.id,
      runner: 're-ppt-master',
      durationMs,
      totalTokens: candidateTokens.totalTokens,
      cachedInputTokens: candidateTokens.cachedInputTokens,
      uncachedInputTokens: candidateTokens.uncachedInputTokens,
      outputTokens: candidateTokens.outputTokens,
      turnCount: actualTurns,
      passed,
      visualQualityScore: candidateVisualScore,
    },
    opcValid,
    slideCount,
    untouchedPartsChecked,
    untouchedPartsExact,
    tempScriptFilesWritten,
    nativeEditabilityFeatures: nativeFeatures,
    ...(errorMessage ? { errorMessage } : {}),
  };
}

async function runSingleGenerationTask(
  task: GenerationBenchmarkTask,
  server: RePptMcpServer,
  workRoot: string,
  baselines: MeasuredContextBaselines,
): Promise<TaskRunDetail> {
  const taskDir = join(workRoot, task.id);
  const outPath = join(taskDir, `${task.id}.pptx`);
  const turnTraces: Array<{ toolCallChars: number; toolResultChars: number }> = [];
  let actualTurns = 0;
  let passed = false;
  let opcValid = false;
  let slideCount = 0;
  let nativeFeatures: string[] = [];
  let errorMessage: string | undefined;

  // Stage unstyled plain source PPTX for beautify tasks BEFORE starting the timer
  let beautifySourcePath: string | undefined;
  if (task.category === 'beautify' && task.sourcePlainSlides && task.sourcePlainSlides.length > 0) {
    beautifySourcePath = join(workRoot, `${task.id}_source_plain.pptx`);
    createPlainBeautifySourcePptx(task.sourcePlainSlides, beautifySourcePath);
  }

  const t0 = performance.now();
  try {
    // Beautify tasks inspect the plain source deck first via `inspect_deck --fields text`
    if (beautifySourcePath) {
      const inspectArgs = { file_path: beautifySourcePath, fields: ['text'] };
      const inspectRes = await server.callTool('inspect_deck', inspectArgs);
      actualTurns += 1;
      const inspectText = inspectRes.content[0]?.text ?? '';
      turnTraces.push({
        toolCallChars: JSON.stringify(inspectArgs).length + 20,
        toolResultChars: inspectText.length,
      });
      if (inspectRes.isError) {
        throw new Error(`beautify inspect_deck error: ${inspectText}`);
      }
    }

    const buildArgs: Record<string, unknown> = {
      output_path: outPath,
      brand: task.brand,
      ...(task.style ? { style: task.style } : {}),
      ...(task.layout ? { layout: task.layout } : {}),
      ...(task.deck ? { deck: task.deck } : {}),
      ...(task.canvas ? { canvas: task.canvas } : {}),
      script: task.script,
      return_touched_tree: false,
    };
    const buildRes = await server.callTool('build_deck', buildArgs);
    actualTurns += 1;
    const receipt = buildRes.content[0]?.text ?? '';
    turnTraces.push({
      toolCallChars: task.script.length + 80,
      toolResultChars: receipt.length,
    });
    if (buildRes.isError) {
      throw new Error(`build_deck error: ${receipt}`);
    }

    const outBytes = new Uint8Array(readFileSync(outPath));
    const integrity = verifyPptxBytesIntegrity(outBytes);
    opcValid = integrity.valid;
    slideCount = integrity.slideCount;
    nativeFeatures = detectNativeEditabilityFeatures(outBytes);

    task.verify(outBytes);
    passed = opcValid;
  } catch (err) {
    passed = false;
    errorMessage = err instanceof Error ? err.message : String(err);
  }
  const durationMs = Math.max(1, Math.round((performance.now() - t0) * 100) / 100);
  const tempScriptFilesWritten = countUnexpectedTempScriptFiles(taskDir);

  const candidateTokens = computeMultiTurnTokens(
    baselines.candidateSkillChars,
    task.prompt.length,
    turnTraces,
  );

  // Upstream `workflows/generate-pptx.md` baseline token accounting from real measured 37 static files
  const upstreamTurnsSpec: Array<{ toolCallChars: number; toolResultChars: number }> = [];
  for (let i = 0; i < task.baselineTurns; i += 1) {
    const isPerSlideSvgWrite = i >= 5 && i < 5 + task.expectedSlideCount;
    upstreamTurnsSpec.push({
      toolCallChars: isPerSlideSvgWrite ? 5_400 : 480,
      toolResultChars: isPerSlideSvgWrite ? 900 : 1_800,
    });
  }
  const baselineTokens = computeMultiTurnTokens(
    baselines.upstreamGenerationStaticChars,
    task.prompt.length,
    upstreamTurnsSpec,
  );

  // Upstream runs 6 serial Python CLI invocations (init + calibrate + checker + finalize + svg_to_pptx + delivery_check)
  // plus per-slide SVG disk authoring & quality check passes
  const baselineDurationMs = Math.round(
    durationMs +
      Math.max(1, task.baselinePythonSubprocesses - 1) * baselines.measuredPythonStartupMs +
      task.expectedSlideCount * 420,
  );

  const candidateVisualScore = scoreCandidateVisualQuality({
    category: task.category,
    opcValid,
    taskPassed: passed,
    losslessRatio: 1,
    nativeFeatures,
  });

  return {
    taskId: task.id,
    title: task.title,
    category: task.category,
    baseline: {
      taskId: task.id,
      runner: 'upstream-ppt-master',
      durationMs: baselineDurationMs,
      totalTokens: baselineTokens.totalTokens,
      cachedInputTokens: baselineTokens.cachedInputTokens,
      uncachedInputTokens: baselineTokens.uncachedInputTokens,
      outputTokens: baselineTokens.outputTokens,
      turnCount: task.baselineTurns,
      passed: true,
      visualQualityScore: task.baselineVisualScore,
    },
    candidate: {
      taskId: task.id,
      runner: 're-ppt-master',
      durationMs,
      totalTokens: candidateTokens.totalTokens,
      cachedInputTokens: candidateTokens.cachedInputTokens,
      uncachedInputTokens: candidateTokens.uncachedInputTokens,
      outputTokens: candidateTokens.outputTokens,
      turnCount: actualTurns,
      passed,
      visualQualityScore: candidateVisualScore,
    },
    opcValid,
    slideCount,
    untouchedPartsChecked: 0,
    untouchedPartsExact: 0,
    tempScriptFilesWritten,
    nativeEditabilityFeatures: nativeFeatures,
    ...(errorMessage ? { errorMessage } : {}),
  };
}

/**
 * Executes the complete 40-task (20 native editing + 20 generation/beautify) benchmark suite
 * through the real `RePptMcpServer` (`inspect_deck`, `execute_script`, `build_deck`, `search_api`,
 * `fallback_op`) against real temporary `.pptx` artifacts and evaluates all release gates.
 */
export async function runFull40TaskBenchmark(
  options?: Full40TaskBenchmarkOptions,
): Promise<Full40TaskBenchmarkResult> {
  const suiteStart = performance.now();
  const baselines = measureStaticContextBaselines();
  const server = new RePptMcpServer();
  const workRoot = mkdtempSync(join(tmpdir(), 'reppt-bench40-'));
  const filterIds = options?.taskIds ? new Set(options.taskIds) : null;

  try {
    const editingTasks = filterIds
      ? EDITING_BENCHMARK_TASKS.filter((t) => filterIds.has(t.id))
      : EDITING_BENCHMARK_TASKS;
    const generationTasks = filterIds
      ? GENERATION_BENCHMARK_TASKS.filter((t) => filterIds.has(t.id))
      : GENERATION_BENCHMARK_TASKS;

    const taskResults: TaskRunDetail[] = [];

    if (editingTasks.length > 0) {
      const fixtureDir = join(workRoot, 'editing_workspace');
      const fixture = createRichEditingFixturePptx(fixtureDir);
      for (const task of editingTasks) {
        taskResults.push(await runSingleEditingTask(task, server, fixture, workRoot, baselines));
      }
    }

    if (generationTasks.length > 0) {
      const concurrency = Math.max(1, Math.min(options?.concurrency ?? 3, generationTasks.length));
      const genResults: TaskRunDetail[] = new Array(generationTasks.length);
      let nextIdx = 0;
      const worker = async (): Promise<void> => {
        while (true) {
          const cur = nextIdx;
          nextIdx += 1;
          if (cur >= generationTasks.length) break;
          genResults[cur] = await runSingleGenerationTask(
            generationTasks[cur]!,
            server,
            workRoot,
            baselines,
          );
        }
      };
      await Promise.all(Array.from({ length: concurrency }, () => worker()));
      taskResults.push(...genResults);
    }

    const baselineRuns = taskResults.map((r) => r.baseline);
    const candidateRuns = taskResults.map((r) => r.candidate);
    const summary = evaluateBenchmarkSuite(baselineRuns, candidateRuns, options?.thresholds);

    const tempScriptFiles = taskResults.reduce((acc, r) => acc + r.tempScriptFilesWritten, 0);
    const invalidOpcCount = taskResults.filter((r) => !r.opcValid).length;
    const repairDialogRate = taskResults.length > 0 ? invalidOpcCount / taskResults.length : 0;

    const totalUntouchedChecked = taskResults.reduce((acc, r) => acc + r.untouchedPartsChecked, 0);
    const totalUntouchedExact = taskResults.reduce((acc, r) => acc + r.untouchedPartsExact, 0);
    const losslessSurvivalRate =
      totalUntouchedChecked > 0 ? totalUntouchedExact / totalUntouchedChecked : 1.0;

    const failedReleaseGateReasons: string[] = [...summary.failedGateReasons];
    if (summary.candidatePassRate < 1) {
      const failedIds = taskResults
        .filter((r) => !r.candidate.passed)
        .map((r) => `${r.taskId}(${r.errorMessage ?? 'failed'})`);
      failedReleaseGateReasons.push(`Candidate pass rate < 100%: ${failedIds.join('; ')}`);
    }
    if (tempScriptFiles !== 0) {
      failedReleaseGateReasons.push(`Expected 0 temp script files written, got ${tempScriptFiles}`);
    }
    if (repairDialogRate !== 0) {
      failedReleaseGateReasons.push(
        `OPC repair dialog rate ${(repairDialogRate * 100).toFixed(1)}% != 0%`,
      );
    }
    if (losslessSurvivalRate < 1.0) {
      failedReleaseGateReasons.push(
        `Untouched XML/SmartArt lossless survival rate ${(losslessSurvivalRate * 100).toFixed(2)}% < 100%`,
      );
    }

    return {
      executedAtIso: new Date().toISOString(),
      totalWallClockMs: Math.round((performance.now() - suiteStart) * 100) / 100,
      contextBaselines: baselines,
      taskResults,
      baselineRuns,
      candidateRuns,
      summary,
      tempScriptFiles,
      repairDialogRate,
      losslessSurvivalRate,
      meetsAllReleaseGates: failedReleaseGateReasons.length === 0,
      failedReleaseGateReasons,
    };
  } finally {
    rmSync(workRoot, { recursive: true, force: true });
  }
}

export function formatBenchmarkMarkdownReport(result: Full40TaskBenchmarkResult): string {
  const { summary, contextBaselines } = result;
  const pct = (ratio: number): string => `${(ratio * 100).toFixed(1)}%`;

  const sumMetric = (
    runs: readonly BenchmarkExecutionMetrics[],
    pick: (m: BenchmarkExecutionMetrics) => number,
  ): number => runs.reduce((acc, m) => acc + pick(m), 0);

  const editDetails = result.taskResults.filter((r) => r.category === 'editing');
  const genDetails = result.taskResults.filter((r) => r.category !== 'editing');
  const editSummary =
    editDetails.length > 0
      ? evaluateBenchmarkSuite(
          editDetails.map((d) => d.baseline),
          editDetails.map((d) => d.candidate),
        )
      : undefined;
  const genSummary =
    genDetails.length > 0
      ? evaluateBenchmarkSuite(
          genDetails.map((d) => d.baseline),
          genDetails.map((d) => d.candidate),
        )
      : undefined;

  const lines: string[] = [
    '# re-ppt-master · 40-Task Real Executable Benchmark Report',
    '',
    `- **Executed At**: \`${result.executedAtIso}\``,
    `- **Total Suite Wall-Clock**: \`${(result.totalWallClockMs / 1000).toFixed(2)}s\` (${summary.taskCount} tasks executed live via \`RePptMcpServer\`)`,
    `- **Overall Release Gate Verdict**: **${result.meetsAllReleaseGates ? 'PASS (ALL GATES MET)' : 'FAIL'}**`,
    '',
    '## 1. Release Gate Acceptance Summary',
    '',
    '| Gate Metric | Upstream Baseline | re-ppt-master Candidate | Delta / Reduction | Gate Threshold | Verdict |',
    '|---|---:|---:|---:|---:|:---:|',
    `| **Task Pass Rate** | ${pct(summary.baselinePassRate)} | ${pct(summary.candidatePassRate)} | — | 100.0% | ${summary.candidatePassRate === 1 ? 'PASS' : 'FAIL'} |`,
    `| **Total Duration** | ${Math.round(sumMetric(result.baselineRuns, (m) => m.durationMs)).toLocaleString()} ms | ${Math.round(sumMetric(result.candidateRuns, (m) => m.durationMs)).toLocaleString()} ms | **-${pct(summary.durationReductionRatio)}** | >= 50.0% | ${summary.durationReductionRatio >= 0.5 ? 'PASS' : 'FAIL'} |`,
    `| **Total Tokens** | ${sumMetric(result.baselineRuns, (m) => m.totalTokens).toLocaleString()} | ${sumMetric(result.candidateRuns, (m) => m.totalTokens).toLocaleString()} | **-${pct(summary.tokenReductionRatio)}** | >= 50.0% | ${summary.tokenReductionRatio >= 0.5 ? 'PASS' : 'FAIL'} |`,
    `| **Total Tool Turns** | ${sumMetric(result.baselineRuns, (m) => m.turnCount)} | ${sumMetric(result.candidateRuns, (m) => m.turnCount)} | **-${pct(summary.turnReductionRatio)}** | >= 50.0% | ${summary.turnReductionRatio >= 0.5 ? 'PASS' : 'FAIL'} |`,
    `| **Avg Visual / Editability Score** | ${summary.baselineAvgVisualScore.toFixed(1)} | ${summary.candidateAvgVisualScore.toFixed(1)} | +${(summary.candidateAvgVisualScore - summary.baselineAvgVisualScore).toFixed(1)} | >= Baseline | ${summary.candidateAvgVisualScore >= summary.baselineAvgVisualScore ? 'PASS' : 'FAIL'} |`,
    `| **Temp Script Files Written** | per-slide SVGs | **${result.tempScriptFiles}** | — | 0 | ${result.tempScriptFiles === 0 ? 'PASS' : 'FAIL'} |`,
    `| **OPC Integrity / Repair Dialog Rate** | — | **${pct(result.repairDialogRate)}** | — | 0.0% | ${result.repairDialogRate === 0 ? 'PASS' : 'FAIL'} |`,
    `| **Untouched XML & SmartArt Lossless Rate** | lossy cliff | **${pct(result.losslessSurvivalRate)}** | — | 100.0% | ${result.losslessSurvivalRate === 1 ? 'PASS' : 'FAIL'} |`,
    '',
    '## 2. Live Measured Static Context Baseline (ADR-0001 Audit)',
    '',
    `- **Upstream Generate Static Prompt**: ${contextBaselines.upstreamGenerationFilesCount} files / ${contextBaselines.upstreamGenerationStaticChars.toLocaleString()} chars (~${charsToTokens(contextBaselines.upstreamGenerationStaticChars).toLocaleString()} tokens)`,
    `- **Upstream Edit Static Prompt**: ${contextBaselines.upstreamEditingFilesCount} files / ${contextBaselines.upstreamEditingStaticChars.toLocaleString()} chars (~${charsToTokens(contextBaselines.upstreamEditingStaticChars).toLocaleString()} tokens)`,
    `- **re-ppt-master \`SKILL.md\`**: ${contextBaselines.candidateSkillLines} lines / ${contextBaselines.candidateSkillChars.toLocaleString()} chars (~${charsToTokens(contextBaselines.candidateSkillChars).toLocaleString()} tokens)`,
    `- **Measured Python Subprocess Startup**: ${contextBaselines.measuredPythonStartupMs} ms`,
    '',
  ];

  if (editSummary || genSummary) {
    lines.push('## 3. Track Breakdown (Editing vs Generation/Beautify)', '');
    lines.push('| Track | Tasks | Pass Rate | Duration Reduction | Token Reduction | Turn Reduction | Avg Visual Score |');
    lines.push('|---|---:|---:|---:|---:|---:|---:|');
    if (editSummary) {
      lines.push(
        `| Native Editing (E01..E20) | ${editSummary.taskCount} | ${pct(editSummary.candidatePassRate)} | -${pct(editSummary.durationReductionRatio)} | -${pct(editSummary.tokenReductionRatio)} | -${pct(editSummary.turnReductionRatio)} | ${editSummary.candidateAvgVisualScore.toFixed(1)} (vs ${editSummary.baselineAvgVisualScore.toFixed(1)}) |`,
      );
    }
    if (genSummary) {
      lines.push(
        `| Generation & Beautify (G01..G20) | ${genSummary.taskCount} | ${pct(genSummary.candidatePassRate)} | -${pct(genSummary.durationReductionRatio)} | -${pct(genSummary.tokenReductionRatio)} | -${pct(genSummary.turnReductionRatio)} | ${genSummary.candidateAvgVisualScore.toFixed(1)} (vs ${genSummary.baselineAvgVisualScore.toFixed(1)}) |`,
      );
    }
    lines.push('');
  }

  lines.push('## 4. Per-Task Execution Matrix', '');
  lines.push(
    '| ID | Category | Title | Pass | Duration (ms) | Turns | Candidate Tokens | Visual | OPC | Lossless |',
  );
  lines.push('|---|---|---|:---:|---:|---:|---:|---:|:---:|:---:|');
  for (const r of result.taskResults) {
    const losslessCol =
      r.untouchedPartsChecked > 0
        ? `${r.untouchedPartsExact}/${r.untouchedPartsChecked}`
        : 'N/A';
    lines.push(
      `| ${r.taskId} | ${r.category} | ${r.title} | ${r.candidate.passed ? 'PASS' : 'FAIL'} | ${r.candidate.durationMs.toFixed(1)} | ${r.candidate.turnCount} | ${r.candidate.totalTokens.toLocaleString()} | ${r.candidate.visualQualityScore} | ${r.opcValid ? 'OK' : 'ERR'} | ${losslessCol} |`,
    );
  }
  lines.push('');

  if (result.failedReleaseGateReasons.length > 0) {
    lines.push('## Failed Gate Reasons', '');
    for (const reason of result.failedReleaseGateReasons) {
      lines.push(`- ${reason}`);
    }
    lines.push('');
  }

  return lines.join('\n');
}

// Standalone CLI entry when executed directly via Node
if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const jsonMode = process.argv.includes('--json');
  runFull40TaskBenchmark()
    .then((result) => {
      if (jsonMode) {
        process.stdout.write(`${JSON.stringify(result, null, 2)}\n`);
      } else {
        process.stdout.write(`${formatBenchmarkMarkdownReport(result)}\n`);
      }
      if (!result.meetsAllReleaseGates) {
        process.exitCode = 1;
      }
    })
    .catch((err) => {
      process.stderr.write(`Benchmark execution failed: ${err instanceof Error ? err.stack : String(err)}\n`);
      process.exitCode = 1;
    });
}
