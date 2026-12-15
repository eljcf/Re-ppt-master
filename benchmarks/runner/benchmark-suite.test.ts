import { describe, expect, it } from 'vitest';
import { EDITING_BENCHMARK_TASKS } from '../tasks/editing-tasks.js';
import { GENERATION_BENCHMARK_TASKS } from '../tasks/generation-tasks.js';
import {
  formatBenchmarkMarkdownReport,
  runFull40TaskBenchmark,
} from './run-benchmark.js';

describe('Phase 3 Slice 3C: 20+20 = 40-Task Real Executable Benchmark Suite', () => {
  it('defines exactly 20 distinct native editing tasks (E01..E20) and 20 generation/beautify tasks (G01..G20)', () => {
    expect(EDITING_BENCHMARK_TASKS).toHaveLength(20);
    expect(GENERATION_BENCHMARK_TASKS).toHaveLength(20);

    const editingIds = EDITING_BENCHMARK_TASKS.map((t) => t.id);
    expect(new Set(editingIds).size).toBe(20);
    expect(editingIds[0]).toBe('E01');
    expect(editingIds[19]).toBe('E20');
    for (const t of EDITING_BENCHMARK_TASKS) {
      expect(t.category).toBe('editing');
      expect(t.expectedTempFiles).toBe(0);
      expect(typeof t.verify).toBe('function');
    }

    const genIds = GENERATION_BENCHMARK_TASKS.map((t) => t.id);
    expect(new Set(genIds).size).toBe(20);
    expect(genIds[0]).toBe('G01');
    expect(genIds[19]).toBe('G20');

    const coveredBrands = new Set(GENERATION_BENCHMARK_TASKS.map((t) => t.brand));
    for (const b of [
      'anthropic',
      'mckinsey',
      'tencent',
      'google',
      'nvidia',
      'huawei',
      'alibaba',
      'aws',
      'bcg',
      'microsoft',
      'ibm',
      '中国电信',
      '中汽研',
    ]) {
      expect(coveredBrands.has(b), `Missing required brand coverage: ${b}`).toBe(true);
    }

    const coveredStyles = new Set(
      GENERATION_BENCHMARK_TASKS.map((t) => t.style).filter((s): s is string => Boolean(s)),
    );
    for (const s of [
      'mbb-consulting',
      'product-launch',
      'investor-pitch',
      'technical-deepdive',
      'operating-review',
      'duty-manual',
    ]) {
      expect(coveredStyles.has(s), `Missing required style coverage: ${s}`).toBe(true);
    }

    const beautifyTasks = GENERATION_BENCHMARK_TASKS.filter((t) => t.category === 'beautify');
    expect(beautifyTasks.length).toBeGreaterThanOrEqual(3);
  });

  it(
    'executes all 40 tasks end-to-end via RePptMcpServer and passes all Phase 3 release acceptance gates',
    async () => {
      const result = await runFull40TaskBenchmark();

      const failures = result.taskResults
        .filter((r) => !r.candidate.passed)
        .map((r) => `${r.taskId}: ${r.errorMessage ?? 'unknown failure'}`);
      expect(failures).toEqual([]);

      expect(result.summary.taskCount).toBe(40);
      expect(result.summary.candidatePassRate).toBe(1);
      expect(result.summary.meetsAcceptanceGates).toBe(true);
      expect(result.meetsAllReleaseGates).toBe(true);
      expect(result.failedReleaseGateReasons).toEqual([]);

      // Core quantitative release gates (AGENTS.md §4 & roadmap §5)
      expect(result.summary.durationReductionRatio).toBeGreaterThanOrEqual(0.5);
      expect(result.summary.tokenReductionRatio).toBeGreaterThanOrEqual(0.5);
      expect(result.summary.turnReductionRatio).toBeGreaterThanOrEqual(0.5);
      expect(result.tempScriptFiles).toBe(0);
      expect(result.repairDialogRate).toBe(0);
      expect(result.losslessSurvivalRate).toBe(1.0);
      expect(result.summary.candidateAvgVisualScore).toBeGreaterThanOrEqual(
        result.summary.baselineAvgVisualScore,
      );

      // Verify live upstream ADR-0001 static context baseline measurement
      expect(result.contextBaselines.upstreamGenerationFilesCount).toBe(37);
      expect(result.contextBaselines.upstreamGenerationStaticChars).toBeGreaterThan(280_000);
      expect(result.contextBaselines.upstreamEditingFilesCount).toBe(6);
      expect(result.contextBaselines.upstreamEditingStaticChars).toBeGreaterThan(70_000);
      expect(result.contextBaselines.candidateSkillLines).toBeLessThanOrEqual(120);

      // Verify Markdown report output
      const report = formatBenchmarkMarkdownReport(result);
      expect(report).toContain('PASS (ALL GATES MET)');
      expect(report).toContain('| E01 |');
      expect(report).toContain('| E20 |');
      expect(report).toContain('| G01 |');
      expect(report).toContain('| G20 |');
    },
    60_000,
  );
});
