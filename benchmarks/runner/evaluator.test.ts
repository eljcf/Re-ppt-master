import { describe, expect, it } from 'vitest';
import { evaluateBenchmarkSuite } from './evaluator.js';
import type { BenchmarkExecutionMetrics } from '../tasks/contracts.js';

describe('Benchmark suite evaluator', () => {
  it('passes AGENTS.md >=50% speed/token/turn reduction and non-regressing quality gates', () => {
    const baseline: BenchmarkExecutionMetrics[] = [
      {
        taskId: 'edit-kpi-comparison-grid',
        runner: 'upstream-ppt-master',
        durationMs: 180_000,
        totalTokens: 1_600_000,
        cachedInputTokens: 1_480_000,
        uncachedInputTokens: 92_000,
        outputTokens: 28_000,
        turnCount: 22,
        passed: true,
        visualQualityScore: 89.0,
      },
    ];
    const candidate: BenchmarkExecutionMetrics[] = [
      {
        taskId: 'edit-kpi-comparison-grid',
        runner: 're-ppt-master',
        durationMs: 68_000,
        totalTokens: 540_000,
        cachedInputTokens: 468_000,
        uncachedInputTokens: 56_000,
        outputTokens: 16_000,
        turnCount: 8,
        passed: true,
        visualQualityScore: 93.5,
      },
    ];

    const summary = evaluateBenchmarkSuite(baseline, candidate);
    expect(summary.meetsAcceptanceGates).toBe(true);
    expect(summary.durationReductionRatio).toBeGreaterThanOrEqual(0.5);
    expect(summary.tokenReductionRatio).toBeGreaterThanOrEqual(0.5);
    expect(summary.turnReductionRatio).toBeGreaterThanOrEqual(0.5);
    expect(summary.candidateAvgVisualScore).toBeGreaterThanOrEqual(summary.baselineAvgVisualScore);
  });
});
