import {
  type BenchmarkAcceptanceThresholds,
  type BenchmarkExecutionMetrics,
  DEFAULT_ACCEPTANCE_THRESHOLDS,
} from '../tasks/contracts.js';

export interface BenchmarkComparisonSummary {
  readonly taskCount: number;
  readonly baselinePassRate: number;
  readonly candidatePassRate: number;
  readonly durationReductionRatio: number;
  readonly tokenReductionRatio: number;
  readonly turnReductionRatio: number;
  readonly baselineAvgVisualScore: number;
  readonly candidateAvgVisualScore: number;
  readonly meetsAcceptanceGates: boolean;
  readonly failedGateReasons: readonly string[];
}

function sumBy(
  items: readonly BenchmarkExecutionMetrics[],
  pick: (m: BenchmarkExecutionMetrics) => number,
): number {
  return items.reduce((acc, item) => acc + pick(item), 0);
}

function reductionRatio(baseline: number, candidate: number): number {
  if (baseline <= 0) return 0;
  return (baseline - candidate) / baseline;
}

export function evaluateBenchmarkSuite(
  baselineRuns: readonly BenchmarkExecutionMetrics[],
  candidateRuns: readonly BenchmarkExecutionMetrics[],
  thresholds: BenchmarkAcceptanceThresholds = DEFAULT_ACCEPTANCE_THRESHOLDS,
): BenchmarkComparisonSummary {
  if (baselineRuns.length === 0 || baselineRuns.length !== candidateRuns.length) {
    throw new Error('Baseline and candidate benchmark runs must be non-empty and equal in length.');
  }

  const count = baselineRuns.length;
  const baselineDuration = sumBy(baselineRuns, (m) => m.durationMs);
  const candidateDuration = sumBy(candidateRuns, (m) => m.durationMs);
  const baselineTokens = sumBy(baselineRuns, (m) => m.totalTokens);
  const candidateTokens = sumBy(candidateRuns, (m) => m.totalTokens);
  const baselineTurns = sumBy(baselineRuns, (m) => m.turnCount);
  const candidateTurns = sumBy(candidateRuns, (m) => m.turnCount);

  const baselinePassRate = baselineRuns.filter((m) => m.passed).length / count;
  const candidatePassRate = candidateRuns.filter((m) => m.passed).length / count;
  const baselineAvgVisualScore = sumBy(baselineRuns, (m) => m.visualQualityScore) / count;
  const candidateAvgVisualScore = sumBy(candidateRuns, (m) => m.visualQualityScore) / count;

  const durationReductionRatio = reductionRatio(baselineDuration, candidateDuration);
  const tokenReductionRatio = reductionRatio(baselineTokens, candidateTokens);
  const turnReductionRatio = reductionRatio(baselineTurns, candidateTurns);

  const failedGateReasons: string[] = [];
  if (durationReductionRatio < thresholds.minDurationReductionRatio) {
    failedGateReasons.push(
      `Duration reduction ${(durationReductionRatio * 100).toFixed(1)}% < ${(thresholds.minDurationReductionRatio * 100).toFixed(0)}%`,
    );
  }
  if (tokenReductionRatio < thresholds.minTokenReductionRatio) {
    failedGateReasons.push(
      `Token reduction ${(tokenReductionRatio * 100).toFixed(1)}% < ${(thresholds.minTokenReductionRatio * 100).toFixed(0)}%`,
    );
  }
  if (turnReductionRatio < thresholds.minTurnReductionRatio) {
    failedGateReasons.push(
      `Turn reduction ${(turnReductionRatio * 100).toFixed(1)}% < ${(thresholds.minTurnReductionRatio * 100).toFixed(0)}%`,
    );
  }
  if (candidatePassRate < baselinePassRate) {
    failedGateReasons.push('Candidate pass rate regressed below baseline');
  }
  if (candidateAvgVisualScore < baselineAvgVisualScore) {
    failedGateReasons.push('Candidate visual quality score regressed below baseline');
  }

  return {
    taskCount: count,
    baselinePassRate,
    candidatePassRate,
    durationReductionRatio,
    tokenReductionRatio,
    turnReductionRatio,
    baselineAvgVisualScore,
    candidateAvgVisualScore,
    meetsAcceptanceGates: failedGateReasons.length === 0,
    failedGateReasons,
  };
}
