export type BenchmarkTaskCategory = 'editing' | 'generation' | 'beautify';

export interface BenchmarkTaskDefinition {
  readonly id: string;
  readonly title: string;
  readonly category: BenchmarkTaskCategory;
  readonly prompt: string;
  readonly inputFixturePath?: string;
}

export interface BenchmarkExecutionMetrics {
  readonly taskId: string;
  readonly runner: 'upstream-ppt-master' | 're-ppt-master';
  readonly durationMs: number;
  readonly totalTokens: number;
  readonly cachedInputTokens: number;
  readonly uncachedInputTokens: number;
  readonly outputTokens: number;
  readonly turnCount: number;
  readonly passed: boolean;
  /** Visual & native editability rubric score (0 - 100). */
  readonly visualQualityScore: number;
}

export interface BenchmarkAcceptanceThresholds {
  /** Minimum end-to-end duration reduction ratio (default 0.50 => >= 50% faster). */
  readonly minDurationReductionRatio: number;
  /** Minimum total token reduction ratio (default 0.50 => >= 50% fewer tokens). */
  readonly minTokenReductionRatio: number;
  /** Minimum turn reduction ratio (default 0.50 => >= 50% fewer turns). */
  readonly minTurnReductionRatio: number;
}

export const DEFAULT_ACCEPTANCE_THRESHOLDS: BenchmarkAcceptanceThresholds = Object.freeze({
  minDurationReductionRatio: 0.5,
  minTokenReductionRatio: 0.5,
  minTurnReductionRatio: 0.5,
});
