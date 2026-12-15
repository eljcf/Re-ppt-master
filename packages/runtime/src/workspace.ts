import {
  DeletedHandleError,
  type HostMutationPort,
  type PresentationInitState,
  type ScriptMutation,
  ScriptValidationError,
  type TemplateAssetKind,
  type TemplateContractDetail,
  type TemplateSummary,
} from '@re-ppt-master/script-api';

export type WorkspaceState = 'clean' | 'staged' | 'locked' | 'pushed';

export type WorkspaceLifecyclePhase =
  | 'CLEAN'
  | 'VALIDATING'
  | 'MUTATING'
  | 'COMMITTED'
  | 'LOCKED_ABORTED'
  | 'DRY_RUN_DONE'
  | 'PUSHED'
  | 'READBACK_VERIFIED';

export class WorkspaceLockedError extends Error {
  public readonly lockReason: string;

  constructor(lockReason: string) {
    super(
      `Workspace is locked and aborted due to a mid-write failure (${lockReason}). Refusing to export or push partial mutations.`,
    );
    this.name = 'WorkspaceLockedError';
    this.lockReason = lockReason;
  }
}

/** Alias matching ADR-0003 §3.2 `LOCKED_ABORTED` state machine contract. */
export const WorkspaceAbortedError = WorkspaceLockedError;
export type WorkspaceAbortedError = WorkspaceLockedError;

export class WorkspaceStateError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'WorkspaceStateError';
  }
}

export interface WorkspacePushTarget {
  /**
   * Persists the ordered mutation batch atomically and immediately performs readback verification.
   */
  saveAndVerifyReadback(mutations: readonly ScriptMutation[]): Promise<{
    slideCount: number;
    integrityValid: boolean;
  }>;
}

export interface WorkspacePushOptions {
  readonly dryRun?: boolean;
  readonly durationMs?: number;
}

export interface WorkspacePushResult {
  readonly committed: boolean;
  readonly dryRun: boolean;
  readonly mutationCount: number;
  readonly readbackVerified: boolean;
  readonly slideCount?: number;
  readonly touchedSlideIds?: readonly string[];
  readonly durationMs?: number;
  readonly summary: string;
}

function collectTouchedSlideIdsFromMutation(
  mutation: ScriptMutation,
  targetSet: Set<string>,
): void {
  if ('slideId' in mutation && typeof mutation.slideId === 'string') {
    targetSet.add(mutation.slideId);
  }
  if (mutation.type === 'duplicate_slide') {
    targetSet.add(mutation.sourceSlideId);
    targetSet.add(mutation.newSlideId);
  } else if (mutation.type === 'apply_deck_blueprint') {
    for (const s of mutation.payload.slides) {
      targetSet.add(s.slideId);
    }
  }
}

/**
 * Git-like isolated Workspace state machine (ADR-0003 §3.2–§3.3):
 * - `clean` (`CLEAN`): cloned replica untouched; pre-validation failures (`ScriptValidationError` /
 *   `DeletedHandleError`) occur in `VALIDATING` before replica commit and do NOT dirty or lock the workspace.
 * - `staged` (`COMMITTED`): 1+ validated mutations committed cleanly to the isolated replica.
 * - `locked` (`LOCKED_ABORTED`): a host/replica write threw mid-commit (`MUTATING`) or an uncaught
 *   sandbox runtime error aborted the transaction; replica is tainted and permanently locked.
 *   Even if user JS wraps calls in `try { ... } catch {}` and swallows the exception, subsequent
 *   `SlidesApp` calls, `exportMutations()`, and `push()` unconditionally throw `WorkspaceLockedError`.
 * - `pushed` (`READBACK_VERIFIED`): mutations atomically saved to target and verified via automatic readback.
 */
export class Workspace {
  private readonly replica: HostMutationPort;
  private readonly stagedMutations: ScriptMutation[] = [];
  private readonly touchedSlides = new Set<string>();
  private state: WorkspaceState = 'clean';
  private lifecyclePhase: WorkspaceLifecyclePhase = 'CLEAN';
  private lockReason: string | null = null;

  constructor(replica: HostMutationPort) {
    this.replica = replica;
  }

  public getState(): WorkspaceState {
    return this.state;
  }

  public getLifecyclePhase(): WorkspaceLifecyclePhase {
    return this.lifecyclePhase;
  }

  public isLocked(): boolean {
    return this.state === 'locked';
  }

  public getLockReason(): string | null {
    return this.lockReason;
  }

  public getStagedCount(): number {
    return this.stagedMutations.length;
  }

  public getTouchedSlideIds(): readonly string[] {
    return [...this.touchedSlides];
  }

  public lock(reason: unknown): void {
    const detail = reason instanceof Error ? reason.message : String(reason);
    if (this.state !== 'locked') {
      this.state = 'locked';
      this.lifecyclePhase = 'LOCKED_ABORTED';
      this.lockReason = detail;
    }
  }

  public assertNotLocked(): void {
    if (this.state === 'locked') {
      throw new WorkspaceLockedError(this.lockReason ?? 'unknown mid-write error');
    }
  }

  private assertWritable(): void {
    this.assertNotLocked();
    if (this.state === 'pushed') {
      throw new WorkspaceStateError('Workspace has already been pushed and finalized.');
    }
  }

  /**
   * Creates a guarded `HostMutationPort` to pass into `createSlidesApp(port)`.
   * Pre-validation exceptions thrown in Layer 2 (or `preValidate`) never enter `MUTATING`;
   * any exception thrown inside `replica.commitMutation` immediately locks the workspace.
   */
  public createHostPort(
    preValidate?: (mutation: ScriptMutation) => void,
  ): HostMutationPort {
    const port: HostMutationPort = {
      getInitialState: (): PresentationInitState => {
        this.assertWritable();
        return this.replica.getInitialState();
      },
      allocateId: (prefix: 's' | 'e' | 'f'): string => {
        this.assertWritable();
        return this.replica.allocateId(prefix);
      },
      commitMutation: (mutation: ScriptMutation): void => {
        this.assertWritable();

        const previousPhase: WorkspaceLifecyclePhase =
          this.stagedMutations.length > 0 ? 'COMMITTED' : 'CLEAN';
        this.lifecyclePhase = 'VALIDATING';

        // Optional extra pre-validation hook: runs BEFORE touching the replica.
        if (preValidate) {
          try {
            preValidate(mutation);
          } catch (err) {
            this.lifecyclePhase = previousPhase;
            throw err;
          }
        }

        this.lifecyclePhase = 'MUTATING';
        try {
          this.replica.commitMutation(mutation);
          this.stagedMutations.push(mutation);
          collectTouchedSlideIdsFromMutation(mutation, this.touchedSlides);
          if (this.state === 'clean') {
            this.state = 'staged';
          }
          this.lifecyclePhase = 'COMMITTED';
        } catch (err) {
          if (err instanceof ScriptValidationError || err instanceof DeletedHandleError) {
            this.lifecyclePhase = previousPhase;
            throw err;
          }
          this.lock(err);
          throw err;
        }
      },
      ...(this.replica.listTemplates
        ? {
            listTemplates: (kind?: TemplateAssetKind): TemplateSummary[] => {
              this.assertWritable();
              return this.replica.listTemplates!(kind);
            },
          }
        : {}),
      ...(this.replica.inspectTemplate
        ? {
            inspectTemplate: (kind: TemplateAssetKind, id: string): TemplateContractDetail => {
              this.assertWritable();
              return this.replica.inspectTemplate!(kind, id);
            },
          }
        : {}),
    };

    return port;
  }

  public exportMutations(): readonly ScriptMutation[] {
    this.assertNotLocked();
    return [...this.stagedMutations];
  }

  public async push(
    target: WorkspacePushTarget,
    options: WorkspacePushOptions = {},
  ): Promise<WorkspacePushResult> {
    this.assertNotLocked();
    if (this.state === 'pushed') {
      throw new WorkspaceStateError('Workspace has already been pushed.');
    }

    const dryRun = options.dryRun === true;
    const count = this.stagedMutations.length;
    const touchedSlideIds = this.getTouchedSlideIds();
    const pagesLabel =
      touchedSlideIds.length > 0 ? `[${touchedSlideIds.join(', ')}]` : 'none';
    const durationSuffix =
      options.durationMs !== undefined ? `; ${options.durationMs}ms` : '';

    if (dryRun) {
      this.lifecyclePhase = 'DRY_RUN_DONE';
      return {
        committed: false,
        dryRun: true,
        mutationCount: count,
        readbackVerified: false,
        touchedSlideIds,
        ...(options.durationMs !== undefined ? { durationMs: options.durationMs } : {}),
        summary: `[dry-run] Validated ${count} mutation(s) on isolated replica (pages: ${pagesLabel}${durationSuffix}); target file untouched.`,
      };
    }

    this.lifecyclePhase = 'PUSHED';
    const verify = await target.saveAndVerifyReadback(this.stagedMutations);
    if (!verify.integrityValid) {
      this.lock('Post-save readback OOXML integrity verification failed');
      throw new WorkspaceLockedError(this.lockReason ?? 'readback verification failed');
    }

    this.state = 'pushed';
    this.lifecyclePhase = 'READBACK_VERIFIED';
    return {
      committed: true,
      dryRun: false,
      mutationCount: count,
      readbackVerified: true,
      slideCount: verify.slideCount,
      touchedSlideIds,
      ...(options.durationMs !== undefined ? { durationMs: options.durationMs } : {}),
      summary: `Committed ${count} mutation(s) and verified readback (${verify.slideCount} slide(s) intact; pages: ${pagesLabel}${durationSuffix}).`,
    };
  }
}
