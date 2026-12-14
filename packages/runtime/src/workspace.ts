import {
  DeletedHandleError,
  type HostMutationPort,
  type PresentationInitState,
  type ScriptMutation,
  ScriptValidationError,
} from '@re-ppt-master/script-api';

export type WorkspaceState = 'clean' | 'staged' | 'locked' | 'pushed';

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
}

export interface WorkspacePushResult {
  readonly committed: boolean;
  readonly dryRun: boolean;
  readonly mutationCount: number;
  readonly readbackVerified: boolean;
  readonly slideCount?: number;
  readonly summary: string;
}

/**
 * Git-like isolated Workspace state machine:
 * - `clean`: cloned replica untouched; pre-validation failures (`ScriptValidationError` / `DeletedHandleError`)
 *   occur before replica commit and do NOT dirty or lock the workspace.
 * - `staged`: 1+ validated mutations committed cleanly to the isolated replica.
 * - `locked`: a host/replica write threw mid-commit; replica is tainted and permanently locked.
 *   Even if user JS wraps calls in `try { ... } catch {}` and swallows the exception,
 *   `exportMutations()` and `push()` unconditionally throw `WorkspaceLockedError`.
 * - `pushed`: mutations atomically saved to target and verified via automatic readback.
 */
export class Workspace {
  private readonly replica: HostMutationPort;
  private readonly stagedMutations: ScriptMutation[] = [];
  private state: WorkspaceState = 'clean';
  private lockReason: string | null = null;

  constructor(replica: HostMutationPort) {
    this.replica = replica;
  }

  public getState(): WorkspaceState {
    return this.state;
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

  public lock(reason: unknown): void {
    const detail = reason instanceof Error ? reason.message : String(reason);
    if (this.state !== 'locked') {
      this.state = 'locked';
      this.lockReason = detail;
    }
  }

  private assertWritable(): void {
    if (this.state === 'locked') {
      throw new WorkspaceLockedError(this.lockReason ?? 'unknown mid-write error');
    }
    if (this.state === 'pushed') {
      throw new WorkspaceStateError('Workspace has already been pushed and finalized.');
    }
  }

  /**
   * Creates a guarded `HostMutationPort` to pass into `createSlidesApp(port)`.
   * Pre-validation exceptions thrown in Layer 2 never enter `commitMutation`;
   * any exception thrown inside `replica.commitMutation` immediately locks the workspace.
   */
  public createHostPort(
    preValidate?: (mutation: ScriptMutation) => void,
  ): HostMutationPort {
    return {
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

        // Optional extra pre-validation hook: runs BEFORE touching the replica.
        if (preValidate) {
          preValidate(mutation);
        }

        try {
          this.replica.commitMutation(mutation);
          this.stagedMutations.push(mutation);
          if (this.state === 'clean') {
            this.state = 'staged';
          }
        } catch (err) {
          if (err instanceof ScriptValidationError || err instanceof DeletedHandleError) {
            throw err;
          }
          this.lock(err);
          throw err;
        }
      },
    };
  }

  public exportMutations(): readonly ScriptMutation[] {
    if (this.state === 'locked') {
      throw new WorkspaceLockedError(this.lockReason ?? 'unknown mid-write error');
    }
    return [...this.stagedMutations];
  }

  public async push(
    target: WorkspacePushTarget,
    options: WorkspacePushOptions = {},
  ): Promise<WorkspacePushResult> {
    if (this.state === 'locked') {
      throw new WorkspaceLockedError(this.lockReason ?? 'unknown mid-write error');
    }
    if (this.state === 'pushed') {
      throw new WorkspaceStateError('Workspace has already been pushed.');
    }

    const dryRun = options.dryRun === true;
    const count = this.stagedMutations.length;

    if (dryRun) {
      return {
        committed: false,
        dryRun: true,
        mutationCount: count,
        readbackVerified: false,
        summary: `[dry-run] Validated ${count} mutation(s) on isolated replica; target file untouched.`,
      };
    }

    const verify = await target.saveAndVerifyReadback(this.stagedMutations);
    if (!verify.integrityValid) {
      this.lock('Post-save readback OOXML integrity verification failed');
      throw new WorkspaceLockedError(this.lockReason ?? 'readback verification failed');
    }

    this.state = 'pushed';
    return {
      committed: true,
      dryRun: false,
      mutationCount: count,
      readbackVerified: true,
      slideCount: verify.slideCount,
      summary: `Committed ${count} mutation(s) and verified readback (${verify.slideCount} slide(s) intact).`,
    };
  }
}
