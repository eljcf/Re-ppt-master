import { describe, expect, it } from 'vitest';
import {
  createSlidesApp,
  type HostMutationPort,
  type ScriptMutation,
  ScriptValidationError,
} from '@re-ppt-master/script-api';
import {
  executeSlideScript,
  Workspace,
  WorkspaceLockedError,
} from '@re-ppt-master/runtime';

function createFailableReplica(failOnMutationNumber?: number): {
  replica: HostMutationPort;
  applied: ScriptMutation[];
} {
  const applied: ScriptMutation[] = [];
  let seq = 1;
  let commitAttempts = 0;

  const replica: HostMutationPort = {
    getInitialState: () => ({
      id: 'prs_ws',
      widthPt: 960,
      heightPt: 540,
      slides: [
        {
          id: 'p01',
          backgroundHex: '#FFFFFF',
          elements: [],
        },
      ],
    }),
    allocateId: (prefix) => `${prefix}_${seq++}`,
    commitMutation: (m) => {
      commitAttempts += 1;
      if (failOnMutationNumber !== undefined && commitAttempts === failOnMutationNumber) {
        throw new Error('Simulated OOXML mid-write XML corruption failure');
      }
      applied.push(m);
    },
  };

  return { replica, applied };
}

describe('@re-ppt-master/runtime Workspace Git-like atomic commit state machine', () => {
  it('keeps Workspace clean (not locked) when pre-validation fails before replica commit', () => {
    const { replica, applied } = createFailableReplica();
    const workspace = new Workspace(replica);
    const app = createSlidesApp(workspace.createHostPort());
    const slide = app.getActivePresentation().getSlides()[0]!;

    expect(workspace.getState()).toBe('clean');
    expect(() => slide.insertShape('RECTANGLE', 10, 10, -100, 50)).toThrow(ScriptValidationError);

    expect(workspace.isLocked()).toBe(false);
    expect(workspace.getState()).toBe('clean');
    expect(applied).toHaveLength(0);
    expect(workspace.exportMutations()).toHaveLength(0);
  });

  it('locks Workspace immediately on mid-write failure and refuses exportMutations()/push() even if user JS swallows the error via try/catch', async () => {
    const { replica } = createFailableReplica(2);
    let saveCalled = false;

    // User script performs 1 valid write, then wraps the 2nd failing write in try/catch and swallows it!
    const sneakyScript = `
      const slide = SlidesApp.getActivePresentation().getSlides()[0];
      slide.insertTextBox("First valid box", 40, 40, 200, 40);
      try {
        slide.insertTextBox("Second box triggers mid-write failure", 40, 100, 200, 40);
      } catch (e) {
        // Intentionally swallow host exception inside script!
      }
    `;

    await expect(
      executeSlideScript({
        scriptCode: sneakyScript,
        replicaPort: replica,
        pushTarget: {
          saveAndVerifyReadback: async () => {
            saveCalled = true;
            return { slideCount: 1, integrityValid: true };
          },
        },
      }),
    ).rejects.toThrow(WorkspaceLockedError);

    // Target PPTX must NEVER be written with half-baked mutations!
    expect(saveCalled).toBe(false);
  });

  it(' also rejects exportMutations() directly on a locked Workspace instance', () => {
    const { replica } = createFailableReplica(1);
    const workspace = new Workspace(replica);
    const app = createSlidesApp(workspace.createHostPort());
    const slide = app.getActivePresentation().getSlides()[0]!;

    try {
      slide.insertTextBox('Boom', 20, 20, 100, 30);
    } catch {
      // swallow
    }

    expect(workspace.isLocked()).toBe(true);
    expect(workspace.getState()).toBe('locked');
    expect(() => workspace.exportMutations()).toThrow(WorkspaceLockedError);
  });

  it('commits atomically with automatic readback verification by default, and skips save on dryRun=true', async () => {
    const { replica: dryReplica } = createFailableReplica();
    let drySaved = false;
    const dryRes = await executeSlideScript({
      scriptCode: 'SlidesApp.getActivePresentation().getSlides()[0].insertTextBox("Hi", 10, 10, 100, 30);',
      replicaPort: dryReplica,
      options: { dryRun: true },
      pushTarget: {
        saveAndVerifyReadback: async () => {
          drySaved = true;
          return { slideCount: 1, integrityValid: true };
        },
      },
    });
    expect(dryRes.committed).toBe(false);
    expect(dryRes.dryRun).toBe(true);
    expect(drySaved).toBe(false);

    const { replica: liveReplica } = createFailableReplica();
    let liveSavedCount = 0;
    const liveRes = await executeSlideScript({
      scriptCode: 'SlidesApp.getActivePresentation().getSlides()[0].insertTextBox("Hi", 10, 10, 100, 30);',
      replicaPort: liveReplica,
      pushTarget: {
        saveAndVerifyReadback: async (mutations) => {
          liveSavedCount = mutations.length;
          return { slideCount: 1, integrityValid: true };
        },
      },
    });
    expect(liveRes.committed).toBe(true);
    expect(liveRes.readbackVerified).toBe(true);
    expect(liveSavedCount).toBe(1);
  });
});
