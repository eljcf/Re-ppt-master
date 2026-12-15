import { describe, expect, it } from 'vitest';
import { CliParseError, parseCliArgs, runCli } from '@re-ppt-master/cli';

describe('@re-ppt-master/cli native stdin (-), inline (-e), and single-step atomic commit', () => {
  it('supports native CLI stdin (-) and inline (-e) execution with default direct commit and rejects standalone diff', async () => {
    const inlineParsed = parseCliArgs([
      'exec',
      '--file',
      'deck.pptx',
      '-e',
      'SlidesApp.getActivePresentation().appendSlide()',
    ]);
    expect(inlineParsed.command).toBe('exec');
    if (inlineParsed.command === 'exec') {
      expect(inlineParsed.dryRun).toBe(false);
      expect(inlineParsed.source).toEqual({
        mode: 'inline',
        code: 'SlidesApp.getActivePresentation().appendSlide()',
      });
    }

    const stdinParsed = parseCliArgs(['exec', '-', '--file', 'deck.pptx', '--dry-run']);
    if (stdinParsed.command === 'exec') {
      expect(stdinParsed.dryRun).toBe(true);
      expect(stdinParsed.source).toEqual({ mode: 'stdin' });
    }

    const inspectParsed = parseCliArgs([
      'inspect',
      'deck.pptx',
      '--pages',
      '0,2-4',
      '--elements',
      'p256_s2,p256_s4',
      '--fields',
      'text,style,table',
    ]);
    expect(inspectParsed.command).toBe('inspect');
    if (inspectParsed.command === 'inspect') {
      expect(inspectParsed.pageIndices).toEqual([0, 2, 3, 4]);
      expect(inspectParsed.elementIds).toEqual(['p256_s2', 'p256_s4']);
      expect(inspectParsed.fields).toEqual(['text', 'style', 'table']);
    }

    expect(() => parseCliArgs(['diff', 'deck.pptx'])).toThrow(CliParseError);

    let savedSlideCount = 0;
    const cliRes = await runCli(['exec', '-', '--file', 'demo.pptx'], {
      stdinText: `
        const prs = SlidesApp.getActivePresentation();
        const s = prs.appendSlide();
        s.insertTextBox("Hello PTC", 48, 36, 400, 50);
      `,
      saveSnapshot: async (_path, snap) => {
        savedSlideCount = snap.presentation.slides.length;
      },
    });

    expect(cliRes.exitCode).toBe(0);
    expect(savedSlideCount).toBe(1);
    expect(cliRes.stdout).toContain('Committed 2 mutation(s) and verified readback');
  });
});
