import { readdirSync, readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { type OoxmlPackageSnapshot, OoxmlWorkspaceReplica } from '@re-ppt-master/adapter-ooxml';
import { executeSlideScript } from '@re-ppt-master/runtime';

const ROOT_DIR = resolve(dirname(fileURLToPath(import.meta.url)), '../..');

describe('OOXML save/reopen integrity & 4-layer architecture guardrails', () => {
  it('enforces SKILL.md <= 120 lines and zero external / Node fs / OOXML dependencies in @re-ppt-master/script-api', () => {
    const skillMdPath = join(ROOT_DIR, 'skills/re-ppt-master/SKILL.md');
    const skillLines = readFileSync(skillMdPath, 'utf8').split('\n');
    // `wc -l` counts newline characters; total lines including any trailing newline must be <= 120.
    const wcLineCount = skillLines[skillLines.length - 1] === ''
      ? skillLines.length - 1
      : skillLines.length;
    expect(wcLineCount).toBeLessThanOrEqual(120);

    const scriptApiPkg = JSON.parse(
      readFileSync(join(ROOT_DIR, 'packages/script-api/package.json'), 'utf8'),
    ) as {
      dependencies?: Record<string, string>;
      devDependencies?: Record<string, string>;
    };
    expect(Object.keys(scriptApiPkg.dependencies ?? {})).toHaveLength(0);
    expect(Object.keys(scriptApiPkg.devDependencies ?? {})).toHaveLength(0);

    const scriptApiSrcDir = join(ROOT_DIR, 'packages/script-api/src');
    for (const entry of readdirSync(scriptApiSrcDir)) {
      if (!entry.endsWith('.ts')) continue;
      const src = readFileSync(join(scriptApiSrcDir, entry), 'utf8');
      expect(src).not.toMatch(/from\s+['"]node:/);
      expect(src).not.toMatch(/from\s+['"](fs|path|child_process|jszip|fast-xml-parser)['"]/);
      expect(src).not.toMatch(/@re-ppt-master\/(adapter-ooxml|compiler-svg|runtime|cli|mcp-server)/);
    }
  });

  it('preserves relationship IDs, speaker notes, untouched slides, and UNSUPPORTED objects across save & reopen', async () => {
    let persistedSnapshot: OoxmlPackageSnapshot = {
      presentation: {
        id: 'enterprise_deck',
        widthPt: 960,
        heightPt: 540,
        slides: [
          {
            id: 'p01',
            backgroundHex: '#FFFFFF',
            hasNotes: true,
            elements: [
              {
                kind: 'SHAPE' as const,
                id: 'title_1',
                shapeType: 'TEXT_BOX' as const,
                left: 48,
                top: 36,
                width: 864,
                height: 48,
                text: '2025 Q4 Review',
              },
              {
                kind: 'UNSUPPORTED' as const,
                id: 'smartart_1',
                nativeType: 'SMARTART',
                left: 80,
                top: 120,
                width: 800,
                height: 320,
              },
            ],
          },
          {
            id: 'p02',
            backgroundHex: '#F7F6F2',
            elements: [],
          },
        ],
      },
      relationshipsByPart: {},
      preservedOpaqueParts: [
        'ppt/diagrams/data1.xml',
        'ppt/notesSlides/notesSlide1.xml',
        'ppt/slideMasters/slideMaster1.xml',
      ],
    };

    const replica = new OoxmlWorkspaceReplica(persistedSnapshot);
    await executeSlideScript({
      scriptCode: `
        const prs = SlidesApp.getActivePresentation();
        prs.replaceAllText("2025 Q4", "2026 Q1");
        const s0 = prs.getSlides()[0];
        s0.insertImage("ppt/media/logo.png", 820, 24, 96, 32);
      `,
      replicaPort: replica,
      pushTarget: {
        saveAndVerifyReadback: async () => {
          persistedSnapshot = replica.exportPackageSnapshot();
          const report = new OoxmlWorkspaceReplica(persistedSnapshot).verifyIntegrity();
          return {
            slideCount: report.slideCount,
            integrityValid: report.valid,
          };
        },
      },
    });

    const reopened = new OoxmlWorkspaceReplica(persistedSnapshot);
    const report = reopened.verifyIntegrity();
    expect(report.valid).toBe(true);
    expect(report.danglingRelationshipIds).toEqual([]);
    expect(report.preservedOpaquePartCount).toBe(3);

    const tree = reopened.toSlideTree();
    expect(tree.slideCount).toBe(2);
    expect(tree.pages[0]?.hasNotes).toBe(true);
    expect(tree.pages[0]?.elements[0]?.kind === 'SHAPE' && tree.pages[0].elements[0].text).toBe(
      '2026 Q1 Review',
    );
    expect(
      tree.pages[0]?.elements.some(
        (e) => e.kind === 'UNSUPPORTED' && e.nativeType === 'SMARTART',
      ),
    ).toBe(true);
  });
});
