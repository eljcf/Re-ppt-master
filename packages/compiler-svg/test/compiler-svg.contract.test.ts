import { describe, expect, it } from 'vitest';
import {
  NativeTsSvgCompiler,
  PythonBridgeCompiler,
} from '@re-ppt-master/compiler-svg';

describe('@re-ppt-master/compiler-svg unified SvgCompilerPort contracts', () => {
  it('supports Phase-1 PythonBridgeCompiler and Phase-2 NativeTsSvgCompiler behind SvgCompilerPort', async () => {
    const bridgeCompiler = new PythonBridgeCompiler({
      upstreamRootDir: '/Users/razwu/Desktop/re-ppt-master/upstream/ppt-master',
      invoke: async (req) => ({
        ok: true,
        shapeTreeXml: `<p:sp><!-- compiled:${req.action} --></p:sp>`,
        embeddedMediaUris: [],
        diagnostics: [],
      }),
    });

    const nativeCompiler = new NativeTsSvgCompiler();

    const validInput = {
      svgMarkup: '<svg viewBox="0 0 960 540"><rect width="100" height="50"/></svg>',
      targetBoundsPt: { left: 0, top: 0, width: 960, height: 540 },
    };

    const bridgeOut = await bridgeCompiler.compile(validInput);
    expect(bridgeOut.backend).toBe('python-bridge');
    expect(bridgeOut.shapeTreeXml).toContain('svg_to_drawingml');

    const nativeOut = await nativeCompiler.compile(validInput);
    expect(nativeOut.backend).toBe('native-ts');

    await expect(
      bridgeCompiler.compile({
        ...validInput,
        svgMarkup: '<html>invalid</html>',
      }),
    ).rejects.toThrow(/SVG pre-compile quality check failed/);
  });
});
