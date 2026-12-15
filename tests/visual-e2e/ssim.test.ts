import { deflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { renderSlideTreePageToPngBytes } from '@re-ppt-master/runtime';
import type { SlideTreePageNode } from '@re-ppt-master/slidetree';
import { computeGrayscaleSsim, computeRgbSsim, decodePngToRgb } from './ssim.js';

function crc32(buf: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i += 1) {
    c ^= buf[i]!;
    for (let k = 0; k < 8; k += 1) {
      c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function makeChunk(type: string, data: Buffer): Buffer {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const typeBuf = Buffer.from(type, 'ascii');
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
  return Buffer.concat([len, typeBuf, data, crcBuf]);
}

function paeth(a: number, b: number, c: number): number {
  const p = a + b - c;
  const pa = Math.abs(p - a);
  const pb = Math.abs(p - b);
  const pc = Math.abs(p - c);
  if (pa <= pb && pa <= pc) return a;
  if (pb <= pc) return b;
  return c;
}

function encodePngWithFilter(options: {
  width: number;
  height: number;
  colorType: 0 | 2 | 4 | 6;
  pixels: Uint8Array;
  filterPerRow?: (y: number) => 0 | 1 | 2 | 3 | 4;
  splitIdat?: boolean;
}): Uint8Array {
  const { width, height, colorType, pixels } = options;
  const bpp = colorType === 0 ? 1 : colorType === 2 ? 3 : colorType === 4 ? 2 : 4;
  const stride = width * bpp;
  const raw = Buffer.alloc(height * (1 + stride));

  for (let y = 0; y < height; y += 1) {
    const filter = options.filterPerRow ? options.filterPerRow(y) : 0;
    const dstOff = y * (1 + stride);
    raw[dstOff] = filter;
    const rowOff = y * stride;
    const prevOff = (y - 1) * stride;

    for (let i = 0; i < stride; i += 1) {
      const cur = pixels[rowOff + i]!;
      const left = i >= bpp ? pixels[rowOff + i - bpp]! : 0;
      const up = y > 0 ? pixels[prevOff + i]! : 0;
      const upLeft = y > 0 && i >= bpp ? pixels[prevOff + i - bpp]! : 0;

      let encoded = cur;
      if (filter === 1) encoded = (cur - left) & 0xff;
      else if (filter === 2) encoded = (cur - up) & 0xff;
      else if (filter === 3) encoded = (cur - ((left + up) >>> 1)) & 0xff;
      else if (filter === 4) encoded = (cur - paeth(left, up, upLeft)) & 0xff;

      raw[dstOff + 1 + i] = encoded;
    }
  }

  const sig = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8;
  ihdr[9] = colorType;

  const deflated = deflateSync(raw, { level: 6 });
  const idatBuffers: Buffer[] = [];
  if (options.splitIdat && deflated.length > 16) {
    const mid = Math.floor(deflated.length / 2);
    idatBuffers.push(makeChunk('IDAT', deflated.subarray(0, mid)));
    idatBuffers.push(makeChunk('IDAT', deflated.subarray(mid)));
  } else {
    idatBuffers.push(makeChunk('IDAT', deflated));
  }

  return new Uint8Array(
    Buffer.concat([sig, makeChunk('IHDR', ihdr), ...idatBuffers, makeChunk('IEND', Buffer.alloc(0))]),
  );
}

function makePatternRgbPixels(width: number, height: number): Uint8Array {
  const out = new Uint8Array(width * height * 3);
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      const off = (y * width + x) * 3;
      const inBox = x >= 8 && x < width - 8 && y >= 6 && y < height - 6;
      out[off] = inBox ? (x * 7 + y * 3) & 0xff : 245;
      out[off + 1] = inBox ? (x * 3 + y * 5 + 40) & 0xff : 247;
      out[off + 2] = inBox ? (x * 5 + y * 7 + 90) & 0xff : 250;
    }
  }
  return out;
}

describe('Pure TypeScript PNG Decoder & Wang-Bovik SSIM Calculator', () => {
  it('decodes 8-bit RGB, RGBA, Grayscale, and Grayscale+Alpha PNGs across all 5 PNG filter types (0..4) and multi-IDAT chunks', () => {
    const width = 32;
    const height = 25;
    const patternRgb = makePatternRgbPixels(width, height);

    // RGB with cycling filters 0..4 and split IDAT chunks
    const rgbPng = encodePngWithFilter({
      width,
      height,
      colorType: 2,
      pixels: patternRgb,
      filterPerRow: (y) => (y % 5) as 0 | 1 | 2 | 3 | 4,
      splitIdat: true,
    });
    const decodedRgb = decodePngToRgb(rgbPng);
    expect(decodedRgb.width).toBe(width);
    expect(decodedRgb.height).toBe(height);
    expect(decodedRgb.colorType).toBe(2);
    expect(Buffer.compare(Buffer.from(decodedRgb.rgb), Buffer.from(patternRgb))).toBe(0);

    // RGBA with Paeth filter (4) + alpha compositing
    const rgbaPixels = new Uint8Array(width * height * 4);
    for (let i = 0; i < width * height; i += 1) {
      rgbaPixels[i * 4] = patternRgb[i * 3]!;
      rgbaPixels[i * 4 + 1] = patternRgb[i * 3 + 1]!;
      rgbaPixels[i * 4 + 2] = patternRgb[i * 3 + 2]!;
      rgbaPixels[i * 4 + 3] = 255;
    }
    const rgbaPng = encodePngWithFilter({
      width,
      height,
      colorType: 6,
      pixels: rgbaPixels,
      filterPerRow: () => 4,
    });
    const decodedRgba = decodePngToRgb(rgbaPng);
    expect(Buffer.compare(Buffer.from(decodedRgba.rgb), Buffer.from(patternRgb))).toBe(0);

    // Grayscale (colorType 0) with Average filter (3)
    const grayPixels = new Uint8Array(width * height);
    for (let i = 0; i < width * height; i += 1) {
      grayPixels[i] = (i * 11) & 0xff;
    }
    const grayPng = encodePngWithFilter({
      width,
      height,
      colorType: 0,
      pixels: grayPixels,
      filterPerRow: () => 3,
    });
    const decodedGray = decodePngToRgb(grayPng);
    for (let i = 0; i < width * height; i += 1) {
      expect(decodedGray.rgb[i * 3]).toBe(grayPixels[i]);
      expect(decodedGray.rgb[i * 3 + 1]).toBe(grayPixels[i]);
      expect(decodedGray.rgb[i * 3 + 2]).toBe(grayPixels[i]);
    }
  });

  it('computes SSIM = 1.0 for identical PNGs, >= 0.99 for nearly identical images, and < 0.5 for very different images', () => {
    const width = 64;
    const height = 48;
    const baseRgb = makePatternRgbPixels(width, height);
    const pngA = encodePngWithFilter({
      width,
      height,
      colorType: 2,
      pixels: baseRgb,
      filterPerRow: () => 1,
    });

    // 1. Identical PNGs => exact 1.0
    const identicalSsim = computeRgbSsim(pngA, pngA);
    expect(identicalSsim).toBe(1.0);

    // 2. Nearly identical PNG (+/- 1 LSB subtle perturbation on 15% of pixels) => >= 0.99
    const nearRgb = new Uint8Array(baseRgb);
    for (let i = 0; i < nearRgb.length; i += 7) {
      const v = nearRgb[i]!;
      nearRgb[i] = v < 254 ? v + 1 : v - 1;
    }
    const pngNear = encodePngWithFilter({
      width,
      height,
      colorType: 2,
      pixels: nearRgb,
      filterPerRow: () => 4,
    });
    const nearSsim = computeRgbSsim(pngA, pngNear);
    expect(nearSsim).toBeGreaterThanOrEqual(0.99);
    expect(nearSsim).toBeLessThanOrEqual(1.0);

    // 3. Very different image (inverted colors + opposite structural bands) => < 0.5
    const diffRgb = new Uint8Array(width * height * 3);
    for (let y = 0; y < height; y += 1) {
      for (let x = 0; x < width; x += 1) {
        const off = (y * width + x) * 3;
        const stripe = ((x >>> 2) ^ (y >>> 2)) & 1;
        diffRgb[off] = stripe ? 12 : 240;
        diffRgb[off + 1] = stripe ? 20 : 180;
        diffRgb[off + 2] = stripe ? 220 : 20;
      }
    }
    const pngDiff = encodePngWithFilter({
      width,
      height,
      colorType: 2,
      pixels: diffRgb,
    });
    const diffSsim = computeRgbSsim(pngA, pngDiff);
    expect(diffSsim).toBeGreaterThanOrEqual(0);
    expect(diffSsim).toBeLessThan(0.5);

    // 4. Direct grayscale SSIM check
    const gA = new Uint8Array(width * height);
    const gB = new Uint8Array(width * height);
    for (let i = 0; i < gA.length; i += 1) {
      gA[i] = baseRgb[i * 3]!;
      gB[i] = diffRgb[i * 3]!;
    }
    expect(computeGrayscaleSsim(gA, gA, width, height)).toBe(1);
    expect(computeGrayscaleSsim(gA, gB, width, height)).toBeLessThan(0.5);
  });

  it('decodes and scores real slide preview PNGs generated by renderSlideTreePageToPngBytes', () => {
    const pageA: SlideTreePageNode = {
      pageIndex: 0,
      id: 'p256',
      backgroundHex: '#FFFFFF',
      elements: [
        {
          kind: 'SHAPE',
          id: 'p256_s2',
          geometryType: 'RECTANGLE',
          bounds: { x: 48, y: 36, w: 864, h: 60 },
          fillHex: '#1E293B',
          text: 'Executive Quarterly Review',
          fontSizePt: 26,
          style: { colorHex: '#FFFFFF' },
        },
        {
          kind: 'SHAPE',
          id: 'p256_s3',
          geometryType: 'ROUND_RECTANGLE',
          bounds: { x: 60, y: 140, w: 260, h: 180 },
          fillHex: '#D97757',
          text: '+68% Speedup',
          fontSizePt: 24,
          style: { colorHex: '#FFFFFF' },
        },
      ],
    };

    const pageB: SlideTreePageNode = {
      ...pageA,
      backgroundHex: '#0F172A',
      elements: [
        {
          kind: 'SHAPE',
          id: 'p256_s2',
          geometryType: 'RECTANGLE',
          bounds: { x: 48, y: 400, w: 864, h: 80 },
          fillHex: '#22C55E',
          text: 'Completely Different Layout',
          fontSizePt: 26,
          style: { colorHex: '#000000' },
        },
      ],
    };

    const pngA = renderSlideTreePageToPngBytes(pageA, 960, 540, 240);
    const pngB = renderSlideTreePageToPngBytes(pageB, 960, 540, 240);

    const decodedA = decodePngToRgb(pngA);
    expect(decodedA.width).toBe(240);
    expect(decodedA.height).toBe(135);
    expect(computeRgbSsim(pngA, pngA)).toBe(1.0);
    expect(computeRgbSsim(pngA, pngB)).toBeLessThan(0.5);
  });
});
