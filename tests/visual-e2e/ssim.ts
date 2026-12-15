import { inflateSync } from 'node:zlib';

const PNG_SIGNATURE = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);

export interface DecodedRgbImage {
  readonly width: number;
  readonly height: number;
  /** Packed 8-bit RGB pixels (`width * height * 3` bytes). */
  readonly rgb: Uint8Array;
  readonly colorType: number;
  readonly bitDepth: number;
}

export interface SsimOptions {
  /** Sliding square window side length in pixels (default `8`, clamped to `min(width, height)`). */
  readonly windowSize?: number;
  /** Wang-Bovik luminance stability constant `K1` (default `0.01`). */
  readonly k1?: number;
  /** Wang-Bovik contrast stability constant `K2` (default `0.03`). */
  readonly k2?: number;
}

function paethPredictor(a: number, b: number, c: number): number {
  const p = a + b - c;
  const pa = Math.abs(p - a);
  const pb = Math.abs(p - b);
  const pc = Math.abs(p - c);
  if (pa <= pb && pa <= pc) return a;
  if (pb <= pc) return b;
  return c;
}

function compositeOverWhite(channel: number, alpha: number): number {
  if (alpha >= 255) return channel;
  if (alpha <= 0) return 255;
  return Math.round((channel * alpha + 255 * (255 - alpha)) / 255);
}

/**
 * Pure TypeScript PNG decoder supporting 8-bit Grayscale (0), Truecolor RGB (2),
 * Indexed PLTE (3), Grayscale+Alpha (4), and Truecolor RGBA (6) with all 5 PNG
 * scanline filters (0=None, 1=Sub, 2=Up, 3=Average, 4=Paeth) via `node:zlib` `inflateSync`.
 */
export function decodePngToRgb(pngBytes: Uint8Array): DecodedRgbImage {
  if (pngBytes.byteLength < 33) {
    throw new Error(`Invalid PNG: payload too short (${pngBytes.byteLength} bytes).`);
  }
  for (let i = 0; i < PNG_SIGNATURE.length; i += 1) {
    if (pngBytes[i] !== PNG_SIGNATURE[i]) {
      throw new Error('Invalid PNG signature.');
    }
  }

  const view = new DataView(pngBytes.buffer, pngBytes.byteOffset, pngBytes.byteLength);
  let offset = 8;
  let width = 0;
  let height = 0;
  let bitDepth = 0;
  let colorType = -1;
  let hasIhdr = false;
  let palette: Uint8Array | undefined;
  const idatChunks: Uint8Array[] = [];

  while (offset + 12 <= pngBytes.byteLength) {
    const chunkLen = view.getUint32(offset, false);
    const type = String.fromCharCode(
      pngBytes[offset + 4]!,
      pngBytes[offset + 5]!,
      pngBytes[offset + 6]!,
      pngBytes[offset + 7]!,
    );
    const dataStart = offset + 8;
    const dataEnd = dataStart + chunkLen;
    if (dataEnd + 4 > pngBytes.byteLength) {
      throw new Error(`Truncated PNG chunk "${type}" at offset ${offset}.`);
    }
    const chunkData = pngBytes.subarray(dataStart, dataEnd);
    offset = dataEnd + 4; // skip 4-byte CRC

    if (type === 'IHDR') {
      if (chunkLen !== 13) {
        throw new Error(`Invalid IHDR length: ${chunkLen}.`);
      }
      const ihdrView = new DataView(chunkData.buffer, chunkData.byteOffset, chunkData.byteLength);
      width = ihdrView.getUint32(0, false);
      height = ihdrView.getUint32(4, false);
      bitDepth = chunkData[8]!;
      colorType = chunkData[9]!;
      const compressionMethod = chunkData[10]!;
      const filterMethod = chunkData[11]!;
      const interlaceMethod = chunkData[12]!;

      if (width <= 0 || height <= 0) {
        throw new Error(`Invalid PNG dimensions: ${width}x${height}.`);
      }
      if (bitDepth !== 8) {
        throw new Error(`Unsupported PNG bit depth ${bitDepth}: only 8-bit PNGs are supported.`);
      }
      if (compressionMethod !== 0 || filterMethod !== 0) {
        throw new Error(
          `Unsupported PNG compression/filter method (${compressionMethod}/${filterMethod}).`,
        );
      }
      if (interlaceMethod !== 0) {
        throw new Error('Unsupported interlaced PNG (Adam7): only non-interlaced PNGs are supported.');
      }
      if (![0, 2, 3, 4, 6].includes(colorType)) {
        throw new Error(`Unsupported PNG color type: ${colorType}.`);
      }
      hasIhdr = true;
    } else if (type === 'PLTE') {
      palette = chunkData;
    } else if (type === 'IDAT') {
      idatChunks.push(chunkData);
    } else if (type === 'IEND') {
      break;
    }
  }

  if (!hasIhdr) {
    throw new Error('Invalid PNG: missing IHDR chunk.');
  }
  if (idatChunks.length === 0) {
    throw new Error('Invalid PNG: missing IDAT chunk.');
  }
  if (colorType === 3 && (!palette || palette.length < 3)) {
    throw new Error('Invalid indexed PNG: missing PLTE palette chunk.');
  }

  const totalIdatLen = idatChunks.reduce((acc, c) => acc + c.byteLength, 0);
  const compressed = new Uint8Array(totalIdatLen);
  let pos = 0;
  for (const chunk of idatChunks) {
    compressed.set(chunk, pos);
    pos += chunk.byteLength;
  }

  const inflated = new Uint8Array(inflateSync(compressed));
  const bpp =
    colorType === 0
      ? 1
      : colorType === 2
        ? 3
        : colorType === 3
          ? 1
          : colorType === 4
            ? 2
            : 4;
  const stride = width * bpp;
  const expectedInflatedLen = height * (1 + stride);
  if (inflated.byteLength < expectedInflatedLen) {
    throw new Error(
      `Inflated PNG scanlines shorter than expected (${inflated.byteLength} < ${expectedInflatedLen}).`,
    );
  }

  const rgb = new Uint8Array(width * height * 3);
  let prevRow = new Uint8Array(stride);
  let curRow = new Uint8Array(stride);

  for (let y = 0; y < height; y += 1) {
    const srcRowOffset = y * (1 + stride);
    const filterType = inflated[srcRowOffset]!;
    const rawStart = srcRowOffset + 1;

    switch (filterType) {
      case 0: // None
        for (let i = 0; i < stride; i += 1) {
          curRow[i] = inflated[rawStart + i]!;
        }
        break;
      case 1: // Sub
        for (let i = 0; i < stride; i += 1) {
          const left = i >= bpp ? curRow[i - bpp]! : 0;
          curRow[i] = (inflated[rawStart + i]! + left) & 0xff;
        }
        break;
      case 2: // Up
        for (let i = 0; i < stride; i += 1) {
          curRow[i] = (inflated[rawStart + i]! + prevRow[i]!) & 0xff;
        }
        break;
      case 3: // Average
        for (let i = 0; i < stride; i += 1) {
          const left = i >= bpp ? curRow[i - bpp]! : 0;
          const up = prevRow[i]!;
          curRow[i] = (inflated[rawStart + i]! + ((left + up) >>> 1)) & 0xff;
        }
        break;
      case 4: // Paeth
        for (let i = 0; i < stride; i += 1) {
          const left = i >= bpp ? curRow[i - bpp]! : 0;
          const up = prevRow[i]!;
          const upLeft = i >= bpp ? prevRow[i - bpp]! : 0;
          curRow[i] = (inflated[rawStart + i]! + paethPredictor(left, up, upLeft)) & 0xff;
        }
        break;
      default:
        throw new Error(`Unsupported PNG scanline filter type ${filterType} at row ${y}.`);
    }

    const dstRowOffset = y * width * 3;
    if (colorType === 2) {
      rgb.set(curRow, dstRowOffset);
    } else if (colorType === 6) {
      for (let x = 0; x < width; x += 1) {
        const s = x * 4;
        const d = dstRowOffset + x * 3;
        const alpha = curRow[s + 3]!;
        rgb[d] = compositeOverWhite(curRow[s]!, alpha);
        rgb[d + 1] = compositeOverWhite(curRow[s + 1]!, alpha);
        rgb[d + 2] = compositeOverWhite(curRow[s + 2]!, alpha);
      }
    } else if (colorType === 0) {
      for (let x = 0; x < width; x += 1) {
        const g = curRow[x]!;
        const d = dstRowOffset + x * 3;
        rgb[d] = g;
        rgb[d + 1] = g;
        rgb[d + 2] = g;
      }
    } else if (colorType === 4) {
      for (let x = 0; x < width; x += 1) {
        const g = compositeOverWhite(curRow[x * 2]!, curRow[x * 2 + 1]!);
        const d = dstRowOffset + x * 3;
        rgb[d] = g;
        rgb[d + 1] = g;
        rgb[d + 2] = g;
      }
    } else if (colorType === 3) {
      const pal = palette!;
      for (let x = 0; x < width; x += 1) {
        const idx = curRow[x]! * 3;
        const d = dstRowOffset + x * 3;
        rgb[d] = pal[idx] ?? 0;
        rgb[d + 1] = pal[idx + 1] ?? 0;
        rgb[d + 2] = pal[idx + 2] ?? 0;
      }
    }

    const swap = prevRow;
    prevRow = curRow;
    curRow = swap;
  }

  return { width, height, rgb, colorType, bitDepth };
}

function buildIntegralPlane(
  width: number,
  height: number,
  pixelAt: (idx: number) => number,
): Float64Array {
  const rowW = width + 1;
  const sat = new Float64Array(rowW * (height + 1));
  for (let y = 0; y < height; y += 1) {
    let rowRunning = 0;
    const curSatRow = (y + 1) * rowW;
    const prevSatRow = y * rowW;
    const pxRow = y * width;
    for (let x = 0; x < width; x += 1) {
      rowRunning += pixelAt(pxRow + x);
      sat[curSatRow + x + 1] = sat[prevSatRow + x + 1]! + rowRunning;
    }
  }
  return sat;
}

function queryBoxSum(
  sat: Float64Array,
  rowW: number,
  x0: number,
  y0: number,
  x1: number,
  y1: number,
): number {
  return (
    sat[y1 * rowW + x1]! -
    sat[y0 * rowW + x1]! -
    sat[y1 * rowW + x0]! +
    sat[y0 * rowW + x0]!
  );
}

/**
 * Computes the Wang-Bovik (2004) Structural Similarity Index (SSIM) over two single-channel
 * 8-bit grayscale planes (`width * height` bytes) in $O(W \cdot H)$ using 2D summed-area tables.
 * Returns a scalar clamped to `[0, 1]` (`1.0` for identical planes).
 */
export function computeGrayscaleSsim(
  grayA: Uint8Array,
  grayB: Uint8Array,
  width: number,
  height: number,
  options?: SsimOptions,
): number {
  const expectedLen = width * height;
  if (width <= 0 || height <= 0) {
    throw new Error(`Invalid image dimensions for SSIM: ${width}x${height}.`);
  }
  if (grayA.byteLength !== expectedLen || grayB.byteLength !== expectedLen) {
    throw new Error(
      `Grayscale buffer length mismatch: expected ${expectedLen}, got ${grayA.byteLength} and ${grayB.byteLength}.`,
    );
  }

  let identical = true;
  for (let i = 0; i < expectedLen; i += 1) {
    if (grayA[i] !== grayB[i]) {
      identical = false;
      break;
    }
  }
  if (identical) {
    return 1;
  }

  const win = Math.max(1, Math.min(options?.windowSize ?? 8, width, height));
  const area = win * win;
  const k1 = options?.k1 ?? 0.01;
  const k2 = options?.k2 ?? 0.03;
  const c1 = (k1 * 255) ** 2;
  const c2 = (k2 * 255) ** 2;

  const satX = buildIntegralPlane(width, height, (i) => grayA[i]!);
  const satY = buildIntegralPlane(width, height, (i) => grayB[i]!);
  const satX2 = buildIntegralPlane(width, height, (i) => {
    const v = grayA[i]!;
    return v * v;
  });
  const satY2 = buildIntegralPlane(width, height, (i) => {
    const v = grayB[i]!;
    return v * v;
  });
  const satXY = buildIntegralPlane(width, height, (i) => grayA[i]! * grayB[i]!);

  const rowW = width + 1;
  const maxX = width - win;
  const maxY = height - win;
  let ssimSum = 0;
  let windowCount = 0;

  for (let y = 0; y <= maxY; y += 1) {
    const y1 = y + win;
    for (let x = 0; x <= maxX; x += 1) {
      const x1 = x + win;
      const muX = queryBoxSum(satX, rowW, x, y, x1, y1) / area;
      const muY = queryBoxSum(satY, rowW, x, y, x1, y1) / area;
      const varX = Math.max(0, queryBoxSum(satX2, rowW, x, y, x1, y1) / area - muX * muX);
      const varY = Math.max(0, queryBoxSum(satY2, rowW, x, y, x1, y1) / area - muY * muY);
      const covXY = queryBoxSum(satXY, rowW, x, y, x1, y1) / area - muX * muY;

      const numerator = (2 * muX * muY + c1) * (2 * covXY + c2);
      const denominator = (muX * muX + muY * muY + c1) * (varX + varY + c2);
      ssimSum += denominator === 0 ? 1 : numerator / denominator;
      windowCount += 1;
    }
  }

  const mean = windowCount > 0 ? ssimSum / windowCount : 1;
  return Math.max(0, Math.min(1, mean));
}

function normalizeImageInput(input: DecodedRgbImage | Uint8Array): DecodedRgbImage {
  return input instanceof Uint8Array ? decodePngToRgb(input) : input;
}

/**
 * Computes the Wang-Bovik RGB Structural Similarity Index (mean across R, G, B planes)
 * over two `DecodedRgbImage` buffers or raw PNG `Uint8Array` payloads.
 * Returns a scalar in `[0, 1]`.
 */
export function computeRgbSsim(
  imgA: DecodedRgbImage | Uint8Array,
  imgB: DecodedRgbImage | Uint8Array,
  options?: SsimOptions,
): number {
  const a = normalizeImageInput(imgA);
  const b = normalizeImageInput(imgB);

  if (a.width !== b.width || a.height !== b.height) {
    throw new Error(
      `SSIM requires images with identical dimensions: got ${a.width}x${a.height} vs ${b.width}x${b.height}.`,
    );
  }

  const pixelCount = a.width * a.height;
  const rA = new Uint8Array(pixelCount);
  const gA = new Uint8Array(pixelCount);
  const bA = new Uint8Array(pixelCount);
  const rB = new Uint8Array(pixelCount);
  const gB = new Uint8Array(pixelCount);
  const bB = new Uint8Array(pixelCount);

  for (let i = 0; i < pixelCount; i += 1) {
    const off = i * 3;
    rA[i] = a.rgb[off]!;
    gA[i] = a.rgb[off + 1]!;
    bA[i] = a.rgb[off + 2]!;
    rB[i] = b.rgb[off]!;
    gB[i] = b.rgb[off + 1]!;
    bB[i] = b.rgb[off + 2]!;
  }

  const ssimR = computeGrayscaleSsim(rA, rB, a.width, a.height, options);
  const ssimG = computeGrayscaleSsim(gA, gB, a.width, a.height, options);
  const ssimB = computeGrayscaleSsim(bA, bB, a.width, a.height, options);
  return Math.max(0, Math.min(1, (ssimR + ssimG + ssimB) / 3));
}
