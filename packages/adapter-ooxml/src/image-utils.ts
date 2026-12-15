import {
  decodeUtf8,
  getAttr,
  localNameOf,
  tryParseXmlDom,
} from './xml-utils.js';

export interface ImageDimensions {
  width: number;
  height: number;
}

export interface OoxmlSrcRect {
  l: number;
  t: number;
  r: number;
  b: number;
}

function readUint16BE(bytes: Uint8Array, offset: number): number {
  return ((bytes[offset]! << 8) | bytes[offset + 1]!) >>> 0;
}

function readUint16LE(bytes: Uint8Array, offset: number): number {
  return (bytes[offset]! | (bytes[offset + 1]! << 8)) >>> 0;
}

function readUint24LE(bytes: Uint8Array, offset: number): number {
  return (
    (bytes[offset]! | (bytes[offset + 1]! << 8) | (bytes[offset + 2]! << 16)) >>> 0
  );
}

function readUint32BE(bytes: Uint8Array, offset: number): number {
  return (
    ((bytes[offset]! * 0x1000000) +
      ((bytes[offset + 1]! << 16) | (bytes[offset + 2]! << 8) | bytes[offset + 3]!)) >>>
    0
  );
}

function readUint32LE(bytes: Uint8Array, offset: number): number {
  return (
    (bytes[offset]! |
      (bytes[offset + 1]! << 8) |
      (bytes[offset + 2]! << 16) |
      (bytes[offset + 3]! * 0x1000000)) >>>
    0
  );
}

function asciiAt(bytes: Uint8Array, offset: number, length: number): string {
  if (offset + length > bytes.length) return '';
  let out = '';
  for (let i = 0; i < length; i += 1) {
    out += String.fromCharCode(bytes[offset + i]!);
  }
  return out;
}

function sniffPngDimensions(bytes: Uint8Array): ImageDimensions | null {
  // PNG 8-byte signature: 89 50 4E 47 0D 0A 1A 0A, followed by IHDR chunk (4-byte len + 'IHDR' + 4-byte W + 4-byte H)
  if (
    bytes.length < 24 ||
    bytes[0] !== 0x89 ||
    bytes[1] !== 0x50 ||
    bytes[2] !== 0x4e ||
    bytes[3] !== 0x47 ||
    bytes[4] !== 0x0d ||
    bytes[5] !== 0x0a ||
    bytes[6] !== 0x1a ||
    bytes[7] !== 0x0a
  ) {
    return null;
  }
  if (asciiAt(bytes, 12, 4) !== 'IHDR') {
    return null;
  }
  const width = readUint32BE(bytes, 16);
  const height = readUint32BE(bytes, 20);
  return width > 0 && height > 0 ? { width, height } : null;
}

function isJpegSofMarker(marker: number): boolean {
  // SOF0..SOF15 are 0xC0..0xCF excluding DHT (0xC4), JPG (0xC8), and DAC (0xCC)
  return (
    marker >= 0xc0 &&
    marker <= 0xcf &&
    marker !== 0xc4 &&
    marker !== 0xc8 &&
    marker !== 0xcc
  );
}

function sniffJpegDimensions(bytes: Uint8Array): ImageDimensions | null {
  if (bytes.length < 4 || bytes[0] !== 0xff || bytes[1] !== 0xd8) {
    return null;
  }

  let offset = 2;
  while (offset < bytes.length) {
    // Advance to next 0xFF marker prefix
    if (bytes[offset] !== 0xff) {
      offset += 1;
      continue;
    }
    // Skip consecutive 0xFF fill bytes
    while (offset < bytes.length && bytes[offset] === 0xff) {
      offset += 1;
    }
    if (offset >= bytes.length) break;

    const marker = bytes[offset]!;
    offset += 1;

    // Standalone markers without payload
    if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
      continue;
    }
    // Stop at EOI (0xD9) or SOS (0xDA)
    if (marker === 0xd9 || marker === 0xda) {
      break;
    }

    if (offset + 2 > bytes.length) break;
    const segmentLength = readUint16BE(bytes, offset);
    if (segmentLength < 2) break;

    if (isJpegSofMarker(marker)) {
      // Frame header: [Lf(2), P(1), Y=height(2 BE), X=width(2 BE), ...]
      if (offset + 7 > bytes.length) return null;
      const height = readUint16BE(bytes, offset + 3);
      const width = readUint16BE(bytes, offset + 5);
      return width > 0 && height > 0 ? { width, height } : null;
    }

    offset += segmentLength;
  }

  return null;
}

function sniffGifDimensions(bytes: Uint8Array): ImageDimensions | null {
  if (bytes.length < 10) return null;
  const sig = asciiAt(bytes, 0, 6);
  if (sig !== 'GIF87a' && sig !== 'GIF89a') {
    return null;
  }
  const width = readUint16LE(bytes, 6);
  const height = readUint16LE(bytes, 8);
  return width > 0 && height > 0 ? { width, height } : null;
}

function sniffWebpDimensions(bytes: Uint8Array): ImageDimensions | null {
  if (
    bytes.length < 20 ||
    asciiAt(bytes, 0, 4) !== 'RIFF' ||
    asciiAt(bytes, 8, 4) !== 'WEBP'
  ) {
    return null;
  }

  let offset = 12;
  while (offset + 8 <= bytes.length) {
    const fourCC = asciiAt(bytes, offset, 4);
    const chunkSize = readUint32LE(bytes, offset + 4);
    const dataOffset = offset + 8;

    if (fourCC === 'VP8X') {
      if (dataOffset + 10 > bytes.length) return null;
      const width = readUint24LE(bytes, dataOffset + 4) + 1;
      const height = readUint24LE(bytes, dataOffset + 7) + 1;
      return width > 0 && height > 0 ? { width, height } : null;
    }

    if (fourCC === 'VP8 ') {
      if (dataOffset + 10 > bytes.length) return null;
      // VP8 keyframe start code: 0x9D 0x01 0x2A at dataOffset + 3..5
      if (
        bytes[dataOffset + 3] !== 0x9d ||
        bytes[dataOffset + 4] !== 0x01 ||
        bytes[dataOffset + 5] !== 0x2a
      ) {
        return null;
      }
      const width = readUint16LE(bytes, dataOffset + 6) & 0x3fff;
      const height = readUint16LE(bytes, dataOffset + 8) & 0x3fff;
      return width > 0 && height > 0 ? { width, height } : null;
    }

    if (fourCC === 'VP8L') {
      if (dataOffset + 5 > bytes.length) return null;
      // VP8L signature byte: 0x2F
      if (bytes[dataOffset] !== 0x2f) return null;
      const packed = readUint32LE(bytes, dataOffset + 1);
      const width = (packed & 0x3fff) + 1;
      const height = ((packed >>> 14) & 0x3fff) + 1;
      return width > 0 && height > 0 ? { width, height } : null;
    }

    const paddedChunkSize = chunkSize + (chunkSize & 1);
    if (paddedChunkSize <= 0 || dataOffset + paddedChunkSize > bytes.length) {
      break;
    }
    offset = dataOffset + paddedChunkSize;
  }

  return null;
}

function parseSvgLengthToPx(raw: string | null): number | undefined {
  if (!raw) return undefined;
  const trimmed = raw.trim();
  if (!trimmed || trimmed.endsWith('%')) return undefined;
  const match = /^([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)\s*([a-zA-Z]*)$/.exec(trimmed);
  if (!match) return undefined;
  const value = Number.parseFloat(match[1]!);
  if (!Number.isFinite(value) || value <= 0) return undefined;
  const unit = (match[2] ?? '').toLowerCase();
  switch (unit) {
    case '':
    case 'px':
      return value;
    case 'pt':
      return value * (96 / 72);
    case 'pc':
      return value * 16;
    case 'in':
      return value * 96;
    case 'cm':
      return value * (96 / 2.54);
    case 'mm':
      return value * (96 / 25.4);
    default:
      return value;
  }
}

function parseSvgViewBox(raw: string | null): ImageDimensions | null {
  if (!raw) return null;
  const parts = raw
    .trim()
    .split(/[\s,]+/)
    .map((token) => Number.parseFloat(token));
  if (parts.length !== 4) return null;
  const vbW = parts[2]!;
  const vbH = parts[3]!;
  if (!Number.isFinite(vbW) || !Number.isFinite(vbH) || vbW <= 0 || vbH <= 0) {
    return null;
  }
  return { width: vbW, height: vbH };
}

function looksLikeXmlOrSvgBytes(bytes: Uint8Array): boolean {
  // Skip UTF-8 BOM and leading ASCII whitespace
  let i = 0;
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    i = 3;
  }
  while (
    i < bytes.length &&
    (bytes[i] === 0x20 || bytes[i] === 0x09 || bytes[i] === 0x0a || bytes[i] === 0x0d)
  ) {
    i += 1;
  }
  return i < bytes.length && bytes[i] === 0x3c; // '<'
}

function sniffSvgDimensions(bytes: Uint8Array): ImageDimensions | null {
  if (!looksLikeXmlOrSvgBytes(bytes)) return null;
  let xmlText: string;
  try {
    xmlText = decodeUtf8(bytes);
  } catch {
    return null;
  }
  const { doc, errors } = tryParseXmlDom(xmlText, 'image.svg');
  if (!doc || !doc.documentElement || errors.length > 0 || localNameOf(doc.documentElement) !== 'svg') {
    return null;
  }

  const root = doc.documentElement;
  const vbDims = parseSvgViewBox(getAttr(root, 'viewBox'));
  const explicitW = parseSvgLengthToPx(getAttr(root, 'width'));
  const explicitH = parseSvgLengthToPx(getAttr(root, 'height'));

  if (explicitW !== undefined && explicitH !== undefined) {
    return { width: explicitW, height: explicitH };
  }
  if (vbDims) {
    if (explicitW !== undefined) {
      return { width: explicitW, height: (explicitW * vbDims.height) / vbDims.width };
    }
    if (explicitH !== undefined) {
      return { width: (explicitH * vbDims.width) / vbDims.height, height: explicitH };
    }
    return vbDims;
  }
  return null;
}

export function detectImageFormatFromBytes(
  bytes: Uint8Array,
): { ext: string; mimeType: string } | null {
  if (
    bytes.length >= 8 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  ) {
    return { ext: 'png', mimeType: 'image/png' };
  }
  if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return { ext: 'jpeg', mimeType: 'image/jpeg' };
  }
  if (
    bytes.length >= 6 &&
    (asciiAt(bytes, 0, 6) === 'GIF87a' || asciiAt(bytes, 0, 6) === 'GIF89a')
  ) {
    return { ext: 'gif', mimeType: 'image/gif' };
  }
  if (
    bytes.length >= 12 &&
    asciiAt(bytes, 0, 4) === 'RIFF' &&
    asciiAt(bytes, 8, 4) === 'WEBP'
  ) {
    return { ext: 'webp', mimeType: 'image/webp' };
  }
  if (looksLikeXmlOrSvgBytes(bytes)) {
    const dims = sniffSvgDimensions(bytes);
    if (dims) {
      return { ext: 'svg', mimeType: 'image/svg+xml' };
    }
  }
  return null;
}

/**
 * Sniffs intrinsic pixel/viewBox width and height from PNG (`IHDR`),
 * JPEG (`SOF0`..`SOF15`), GIF (`GIF87a`/`GIF89a`), WebP (`VP8 `/`VP8L`/`VP8X`), and SVG (`viewBox` or `width`/`height`).
 */
export function sniffImageDimensions(
  bytes: Uint8Array,
  mimeType?: string,
): ImageDimensions | null {
  const mime = (mimeType ?? '').toLowerCase();

  if (mime.includes('png')) {
    return sniffPngDimensions(bytes);
  }
  if (mime.includes('jpeg') || mime.includes('jpg')) {
    return sniffJpegDimensions(bytes);
  }
  if (mime.includes('gif')) {
    return sniffGifDimensions(bytes);
  }
  if (mime.includes('webp')) {
    return sniffWebpDimensions(bytes);
  }
  if (mime.includes('svg')) {
    return sniffSvgDimensions(bytes);
  }

  return (
    sniffPngDimensions(bytes) ??
    sniffJpegDimensions(bytes) ??
    sniffGifDimensions(bytes) ??
    sniffWebpDimensions(bytes) ??
    sniffSvgDimensions(bytes)
  );
}

/**
 * Computes DrawingML `<a:srcRect l="..." t="..." r="..." b="..."/>` center-crop offsets
 * in `1/100,000` units (`100000 = 100%`) so an image fills `frameWPt x frameHPt` without aspect distortion.
 * Returns `{ l: 0, t: 0, r: 0, b: 0 }` when aspect ratios match within `1e-6` or inputs are non-positive.
 */
export function computeCenterCropSrcRect(
  imgW: number,
  imgH: number,
  frameWPt: number,
  frameHPt: number,
): OoxmlSrcRect {
  if (
    !Number.isFinite(imgW) ||
    !Number.isFinite(imgH) ||
    !Number.isFinite(frameWPt) ||
    !Number.isFinite(frameHPt) ||
    imgW <= 0 ||
    imgH <= 0 ||
    frameWPt <= 0 ||
    frameHPt <= 0
  ) {
    return { l: 0, t: 0, r: 0, b: 0 };
  }

  const rImg = imgW / imgH;
  const rFrame = frameWPt / frameHPt;

  if (rImg > rFrame + 1e-6) {
    const cropEach = Math.round(((1 - rFrame / rImg) / 2) * 100_000);
    if (cropEach > 0) {
      return { l: cropEach, t: 0, r: cropEach, b: 0 };
    }
  } else if (rImg < rFrame - 1e-6) {
    const cropEach = Math.round(((1 - rImg / rFrame) / 2) * 100_000);
    if (cropEach > 0) {
      return { l: 0, t: cropEach, r: 0, b: cropEach };
    }
  }

  return { l: 0, t: 0, r: 0, b: 0 };
}
