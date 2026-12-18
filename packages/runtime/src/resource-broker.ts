import { existsSync, readFileSync, realpathSync, statSync } from 'node:fs';
import { dirname, extname, isAbsolute, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { resolveTemplatesRootDir } from '@re-ppt-master/compiler-svg';
import type { ResourceWhitelistBridgePort } from './sandbox.js';

export const DEFAULT_MAX_RESOURCE_BYTES = 25 * 1024 * 1024; // 25 MB

export type ResourceErrorCode =
  | 'RESOURCE_ACCESS_DENIED'
  | 'RESOURCE_TOO_LARGE'
  | 'RESOURCE_NOT_FOUND'
  | 'INVALID_DATA_URI';

export class ResourceAccessError extends Error {
  public readonly code: ResourceErrorCode;
  public readonly uri: string;

  constructor(code: ResourceErrorCode, uri: string, message: string) {
    super(message);
    this.name = 'ResourceAccessError';
    this.code = code;
    this.uri = uri;
  }
}

export interface ResourceMetadata {
  readonly mimeType: string;
  readonly byteLength: number;
  readonly widthPx?: number;
  readonly heightPx?: number;
}

export interface ResourceBrokerOptions {
  /** Target `.pptx` path whose parent directory is automatically whitelisted. */
  readonly targetFilePath?: string;
  /** Additional explicitly authorized directories (`--allow-dir`). */
  readonly allowDirs?: readonly string[];
  /** Include built-in read-only `skills/re-ppt-master/templates/` directory (default: `true`). */
  readonly includeBuiltinTemplates?: boolean;
  /** Optional explicit override for built-in templates directory. */
  readonly builtinTemplatesDir?: string;
  /** Maximum allowed resource size in bytes (default: `25 MB`). */
  readonly maxBytes?: number;
}

const DATA_IMAGE_URI_REGEX =
  /^data:(image\/(?:png|jpeg|gif|webp|svg\+xml));base64,([A-Za-z0-9+/=\r\n\s]*)$/i;

const BLOCKED_URI_SCHEME_REGEX = /^[a-zA-Z][a-zA-Z0-9+.-]*:/;

const EXT_TO_MIME: Readonly<Record<string, string>> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml',
  '.json': 'application/json',
  '.xml': 'application/xml',
  '.md': 'text/markdown',
  '.txt': 'text/plain',
};

/**
 * Canonicalizes a directory or non-existent target path by resolving the nearest existing
 * ancestor via `fs.realpathSync` (handling macOS `/var -> /private/var` and `/tmp -> /private/tmp`)
 * and joining remaining segments.
 */
function canonicalizePathAllowingMissingLeaf(inputPath: string): string {
  const abs = resolve(inputPath);
  if (existsSync(abs)) {
    return realpathSync(abs);
  }
  const trailingSegments: string[] = [];
  let cursor = abs;
  while (!existsSync(cursor)) {
    const parent = dirname(cursor);
    if (parent === cursor) {
      break;
    }
    const base = cursor.slice(parent.length).replace(/^[/\\]+/, '');
    trailingSegments.unshift(base);
    cursor = parent;
  }
  const realBase = existsSync(cursor) ? realpathSync(cursor) : cursor;
  return trailingSegments.length > 0 ? join(realBase, ...trailingSegments) : realBase;
}

function isWithinCanonicalRoot(rootDir: string, candidateFile: string): boolean {
  const rel = relative(rootDir, candidateFile);
  return rel !== '' && !rel.startsWith('..') && !isAbsolute(rel);
}

function resolveDefaultBuiltinTemplatesDirs(): string[] {
  const dirs = new Set<string>();
  try {
    const resolved = resolveTemplatesRootDir();
    if (existsSync(resolved) && statSync(resolved).isDirectory()) {
      dirs.add(realpathSync(resolved));
    }
  } catch {
    // Ignore if unavailable.
  }
  try {
    const here = dirname(fileURLToPath(import.meta.url));
    const candidate = resolve(here, '../../../skills/re-ppt-master/templates');
    if (existsSync(candidate) && statSync(candidate).isDirectory()) {
      dirs.add(realpathSync(candidate));
    }
  } catch {
    // Ignore if packaged without repository layout.
  }
  return [...dirs];
}

/**
 * Lightweight binary header sniffer for PNG (`IHDR`), JPEG (`SOFn`), GIF, and WebP dimensions.
 */
export function sniffImageHeader(
  bytes: Uint8Array,
  fallbackMime?: string,
): { mimeType: string; widthPx?: number; heightPx?: number } {
  // 1. PNG: 89 50 4E 47 0D 0A 1A 0A + 4-byte len + 'IHDR' + uint32BE width + uint32BE height
  if (
    bytes.byteLength >= 24 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47 &&
    bytes[4] === 0x0d &&
    bytes[5] === 0x0a &&
    bytes[6] === 0x1a &&
    bytes[7] === 0x0a &&
    bytes[12] === 0x49 &&
    bytes[13] === 0x48 &&
    bytes[14] === 0x44 &&
    bytes[15] === 0x52
  ) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const widthPx = view.getUint32(16, false);
    const heightPx = view.getUint32(20, false);
    return {
      mimeType: 'image/png',
      ...(widthPx > 0 && heightPx > 0 ? { widthPx, heightPx } : {}),
    };
  }

  // 2. JPEG: FF D8 ... scan markers for SOF0..SOF15 (excluding C4 DHT, C8 JPG, CC DAC)
  if (bytes.byteLength >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    let offset = 2;
    const len = bytes.byteLength;
    while (offset + 1 < len) {
      if (bytes[offset] !== 0xff) {
        offset += 1;
        continue;
      }
      // Skip any extra 0xFF fill bytes
      while (offset < len && bytes[offset] === 0xff) {
        offset += 1;
      }
      if (offset >= len) {
        break;
      }
      const marker = bytes[offset]!;
      offset += 1;

      // Standalone markers with no length field
      if (
        marker === 0xd8 ||
        marker === 0x01 ||
        (marker >= 0xd0 && marker <= 0xd7)
      ) {
        continue;
      }
      // EOI or SOS (compressed image stream follows SOS)
      if (marker === 0xd9 || marker === 0xda) {
        break;
      }
      if (offset + 1 >= len) {
        break;
      }
      const segLen = (bytes[offset]! << 8) | bytes[offset + 1]!;
      if (segLen < 2 || offset + segLen > len) {
        break;
      }

      const isSof =
        marker >= 0xc0 &&
        marker <= 0xcf &&
        marker !== 0xc4 &&
        marker !== 0xc8 &&
        marker !== 0xcc;
      if (isSof && segLen >= 7) {
        const heightPx = (bytes[offset + 3]! << 8) | bytes[offset + 4]!;
        const widthPx = (bytes[offset + 5]! << 8) | bytes[offset + 6]!;
        return {
          mimeType: 'image/jpeg',
          ...(widthPx > 0 && heightPx > 0 ? { widthPx, heightPx } : {}),
        };
      }

      offset += segLen;
    }
    return { mimeType: 'image/jpeg' };
  }

  // 3. GIF87a / GIF89a: 6-byte header + uint16LE width + uint16LE height
  if (
    bytes.byteLength >= 10 &&
    bytes[0] === 0x47 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x38 &&
    (bytes[4] === 0x37 || bytes[4] === 0x39) &&
    bytes[5] === 0x61
  ) {
    const widthPx = bytes[6]! | (bytes[7]! << 8);
    const heightPx = bytes[8]! | (bytes[9]! << 8);
    return {
      mimeType: 'image/gif',
      ...(widthPx > 0 && heightPx > 0 ? { widthPx, heightPx } : {}),
    };
  }

  // 4. WebP: 'RIFF' + 4-byte size + 'WEBP'
  if (
    bytes.byteLength >= 30 &&
    bytes[0] === 0x52 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x46 &&
    bytes[8] === 0x57 &&
    bytes[9] === 0x45 &&
    bytes[10] === 0x42 &&
    bytes[11] === 0x50
  ) {
    const chunkTag = String.fromCharCode(bytes[12]!, bytes[13]!, bytes[14]!, bytes[15]!);
    if (chunkTag === 'VP8X') {
      const widthPx = 1 + (bytes[24]! | (bytes[25]! << 8) | (bytes[26]! << 16));
      const heightPx = 1 + (bytes[27]! | (bytes[28]! << 8) | (bytes[29]! << 16));
      return { mimeType: 'image/webp', widthPx, heightPx };
    }
    return { mimeType: 'image/webp' };
  }

  return { mimeType: fallbackMime ?? 'application/octet-stream' };
}

/**
 * Strict main-thread ResourceBroker enforcing canonical `realpathSync` directory whitelists,
 * blocking `..` traversal, symlink escapes, and SSRF schemes (`http://`, `https://`, `file://`),
 * and providing lightweight PNG/JPEG dimension sniffing.
 */
export class ResourceBroker implements ResourceWhitelistBridgePort {
  private readonly allowedRoots: readonly string[];
  private readonly defaultBaseDir: string | undefined;
  private readonly maxBytes: number;

  constructor(options: ResourceBrokerOptions = {}) {
    this.maxBytes = options.maxBytes ?? DEFAULT_MAX_RESOURCE_BYTES;
    const roots = new Set<string>();

    if (options.targetFilePath) {
      const targetParent = canonicalizePathAllowingMissingLeaf(
        dirname(resolve(options.targetFilePath)),
      );
      roots.add(targetParent);
      this.defaultBaseDir = targetParent;
    } else if (options.allowDirs && options.allowDirs.length > 0) {
      this.defaultBaseDir = canonicalizePathAllowingMissingLeaf(options.allowDirs[0]!);
    }

    if (options.allowDirs) {
      for (const dir of options.allowDirs) {
        roots.add(canonicalizePathAllowingMissingLeaf(dir));
      }
    }

    if (options.includeBuiltinTemplates !== false) {
      if (options.builtinTemplatesDir) {
        roots.add(canonicalizePathAllowingMissingLeaf(options.builtinTemplatesDir));
      } else {
        for (const builtin of resolveDefaultBuiltinTemplatesDirs()) {
          roots.add(builtin);
        }
      }
    }

    this.allowedRoots = [...roots];
  }

  public getAllowedRoots(): readonly string[] {
    return this.allowedRoots;
  }

  public getMaxBytes(): number {
    return this.maxBytes;
  }

  public isAllowedUri(uri: string): boolean {
    try {
      this.inspectResourceSync(uri);
      return true;
    } catch {
      return false;
    }
  }

  public readWhitelistedBytesSync(uri: string): Uint8Array {
    return this.readAndInspectSync(uri).bytes;
  }

  public inspectResourceSync(uri: string): ResourceMetadata {
    return this.readAndInspectSync(uri).metadata;
  }

  public readAndInspectSync(uri: string): {
    bytes: Uint8Array;
    metadata: ResourceMetadata;
  } {
    if (typeof uri !== 'string' || uri.trim().length === 0) {
      throw new ResourceAccessError(
        'RESOURCE_ACCESS_DENIED',
        String(uri),
        'Resource URI must be a non-empty string.',
      );
    }
    if (uri.includes('\0')) {
      throw new ResourceAccessError(
        'RESOURCE_ACCESS_DENIED',
        uri,
        'Resource URI contains illegal NUL byte.',
      );
    }

    const trimmed = uri.trim();

    // 1. Inline data:image/(png|jpeg|gif|webp|svg+xml);base64,... URI
    if (trimmed.toLowerCase().startsWith('data:')) {
      return this.decodeInlineDataImageUri(trimmed);
    }

    // 2. Block all external / SSRF / file:// protocol URIs (http://, https://, file://, ftp://, etc.)
    // Note: allow Windows drive letters like `C:\...` (`^[a-zA-Z]:[\\/]`)
    if (BLOCKED_URI_SCHEME_REGEX.test(trimmed) && !/^[a-zA-Z]:[\\/]/.test(trimmed)) {
      throw new ResourceAccessError(
        'RESOURCE_ACCESS_DENIED',
        trimmed,
        `Blocked non-whitelisted protocol URI "${trimmed.slice(0, 64)}": remote network and file:// schemes are forbidden (SSRF protection).`,
      );
    }

    // 3. Resolve filesystem candidate against defaultBaseDir (or allowedRoots) and canonicalize via realpathSync
    const realFilePath = this.resolveWhitelistedFilePath(trimmed);

    let stat;
    try {
      stat = statSync(realFilePath);
    } catch {
      throw new ResourceAccessError(
        'RESOURCE_NOT_FOUND',
        trimmed,
        `Whitelisted resource file does not exist: "${trimmed}".`,
      );
    }

    if (!stat.isFile()) {
      throw new ResourceAccessError(
        'RESOURCE_ACCESS_DENIED',
        trimmed,
        `Whitelisted resource target is not a regular file: "${trimmed}".`,
      );
    }

    if (stat.size > this.maxBytes) {
      throw new ResourceAccessError(
        'RESOURCE_TOO_LARGE',
        trimmed,
        `Resource "${trimmed}" size (${stat.size} bytes) exceeds maximum allowed limit (${this.maxBytes} bytes).`,
      );
    }

    const buf = readFileSync(realFilePath);
    if (buf.byteLength > this.maxBytes) {
      throw new ResourceAccessError(
        'RESOURCE_TOO_LARGE',
        trimmed,
        `Resource "${trimmed}" size (${buf.byteLength} bytes) exceeds maximum allowed limit (${this.maxBytes} bytes).`,
      );
    }

    const bytes = new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
    const extMime = EXT_TO_MIME[extname(realFilePath).toLowerCase()];
    const sniffed = sniffImageHeader(bytes, extMime);

    return {
      bytes,
      metadata: {
        mimeType: sniffed.mimeType,
        byteLength: bytes.byteLength,
        ...(sniffed.widthPx !== undefined ? { widthPx: sniffed.widthPx } : {}),
        ...(sniffed.heightPx !== undefined ? { heightPx: sniffed.heightPx } : {}),
      },
    };
  }

  private decodeInlineDataImageUri(dataUri: string): {
    bytes: Uint8Array;
    metadata: ResourceMetadata;
  } {
    const match = DATA_IMAGE_URI_REGEX.exec(dataUri);
    if (!match) {
      throw new ResourceAccessError(
        'INVALID_DATA_URI',
        dataUri.slice(0, 64),
        'Only base64 inline data:image/(png|jpeg|gif|webp|svg+xml);base64,... URIs are permitted.',
      );
    }
    const declaredMime = match[1]!.toLowerCase();
    const rawB64 = match[2]!.replace(/\s+/g, '');
    if (rawB64.length % 4 === 1 || /[^A-Za-z0-9+/=]/.test(rawB64)) {
      throw new ResourceAccessError(
        'INVALID_DATA_URI',
        dataUri.slice(0, 64),
        'Malformed base64 payload in inline data:image URI.',
      );
    }

    const estimatedBytes = Math.floor((rawB64.length * 3) / 4);
    if (estimatedBytes > this.maxBytes) {
      throw new ResourceAccessError(
        'RESOURCE_TOO_LARGE',
        dataUri.slice(0, 64),
        `Inline data URI payload (~${estimatedBytes} bytes) exceeds maximum allowed limit (${this.maxBytes} bytes).`,
      );
    }

    const buf = Buffer.from(rawB64, 'base64');
    if (buf.byteLength > this.maxBytes) {
      throw new ResourceAccessError(
        'RESOURCE_TOO_LARGE',
        dataUri.slice(0, 64),
        `Inline data URI payload (${buf.byteLength} bytes) exceeds maximum allowed limit (${this.maxBytes} bytes).`,
      );
    }

    const bytes = new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
    const sniffed = sniffImageHeader(bytes, declaredMime);
    return {
      bytes,
      metadata: {
        mimeType: declaredMime === 'image/svg+xml' ? 'image/svg+xml' : sniffed.mimeType,
        byteLength: bytes.byteLength,
        ...(sniffed.widthPx !== undefined ? { widthPx: sniffed.widthPx } : {}),
        ...(sniffed.heightPx !== undefined ? { heightPx: sniffed.heightPx } : {}),
      },
    };
  }

  private resolveWhitelistedFilePath(rawPath: string): string {
    if (this.allowedRoots.length === 0) {
      throw new ResourceAccessError(
        'RESOURCE_ACCESS_DENIED',
        rawPath,
        'Access denied: ResourceBroker has no whitelisted directories configured.',
      );
    }

    // Build ordered candidate paths:
    // - If absolute: check only that exact absolute path.
    // - If relative: check relative to defaultBaseDir first, then any additional allowedRoots
    //   (e.g., built-in templates relative lookup), PROVIDED it does not traverse outside that root.
    const candidates: string[] = [];
    if (isAbsolute(rawPath)) {
      candidates.push(rawPath);
    } else {
      if (this.defaultBaseDir) {
        candidates.push(resolve(this.defaultBaseDir, rawPath));
      }
      for (const root of this.allowedRoots) {
        if (root !== this.defaultBaseDir) {
          candidates.push(resolve(root, rawPath));
        }
      }
    }

    let authorizedMissingCandidate: string | undefined;

    for (const candidate of candidates) {
      const canonical = canonicalizePathAllowingMissingLeaf(candidate);
      const insideAnyRoot = this.allowedRoots.some((root) =>
        isWithinCanonicalRoot(root, canonical),
      );
      if (!insideAnyRoot) {
        continue;
      }
      if (existsSync(canonical)) {
        // Double-check actual `realpathSync` directly on the target file to block symlink escapes!
        const strictReal = realpathSync(canonical);
        const strictAllowed = this.allowedRoots.some((root) =>
          isWithinCanonicalRoot(root, strictReal),
        );
        if (!strictAllowed) {
          throw new ResourceAccessError(
            'RESOURCE_ACCESS_DENIED',
            rawPath,
            `Access denied: symlink target for "${rawPath}" escapes whitelisted directories.`,
          );
        }
        return strictReal;
      }
      if (!authorizedMissingCandidate) {
        authorizedMissingCandidate = canonical;
      }
    }

    if (authorizedMissingCandidate) {
      throw new ResourceAccessError(
        'RESOURCE_NOT_FOUND',
        rawPath,
        `Whitelisted resource file not found: "${rawPath}".`,
      );
    }

    throw new ResourceAccessError(
      'RESOURCE_ACCESS_DENIED',
      rawPath,
      `Access denied: "${rawPath}" resolves outside whitelisted directories.`,
    );
  }
}
