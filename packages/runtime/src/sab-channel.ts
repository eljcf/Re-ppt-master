import type { MessagePort } from 'node:worker_threads';
import {
  type HostMutationPort,
  ScriptValidationError,
  type TemplateAssetKind,
  type TemplateContractDetail,
  type TemplateSummary,
} from '@re-ppt-master/script-api';
import { SandboxTimeoutError } from './quickjs-sandbox.js';
import {
  ResourceAccessError,
  type ResourceBroker,
  type ResourceErrorCode,
  type ResourceMetadata,
} from './resource-broker.js';
import type { ResourceWhitelistBridgePort } from './sandbox.js';

export const SAB_HEADER_INT32_LENGTH = 16;
export const SAB_HEADER_BYTE_LENGTH = SAB_HEADER_INT32_LENGTH * Int32Array.BYTES_PER_ELEMENT; // 64 bytes
export const DEFAULT_SAB_PAYLOAD_BYTE_LENGTH = 4 * 1024 * 1024; // 4 MB frame window

export const SAB_CTRL_STATE = 0;
export const SAB_CTRL_REQ_SEQ = 1;
export const SAB_CTRL_TOTAL_LEN = 2;
export const SAB_CTRL_CHUNK_LEN = 3;
export const SAB_CTRL_MIME_LEN = 4;
export const SAB_CTRL_WIDTH_PX = 5;
export const SAB_CTRL_HEIGHT_PX = 6;

export const SAB_STATE_IDLE = 0;
export const SAB_STATE_PENDING = 1;
export const SAB_STATE_OK = 2;
export const SAB_STATE_ERROR = 3;

export type SabResourceRequestMessage =
  | {
      readonly op: 'INSPECT_RESOURCE';
      readonly reqSeq: number;
      readonly uri: string;
    }
  | {
      readonly op: 'READ_RESOURCE';
      readonly reqSeq: number;
      readonly uri: string;
      readonly offset: number;
    }
  | {
      readonly op: 'ALLOCATE_ID';
      readonly reqSeq: number;
      readonly prefix: 's' | 'e' | 'f';
    }
  | {
      readonly op: 'LIST_TEMPLATES';
      readonly reqSeq: number;
      readonly kind?: TemplateAssetKind;
    }
  | {
      readonly op: 'INSPECT_TEMPLATE';
      readonly reqSeq: number;
      readonly kind: TemplateAssetKind;
      readonly id: string;
    };

export type SabHostControlBridge = Partial<
  Pick<HostMutationPort, 'allocateId' | 'listTemplates' | 'inspectTemplate'>
>;

interface SerializedSabError {
  readonly name?: string;
  readonly code?: ResourceErrorCode;
  readonly uri?: string;
  readonly message: string;
}

const textEncoder = new TextEncoder();
const textDecoder = new TextDecoder();

export function createResourceSharedArrayBuffer(
  payloadBytes = DEFAULT_SAB_PAYLOAD_BYTE_LENGTH,
): SharedArrayBuffer {
  return new SharedArrayBuffer(SAB_HEADER_BYTE_LENGTH + payloadBytes);
}

/**
 * Attaches the main-thread `ResourceBroker` and optional host control bridge (`allocateId`,
 * `listTemplates`, `inspectTemplate`) onto a `MessagePort` + `SharedArrayBuffer`.
 * Writes response bytes into `sab` and wakes the blocked Worker thread via `Atomics.notify`.
 */
export function attachResourceBrokerToSabPort(
  port: MessagePort,
  sab: SharedArrayBuffer,
  broker?: ResourceBroker,
  hostBridge?: SabHostControlBridge,
): () => void {
  const ctrl = new Int32Array(sab, 0, SAB_HEADER_INT32_LENGTH);
  const data = new Uint8Array(sab, SAB_HEADER_BYTE_LENGTH);

  let lastCache: {
    uri: string;
    bytes: Uint8Array;
    metadata: ResourceMetadata;
  } | null = null;

  const writeJsonOk = (reqSeq: number, payload: unknown): void => {
    const encoded = textEncoder.encode(JSON.stringify(payload));
    if (encoded.byteLength > data.byteLength) {
      throw new Error(
        `SharedArrayBuffer frame (${data.byteLength} bytes) exceeded by host bridge payload (${encoded.byteLength} bytes).`,
      );
    }
    data.set(encoded, 0);
    Atomics.store(ctrl, SAB_CTRL_MIME_LEN, 0);
    Atomics.store(ctrl, SAB_CTRL_TOTAL_LEN, encoded.byteLength);
    Atomics.store(ctrl, SAB_CTRL_CHUNK_LEN, encoded.byteLength);
    Atomics.store(ctrl, SAB_CTRL_WIDTH_PX, 0);
    Atomics.store(ctrl, SAB_CTRL_HEIGHT_PX, 0);
    Atomics.store(ctrl, SAB_CTRL_REQ_SEQ, reqSeq);
    Atomics.store(ctrl, SAB_CTRL_STATE, SAB_STATE_OK);
    Atomics.notify(ctrl, SAB_CTRL_STATE, 1);
  };

  const writeError = (reqSeq: number, uri: string, err: unknown): void => {
    const payload: SerializedSabError =
      err instanceof ResourceAccessError
        ? { name: err.name, code: err.code, uri: err.uri, message: err.message }
        : {
            name: err instanceof Error ? err.name : 'Error',
            code: 'RESOURCE_ACCESS_DENIED',
            uri,
            message: err instanceof Error ? err.message : String(err),
          };
    const encoded = textEncoder.encode(JSON.stringify(payload));
    const len = Math.min(encoded.byteLength, data.byteLength);
    data.set(encoded.subarray(0, len), 0);
    Atomics.store(ctrl, SAB_CTRL_TOTAL_LEN, len);
    Atomics.store(ctrl, SAB_CTRL_REQ_SEQ, reqSeq);
    Atomics.store(ctrl, SAB_CTRL_STATE, SAB_STATE_ERROR);
    Atomics.notify(ctrl, SAB_CTRL_STATE, 1);
  };

  const onMessage = (msg: SabResourceRequestMessage): void => {
    if (!msg || typeof msg !== 'object') {
      return;
    }

    if (msg.op === 'ALLOCATE_ID') {
      try {
        if (!hostBridge?.allocateId) {
          throw new Error('Host allocateId bridge is not attached.');
        }
        const id = hostBridge.allocateId(msg.prefix);
        writeJsonOk(msg.reqSeq, { id });
      } catch (err) {
        writeError(msg.reqSeq, msg.prefix, err);
      }
      return;
    }

    if (msg.op === 'LIST_TEMPLATES') {
      try {
        if (!hostBridge?.listTemplates) {
          writeJsonOk(msg.reqSeq, []);
          return;
        }
        const summaries = hostBridge.listTemplates(msg.kind);
        writeJsonOk(msg.reqSeq, summaries);
      } catch (err) {
        writeError(msg.reqSeq, msg.kind ?? 'all', err);
      }
      return;
    }

    if (msg.op === 'INSPECT_TEMPLATE') {
      try {
        if (!hostBridge?.inspectTemplate) {
          throw new ScriptValidationError('TemplateRegistry inspectTemplate is not available.');
        }
        const detail = hostBridge.inspectTemplate(msg.kind, msg.id);
        writeJsonOk(msg.reqSeq, detail);
      } catch (err) {
        writeError(msg.reqSeq, `${msg.kind}:${msg.id}`, err);
      }
      return;
    }

    if (msg.op !== 'INSPECT_RESOURCE' && msg.op !== 'READ_RESOURCE') {
      return;
    }

    try {
      if (!broker) {
        throw new ResourceAccessError(
          'RESOURCE_ACCESS_DENIED',
          msg.uri,
          'Access denied: no ResourceBroker attached to isolated Worker host.',
        );
      }

      const resolved =
        lastCache && lastCache.uri === msg.uri
          ? lastCache
          : (() => {
              const fresh = broker.readAndInspectSync(msg.uri);
              lastCache = { uri: msg.uri, ...fresh };
              return lastCache;
            })();

      const mimeBytes = textEncoder.encode(resolved.metadata.mimeType);
      if (mimeBytes.byteLength >= data.byteLength) {
        throw new ResourceAccessError(
          'RESOURCE_ACCESS_DENIED',
          msg.uri,
          'SharedArrayBuffer window too small for MIME header.',
        );
      }

      data.set(mimeBytes, 0);
      Atomics.store(ctrl, SAB_CTRL_MIME_LEN, mimeBytes.byteLength);
      Atomics.store(ctrl, SAB_CTRL_TOTAL_LEN, resolved.bytes.byteLength);
      Atomics.store(ctrl, SAB_CTRL_WIDTH_PX, resolved.metadata.widthPx ?? 0);
      Atomics.store(ctrl, SAB_CTRL_HEIGHT_PX, resolved.metadata.heightPx ?? 0);

      if (msg.op === 'READ_RESOURCE') {
        const maxChunk = data.byteLength - mimeBytes.byteLength;
        const start = Math.max(0, Math.min(msg.offset, resolved.bytes.byteLength));
        const end = Math.min(resolved.bytes.byteLength, start + maxChunk);
        const chunk = resolved.bytes.subarray(start, end);
        data.set(chunk, mimeBytes.byteLength);
        Atomics.store(ctrl, SAB_CTRL_CHUNK_LEN, chunk.byteLength);
      } else {
        Atomics.store(ctrl, SAB_CTRL_CHUNK_LEN, 0);
      }

      Atomics.store(ctrl, SAB_CTRL_REQ_SEQ, msg.reqSeq);
      Atomics.store(ctrl, SAB_CTRL_STATE, SAB_STATE_OK);
      Atomics.notify(ctrl, SAB_CTRL_STATE, 1);
    } catch (err) {
      writeError(msg.reqSeq, msg.uri, err);
    }
  };

  port.on('message', onMessage);
  return () => {
    port.off('message', onMessage);
  };
}

/**
 * Worker-side synchronous host bridge client backed by `SharedArrayBuffer` + `Atomics.wait`.
 * Allows synchronous GAS-style `SlidesApp`, `DeckBuilder`, and `TemplateRegistry` calls inside
 * an `env: {}` Worker without giving the Worker host env vars, direct filesystem config, or async Promises.
 */
export class SharedBufferResourceClient implements ResourceWhitelistBridgePort {
  private readonly port: MessagePort;
  private readonly ctrl: Int32Array;
  private readonly data: Uint8Array;
  private readonly timeoutMs: number;
  private seq = 0;

  constructor(port: MessagePort, sab: SharedArrayBuffer, timeoutMs = 10_000) {
    this.port = port;
    this.ctrl = new Int32Array(sab, 0, SAB_HEADER_INT32_LENGTH);
    this.data = new Uint8Array(sab, SAB_HEADER_BYTE_LENGTH);
    this.timeoutMs = timeoutMs;
  }

  public allocateIdSync(prefix: 's' | 'e' | 'f'): string {
    const res = this.callJsonControlSync<{ id: string }>(
      {
        op: 'ALLOCATE_ID',
        reqSeq: ++this.seq,
        prefix,
      },
      `allocateId(${prefix})`,
    );
    return res.id;
  }

  public listTemplatesSync(kind?: TemplateAssetKind): TemplateSummary[] {
    return this.callJsonControlSync<TemplateSummary[]>(
      {
        op: 'LIST_TEMPLATES',
        reqSeq: ++this.seq,
        ...(kind !== undefined ? { kind } : {}),
      },
      `listTemplates(${kind ?? 'all'})`,
    );
  }

  public inspectTemplateSync(kind: TemplateAssetKind, id: string): TemplateContractDetail {
    return this.callJsonControlSync<TemplateContractDetail>(
      {
        op: 'INSPECT_TEMPLATE',
        reqSeq: ++this.seq,
        kind,
        id,
      },
      `inspectTemplate(${kind}, ${id})`,
    );
  }

  public isAllowedUri(uri: string): boolean {
    try {
      this.inspectResourceSync(uri);
      return true;
    } catch {
      return false;
    }
  }

  public inspectResourceSync(uri: string): ResourceMetadata {
    const reqSeq = ++this.seq;
    Atomics.store(this.ctrl, SAB_CTRL_STATE, SAB_STATE_PENDING);
    const req: SabResourceRequestMessage = {
      op: 'INSPECT_RESOURCE',
      reqSeq,
      uri,
    };
    this.port.postMessage(req);
    this.waitForHostNotification(uri, true);

    try {
      const mimeLen = Atomics.load(this.ctrl, SAB_CTRL_MIME_LEN);
      const totalLen = Atomics.load(this.ctrl, SAB_CTRL_TOTAL_LEN);
      const widthPx = Atomics.load(this.ctrl, SAB_CTRL_WIDTH_PX);
      const heightPx = Atomics.load(this.ctrl, SAB_CTRL_HEIGHT_PX);
      // Copy out of SharedArrayBuffer into a non-shared Uint8Array before TextDecoder
      const mimeCopy = this.data.slice(0, mimeLen);
      const mimeType = textDecoder.decode(mimeCopy);
      return {
        mimeType,
        byteLength: totalLen,
        ...(widthPx > 0 ? { widthPx } : {}),
        ...(heightPx > 0 ? { heightPx } : {}),
      };
    } finally {
      Atomics.store(this.ctrl, SAB_CTRL_STATE, SAB_STATE_IDLE);
    }
  }

  public readWhitelistedBytesSync(uri: string): Uint8Array {
    return this.readAndInspectSync(uri).bytes;
  }

  public readAndInspectSync(uri: string): {
    bytes: Uint8Array;
    metadata: ResourceMetadata;
  } {
    let offset = 0;
    let output: Uint8Array | null = null;
    let metadata: ResourceMetadata | null = null;

    while (true) {
      const reqSeq = ++this.seq;
      Atomics.store(this.ctrl, SAB_CTRL_STATE, SAB_STATE_PENDING);
      const req: SabResourceRequestMessage = {
        op: 'READ_RESOURCE',
        reqSeq,
        uri,
        offset,
      };
      this.port.postMessage(req);
      this.waitForHostNotification(uri, true);

      try {
        const mimeLen = Atomics.load(this.ctrl, SAB_CTRL_MIME_LEN);
        const totalLen = Atomics.load(this.ctrl, SAB_CTRL_TOTAL_LEN);
        const chunkLen = Atomics.load(this.ctrl, SAB_CTRL_CHUNK_LEN);
        const widthPx = Atomics.load(this.ctrl, SAB_CTRL_WIDTH_PX);
        const heightPx = Atomics.load(this.ctrl, SAB_CTRL_HEIGHT_PX);

        if (!metadata) {
          const mimeType = textDecoder.decode(this.data.slice(0, mimeLen));
          metadata = {
            mimeType,
            byteLength: totalLen,
            ...(widthPx > 0 ? { widthPx } : {}),
            ...(heightPx > 0 ? { heightPx } : {}),
          };
          output = new Uint8Array(totalLen);
        }

        if (chunkLen > 0 && output) {
          output.set(this.data.subarray(mimeLen, mimeLen + chunkLen), offset);
          offset += chunkLen;
        }

        if (offset >= totalLen || chunkLen === 0) {
          break;
        }
      } finally {
        Atomics.store(this.ctrl, SAB_CTRL_STATE, SAB_STATE_IDLE);
      }
    }

    return {
      bytes: output ?? new Uint8Array(0),
      metadata: metadata ?? { mimeType: 'application/octet-stream', byteLength: 0 },
    };
  }

  private callJsonControlSync<T>(req: SabResourceRequestMessage, label: string): T {
    Atomics.store(this.ctrl, SAB_CTRL_STATE, SAB_STATE_PENDING);
    this.port.postMessage(req);
    this.waitForHostNotification(label, false);

    try {
      const totalLen = Atomics.load(this.ctrl, SAB_CTRL_TOTAL_LEN);
      const rawJson = textDecoder.decode(this.data.slice(0, totalLen));
      return JSON.parse(rawJson) as T;
    } finally {
      Atomics.store(this.ctrl, SAB_CTRL_STATE, SAB_STATE_IDLE);
    }
  }

  private waitForHostNotification(label: string, isResourceOp: boolean): void {
    const deadline = Date.now() + this.timeoutMs;
    while (Atomics.load(this.ctrl, SAB_CTRL_STATE) === SAB_STATE_PENDING) {
      const remaining = deadline - Date.now();
      if (remaining <= 0) {
        Atomics.store(this.ctrl, SAB_CTRL_STATE, SAB_STATE_IDLE);
        throw new SandboxTimeoutError(
          this.timeoutMs,
          `Worker timed out after ${this.timeoutMs}ms waiting for main-thread host bridge on "${label}".`,
        );
      }
      Atomics.wait(this.ctrl, SAB_CTRL_STATE, SAB_STATE_PENDING, remaining);
    }

    const finalState = Atomics.load(this.ctrl, SAB_CTRL_STATE);
    if (finalState === SAB_STATE_ERROR) {
      const errLen = Atomics.load(this.ctrl, SAB_CTRL_TOTAL_LEN);
      const rawJson = textDecoder.decode(this.data.slice(0, errLen));
      Atomics.store(this.ctrl, SAB_CTRL_STATE, SAB_STATE_IDLE);
      let parsed: SerializedSabError | undefined;
      try {
        parsed = JSON.parse(rawJson) as SerializedSabError;
      } catch {
        // Fallback below
      }
      if (isResourceOp || parsed?.name === 'ResourceAccessError') {
        throw new ResourceAccessError(
          parsed?.code ?? 'RESOURCE_ACCESS_DENIED',
          parsed?.uri ?? label,
          parsed?.message ?? (rawJson || `Access denied for resource "${label}"`),
        );
      }
      if (parsed?.name === 'ScriptValidationError') {
        throw new ScriptValidationError(parsed.message);
      }
      throw new Error(parsed?.message ?? (rawJson || `Host bridge error on "${label}"`));
    }
  }
}
