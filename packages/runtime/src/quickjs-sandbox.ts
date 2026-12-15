import {
  ScriptValidationError,
  type SlidesAppInstance,
  UnsupportedScriptMethodError,
} from '@re-ppt-master/script-api';
import {
  getQuickJS,
  type QuickJSContext,
  type QuickJSHandle,
  type QuickJSWASMModule,
  shouldInterruptAfterDeadline,
} from 'quickjs-emscripten';
import type {
  SandboxExecutionLimits,
  SandboxExecutionReport,
  SandboxExecutorPort,
} from './sandbox.js';

export const DEFAULT_SANDBOX_MEMORY_LIMIT_BYTES = 64 * 1024 * 1024; // 64 MB
export const DEFAULT_SANDBOX_MAX_STACK_SIZE_BYTES = 512 * 1024; // 512 KB
export const DEFAULT_SANDBOX_TIMEOUT_MS = 10_000; // 10s
export const MAX_SANDBOX_CONSOLE_CHARS = 4_000;

/**
 * Internal symbol attached by `Workspace` onto `SlidesAppInstance` so every host bridge
 * access immediately fails with `WorkspaceLockedError` once a mid-write mutation locks the workspace.
 */
export const WORKSPACE_HEALTH_GUARD_SYMBOL = Symbol.for(
  're-ppt-master.runtime.workspaceHealthGuard',
);

export class SandboxTimeoutError extends Error {
  public readonly code = 'SANDBOX_TIMEOUT' as const;
  public readonly timeoutMs: number;

  constructor(timeoutMs: number, detail?: string) {
    const msg =
      detail ??
      `Slide Script execution timed out after ${timeoutMs}ms (infinite loop or excessive computation interrupted).`;
    super(msg);
    this.name = 'SandboxTimeoutError';
    this.timeoutMs = timeoutMs;
    this.stack = `${this.name}: ${this.message}`;
  }
}

export class SandboxMemoryLimitError extends Error {
  public readonly code = 'SANDBOX_MEMORY_LIMIT' as const;
  public readonly memoryLimitBytes: number;

  constructor(memoryLimitBytes: number) {
    super(
      `Slide Script exceeded QuickJS WASM sandbox memory limit (${memoryLimitBytes} bytes).`,
    );
    this.name = 'SandboxMemoryLimitError';
    this.memoryLimitBytes = memoryLimitBytes;
    this.stack = `${this.name}: ${this.message}`;
  }
}

export class SandboxRuntimeError extends Error {
  public readonly code = 'SANDBOX_RUNTIME_ERROR' as const;

  constructor(guestErrorName: string, message: string, guestStack?: string) {
    const cleanMsg = desensitizeHostPaths(message);
    super(cleanMsg);
    this.name = guestErrorName || 'Error';
    this.stack = formatGuestOnlyStack(this.name, cleanMsg, guestStack);
  }
}

const HOST_PATH_PATTERNS: readonly RegExp[] = [
  /file:\/\/\/[^\s):'"]+/g,
  /\/(?:Users|home|private\/var|private\/tmp|var\/folders|tmp|opt|etc)\/[^\s):'"]+/g,
  /[A-Za-z]:\\[^\s):'"]+/g,
];

/**
 * Strips host filesystem paths (`/Users/...`, `/home/...`, `/private/var/...`, `file:///...`)
 * from error messages and stack traces while preserving API names, `Fix:` hints, and guest line numbers.
 */
export function desensitizeHostPaths(input: string): string {
  let out = input;
  for (const pattern of HOST_PATH_PATTERNS) {
    out = out.replace(pattern, '<redacted-host-path>');
  }
  return out;
}

export function formatGuestOnlyStack(
  errorName: string,
  cleanMessage: string,
  rawGuestStack?: string,
): string {
  const header = `${errorName}: ${cleanMessage}`;
  if (!rawGuestStack) {
    return header;
  }
  const guestLines = rawGuestStack
    .split('\n')
    .map((line) => line.trimEnd())
    .filter((line) => {
      const trimmed = line.trim();
      if (!trimmed.startsWith('at ')) return false;
      if (trimmed.includes('<sandbox-bootstrap>')) return false;
      if (trimmed.includes('node:internal')) return false;
      return true;
    })
    .map((line) => `    ${desensitizeHostPaths(line.trim())}`);

  return guestLines.length > 0 ? `${header}\n${guestLines.join('\n')}` : header;
}

const EXTRA_MISGUESS_FIXES: Readonly<Record<string, string>> = {
  'SlidesApp.openById':
    'SlidesApp operates on the active presentation passed via CLI/MCP; call SlidesApp.getActivePresentation() instead',
  'SlidesApp.openByUrl':
    'SlidesApp operates on the active presentation passed via CLI/MCP; call SlidesApp.getActivePresentation() instead',
  'SlidesApp.create':
    'call DeckBuilder.create(config) or SlidesApp.getActivePresentation() instead',
  'TextStyle.setColor': 'call getTextStyle().setForegroundColor(hexColor) instead',
  'TextStyle.setSize': 'call getTextStyle().setFontSize(pt) instead',
  'ParagraphStyle.setAlignment':
    'call getParagraphStyle().setParagraphAlignment(alignment) instead',
};

const PASS_THROUGH_PROPS = new Set<string>([
  'then',
  'toJSON',
  'valueOf',
  'toString',
  'constructor',
  'prototype',
  'asymmetricMatch',
  'nodeType',
  '_isMockFunction',
  '$$typeof',
  'inspect',
]);

/**
 * Closed-lexical-scope QuickJS bootstrap creating guest `Proxy` handles backed by a private
 * `WeakMap` (`proxy -> hostId`) and `Map` (`hostId -> proxy`), plus a buffered `console`.
 * None of the host syscalls or maps are attached to `globalThis`.
 */
const GUEST_BOOTSTRAP_JS = `(function(hostPropKind, hostHasProp, hostGetProp, hostCallMethod, hostOwnKeys, hostConsole) {
  "use strict";
  const proxyToId = new WeakMap();
  const idToProxy = new Map();

  function wrapHandle(hostId, className) {
    const cached = idToProxy.get(hostId);
    if (cached !== undefined) {
      return cached;
    }

    const target = Object.create(null);
    const methodCache = new Map();

    const proxy = new Proxy(target, {
      get(_t, prop) {
        if (typeof prop === "symbol") {
          if (prop === Symbol.toStringTag) return className;
          return undefined;
        }
        if (prop === "toString") {
          return function toString() { return "[object " + className + "]"; };
        }
        if (prop === "valueOf") {
          return function valueOf() { return proxy; };
        }
        if (
          prop === "then" ||
          prop === "toJSON" ||
          prop === "constructor" ||
          prop === "prototype" ||
          prop.startsWith("_") ||
          prop.startsWith("@@")
        ) {
          return undefined;
        }

        const kind = hostPropKind(hostId, prop);
        if (kind === 0) {
          return undefined;
        }
        if (kind === 1) {
          return hostGetProp(hostId, prop);
        }
        let fn = methodCache.get(prop);
        if (fn === undefined) {
          fn = function(...args) {
            return hostCallMethod(hostId, prop, args);
          };
          methodCache.set(prop, fn);
        }
        return fn;
      },
      has(_t, prop) {
        if (typeof prop === "symbol") {
          return prop === Symbol.toStringTag;
        }
        if (typeof prop !== "string" || prop.startsWith("_") || prop.startsWith("@@")) {
          return false;
        }
        return hostHasProp(hostId, prop);
      },
      ownKeys() {
        return hostOwnKeys(hostId);
      },
      getOwnPropertyDescriptor(_t, prop) {
        if (typeof prop !== "string" || !hostHasProp(hostId, prop)) {
          return undefined;
        }
        const kind = hostPropKind(hostId, prop);
        if (kind === 0) {
          return undefined;
        }
        return {
          configurable: true,
          enumerable: true,
          writable: false,
          value: kind === 1 ? hostGetProp(hostId, prop) : proxy[prop],
        };
      },
      set() {
        throw new TypeError("Cannot assign properties on read-only SlidesApp handle (" + className + ")");
      }
    });

    proxyToId.set(proxy, hostId);
    idToProxy.set(hostId, proxy);
    return proxy;
  }

  function unwrapHandleId(val) {
    if ((typeof val === "object" && val !== null) || typeof val === "function") {
      const id = proxyToId.get(val);
      return id === undefined ? -1 : id;
    }
    return -1;
  }

  const safeConsole = Object.freeze({
    log: function(...args) { hostConsole("log", args); },
    warn: function(...args) { hostConsole("warn", args); },
    error: function(...args) { hostConsole("error", args); },
    info: function(...args) { hostConsole("log", args); }
  });

  return {
    wrapHandle: wrapHandle,
    unwrapHandleId: unwrapHandleId,
    isArray: Array.isArray,
    safeConsole: safeConsole
  };
})`;

let cachedQuickJsModule: QuickJSWASMModule | null = null;
let cachedQuickJsPromise: Promise<QuickJSWASMModule> | null = null;

/**
 * Loads and caches the `QuickJS-ng` WebAssembly module singleton in memory so subsequent
 * `newRuntime()` / `newContext()` invocations complete in `< 5ms`.
 */
export async function getQuickJsModuleSingleton(): Promise<QuickJSWASMModule> {
  if (cachedQuickJsModule) {
    return cachedQuickJsModule;
  }
  if (!cachedQuickJsPromise) {
    cachedQuickJsPromise = getQuickJS().then((mod) => {
      cachedQuickJsModule = mod;
      return mod;
    });
  }
  return cachedQuickJsPromise;
}

/**
 * Asynchronously initializes a ready-to-run synchronous `QuickJsSandboxExecutor`.
 */
export async function createQuickJsSandboxExecutor(): Promise<QuickJsSandboxExecutor> {
  const mod = await getQuickJsModuleSingleton();
  return new QuickJsSandboxExecutor(mod);
}

function isPurePlainData(val: unknown, depth = 0): boolean {
  if (val === null || typeof val !== 'object') {
    return typeof val !== 'function' && typeof val !== 'symbol';
  }
  if (depth > 8) {
    return false;
  }
  if (Array.isArray(val)) {
    return val.every((item) => isPurePlainData(item, depth + 1));
  }
  const proto = Object.getPrototypeOf(val);
  if (proto !== Object.prototype && proto !== null) {
    return false;
  }
  for (const key of Object.keys(val)) {
    const child = (val as Record<string, unknown>)[key];
    if (!isPurePlainData(child, depth + 1)) {
      return false;
    }
  }
  return true;
}

function detectHostClassName(obj: object, slidesApp: SlidesAppInstance): string {
  if (obj === slidesApp) {
    return 'SlidesApp';
  }
  const proto = Object.getPrototypeOf(obj) as { constructor?: { name?: string } } | null;
  const rawName = proto?.constructor?.name;
  if (!rawName || rawName === 'Object') {
    return 'HostObject';
  }
  if (rawName === 'DeckBuilderNamespace') {
    return 'DeckBuilder';
  }
  if (rawName === 'TemplateRegistryNamespace') {
    return 'TemplateRegistry';
  }
  return rawName;
}

function collectPublicPropertyNames(obj: object): string[] {
  const keys = new Set<string>();
  let cursor: object | null = obj;
  while (cursor && cursor !== Object.prototype) {
    for (const k of Reflect.ownKeys(cursor)) {
      if (
        typeof k === 'string' &&
        k !== 'constructor' &&
        !k.startsWith('_') &&
        !k.startsWith('@@')
      ) {
        keys.add(k);
      }
    }
    cursor = Object.getPrototypeOf(cursor) as object | null;
  }
  return [...keys];
}

function formatConsoleArg(arg: unknown): string {
  if (typeof arg === 'string') return arg;
  if (
    arg === null ||
    arg === undefined ||
    typeof arg === 'number' ||
    typeof arg === 'boolean' ||
    typeof arg === 'bigint'
  ) {
    return String(arg);
  }
  try {
    return JSON.stringify(arg);
  } catch {
    return String(arg);
  }
}

/**
 * Production Layer 4 QuickJS-ng WASM sandbox executor enforcing strict memory, stack, and
 * instruction-deadline limits with generic bidirectional `SlidesApp` object-graph marshaling.
 */
export class QuickJsSandboxExecutor implements SandboxExecutorPort {
  public readonly engineName = 'quickjs-wasm' as const;
  private readonly qjsModule: QuickJSWASMModule;

  constructor(qjsModule: QuickJSWASMModule) {
    this.qjsModule = qjsModule;
  }

  public executeSync(
    scriptCode: string,
    slidesApp: SlidesAppInstance,
    limits?: SandboxExecutionLimits,
  ): SandboxExecutionReport {
    const memoryLimitBytes = limits?.memoryLimitBytes ?? DEFAULT_SANDBOX_MEMORY_LIMIT_BYTES;
    const maxStackSizeBytes = limits?.maxStackSizeBytes ?? DEFAULT_SANDBOX_MAX_STACK_SIZE_BYTES;
    const timeoutMs = limits?.timeoutMs ?? DEFAULT_SANDBOX_TIMEOUT_MS;

    const startMs = Date.now();
    const deadlineMs = startMs + timeoutMs;

    const runtime = this.qjsModule.newRuntime();
    runtime.setMemoryLimit(memoryLimitBytes);
    runtime.setMaxStackSize(maxStackSizeBytes);

    let interruptedByDeadline = false;
    const checkDeadline = shouldInterruptAfterDeadline(deadlineMs);
    runtime.setInterruptHandler((rt) => {
      if (checkDeadline(rt)) {
        interruptedByDeadline = true;
        return true;
      }
      return false;
    });

    const ctx = runtime.newContext();
    const managedHandles: QuickJSHandle[] = [];
    const track = <T extends QuickJSHandle>(h: T): T => {
      managedHandles.push(h);
      return h;
    };

    // Per-execution host handle table
    let nextHostId = 1;
    const idToHost = new Map<number, object>();
    const hostToId = new Map<object, number>();
    const registerHostObject = (obj: object): number => {
      const existing = hostToId.get(obj);
      if (existing !== undefined) {
        return existing;
      }
      const id = nextHostId++;
      hostToId.set(obj, id);
      idToHost.set(id, obj);
      return id;
    };

    // Per-execution host exception table so uncaught API errors preserve exact host class & prototype
    let nextErrId = 1;
    const hostErrorsById = new Map<number, Error>();

    // Optional workspace health guard attached onto slidesApp
    const healthGuard = (
      slidesApp as unknown as Record<symbol, (() => void) | undefined>
    )[WORKSPACE_HEALTH_GUARD_SYMBOL];

    // Buffered console (capped at 4,000 chars total, zero process.stdout pollution)
    const logs: string[] = [];
    let loggedChars = 0;
    let logsTruncated = false;
    const pushConsoleLine = (line: string): void => {
      if (logsTruncated) return;
      const remaining = MAX_SANDBOX_CONSOLE_CHARS - loggedChars;
      if (line.length <= remaining) {
        logs.push(line);
        loggedChars += line.length;
      } else {
        if (remaining > 0) {
          logs.push(`${line.slice(0, remaining)} ...[truncated]`);
        } else {
          logs.push('...[truncated]');
        }
        loggedChars = MAX_SANDBOX_CONSOLE_CHARS;
        logsTruncated = true;
      }
    };

    let guestWrapHandleFn!: QuickJSHandle;
    let guestUnwrapIdFn!: QuickJSHandle;
    let guestIsArrayFn!: QuickJSHandle;

    const toGuestErrorResult = (err: unknown): { error: QuickJSHandle } => {
      const hostErr = err instanceof Error ? err : new Error(String(err));
      const errId = nextErrId++;
      hostErrorsById.set(errId, hostErr);

      const cleanMsg = desensitizeHostPaths(hostErr.message);
      const qjsErr = ctx.newError({
        name: hostErr.name || 'Error',
        message: cleanMsg,
      });

      const idHandle = ctx.newNumber(errId);
      try {
        ctx.setProp(qjsErr, '__hostErrId', idHandle);
      } finally {
        idHandle.dispose();
      }

      if ('code' in hostErr && typeof (hostErr as { code?: unknown }).code === 'string') {
        const codeHandle = ctx.newString((hostErr as { code: string }).code);
        try {
          ctx.setProp(qjsErr, 'code', codeHandle);
        } finally {
          codeHandle.dispose();
        }
      }

      return { error: qjsErr };
    };

    const marshalHostToGuest = (val: unknown): QuickJSHandle => {
      if (val === undefined) return ctx.undefined;
      if (val === null) return ctx.null;
      if (typeof val === 'boolean') return val ? ctx.true : ctx.false;
      if (typeof val === 'number') return ctx.newNumber(val);
      if (typeof val === 'string') return ctx.newString(val);
      if (typeof val === 'bigint') return ctx.newBigInt(val);

      if (Array.isArray(val)) {
        const arr = ctx.newArray();
        try {
          for (let i = 0; i < val.length; i += 1) {
            const elemH = marshalHostToGuest(val[i]);
            try {
              ctx.setProp(arr, i, elemH);
            } finally {
              elemH.dispose();
            }
          }
          return arr;
        } catch (err) {
          arr.dispose();
          throw err;
        }
      }

      if (typeof val === 'object') {
        if (isPurePlainData(val)) {
          const obj = ctx.newObject();
          try {
            for (const [k, v] of Object.entries(val as Record<string, unknown>)) {
              const propH = marshalHostToGuest(v);
              try {
                ctx.setProp(obj, k, propH);
              } finally {
                propH.dispose();
              }
            }
            return obj;
          } catch (err) {
            obj.dispose();
            throw err;
          }
        }

        const hostId = registerHostObject(val);
        const className = detectHostClassName(val, slidesApp);
        const idH = ctx.newNumber(hostId);
        const nameH = ctx.newString(className);
        let callRes;
        try {
          callRes = ctx.callFunction(guestWrapHandleFn, ctx.undefined, idH, nameH);
        } finally {
          idH.dispose();
          nameH.dispose();
        }
        return ctx.unwrapResult(callRes);
      }

      return ctx.undefined;
    };

    const unmarshalGuestToHost = (
      qjsCtx: QuickJSContext,
      handle: QuickJSHandle,
      depth = 0,
    ): unknown => {
      const kind = qjsCtx.typeof(handle);
      if (kind === 'undefined') return undefined;
      if (kind === 'boolean') return qjsCtx.eq(handle, qjsCtx.true);
      if (kind === 'number') return qjsCtx.getNumber(handle);
      if (kind === 'string') return qjsCtx.getString(handle);
      if (kind === 'bigint') return qjsCtx.getBigInt(handle);
      if (kind === 'symbol' || kind === 'function') return undefined;

      if (kind === 'object') {
        if (qjsCtx.eq(handle, qjsCtx.null)) {
          return null;
        }

        // 1. Unwrap wrapped SlidesApp host handles back to exact host instances
        const idRes = qjsCtx.callFunction(guestUnwrapIdFn, qjsCtx.undefined, handle);
        const idHandle = qjsCtx.unwrapResult(idRes);
        let unwrappedId = -1;
        try {
          unwrappedId = qjsCtx.getNumber(idHandle);
        } finally {
          idHandle.dispose();
        }
        if (unwrappedId > 0) {
          return idToHost.get(unwrappedId);
        }

        if (depth > 16) {
          throw new ScriptValidationError(
            'Guest argument object exceeds maximum nesting depth (16).',
          );
        }

        // 2. Guest Array -> Host Array
        const isArrRes = qjsCtx.callFunction(guestIsArrayFn, qjsCtx.undefined, handle);
        const isArrHandle = qjsCtx.unwrapResult(isArrRes);
        let isArr = false;
        try {
          isArr = qjsCtx.eq(isArrHandle, qjsCtx.true);
        } finally {
          isArrHandle.dispose();
        }
        if (isArr) {
          const len = qjsCtx.getLength(handle) ?? 0;
          const out: unknown[] = new Array(len);
          for (let i = 0; i < len; i += 1) {
            const itemH = qjsCtx.getProp(handle, i);
            try {
              out[i] = unmarshalGuestToHost(qjsCtx, itemH, depth + 1);
            } finally {
              itemH.dispose();
            }
          }
          return out;
        }

        // 3. Plain Guest Object -> Null-safe Host Plain Object (blocks prototype pollution)
        const keysRes = qjsCtx.getOwnPropertyNames(handle, {
          strings: true,
          numbersAsStrings: true,
          onlyEnumerable: true,
        });
        const keyHandles = qjsCtx.unwrapResult(keysRes);
        try {
          const out: Record<string, unknown> = {};
          for (const kh of keyHandles) {
            const key = qjsCtx.getString(kh);
            if (key === '__proto__' || key === 'constructor' || key === 'prototype') {
              continue;
            }
            const valH = qjsCtx.getProp(handle, kh);
            try {
              Object.defineProperty(out, key, {
                value: unmarshalGuestToHost(qjsCtx, valH, depth + 1),
                enumerable: true,
                configurable: true,
                writable: true,
              });
            } finally {
              valH.dispose();
            }
          }
          return out;
        } finally {
          keyHandles.dispose();
        }
      }

      return undefined;
    };

    try {
      const fnPropKind = track(
        ctx.newFunction('hostPropKind', (idH, propH) => {
          try {
            const hostId = ctx.getNumber(idH);
            const prop = ctx.getString(propH);
            const target = idToHost.get(hostId);
            if (!target || PASS_THROUGH_PROPS.has(prop) || prop.startsWith('_')) {
              return ctx.newNumber(0);
            }
            if (prop in target) {
              const val = (target as Record<string, unknown>)[prop];
              return ctx.newNumber(typeof val === 'function' ? 2 : 1);
            }
            // Non-existent property returns kind=2 so calling `obj.wrongMethod()` triggers Layer-2 misguess trap
            return ctx.newNumber(2);
          } catch (err) {
            return toGuestErrorResult(err);
          }
        }),
      );

      const fnHasProp = track(
        ctx.newFunction('hostHasProp', (idH, propH) => {
          const hostId = ctx.getNumber(idH);
          const prop = ctx.getString(propH);
          const target = idToHost.get(hostId);
          if (!target || prop.startsWith('_')) {
            return ctx.false;
          }
          return prop in target ? ctx.true : ctx.false;
        }),
      );

      const fnGetProp = track(
        ctx.newFunction('hostGetProp', (idH, propH) => {
          try {
            healthGuard?.();
            const hostId = ctx.getNumber(idH);
            const prop = ctx.getString(propH);
            const target = idToHost.get(hostId);
            if (!target) {
              return ctx.undefined;
            }
            const val = (target as Record<string, unknown>)[prop];
            return marshalHostToGuest(val);
          } catch (err) {
            return toGuestErrorResult(err);
          }
        }),
      );

      const fnCallMethod = track(
        ctx.newFunction('hostCallMethod', (idH, propH, argsH) => {
          try {
            healthGuard?.();
            const hostId = ctx.getNumber(idH);
            const prop = ctx.getString(propH);
            const target = idToHost.get(hostId);
            if (!target) {
              throw new ScriptValidationError(`Invalid host handle reference #${hostId}`);
            }

            const unmarshaledArgs = unmarshalGuestToHost(ctx, argsH);
            const argList = Array.isArray(unmarshaledArgs) ? unmarshaledArgs : [];

            if (prop in target) {
              const member = (target as Record<string, unknown>)[prop];
              if (typeof member === 'function') {
                const ret = (member as (...a: unknown[]) => unknown).apply(target, argList);
                return marshalHostToGuest(ret);
              }
            }

            // Delegate to Layer-2 guardHandle trap if present (throws UnsupportedScriptMethodError with exact Fix)
            const maybeTrap = (target as Record<string, unknown>)[prop];
            if (typeof maybeTrap === 'function') {
              const ret = (maybeTrap as (...a: unknown[]) => unknown).apply(target, argList);
              return marshalHostToGuest(ret);
            }

            // Fallback misguess trap for classes without Layer-2 guardHandle
            const className = detectHostClassName(target, slidesApp);
            const qualified = `${className}.${prop}`;
            const fix =
              EXTRA_MISGUESS_FIXES[qualified] ??
              `run \`re-ppt doc ${className}\` (or \`search_api\`) to inspect supported ${className} methods`;
            throw new UnsupportedScriptMethodError(qualified, fix);
          } catch (err) {
            return toGuestErrorResult(err);
          }
        }),
      );

      const fnOwnKeys = track(
        ctx.newFunction('hostOwnKeys', (idH) => {
          const hostId = ctx.getNumber(idH);
          const target = idToHost.get(hostId);
          const keys = target ? collectPublicPropertyNames(target) : [];
          return marshalHostToGuest(keys);
        }),
      );

      const fnConsole = track(
        ctx.newFunction('hostConsole', (_levelH, argsH) => {
          if (logsTruncated) {
            return ctx.undefined;
          }
          try {
            const len = ctx.getLength(argsH) ?? 0;
            const parts: string[] = [];
            for (let i = 0; i < len; i += 1) {
              const itemH = ctx.getProp(argsH, i);
              try {
                if (ctx.typeof(itemH) === 'object' && !ctx.eq(itemH, ctx.null)) {
                  const idRes = ctx.callFunction(guestUnwrapIdFn, ctx.undefined, itemH);
                  const idH = ctx.unwrapResult(idRes);
                  let hid = -1;
                  try {
                    hid = ctx.getNumber(idH);
                  } finally {
                    idH.dispose();
                  }
                  if (hid > 0) {
                    const hostObj = idToHost.get(hid);
                    parts.push(
                      `[object ${hostObj ? detectHostClassName(hostObj, slidesApp) : 'HostObject'}]`,
                    );
                    continue;
                  }
                }
                const plain = unmarshalGuestToHost(ctx, itemH);
                parts.push(formatConsoleArg(plain));
              } finally {
                itemH.dispose();
              }
            }
            pushConsoleLine(parts.join(' '));
          } catch {
            // Never allow console serialization edge cases to crash guest execution.
          }
          return ctx.undefined;
        }),
      );

      // Evaluate bootstrap IIFE inside QuickJS context
      const bootFactoryRes = ctx.evalCode(GUEST_BOOTSTRAP_JS, '<sandbox-bootstrap>');
      const bootFactory = track(ctx.unwrapResult(bootFactoryRes));
      const bootCallRes = ctx.callFunction(
        bootFactory,
        ctx.undefined,
        fnPropKind,
        fnHasProp,
        fnGetProp,
        fnCallMethod,
        fnOwnKeys,
        fnConsole,
      );
      const bootExports = track(ctx.unwrapResult(bootCallRes));

      guestWrapHandleFn = track(ctx.getProp(bootExports, 'wrapHandle'));
      guestUnwrapIdFn = track(ctx.getProp(bootExports, 'unwrapHandleId'));
      guestIsArrayFn = track(ctx.getProp(bootExports, 'isArray'));
      const guestConsole = track(ctx.getProp(bootExports, 'safeConsole'));

      // Expose ONLY controlled globals: SlidesApp, DeckBuilder, TemplateRegistry, console
      const slidesAppH = marshalHostToGuest(slidesApp);
      try {
        ctx.setProp(ctx.global, 'SlidesApp', slidesAppH);
      } finally {
        slidesAppH.dispose();
      }

      const deckBuilderH = marshalHostToGuest(slidesApp.DeckBuilder);
      try {
        ctx.setProp(ctx.global, 'DeckBuilder', deckBuilderH);
      } finally {
        deckBuilderH.dispose();
      }

      const templateRegistryH = marshalHostToGuest(slidesApp.TemplateRegistry);
      try {
        ctx.setProp(ctx.global, 'TemplateRegistry', templateRegistryH);
      } finally {
        templateRegistryH.dispose();
      }

      ctx.setProp(ctx.global, 'console', guestConsole);

      // Execute untrusted Slide Script in strict global mode with backtraceBarrier
      const evalResult = ctx.evalCode(scriptCode, 'slide-script.js', {
        type: 'global',
        strict: true,
        backtraceBarrier: true,
      });

      // Lift memory limit & interrupt handler immediately after evalCode so error extraction never OOMs or re-interrupts
      runtime.removeInterruptHandler();
      runtime.setMemoryLimit(-1);

      if (evalResult.error) {
        const errH = evalResult.error;
        try {
          if (interruptedByDeadline) {
            throw new SandboxTimeoutError(timeoutMs);
          }

          let guestName = 'Error';
          let guestMessage = '';
          let guestStack: string | undefined;
          let hostErrId = -1;

          if (ctx.typeof(errH) === 'object' && !ctx.eq(errH, ctx.null)) {
            const tagH = ctx.getProp(errH, '__hostErrId');
            try {
              if (ctx.typeof(tagH) === 'number') {
                hostErrId = ctx.getNumber(tagH);
              }
            } finally {
              tagH.dispose();
            }

            const nameH = ctx.getProp(errH, 'name');
            try {
              if (ctx.typeof(nameH) === 'string') {
                guestName = ctx.getString(nameH);
              }
            } finally {
              nameH.dispose();
            }

            const msgH = ctx.getProp(errH, 'message');
            try {
              if (ctx.typeof(msgH) === 'string') {
                guestMessage = ctx.getString(msgH);
              }
            } finally {
              msgH.dispose();
            }

            const stackH = ctx.getProp(errH, 'stack');
            try {
              if (ctx.typeof(stackH) === 'string') {
                guestStack = ctx.getString(stackH);
              }
            } finally {
              stackH.dispose();
            }
          } else {
            guestMessage = String(ctx.dump(errH));
          }

          if (guestName === 'InternalError' && guestMessage === 'interrupted') {
            throw new SandboxTimeoutError(timeoutMs);
          }

          if (guestMessage.toLowerCase().includes('out of memory')) {
            throw new SandboxMemoryLimitError(memoryLimitBytes);
          }

          if (hostErrId > 0) {
            const origErr = hostErrorsById.get(hostErrId);
            if (origErr) {
              const cleanMsg = desensitizeHostPaths(origErr.message);
              origErr.message = cleanMsg;
              origErr.stack = formatGuestOnlyStack(origErr.name, cleanMsg, guestStack);
              throw origErr;
            }
          }

          throw new SandboxRuntimeError(guestName, guestMessage, guestStack);
        } finally {
          if (errH.alive) {
            errH.dispose();
          }
        }
      }

      if (evalResult.value.alive) {
        evalResult.value.dispose();
      }

      return {
        logs,
        durationMs: Math.max(0, Date.now() - startMs),
      };
    } finally {
      for (let i = managedHandles.length - 1; i >= 0; i -= 1) {
        const h = managedHandles[i];
        if (h && h.alive) {
          h.dispose();
        }
      }
      if (ctx.alive) {
        ctx.dispose();
      }
      if (runtime.alive) {
        runtime.dispose();
      }
    }
  }
}
