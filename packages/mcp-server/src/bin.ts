#!/usr/bin/env node
import { type JsonRpcRequest, RePptMcpServer } from './server.js';

const server = new RePptMcpServer();
let buffer = Buffer.alloc(0);
let useContentLengthFraming = false;

function sendResponse(payload: unknown): void {
  const json = JSON.stringify(payload);
  if (useContentLengthFraming) {
    const byteLen = Buffer.byteLength(json, 'utf8');
    process.stdout.write(`Content-Length: ${byteLen}\r\n\r\n${json}`);
  } else {
    process.stdout.write(`${json}\n`);
  }
}

async function processRawMessage(rawJson: string): Promise<void> {
  const trimmed = rawJson.trim();
  if (!trimmed) return;
  try {
    const parsed = JSON.parse(trimmed) as JsonRpcRequest;
    const res = await server.handleJsonRpc(parsed);
    if (res) {
      sendResponse(res);
    }
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    sendResponse({
      jsonrpc: '2.0',
      id: null,
      error: { code: -32700, message: `Parse error: ${message}` },
    });
  }
}

let processing = false;
const messageQueue: string[] = [];

async function drainQueue(): Promise<void> {
  if (processing) return;
  processing = true;
  try {
    while (messageQueue.length > 0) {
      const next = messageQueue.shift()!;
      await processRawMessage(next);
    }
  } finally {
    processing = false;
  }
}

function tryExtractMessages(): void {
  while (buffer.length > 0) {
    // Support standard LSP / MCP Content-Length framing as well as NDJSON newline-delimited JSON
    const headerPreview = buffer.subarray(0, Math.min(32, buffer.length)).toString('ascii');
    if (/^Content-Length:\s*/i.test(headerPreview)) {
      useContentLengthFraming = true;
      const sepIdx = buffer.indexOf('\r\n\r\n');
      if (sepIdx < 0) return;
      const headerText = buffer.subarray(0, sepIdx).toString('ascii');
      const lenMatch = /Content-Length:\s*(\d+)/i.exec(headerText);
      if (!lenMatch?.[1]) {
        buffer = buffer.subarray(sepIdx + 4);
        continue;
      }
      const bodyLen = Number.parseInt(lenMatch[1], 10);
      const bodyStart = sepIdx + 4;
      if (buffer.length < bodyStart + bodyLen) return;
      const body = buffer.subarray(bodyStart, bodyStart + bodyLen).toString('utf8');
      buffer = buffer.subarray(bodyStart + bodyLen);
      messageQueue.push(body);
    } else {
      const nlIdx = buffer.indexOf('\n');
      if (nlIdx < 0) return;
      const line = buffer.subarray(0, nlIdx).toString('utf8');
      buffer = buffer.subarray(nlIdx + 1);
      if (line.trim().length > 0) {
        messageQueue.push(line);
      }
    }
  }
}

process.stdin.on('data', (chunk: Buffer) => {
  buffer = Buffer.concat([buffer, chunk]);
  tryExtractMessages();
  void drainQueue();
});

process.stdin.on('end', () => {
  if (buffer.length > 0) {
    const rest = buffer.toString('utf8').trim();
    buffer = Buffer.alloc(0);
    if (rest.startsWith('{')) {
      messageQueue.push(rest);
      void drainQueue();
    }
  }
});
