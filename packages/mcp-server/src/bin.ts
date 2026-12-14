#!/usr/bin/env node
import { createInterface } from 'node:readline';
import { type JsonRpcRequest, RePptMcpServer } from './server.js';

const server = new RePptMcpServer();
const rl = createInterface({ input: process.stdin, crlfDelay: Infinity });

rl.on('line', async (line) => {
  const trimmed = line.trim();
  if (!trimmed) return;
  try {
    const parsed = JSON.parse(trimmed) as JsonRpcRequest;
    const res = await server.handleJsonRpc(parsed);
    if (res) {
      process.stdout.write(`${JSON.stringify(res)}\n`);
    }
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    process.stdout.write(
      `${JSON.stringify({
        jsonrpc: '2.0',
        id: null,
        error: { code: -32700, message: `Parse error: ${message}` },
      })}\n`,
    );
  }
});
