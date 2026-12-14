#!/usr/bin/env node
import { runCli } from './runner.js';

async function readStdinIfPiped(): Promise<string | undefined> {
  if (process.stdin.isTTY) {
    return undefined;
  }
  const chunks: Buffer[] = [];
  for await (const chunk of process.stdin) {
    chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(String(chunk)));
  }
  return Buffer.concat(chunks).toString('utf8');
}

const argv = process.argv.slice(2);
const needsStdin = argv.includes('-');
const stdinText = needsStdin ? await readStdinIfPiped() : undefined;
const result = await runCli(argv, { stdinText });

if (result.stdout.length > 0) {
  process.stdout.write(`${result.stdout}\n`);
}
if (result.stderr.length > 0) {
  process.stderr.write(`${result.stderr}\n`);
}
process.exitCode = result.exitCode;
