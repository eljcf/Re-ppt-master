#!/usr/bin/env node
// Thin CLI forwarding entry for skills/re-ppt-master -> @re-ppt-master/cli.
// Do NOT add business logic here; see docs/development-rules-and-roadmap.md §1.1.
import { runPluginEntry } from '../../../scripts/bootstrap-run.mjs';

await runPluginEntry('cli', process.argv.slice(2));
