# Changelog

All notable changes to `re-ppt-master` are documented in this file.

## [0.1.0] - 2026-12-20

### Added
- **Four-layer PTC + Slide Script architecture** across 8 TypeScript packages (`script-api`, `slidetree`, `adapter-ooxml`, `compiler-svg`, `runtime`, `doc-index`, `cli`, `mcp-server`).
- **Compact `SlideTree` perception**: 2-space indented, box-drawing-free outline with global `pt` coordinates (recursive `GROUP` expansion), `--pages` / `--elements` / `--fields` slicing, and `UNSUPPORTED(TYPE)` annotations.
- **Lossless OOXML editing (`adapter-ooxml`)**: in-place DOM mutation for text (`getRange` run splitting), shapes, connectors (`ConnectionSite`), `Image.replace` center-crop, merged `<a:tbl>` tables, speaker notes (with dedicated `notesMaster1.xml` theme part for zero-repair Microsoft PowerPoint opening), preserving untouched slides and SmartArt byte-for-byte.
- **Zero-Python native generator (`compiler-svg` · `NativeTsSvgCompiler`)**: pure TypeScript compilation for 187 preset shapes, 22 Classic/ChartEx native charts with embedded `.xlsx` workbooks, LaTeX/mhchem → native OMML `<m:oMath>`, native tables, 203 animation presets, 48 transitions (including `morph`), 6 vector boolean operations (with optional `pathkit-wasm` / `harfbuzzjs` peer dependencies), and bundled brand/layout/deck/style/chart/table templates.
- **Sandboxed execution (`runtime`)**: default `env: {}` Worker thread pool + QuickJS-ng WASM sandbox, `SharedArrayBuffer` + `Atomics.wait` bridge, `ResourceBroker` path allowlisting, and Git-like two-phase `Workspace` poison-lock atomic commits.
- **Code Mode MCP Server & Agent Skill**: strictly 5 MCP meta-tools (`inspect_deck`, `execute_script`, `search_api`, `build_deck`, `fallback_op`), 114-line `SKILL.md`, and offline TS AST `doc-index` search.
- **Zero-npm multi-platform GitHub plugin packaging**: direct GitHub installation manifests for Antigravity, DeepSeek Harness (`dsh`), Claude Code, OpenAI Codex, and Cursor, powered by `scripts/bootstrap-run.mjs` first-run auto-setup.
- **Verification & CI**: 138 automated unit/integration/benchmark tests, real Claude Code E2E verification (1–2 MCP calls per task, 7–8s), macOS Microsoft PowerPoint 16.110.2 zero-repair verification, and GitHub Actions CI with Ubuntu LibreOffice headless PDF/PNG rendering.
