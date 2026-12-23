<div align="center">

<h1 align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="./assets/wordmark_dark.svg" />
    <source media="(prefers-color-scheme: light)" srcset="./assets/wordmark.svg" />
    <img src="./assets/wordmark.svg" alt="Re-ppt-master" width="356" />
  </picture>
</h1>

[![CI](https://img.shields.io/github/actions/workflow/status/eljcf/Re-ppt-master/ci.yml?branch=main&style=flat-square&label=CI)](https://github.com/eljcf/Re-ppt-master/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/eljcf/Re-ppt-master?style=flat-square&color=EA580C&label=Release)](https://github.com/eljcf/Re-ppt-master/releases)
[![Node.js 20+](https://img.shields.io/badge/Node.js-20%2B-334155?style=flat-square&logo=nodedotjs&logoColor=white)](https://nodejs.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-10B981?style=flat-square)](./LICENSE)

**Lossless `.pptx` editing and zero-Python native generation for AI agents**

[简体中文](./README.md) | **English**

[Install](#installation) · [Showcase](#showcase) · [Why re-ppt-master](#why-re-ppt-master) · [Quick start](#quick-start) · [Benchmarks](#benchmarks) · [Compatibility & security](#compatibility--security) · [Docs](#documentation)

</div>

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="./docs/assets/architecture_en_dark.svg" />
    <source media="(prefers-color-scheme: light)" srcset="./docs/assets/architecture_en.svg" />
    <img src="./docs/assets/architecture_en.svg" alt="re-ppt-master two-track architecture: existing .pptx decks flow through inspect_deck into Track A execute_script for lossless editing, new decks flow into Track B build_deck for zero-Python compilation inside a shared Worker + QuickJS-ng WASM sandbox, committing atomically to a clean .pptx" width="100%" />
  </picture>
</p>

## Installation

Requires **Node.js 20+** and [`pnpm`](https://pnpm.io/). Installs directly from GitHub without npm—dependencies and `dist/` bootstrap automatically on first launch, with no Python, PowerPoint, or LibreOffice required at runtime.

### One-prompt AI Agent install

```text
Install https://github.com/eljcf/Re-ppt-master and configure the plugin or MCP server for your current platform.
```

### Manual install

| Platform | Command |
| :--- | :--- |
| **Antigravity** | `agy plugin install https://github.com/eljcf/Re-ppt-master` |
| **DeepSeek Harness (`dsh`)** | Desktop: `https://github.com/eljcf/Re-ppt-master`; CLI: `dsh plugin --profile web add https://github.com/eljcf/Re-ppt-master` |
| **Claude Code** | `claude plugin marketplace add eljcf/Re-ppt-master` → `claude plugin install re-ppt-master@re-ppt-master` |
| **OpenAI Codex** | `codex plugin marketplace add https://github.com/eljcf/Re-ppt-master.git` → `codex plugin add re-ppt-master@re-ppt-master` |
| **Cursor** | `git clone https://github.com/eljcf/Re-ppt-master.git ~/.cursor/plugins/local/re-ppt-master` |

> Only Claude Code has been live E2E-tested so far; manifests for the other 4 hosts are bundled and pending live verification. See [`docs/agent-integration.md`](./docs/agent-integration.md) for details.

<details>
<summary>Standalone MCP server, skill-only setup, or update prompt</summary>

- **Claude Code MCP**: `claude mcp add re-ppt-master -- node /ABSOLUTE/PATH/TO/re-ppt-master/scripts/bootstrap-run.mjs mcp`
- **Codex MCP**: `codex mcp add re-ppt-master -- node /ABSOLUTE/PATH/TO/re-ppt-master/scripts/bootstrap-run.mjs mcp`
- **Skill only**: Copy [`skills/re-ppt-master`](./skills/re-ppt-master/SKILL.md) into `~/.agents/skills/` or your agent's skills directory
- **Generic `mcp.json`**:

```json
{
  "mcpServers": {
    "re-ppt-master": {
      "command": "node",
      "args": ["/ABSOLUTE/PATH/TO/re-ppt-master/scripts/bootstrap-run.mjs", "mcp"]
    }
  }
}
```

- **Version check & update prompt**:

```text
Check my locally installed re-ppt-master version (re-ppt --version or plugin.json), compare it against the latest release on https://github.com/eljcf/Re-ppt-master, and update it for my current platform if outdated.
```

</details>

## Showcase

### *The Future of Humanity (2026–2100)* — 16-Slide Native Editable Deck

Generated end-to-end with zero Python by an AI agent calling `re-ppt-master` MCP tools (`build_deck` plus two targeted `execute_script` z-order passes). Synthesizes 10 distinct presentation design styles (Swiss Grid, Bloomberg Dark Data Journalism, Glassmorphism, Minimal Architecture, Morph Space, and Dark Minimalism) and verified slide-by-slide via macOS Microsoft PowerPoint with **zero repair dialogs and zero overlaps**.

- **Download**: [`examples/the-future-of-humanity/人类的未来_The_Future_of_Humanity.pptx`](./examples/the-future-of-humanity/人类的未来_The_Future_of_Humanity.pptx) (`3.23 MB` · `16 slides` · `16:9`)
- **Native OOXML depth**: `5` editable charts backed by embedded Excel `.xlsx` workbooks (slides 5/6/7/9/11) · `1` native Office Math (OMML) equation (slide 12 Kardashev Scale) · `1` styled native 4×5 roadmap table (slide 14) · `morph` transitions across the deck · `16` speaker notes
- **Verified sources & public-domain imagery**: Statistics sourced from Stanford HAI *2026 AI Index Report*, WEF *Future of Jobs 2025*, IEA 2026, FIA *2026 Global Fusion Report*, UN *WPP 2024*, and NASA Ames / NowSky (2026); NASA public-domain photography (`ISS023E057948`, `Black Marble`, `PIA17172`, `JWST Carina Nebula`)

<p align="center">
  <img src="./examples/the-future-of-humanity/preview_overview.png" alt="16-slide overview of The Future of Humanity rendered by Microsoft PowerPoint" width="100%" />
</p>

| Cover · ISS Sunrise Limb (Slide 1) | Native Excel Chart (Slide 5) | Native OMML Equation · JWST (Slide 12) |
| :---: | :---: | :---: |
| <img src="./examples/the-future-of-humanity/slide_01_cover.png" alt="Slide 1 cover" width="100%" /> | <img src="./examples/the-future-of-humanity/slide_05_chart.png" alt="Slide 5 native chart" width="100%" /> | <img src="./examples/the-future-of-humanity/slide_12_omml.png" alt="Slide 12 native OMML formula" width="100%" /> |

## Why re-ppt-master

Conventional AI slide workflows rely on lossy `pptx → svg → pptx` round-trips, per-slide temp files, and Python toolchains—often breaking SmartArt, slide masters, or triggering PowerPoint repair prompts. `re-ppt-master` preserves the visual design specs and template taxonomy of [hugohe3/ppt-master](https://github.com/hugohe3/ppt-master), while replacing the execution layer with **PTC (Programmatic Tool Calling) and a sandboxed `SlidesApp`-style script engine** that closes inspection, mutation, compilation, and verification in one pass.

| Dimension | Upstream `ppt-master` | `re-ppt-master` |
| :--- | :--- | :--- |
| **Execution model** | Per-slide SVG files + multi-turn I/O | Single inline JS script (`stdin` / `-e`), 0 temp files |
| **Existing deck edits** | `pptx → svg → pptx` re-serialization | In-memory OOXML DOM; untouched slides & SmartArt byte-exact |
| **Runtime stack** | Python + `python-pptx` / `XlsxWriter` | Pure TypeScript (`NativeTsSvgCompiler`), zero Python by default |
| **Agent context** | Large multi-file prompt injection | 114-line `SKILL.md` + offline TS AST `doc` search |
| **Delivery** | Skill + script bundle | Unified engine exposed as CLI, 5-tool MCP server & Agent plugin |

## Core tool surface

The MCP server follows the Code Mode pattern, exposing strictly 5 meta-tools mapped 1:1 to CLI commands:

| Job | MCP Meta-Tool | CLI Command | Summary |
| :--- | :--- | :--- | :--- |
| **Perceive** | `inspect_deck` | `re-ppt inspect` | Compact 2-space `SlideTree` (no box-drawing chars, global `pt` coords, `GROUP` expansion, page/field slicing) |
| **Edit losslessly** | `execute_script` | `re-ppt exec` | Run a single sandboxed JS script to batch-edit text, styles, images, tables & connectors with atomic commit |
| **Build natively** | `build_deck` | `re-ppt build` | Pure TS compilation of templates, native charts (with embedded `.xlsx`), tables, OMML formulas & transitions |
| **Lookup offline** | `search_api` | `re-ppt doc` | Build-time TS AST API search (`< 1 ms` warm / `~10 ms` cold) with common misguess correction |
| **Escape hatch** | `fallback_op` | `re-ppt fallback` | Lossless native ops for `morph` transitions, chart `.xlsx` hot updates, SmartArt text edits, media & previews |

## Quick start

### CLI workflow

```bash
git clone https://github.com/eljcf/Re-ppt-master.git && cd Re-ppt-master
pnpm install && pnpm build
# macOS / Linux interactive shell; on Windows call node skills/re-ppt-master/scripts/re-ppt.mjs
alias re-ppt="node $PWD/skills/re-ppt-master/scripts/re-ppt.mjs"

# 1. Build a template-driven deck with a native chart (embedded .xlsx) and speaker notes
re-ppt build - --out report.pptx --brand anthropic --layout presentation_core <<'JS'
const session = DeckBuilder.fromActive();
session.addStructuredSlide(
  "title_slide",
  { title: "2026 Runtime Architecture", subtitle: "Quarterly Technical Review" },
  { notes: "Opening note" },
);
const s1 = session.addStructuredSlide("chart_insight", {
  title: "Quarterly Throughput",
  key_message: "Steady growth from Q1 to Q4",
});
session.insertNativeChart(s1, {
  chartType: "COLUMN_CLUSTERED",
  title: "QPS (Thousands)",
  categories: ["Q1", "Q2", "Q3", "Q4"],
  series: [{ name: "Throughput", values: [120, 185, 260, 390], colorHex: "#D97757" }],
  showDataLabels: true,
}, { left: 54, top: 132, width: 540, height: 340 });
JS
# -> Committed 4 mutation(s) and verified readback
#    (2 slide(s) intact; pages: [p256, p257]; 12ms).

# 2. Slice a compact SlideTree outline by page and field
re-ppt inspect report.pptx --pages 0-1 --fields text,geo,notes

# 3. Offline API lookup with misguess correction
re-ppt doc Shape.setText

# 4. Inline lossless edit (atomic commit + readback; accepts -e or stdin -)
re-ppt exec --file report.pptx --out report-edited.pptx -e \
  'SlidesApp.getActivePresentation().getSlides()[0]
    .replaceAllText("2026 Runtime Architecture", "2026 Platform Architecture")'
# -> Committed 1 mutation(s) and verified readback
#    (2 slide(s) intact; pages: [p256]; 10ms).
```

Actual `inspect` and `doc` output (`...` omits decorative shapes; `UNSUPPORTED(CHART)` marks elements routed to `fallback_op`):

```text
Page 0 [p256] [notes]
  "Opening note"
  ...
  p256_s8 SHAPE "2026 Runtime Architecture" (66,142 517.98x52.2)
  p256_s9 SHAPE "Quarterly Technical Review" (66,197.75 229.35x23.93)
Page 1 [p257]
  ...
  p257_s3 SHAPE "Quarterly Throughput" (48,25.5 292.45x35.89)
  ...
  p257_s11 SHAPE "Steady growth from Q1 to Q4" (661.5,156 188.41x18.49)
  p257_s12 SHAPE "2 / 2" (886.74,510 25.26x13.05)
  p257_s13 UNSUPPORTED(CHART) (54,132 540x340)
```

```text
$ re-ppt doc Shape.setText
Unsupported: Shape.setText
Fix: call getText().setText() instead
```

### Slide Script editing example

```js
const slides = SlidesApp.getActivePresentation().getSlides();

// Modify slides 1-18 only; slide 19 (SmartArt) and slide 20 stay SHA-256 byte-identical
for (let i = 0; i < 18; i++) {
  slides[i].replaceAllText("2025 Q4", "2026 Q1");
}
for (let i = 1; i < 16; i++) {
  slides[i].getShapes()[0]?.getText().getTextStyle()
    .setFontSize(26).setBold(true).setForegroundColor("#1D4ED8");
}

// Partial rich-text run split (<a:r>) + center-cropped image swap
// Keeps position, Z-order, and Alt Text
const s0 = slides[0];
s0.getShapes().find((sh) => sh.getText().asString().startsWith("CRITICAL:"))
  ?.getText().getRange(0, 9).getTextStyle()
  .setBold(true).setFontSize(18).setForegroundColor("#DC2626");
s0.getImages()[0]?.replace("assets/hero.png", true);
```

## Benchmarks

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="./docs/assets/benchmark_en_dark.svg" />
    <source media="(prefers-color-scheme: light)" srcset="./docs/assets/benchmark_en.svg" />
    <img src="./docs/assets/benchmark_en.svg" alt="Real Claude Code end-to-end benchmarks comparing baseline versus optimized SKILL.md across wall-clock time, MCP calls, and total input tokens" width="100%" />
  </picture>
</p>

| Task | Turns | MCP | Time (s) | Input Tokens | Verification |
| :--- | :---: | :---: | :---: | :---: | :--- |
| **Task A · 5-slide build** | 30→**2** | 29→**1** | 118.4→**7.0** | 882.5k→**17.6k** | 100% OPC · PowerPoint `16.110.2` 0 dialogs · QuickLook PASS |
| **Task B · 20-slide edit** | 25→**3** | 24→**2** | 69.9→**8.0** | 416.3k→**26.1k** | 100% OPC · Untouched & SmartArt SHA-256 exact · 0 dialogs |

Full trace and environment details in [`real-agent-e2e-report.md`](./benchmarks/reports/real-agent-e2e-report.md) (0 temp scripts; baseline is prior `SKILL.md` snapshot).

<details>
<summary>40-task scripted regression & Phase 4 differential gate</summary>

- **40-task scripted regression** (20 edit + 20 generate/beautify, [`phase3-4-benchmark-report.md`](./benchmarks/reports/phase3-4-benchmark-report.md)): 40/40 passed, candidate executed live via MCP in `4,007 ms` sum (`3.35 s` wall-clock), 66 tool calls, 0 temp scripts, 100% OPC valid, 100% untouched/SmartArt byte preservation. *Upstream baseline timings, tokens, visual scores, and candidate visual scores are formula/heuristic modeled from static prompt sizes, not live LLM runs.*
- **Phase 4 Differential Gate** (`NativeTsSvgCompiler` vs `PythonBridgeCompiler`): 5-slide compile `11.6 ms` vs `1,128.6 ms` (**97.0x** faster), 100% OPC & `.xlsx` parity, avg deterministic `SlideTree` raster SSIM `0.9930`. *Real Linux LibreOffice headless PDF/PNG rendering is checked automatically in CI (`verify-libreoffice-render`).*

</details>

## Capabilities

See [`skills/re-ppt-master/SKILL.md`](./skills/re-ppt-master/SKILL.md) (strictly `≤ 120` lines) for exact recipes and parameter contracts.

| Area | Coverage |
| :--- | :--- |
| **Lossless editing** (`adapter-ooxml`) | Cross-slide text replace, `getRange` rich-text run splitting, list presets, `ConnectionSite` connector binding, `Image.replace` center-crop, merged `<a:tbl>` safety, speaker notes |
| **Native compilation** (`compiler-svg`) | 187 preset shapes, 25 native chart variants (18 base types incl. 7 ChartEx) + embedded `.xlsx`, LaTeX/mhchem → native OMML, native tables, 203 animation presets, 48 transitions (incl. `morph`), 6 vector boolean ops |
| **Bundled templates** | 21 brands · 7 layouts · 2 decks (Chinese enterprise) · 14 styles · 33 charts · 6 tables · 48 offline icons (extendable to 12,027 via `REPPT_TEMPLATES_DIR`) |

## Compatibility & security

- **ECMA-376 zero-repair compliance**: untouched slides are never rewritten; presentations with notes automatically emit `notesMaster1.xml` with its own dedicated `ppt/theme/themeN.xml` (verified with zero repair prompts in macOS PowerPoint), plus automated Ubuntu LibreOffice Impress headless PDF/PNG rendering in CI.
- **Double isolation & atomic commits**: untrusted scripts run inside a QuickJS-ng WASM sandbox inside an `env: {}` Worker pool with allowlisted `SharedArrayBuffer` / `Atomics.wait` bridging and hard timeout termination; mid-mutation failures poison-lock the `Workspace` (even if caught in JS) and abort before atomic rename.
- **Optional WASM & env vars**: `pathkit-wasm` and `harfbuzzjs` are optional `peerDependencies` on `@re-ppt-master/compiler-svg` (pure TS fallback by default). Optional overrides: `REPPT_SANDBOX_ISOLATION=worker|in-process` (default `worker`), `REPPT_COMPILER_BACKEND=native-ts|python-bridge` (default `native-ts`), and `REPPT_TEMPLATES_DIR`.
- **Verification scope**: Claude Code MCP E2E, macOS PowerPoint, and Ubuntu LibreOffice CI are live-verified; the remaining bundled host manifests are pending per-host live verification.

## Documentation

| Document | Description |
| :--- | :--- |
| [`skills/re-ppt-master/SKILL.md`](./skills/re-ppt-master/SKILL.md) | Agent entrypoint & high-frequency script recipes |
| [`docs/architecture.md`](./docs/architecture.md) | Four-layer unidirectional architecture & directory index |
| [`docs/agent-integration.md`](./docs/agent-integration.md) | Multi-platform plugin manifests, stdio framing & MCP setup |
| [`docs/adr/`](./docs/adr/) · [`docs/specs/`](./docs/specs/) | Architecture Decision Records (0001–0003) & `SlideTree` / `Slide Script` specs |
| [`benchmarks/reports/`](./benchmarks/reports/) | Live Agent E2E verification & 40-task regression reports |
| [`CHANGELOG.md`](./CHANGELOG.md) | Release history |

## Development

```bash
pnpm install
pnpm typecheck && pnpm build && pnpm test
node scripts/ci-gates.mjs
```

## Acknowledgements & license

Architecturally refactored from [`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master) by [Hugo He](https://github.com/hugohe3) (MIT License). See [`NOTICE`](./NOTICE) for full upstream attribution and lineage.

Released under the [MIT License](./LICENSE).
