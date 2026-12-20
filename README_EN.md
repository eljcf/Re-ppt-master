<div align="center">

<img src="assets/logo.svg" alt="re-ppt-master logo" width="72" height="72" />

# re-ppt-master

**Lossless `.pptx` batch editing · Zero-Python native `.pptx` generation · Clean in PowerPoint & LibreOffice**

[![CI](https://github.com/eljcf/re-ppt-master/actions/workflows/ci.yml/badge.svg)](https://github.com/eljcf/re-ppt-master/actions/workflows/ci.yml)
[![Node.js 20+](https://img.shields.io/badge/Node.js-20%2B-339933?logo=node.js&logoColor=white)](https://nodejs.org/)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-4B5563)](#install-as-an-agent-plugin)
[![License: MIT](https://img.shields.io/badge/License-MIT-10B981)](./LICENSE)

[简体中文](./README.md) | **English**

[What it does](#what-it-does) · [Install](#install-as-an-agent-plugin) · [Quick start](#quick-start) · [Capabilities & metrics](#capabilities--verified-metrics) · [Compatibility & limits](#compatibility--limits)

</div>

<p align="center">
  <img src="./docs/assets/architecture_en.svg" alt="re-ppt-master architecture: Read SlideTree -> Lossless Batch Edit or Zero-Python Build -> Clean PowerPoint and LibreOffice .pptx" width="100%" />
</p>

---

## What it does

Refactored from [hugohe3/ppt-master](https://github.com/hugohe3/ppt-master) around **PTC (Programmatic Tool Calling) + a sandboxed `SlidesApp`-style script engine**, exposing strictly 5 Code Mode MCP meta-tools:

| Job | MCP Meta-Tool | CLI Command | Summary |
| :--- | :--- | :--- | :--- |
| **Inspect structure** | `inspect_deck` | `re-ppt inspect` | Compact 2-space `SlideTree` (no box-drawing chars, global `pt` coords, recursive `GROUP` expansion, page/field slicing) |
| **Lossless batch edit** | `execute_script` | `re-ppt exec` | Run a single inline JS script in a sandbox to batch-edit text, styles, images, tables & connectors; untouched slides and SmartArt stay byte-identical |
| **Zero-Python build** | `build_deck` | `re-ppt build` | Pure TypeScript compilation of brand/layout templates, native editable charts (with embedded `.xlsx`), tables, OMML formulas & transitions in one shot |
| **Offline API lookup** | `search_api` | `re-ppt doc` | Build-time TS AST offline search (< 5 ms) with common misguess correction and fallback routing |
| **Long-tail escape hatch** | `fallback_op` | `re-ppt fallback` | Lossless native ops for `morph` transitions, chart + `.xlsx` hot updates, SmartArt text edits, media extraction & preview exports |

---

## Install as an agent plugin

> Requires **Node.js 20+** and [`pnpm`](https://pnpm.io/). **Zero Python runtime** by default, works across Windows, macOS, and Linux, and installs **directly from GitHub without npm**—the first launch automatically installs dependencies and builds `dist/`, with no PowerPoint or LibreOffice needed at runtime.

### One-prompt AI Agent install

```text
Install https://github.com/eljcf/re-ppt-master and configure the plugin or MCP server for your current platform.
```

### One-prompt version check & update

Already installed an earlier version? Paste this prompt into your AI Agent to check and update:

```text
Check my locally installed re-ppt-master version (via re-ppt --version or plugin.json), compare it against the latest version on https://github.com/eljcf/re-ppt-master, and update it for my current platform if outdated.
```

### Manual install

| Platform | Command |
| :--- | :--- |
| **Antigravity** | `agy plugin install https://github.com/eljcf/re-ppt-master` |
| **DeepSeek Harness (`dsh`)** | `dsh plugin --profile web add https://github.com/eljcf/re-ppt-master` |
| **Claude Code** | `claude plugin marketplace add eljcf/re-ppt-master` → `claude plugin install re-ppt-master@re-ppt-master` |
| **OpenAI Codex** | `codex plugin marketplace add https://github.com/eljcf/re-ppt-master.git` → `codex plugin add re-ppt-master@re-ppt-master` |
| **Cursor** | `git clone https://github.com/eljcf/re-ppt-master.git ~/.cursor/plugins/local/re-ppt-master` |

<details>
<summary>Standalone MCP server or skill-only setup</summary>

- **Claude Code MCP**: `claude mcp add re-ppt-master -- node /ABSOLUTE/PATH/TO/re-ppt-master/scripts/bootstrap-run.mjs mcp`
- **Codex MCP**: `codex mcp add re-ppt-master -- node /ABSOLUTE/PATH/TO/re-ppt-master/scripts/bootstrap-run.mjs mcp`
- **Skill only**: Copy [`skills/re-ppt-master`](./skills/re-ppt-master/SKILL.md) (114 lines) into `~/.agents/skills/`
- **Generic `mcp.json`** (zero npm, auto-bootstraps on first run):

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

</details>

---

## Quick start

### CLI

```bash
git clone https://github.com/eljcf/re-ppt-master.git && cd re-ppt-master
pnpm install && pnpm build

# 1. Inspect compact SlideTree or slice by pages/fields
node skills/re-ppt-master/scripts/re-ppt.mjs inspect deck.pptx --pages 0,2-4 --fields text,style,table

# 2. Offline API lookup & misguess correction
node skills/re-ppt-master/scripts/re-ppt.mjs doc Shape.setText

# 3. Inline lossless batch edit (-e or stdin -, atomic commit + readback verify by default)
node skills/re-ppt-master/scripts/re-ppt.mjs exec --file deck.pptx -e 'SlidesApp.getActivePresentation().replaceAllText("2025 Q4", "2026 Q1")'

# 4. Zero-Python template deck build with native chart & speaker notes
node skills/re-ppt-master/scripts/re-ppt.mjs build - --out report.pptx --brand anthropic --layout presentation_core <<'JS'
const session = DeckBuilder.fromActive();
session.addStructuredSlide("title_slide", { title: "2026 Architecture Review", subtitle: "Quarterly Deep Dive" }, { notes: "Opening note" });
const s1 = session.addStructuredSlide("chart_insight", { title: "Throughput Growth", key_message: "3.5x faster via PTC" });
session.insertNativeChart(s1, {
  chartType: "COLUMN_CLUSTERED",
  title: "QPS (Thousands)",
  categories: ["Q1", "Q2", "Q3", "Q4"],
  series: [{ name: "PTC Engine", values: [120, 185, 260, 390], colorHex: "#D97757" }],
  showDataLabels: true,
}, { left: 54, top: 132, width: 540, height: 340 });
JS
```

### Slide Script editing example

```js
const slides = SlidesApp.getActivePresentation().getSlides();

// Modify slides 1-18 only; slide 19 (SmartArt) and slide 20 remain byte-identical
for (let i = 0; i < 18; i++) {
  slides[i].replaceAllText("2025 Q4", "2026 Q1");
}
for (let i = 1; i < 16; i++) {
  slides[i].getShapes()[0]?.getText().getTextStyle().setFontSize(26).setBold(true).setForegroundColor("#1D4ED8");
}

// Partial rich-text run split + center-cropped image swap (keeps coords, Z-order & Alt Text)
const s0 = slides[0];
s0.getShapes().find((sh) => sh.getText().asString().startsWith("CRITICAL:"))
  ?.getText().getRange(0, 9).getTextStyle().setBold(true).setFontSize(18).setForegroundColor("#DC2626");
s0.getImages()[0]?.replace("assets/hero.png", true);
```

---

## Capabilities & verified metrics

See [`skills/re-ppt-master/SKILL.md`](./skills/re-ppt-master/SKILL.md) (114 lines, strictly <= 120) for full recipes and parameters.

- **Lossless OOXML editing (`adapter-ooxml`)**: direct in-memory OPC DOM edits for cross-slide text replacement, `TextRange.getRange` run splitting, list presets, connector `ConnectionSite` binding, `Image.replace` center-crop, merged `<a:tbl>` safety, and speaker notes—preserving untouched slides and SmartArt byte-for-byte.
- **Zero-Python native generation (`compiler-svg` · `NativeTsSvgCompiler`)**: pure TypeScript support for **187 preset shapes**, **22 Classic/ChartEx native charts + embedded `.xlsx`**, **LaTeX/mhchem → native OMML**, **native tables**, **203 animation presets + 48 transitions (incl. `morph`)**, **6 vector boolean ops**, and static layout checks; ships with **21 brands / 7 layouts / 2 decks / 14 styles / 33 charts / 6 tables / 48 offline icons**.
- **Real Coding Agent E2E verification** (Claude Code with only the 5 MCP meta-tools, zero Python, default Worker sandbox, 0 temp script files; full trace in [`benchmarks/reports/real-agent-e2e-report.md`](./benchmarks/reports/real-agent-e2e-report.md)):

| Live E2E Task | Turns | MCP Calls | Wall-Clock | Total Input Tokens | Client Verification |
| :--- | ---: | ---: | ---: | ---: | :--- |
| **Task A · Generate 5-slide deck** (chart+`.xlsx` / OMML / notes / `morph`) | **2** | **1** | **7.0 s** | 17,582 | 100% OPC · PowerPoint `16.110.2` **0 dialogs** · QuickLook PASS |
| **Task B · 20-slide lossless edit** (replace / rich text / image / connector + SmartArt) | **3** | **2** | **8.0 s** | 26,129 | 100% OPC · Untouched & SmartArt **SHA-256 exact** · PowerPoint **0 dialogs** |

<details>
<summary>40-task scripted benchmark & Phase 4 differential gate (methodology notes)</summary>

- **40-task scripted regression** (20 editing + 20 generation/beautify, [`benchmarks/reports/phase3-4-benchmark-report.md`](./benchmarks/reports/phase3-4-benchmark-report.md)): 40/40 passed, candidate executed live via MCP in `4,007 ms` sum (`3.35 s` wall-clock), `66` tool calls, 0 temp scripts, 100% OPC valid, 100% untouched/SmartArt byte preservation. *Note: upstream baseline timings/tokens/visual scores and candidate visual scores are formula/heuristic modeled from measured static prompt sizes, not live upstream LLM runs.*
- **Phase 4 Differential Gate** (`NativeTsSvgCompiler` vs `PythonBridgeCompiler`): 5-slide compile `11.6 ms` vs `1,128.6 ms` (**97.0x** faster), 100% OPC & `.xlsx` parity, avg `SlideTree` raster SSIM `0.9930`. *Note: SSIM uses deterministic `SlideTree` rasterization; real Linux LibreOffice headless PDF/PNG rendering runs automatically in GitHub Actions CI (`verify-libreoffice-render`).*

</details>

---

## Compatibility & limits

- **Zero-repair PowerPoint & LibreOffice design**:
  - **Touched-only edits**: unmodified slides, master inheritance, SmartArt diagrams, embedded chart workbooks, and speaker notes are never rewritten.
  - **Strict ECMA-376 compliance**: automatically emits `notesMaster1.xml` with its own dedicated `ppt/theme/themeN.xml` (verified with zero repair prompts in macOS Microsoft PowerPoint `16.110.2`), plus automated Ubuntu LibreOffice Impress headless PDF/PNG render checks in CI.
  - **Double isolation & atomic commits**: scripts run inside a QuickJS-ng WASM sandbox inside an `env: {}` Worker pool with allowlisted `SharedArrayBuffer`/`Atomics.wait` bridging and hard timeout termination; mid-mutation errors poison-lock the `Workspace` (even if caught in JS), and commits auto-verify OPC integrity before atomic rename.
- **Limits & notes**:
  - **Zero default WASM downloads**: `pathkit-wasm` and `harfbuzzjs` are declared as optional `peerDependencies` on `@re-ppt-master/compiler-svg` (pure TS fallback by default); extend with the full 12,027-icon library via `REPPT_TEMPLATES_DIR`.
  - **Platform verification scope**: Claude Code MCP E2E, macOS PowerPoint `16.110.2`, and Ubuntu LibreOffice CI are live-verified; plugin manifests and MCP configs for Antigravity, DeepSeek Harness (`dsh`), Codex, Cursor, and Windsurf are included and pending per-host live verification.
  - Optional env vars: `REPPT_SANDBOX_ISOLATION=worker|in-process` (default `worker`), `REPPT_COMPILER_BACKEND=native-ts|python-bridge` (default `native-ts`).

---

## Development & testing

```bash
pnpm install
pnpm typecheck && pnpm build && pnpm test
node scripts/ci-gates.mjs
```

Architecture [`docs/architecture.md`](./docs/architecture.md) · Integration [`docs/agent-integration.md`](./docs/agent-integration.md) · Changes [`CHANGELOG.md`](./CHANGELOG.md) · Attribution [`NOTICE`](./NOTICE) ([Hugo He](https://github.com/hugohe3) / [`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master)) · [MIT License](./LICENSE)
