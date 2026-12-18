# re-ppt-master · 40-Task Real Executable Benchmark Report

- **Executed At**: `2026-12-15T07:52:08.964Z`
- **Total Suite Wall-Clock**: `3.35s` (40 tasks executed live via `RePptMcpServer`)
- **Overall Release Gate Verdict**: **PASS (ALL GATES MET)** *(scripted candidate vs. modeled baseline; see methodology note below)*

> **Methodology & Scope Notes** (`benchmarks/runner/run-benchmark.ts`)
> - **Scripted candidate execution (no LLM)**: All 40 candidate tasks run deterministic, pre-written scripted MCP tool calls directly against `RePptMcpServer` (`inspect_deck`, `execute_script`, `build_deck`, `search_api`, `fallback_op`) on real temporary `.pptx` files. No LLM inference is invoked; `Total Duration` (`4,007 ms`) sums per-task `durationMs` (with `G01..G20` executed at `concurrency: 3`, so the sum exceeds the `3.35s` suite wall-clock) and excludes LLM latency.
> - **Modeled / heuristic baseline & scoring**:
>   - `Candidate Tokens` (`226,973`) are estimated via `computeMultiTurnTokens` (`ceil(chars / 3.6)` prefix-caching accounting) from actual `SKILL.md` + task prompt + actual MCP tool call/result character lengths plus a fixed 160-char final assistant reply — not live LLM tokenizer counts.
>   - `Upstream Baseline` duration (`210,618 ms`), tokens (`35,946,610`), turns (`552`), pass rate (hardcoded `passed: true`), and visual score (`87.9`) are **formula-modeled / heuristic** (combining measured upstream static prompt file lengths and measured Python startup latency `814.4 ms` with per-task `baselineTurns`, fixed per-turn char assumptions, per-slide timing constants, and static `baselineVisualScore` values) — **not** live end-to-end LLM runs of `upstream/ppt-master`.
>   - `Candidate Avg Visual / Editability Score` (`97.8`) uses the rule-based `scoreCandidateVisualQuality` heuristic (`25` OPC valid + `25` task pass + `21` native shapes + up to `4` additional native OOXML features + up to `25` lossless ratio for editing or `22` for generation/beautify), not human or pixel-rendered aesthetic grading.
> - **OPC check vs. desktop repair dialogs**: `OPC Integrity / Repair Dialog Rate` (`0.0%`) measures `invalidOpcCount / 40` via `verifyPptxBytesIntegrity` (ECMA-376 XML/rels/ID checks), not opening all 40 decks in Microsoft PowerPoint or Keynote.
> - **Phase 4 SSIM vs. Office rendering**: The Phase 4 SSIM (`0.9930`) is computed using deterministic `SlideTree` PNG rasterization (`renderSlideTreePageToPngBytes` + `computeRgbSsim`), **not** LibreOffice, PowerPoint, or Keynote pixel rendering (headless LibreOffice is not installed locally; see `.github/workflows/ci.yml` for Linux headless LibreOffice rendering via `verify-libreoffice-render`).
> - **Snapshot & live Agent E2E**: Section 2 `SKILL.md` counts (`103` lines / `6,309` chars) reflect the `2026-12-15` snapshot at execution time (measured numbers below are kept verbatim; the current `SKILL.md` is `114` lines / `10,175` chars, `~2,827` tokens at `chars / 3.6`). For live end-to-end runs driven by a real Coding Agent (Claude Code), see [`benchmarks/reports/real-agent-e2e-report.md`](./real-agent-e2e-report.md).

## 1. Release Gate Acceptance Summary

| Gate Metric | Upstream Baseline (Modeled) | re-ppt-master Candidate (Scripted MCP) | Delta / Reduction | Gate Threshold | Verdict |
|---|---:|---:|---:|---:|:---:|
| **Task Pass Rate** | 100.0% | 100.0% | — | 100.0% | PASS |
| **Total Duration** | 210,618 ms | 4,007 ms | **-98.1%** | >= 50.0% | PASS |
| **Total Tokens** | 35,946,610 | 226,973 | **-99.4%** | >= 50.0% | PASS |
| **Total Tool Turns** | 552 | 66 | **-88.0%** | >= 50.0% | PASS |
| **Avg Visual / Editability Score** | 87.9 | 97.8 | +9.9 | >= Baseline | PASS |
| **Temp Script Files Written** | per-slide SVGs | **0** | — | 0 | PASS |
| **OPC Integrity / Repair Dialog Rate** | — | **0.0%** | — | 0.0% | PASS |
| **Untouched XML & SmartArt Lossless Rate** | lossy cliff | **100.0%** | — | 100.0% | PASS |

## 2. Live Measured Static Context Baseline (ADR-0001 Audit)

- **Upstream Generate Static Prompt**: 37 files / 291,803 chars (~81,057 tokens)
- **Upstream Edit Static Prompt**: 6 files / 71,880 chars (~19,967 tokens)
- **re-ppt-master `SKILL.md`**: 103 lines / 6,309 chars (~1,753 tokens)
- **Measured Python Subprocess Startup**: 814.4 ms

## 3. Track Breakdown (Editing vs Generation/Beautify)

| Track | Tasks | Pass Rate | Duration Reduction | Token Reduction | Turn Reduction | Avg Visual Score |
|---|---:|---:|---:|---:|---:|---:|
| Native Editing (E01..E20) | 20 | 100.0% | -98.6% | -98.2% | -82.8% | 100.0 (vs 85.3) |
| Generation & Beautify (G01..G20) | 20 | 100.0% | -97.6% | -99.7% | -92.4% | 95.5 (vs 90.5) |

## 4. Per-Task Execution Matrix

| ID | Category | Title | Pass | Duration (ms) | Turns | Candidate Tokens | Visual | OPC | Lossless |
|---|---|---|:---:|---:|---:|---:|---:|:---:|:---:|
| E01 | editing | Global text replace across 20 slides | PASS | 104.7 | 2 | 6,031 | 100 | OK | 5/5 |
| E02 | editing | Batch title style update across 18 scorecard slides | PASS | 88.7 | 2 | 6,660 | 100 | OK | 5/5 |
| E03 | editing | 3-column dynamic KPI card layout refactor | PASS | 86.3 | 2 | 6,438 | 100 | OK | 5/5 |
| E04 | editing | Partial rich text getRange run splitting & styling | PASS | 75.1 | 2 | 6,397 | 100 | OK | 5/5 |
| E05 | editing | Native bullet and numbered list presets | PASS | 72.5 | 2 | 6,020 | 100 | OK | 5/5 |
| E06 | editing | Connector line with ConnectionSite binding & arrowhead | PASS | 75.5 | 2 | 6,159 | 100 | OK | 5/5 |
| E07 | editing | In-place Image.replace center-crop preserving Z-order & Alt Text | PASS | 74.2 | 2 | 5,872 | 100 | OK | 5/5 |
| E08 | editing | Native Table appendRow, removeRow & header cell fill | PASS | 75.6 | 2 | 6,219 | 100 | OK | 5/5 |
| E09 | editing | Merged table cell guard (mergeCells + head cell edit) | PASS | 72.1 | 2 | 6,344 | 100 | OK | 5/5 |
| E10 | editing | Slide duplicate, move, and remove | PASS | 71.8 | 2 | 6,280 | 100 | OK | 5/5 |
| E11 | editing | Hidden and skipped slide toggle | PASS | 70.2 | 2 | 5,973 | 100 | OK | 5/5 |
| E12 | editing | Speaker notes update on existing & newly noted slides | PASS | 70.4 | 2 | 5,851 | 100 | OK | 5/5 |
| E13 | editing | Group children inspection & global pt coordinate alignment | PASS | 69.4 | 2 | 6,023 | 100 | OK | 5/5 |
| E14 | editing | fallback_op: update_slide_transition (morph) | PASS | 65.2 | 3 | 9,137 | 100 | OK | 5/5 |
| E15 | editing | fallback_op: update_chart_data (XML + embedded .xlsx sync) | PASS | 83.2 | 3 | 8,239 | 100 | OK | 3/3 |
| E16 | editing | fallback_op: update_smartart_text lossless diagram node edit | PASS | 51.9 | 3 | 8,518 | 100 | OK | 4/4 |
| E17 | editing | fallback_op: extract_media asset dump | PASS | 35.5 | 2 | 6,097 | 100 | OK | 5/5 |
| E18 | editing | fallback_op: export_slide_previews deterministic PNG rendering | PASS | 50.0 | 2 | 6,631 | 100 | OK | 5/5 |
| E19 | editing | Hybrid Track-A SlidesApp edit + insertSvgFragment vector overlay | PASS | 72.3 | 2 | 6,161 | 100 | OK | 5/5 |
| E20 | editing | Multi-slide untouched XML & SmartArt byte-exact lossless preservation | PASS | 70.2 | 2 | 6,910 | 100 | OK | 7/7 |
| G01 | generation | Anthropic product-launch deck: cover + kpi_dashboard + COLUMN_CLUSTERED chart | PASS | 141.3 | 1 | 4,498 | 96 | OK | N/A |
| G02 | generation | McKinsey mbb-consulting deck: section + comparison + table_summary (<a:tbl>) | PASS | 167.2 | 1 | 4,451 | 95 | OK | N/A |
| G03 | generation | Tencent operating-review deck: kpi_dashboard + LINE_MARKERS chart | PASS | 179.2 | 1 | 4,379 | 96 | OK | N/A |
| G04 | generation | Google product-launch deck: cover + three_card + PIE chart | PASS | 119.7 | 1 | 4,413 | 96 | OK | N/A |
| G05 | generation | NVIDIA technical-deepdive deck: data_story + OMML formula + SCATTER chart | PASS | 130.7 | 1 | 4,439 | 97 | OK | N/A |
| G06 | generation | Huawei operating-review deck: two_column + DOUGHNUT chart | PASS | 142.4 | 1 | 4,363 | 96 | OK | N/A |
| G07 | generation | Alibaba investor-pitch deck: cover + timeline + closing with speaker notes | PASS | 110.5 | 1 | 4,282 | 94 | OK | N/A |
| G08 | generation | AWS technical-deepdive deck: RADAR chart + OMML Amdahl Law formula | PASS | 122.3 | 1 | 4,505 | 97 | OK | N/A |
| G09 | generation | BCG mbb-consulting deck: ChartEx WATERFALL EBITDA bridge + table_summary | PASS | 136.9 | 1 | 4,317 | 97 | OK | N/A |
| G10 | generation | Microsoft investor-pitch deck: ChartEx FUNNEL conversion + kpi_dashboard | PASS | 116.9 | 1 | 4,311 | 96 | OK | N/A |
| G11 | generation | IBM operating-review deck: ChartEx TREEMAP cost allocation + comparison | PASS | 129.0 | 1 | 4,335 | 96 | OK | N/A |
| G12 | generation | 中国电信 deck template: 5G & Cloud executive review (cover + kpi + table) | PASS | 146.1 | 1 | 4,164 | 95 | OK | N/A |
| G13 | generation | 中汽研 duty-manual dark-field deck: cover + two_column + timeline | PASS | 117.4 | 1 | 4,141 | 94 | OK | N/A |
| G14 | generation | Scientific multi-OMML equations deck (Bayes, Cross-Entropy & Transformer scaling) | PASS | 128.8 | 1 | 4,326 | 95 | OK | N/A |
| G15 | generation | Multi-chart executive pack: BAR_CLUSTERED + AREA + COLUMN_STACKED (3 charts + 3 .xlsx) | PASS | 142.0 | 1 | 4,591 | 96 | OK | N/A |
| G16 | generation | Raw SVG slide compilation (addSvgSlide) + slide transition & animation spec | PASS | 61.6 | 1 | 4,379 | 94 | OK | N/A |
| G17 | generation | Hybrid Track-A + Track-B Board Deck (Templates + Chart + SlidesApp Table/Line/SVG Fragment) | PASS | 77.5 | 1 | 5,191 | 97 | OK | N/A |
| G18 | beautify | Multi-slide beautify #1: Plain 3-slide SaaS QBR -> Anthropic mbb-consulting (1:1 text) | PASS | 127.5 | 2 | 6,676 | 94 | OK | N/A |
| G19 | beautify | Multi-slide beautify #2: Plain 3-slide launch notes -> Tencent product-launch (1:1 text) | PASS | 175.4 | 2 | 6,547 | 94 | OK | N/A |
| G20 | beautify | Multi-slide beautify #3: Plain 3-slide ops review -> Huawei operating-review hybrid (1:1 text) | PASS | 99.3 | 2 | 6,705 | 95 | OK | N/A |

---

## Phase 4 Dual-Engine Differential Gate (`PythonBridgeCompiler` vs `NativeTsSvgCompiler`)

| Metric | `PythonBridgeCompiler` | `NativeTsSvgCompiler` (Default) | Gate |
|---|---:|---:|---|
| 5-Slide Compile Time | 1128.6 ms | **11.6 ms** (97.0x faster) | PASS |
| OPC Integrity Valid | true | **true** | PASS (100%) |
| Avg SlideTree Raster SSIM | 1.0000 (ref) | **0.9930** (per-slide: 0.9989, 0.9893, 0.9922, 0.9923, 0.9923) | PASS (>= 0.99) |
| Python Runtime Required | Yes (CPython + python-pptx + XlsxWriter) | **No (Zero Python, Pure TS + Optional WASM)** | PASS |

> Note: Headless LibreOffice (`soffice`) is not installed in this macOS environment; visual SSIM (`0.9930`) was measured using deterministic `SlideTree` PNG rasterization (`renderSlideTreePageToPngBytes` + `computeRgbSsim`) rather than LibreOffice, PowerPoint, or Keynote pixel rendering, paired with 100% ECMA-376 OPC XML/rels/workbook verification. For Linux headless LibreOffice rendering validation, see the `verify-libreoffice-render` job in `.github/workflows/ci.yml`.
