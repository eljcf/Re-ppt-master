---
name: re-ppt-master
description: High-aesthetic PPTX generation and lossless native editing via PTC SlideTree + synchronous GAS-style Slide Script (SlidesApp & DeckBuilder). Use whenever creating, editing, beautifying, or templating PowerPoint (.pptx) decks.
license: MIT
---

# re-ppt-master · PTC Slide Script Skill

Use the 5 Code Mode MCP meta-tools (`inspect_deck`, `execute_script`, `search_api`, `build_deck`, `fallback_op`), or CLI `re-ppt <cmd>` (zero-setup: `node <skillDir>/scripts/re-ppt.mjs <cmd>`).

## 1. Task Routing

| Task Intent | MCP / CLI Flow | Engine Path |
|---|---|---|
| **Generate from scratch** | `build_deck` / `re-ppt build - --out out.pptx` | Templates (`brand`/`layout`/`style`/`deck`) + native DrawingML |
| **Edit existing `.pptx`** | `inspect_deck` → `execute_script` (`inspect` → `exec -`) | Lossless OOXML DOM mutation via `SlidesApp` |
| **Beautify deck** | `inspect_deck` → `execute_script` (`DeckBuilder.fromActive` / `insertSvgFragment`) | Hybrid preservation + DrawingML synthesis |
| **Long-tail `UNSUPPORTED(...)`** | `fallback_op` / `re-ppt fallback <op>` | Atomic OOXML escape hatch (transitions, charts, SmartArt, media) |

## 2. Minimum-Round Discipline (最少轮次纪律)

1. **Direct atomic submit**: Keep `dry_run: false` (omit `--dry-run`). Do NOT call `dry_run: true` first unless the user asks, you are previewing destructive multi-slide deletions, or you are retrying after an error.
2. **No redundant post-check loops**: `build_deck`, `execute_script`, and mutating `fallback_op` automatically run atomic OPC readback verification and return a receipt + compact `SlideTree` (`return_touched_tree: true`). When `isError` is `false` (exit 0), do NOT run extra `inspect_deck`, `update_chart_data`, or `export_slide_previews` verification calls. Only call `export_slide_previews` if explicitly requested.
3. **No redundant doc/schema lookups**: Do NOT call `search_api` (`doc`) or `fallback_op(list_ops|get_schema)` for methods or ops listed below. For any unlisted API, batch 1–10 queries in ONE `search_api({ queries: [...] })` call (CLI: `re-ppt doc --batch ...`).
4. **One batch script per job**: Put all slides, notes, native charts, OMML formulas, and transitions in ONE `build_deck` call; put all edits in ONE `execute_script` call (typical budget: **1 call** to generate, **2 calls** to edit: `inspect_deck` + `execute_script`).

## 3. Exact High-Frequency Recipes (Pass Inline via MCP `script` or CLI `-` / `-e`)

### A. Generate Deck (`build_deck` — `960x540` pt for `ppt169`)
```js
const session = DeckBuilder.fromActive({
  canvas: "ppt169", brand: "anthropic", layout: "presentation_core", // optional: style, deck
});
// Slide 1: Cover + speaker notes (auto-writes notesMaster1.xml; also slide.setNotesText(str))
const s0 = session.addStructuredSlide("title_slide",
  { title: "2026 Runtime Architecture", subtitle: "PTC + Native DrawingML" },
  { notes: "Opening speaker note." });
// Slide 2: KPI dashboard (slot keys are case-insensitive; KPI accepts { value, label, subtext? } or string)
const s1 = session.addStructuredSlide("kpi_dashboard", {
  title: "Key Metrics", kpi_1: { value: "99.98%", label: "Availability" },
  kpi_2: { value: "38ms", label: "P99 Latency" }, kpi_3: { value: "2.6x", label: "Throughput" },
});
// Slide 3: Native chart (embeds synced .xlsx + XML cache directly; do NOT call update_chart_data after)
const s2 = session.addStructuredSlide("chart_insight", {
  title: "Quarterly Throughput", key_message: "PTC scales 3.5x", source: "Internal Benchmark",
});
session.insertNativeChart(s2, {
  chartType: "COLUMN_CLUSTERED", title: "Req / Sec", categories: ["Q1", "Q2", "Q3", "Q4"],
  series: [
    { name: "Engine A", values: [120, 185, 260, 390], colorHex: "#D97757" },
    { name: "Baseline", values: [80, 92, 105, 118], colorHex: "#94A3B8" },
  ],
  showLegend: true, showDataLabels: true,
}, { left: 54, top: 132, width: 540, height: 340 }); // fits left chart frame (48..606pt)
// Slide 4: Native OMML formula (compiled offline to <m:oMath>)
const s3 = session.addStructuredSlide("title_content", { title: "Performance Model", content_area: "Latency speedup." });
session.insertFormula(s3, "\\text{Speedup} = \\frac{T_{\\text{old}}}{T_{\\text{new}}} \\ge 2.4\\times",
  { left: 100, top: 210, width: 420, height: 100 }, { fontSizePt: 22, colorHex: "#1E293B", align: "CENTER" });
// Slide 5: Closing + native transitions directly inside build_deck (no fallback_op needed)
const s4 = session.addStructuredSlide("closing", { title: "Summary", subtitle: "Thank You" });
session.setSlideTransition(s4, { effect: "morph", durationSec: 0.75 });
```
- `presentation_core` `pageKey`s: `title_slide`, `title_content`, `two_content`, `comparison`, `three_card`, `kpi_dashboard`, `process_timeline`, `data_story`, `chart_insight`, `table_summary`, `hero_statement`, `section_header`, `title_only`, `blank` (alias: `closing`). Common slots: `title`, `subtitle`, `content_area`, `left_content`, `right_content`, `card_1..3`, `kpi_1..4`, `step_1..4`, `key_message`, `source`.
- Notes also work via `s.setNotesText("...")` or `s.getNotesPage().getSpeakerNotesShape().getText().setText("...")`. Inline SVG overlay: `s.insertSvgFragment("<svg viewBox='0 0 300 80'>...</svg>", l, t, w, h)`. Inspect catalog via `TemplateRegistry.list(kind)` / `inspectTemplate(kind, id)` (`brand|layout|deck|style|chart|table|icon`).

### B. Lossless Batch Edit (`execute_script` — `file_path`, optional `output_path` & `allow_dirs`)
```js
const prs = SlidesApp.getActivePresentation();
const slides = prs.getSlides(); // 0-based: slide 1 is slides[0]
// Use prs.replaceAllText(find, repl, matchCase?) for whole deck, OR slide.replaceAllText(...) to preserve untouched slides byte-for-byte!
for (let i = 0; i < 5; i++) slides[i].replaceAllText("2025 Q4", "2026 Q1");
// Batch title styling & partial rich text via getRange(start, end)
for (let i = 1; i < 5; i++) {
  const t = slides[i].getShapes()[0];
  t?.getText().getTextStyle().setFontSize(24).setBold(true).setForegroundColor("#2563EB");
}
const s0 = slides[0];
const note = s0.getShapes().find((sh) => sh.getText().asString().startsWith("NOTE:"));
note?.getText().getRange(0, 5).getTextStyle().setBold(true).setFontSize(16).setForegroundColor("#DC2626");
// In-place image swap with center-crop (deck parent dir auto-whitelisted; preserves position, Z-order & Alt Text)
s0.getImages()[0]?.replace("assets/hero.png", true); // or s0.getPageElementById(id)?.asImage().replace(src, true)
// Shape connector line: getConnectionSites() => 0:TOP, 1:LEFT, 2:BOTTOM, 3:RIGHT
const a = s0.getPageElementById("p256_s10").asShape();
const b = s0.getPageElementById("p256_s11").asShape();
s0.insertLine(SlidesApp.LineCategory.STRAIGHT,
  a.getLeft() + a.getWidth(), a.getTop() + a.getHeight() / 2, b.getLeft(), b.getTop() + b.getHeight() / 2)
  .setStartConnection(a.getConnectionSites()[3]).setEndConnection(b.getConnectionSites()[1])
  .setEndArrow(SlidesApp.ArrowStyle.FILL_ARROW).setStrokeColor("#2563EB").setWeight(2);
// Merged-table guard & shape/border helpers
const tbl = s0.getTables()[0];
if (tbl) for (let r = 0; r < tbl.getNumRows(); r++) for (let c = 0; c < tbl.getNumColumns(); c++) {
  const cell = tbl.getCell(r, c);
  if (!cell.isMergedSlave() && r === 0) cell.setFillColor("#0F172A").getText().getTextStyle().setBold(true).setForegroundColor("#FFFFFF");
}
```
- Shape helpers: `s.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, l, t, w, h)` / `s.insertTextBox(txt, l, t, w, h)` / `.setFillColor(hex, alpha?)` / `.setContentAlignment(SlidesApp.ContentAlignment.MIDDLE)` / `.getBorder().setWeight(pt).setDashStyle("SOLID"|"DASH"|"DOT").getLineFill().setSolidFill(hex)` (or `.setTransparent()`).
- Text helpers: `.getText()` → `.asString()`, `.setText(s)`, `.getRange(start, end)`, `.getTextStyle()` (`.setFontSize(pt)`, `.setBold(b)`, `.setItalic(b)`, `.setUnderline(b)`, `.setForegroundColor(hex)`, `.setFontFamily(f)`), `.getParagraphStyle().setParagraphAlignment("LEFT"|"CENTER"|"RIGHT"|"JUSTIFIED")`.
- Do NOT touch or call mutators on slides the user asked to leave untouched (their XML & SmartArt parts stay SHA-256 identical).

### C. `fallback_op` Exact `params` (also `re-ppt fallback <op> --file deck.pptx --params '<json>'`)
- `update_slide_transition`: `{ pages?: [0, 1], effect: "morph"|"fade"|"push"|"wipe"|"split"|"cut"|"cover"|"uncover"|"zoom"|"dissolve"|"none", durationSec?: 0.75, direction?: "l"|"r"|"u"|"d", advanceOnClick?: true, advanceAfterSec?: number, morphOption?: "byObject"|"byWord"|"byChar" }`
- `update_chart_data`: `{ slideIndex?: number, chartId?: string, title?: string, categories?: string[], series: [{ name?: string, values: number[], xValues?: number[] }] }`
- `update_smartart_text`: `{ slideIndex?: number, replacements?: { "old": "new" }, nodeTexts?: string[] }`
- `extract_media`: `{ outputDir?: string }`
- `export_slide_previews`: `{ outputDir?: string, format?: "png"|"svg"|"pdf", pages?: number[], widthPx?: 960, renderer?: "auto"|"libreoffice"|"builtin" }`

## 4. Hard Rules & Key Enums

- **Zero temp script/SVG files**: Always pass inline JS via MCP `script` or CLI `-` / `-e`. Never write `/tmp/*.js` or per-slide `.svg` files; never `unzip` or regex-edit `.pptx` XML.
- **Units & colors**: All coordinates, sizes (`width > 0`, `height > 0`), and fonts use global `pt` (`ppt169` = `960x540`, `ppt43` = `720x540`). Use `#RRGGBB` / `#RGB` hex or `SlidesApp.ThemeColorType`; never compute raw `EMU`.
- **Atomicity & tombstones**: Never swallow host mutation errors in `try/catch` (mid-write failure poison-locks `Workspace` and aborts export). Never read or mutate any `Slide` / `PageElement` / `TextRange` after `.remove()`.
- **Enums**: `LineCategory` (`STRAIGHT|BENT|CURVED`); `ArrowStyle` (`NONE|STEALTH_ARROW|FILL_ARROW|OPEN_ARROW|FILL_CIRCLE|FILL_DIAMOND|FILL_SQUARE`); `ContentAlignment` (`TOP|MIDDLE|BOTTOM`); `chartType` (`COLUMN_CLUSTERED|COLUMN_STACKED|BAR_CLUSTERED|BAR_STACKED|LINE|LINE_MARKERS|AREA|PIE|DOUGHNUT|SCATTER|RADAR|WATERFALL|FUNNEL|TREEMAP`).

> Attribution: Refactored from [`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master) (Copyright (c) 2025-2026 Hugo He, MIT License).
