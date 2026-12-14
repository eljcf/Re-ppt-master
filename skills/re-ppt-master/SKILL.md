---
name: re-ppt-master
description: High-aesthetic PPTX generation and lossless native editing via PTC SlideTree + synchronous GAS-style Slide Script (SlidesApp). Use whenever creating, editing, restyling, or templating PowerPoint (.pptx) decks.
license: MIT
---

# re-ppt-master · Agent Entry Guide

## 1. Task Routing

| Task Intent | Entry Flow (CLI / MCP) | Engine Path |
|---|---|---|
| **Edit existing `.pptx`** | `inspect` (`inspect_deck`) → `exec` (`execute_script`) | Lossless OOXML `SlidesApp` mutation |
| **Generate deck from scratch** | `build` (`build_deck`) via `SlidesApp.DeckBuilder` | `brand`/`layout`/`deck` templates + `compiler-svg` |
| **Beautify / rebuild layout** | `inspect --fields text` → `exec` (`slide.insertSvgFragment` + delete old shapes) | Hybrid OOXML preservation + native DrawingML |
| **Author reusable template** | Extract palette/slots into `skills/re-ppt-master/templates/{brand,layout,deck}/` | Declarative template metadata |
| **Long-tail `UNSUPPORTED(TYPE)`** | `doc` (`search_api`) → `fallback <op>` (`fallback_op`) | Dedicated native escape hatch |

## 2. Standard 3-Step PTC Workflow

1. **Read `SlideTree` once**: Pull full-deck structure (`re-ppt inspect deck.pptx`) or compact field slice (`--fields text,bounds`). Coordinates are global `pt`; untouched attributes (`[notes]`, `[list]`, `[merged]`, `UNSUPPORTED(CHART)`) are surfaced inline.
2. **Lookup uncertain APIs offline**: Never guess cold GAS methods. Run `re-ppt doc --batch "Shape.setText" "垂直居中"` (or `search_api`) in parallel with `inspect` to get exact signatures, misguess fixes, or `fallback` routes.
3. **Commit in one inline script**: Pass synchronous JS directly via `-e` or `stdin` (`-` heredoc). The host executes inside an isolated QuickJS-ng WASM `Workspace`, saves atomically, verifies OOXML readback, and returns a 1-line summary.

## 3. High-Frequency Recipes

### A. One-liner / Batch Edit (`exec -e` & `exec -` stdin)
```bash
# Quick global replacement (commits + verifies readback automatically)
re-ppt exec --file deck.pptx -e 'SlidesApp.getActivePresentation().replaceAllText("2025 Q4", "2026 Q1")'

# Multi-element KPI card loop via stdin heredoc (no temporary .js file!)
re-ppt exec - --file deck.pptx <<'JS'
const slide = SlidesApp.getActivePresentation().getSlides()[2];
["e01", "e02", "e03"].forEach((id) => slide.getPageElementById(id)?.remove());

const cards = [
  { left: 72, num: "99.95", unit: "%", desc: "Global Service Availability" },
  { left: 356, num: "42", unit: "ms", desc: "P99 Edge Gateway Latency" },
  { left: 640, num: "3.4", unit: "x", desc: "Batch Throughput Gain" },
];
for (const c of cards) {
  const card = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, c.left, 180, 252, 260);
  card.setFillColor("#F4F6FA").setContentAlignment(SlidesApp.ContentAlignment.MIDDLE);
  const metric = slide.insertTextBox(c.num + c.unit, c.left + 20, 220, 212, 48);
  metric.getText().getRange(0, c.num.length).getTextStyle().setFontSize(34).setBold(true);
  slide.insertLine(SlidesApp.LineCategory.STRAIGHT, c.left + 20, 285, c.left + 232, 285);
  slide.insertTextBox(c.desc, c.left + 20, 300, 212, 60);
}
JS
```

### B. From-Scratch Deck & Native SVG Fragment Compilation
```bash
re-ppt build - --out pitch.pptx --brand tech-dark <<'JS'
SlidesApp.DeckBuilder.buildFromPlan({
  brandId: "tech-dark",
  slides: [
    { layoutId: "cover-hero", slots: { title: "2026 Platform Roadmap", subtitle: "PTC Engine" } },
    { layoutId: "three-column-kpi", slots: { title: "Core Gains" }, svgFragment: "<svg viewBox='0 0 800 300'><g></g></svg>" },
  ],
});
JS
```

### C. In-Place Image Swap, Lists & Tables
```javascript
const slide = SlidesApp.getActivePresentation().getSlides()[0];
slide.getPageElementById("e03").asImage().replace("assets/hero.png", true).setAltTitle("Hero");
const listBox = slide.insertTextBox("Latency -55%\nTokens -62%", 72, 140, 400, 120);
listBox.getText().applyListPreset(SlidesApp.ListPreset.DISC_CIRCLE_SQUARE);
const tbl = slide.insertTable(2, 2, 520, 140, 360, 120);
tbl.getCell(0, 0).getText().setText("Metric");
```

## 4. Hard Boundary Rules

- **Units & Colors**: Always pass finite `pt` numbers (`width > 0`, `height > 0`) and `#RRGGBB` / `#RGB` hex colors. Never compute raw OOXML `EMU`.
- **Zero Temp Files**: Always use `-e` or `-` (`stdin`); never create scratch `.js` files on disk for routine scripts.
- **Direct Atomic Commit**: Omit `--dry-run` by default. Add `--dry-run` only before destructive multi-slide deletions. Never invent a separate `diff` round-trip.
- **No `try/catch` Error Swallowing**: If a host write fails mid-execution, `Workspace` locks and aborts export even if caught; fix the root cause instead of catching host errors.
- **Deleted Handles**: Never read or mutate an element (or its `TextRange` / `TableCell`) after `.remove()`.
- **Respect Native Boundaries**: Never `unzip` or hand-edit `.pptx` XML. Route `UNSUPPORTED(...)` elements (e.g. `CHART`, `SMARTART`, transitions) through `re-ppt doc` → `re-ppt fallback`.

> Attribution: Refactored from [`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master) (Copyright (c) 2025-2026 Hugo He, MIT License).
