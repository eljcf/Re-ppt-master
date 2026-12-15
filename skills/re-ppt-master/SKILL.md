---
name: re-ppt-master
description: High-aesthetic PPTX generation and lossless native editing via PTC SlideTree + synchronous GAS-style Slide Script (SlidesApp & DeckBuilder). Use whenever creating, editing, beautifying, or templating PowerPoint (.pptx) decks.
license: MIT
---

# re-ppt-master · PTC Slide Script Skill

Invoke CLI via `re-ppt <cmd>` (or zero-setup `node <skillDir>/scripts/re-ppt.mjs <cmd>`), or use the 5 Code Mode MCP meta-tools (`inspect_deck`, `execute_script`, `search_api`, `build_deck`, `fallback_op`).

## 1. Task Routing

| Task Intent | Recommended Flow (CLI / MCP) | Engine Path |
|---|---|---|
| **Edit existing `.pptx`** | `inspect` (`inspect_deck`) → `exec -` (`execute_script`) | Lossless OOXML DOM mutation via `SlidesApp` |
| **Generate from scratch** | `build -` (`build_deck`) via `DeckBuilder` | `brand`/`style`/`layout`/`deck` templates + `compiler-svg` |
| **Beautify deck** | `inspect --fields text,style` → `exec -` (`DeckBuilder.fromActive` / `slide.insertSvgFragment`) | Hybrid native preservation + DrawingML synthesis |
| **Inspect templates** | `TemplateRegistry.list(kind)` / `inspectTemplate(kind, id)` | Offline `templates/` catalog (21 brands, 7 layouts, 2 decks, 14 styles, 33 charts, 6 tables, 5 icon packs) |
| **Long-tail `UNSUPPORTED(...)`** | `doc` (`search_api`) → `fallback <op>` (`fallback_op`) | Atomic native escape hatch (transitions, chart data, previews) |

## 2. Core 2-to-3 Step PTC Workflow

1. **Inspect + Lookup in parallel**: Read compact `SlideTree` once (`re-ppt inspect deck.pptx --pages 0,2-4 --fields text,style,table`) AND batch-query any uncertain API signatures offline (`re-ppt doc --batch "Image.replace" "TableCell.isMergedSlave" "insertNativeChart"`). Never guess cold GAS methods.
2. **Execute in one atomic inline script**: Pipe synchronous JS via `-e` or `-` (`stdin` heredoc). QuickJS-ng WASM runs against an isolated `Workspace`, commits atomically, verifies OOXML/OPC readback, and prints a 1-line receipt.

## 3. High-Frequency Inline Recipes

### A. Batch `SlidesApp` Edit: Rich Text `getRange`, `Image.replace` & `Table` Merged Guard
```bash
# Single-line global text replacement (direct commit + auto readback verify)
re-ppt exec --file deck.pptx -e 'SlidesApp.getActivePresentation().replaceAllText("2025 Q4", "2026 Q1")'

# Multi-step layout, partial rich text, center-crop image swap, and safe merged-table update
re-ppt exec - --file deck.pptx --allow-dir ./assets <<'JS'
const s0 = SlidesApp.getActivePresentation().getSlides()[0];
const kpis = [
  { left: 60, val: "99.98%", label: "Availability" },
  { left: 354, val: "38ms", label: "P99 Latency" },
  { left: 648, val: "2.6x", label: "Token Efficiency" },
];
for (const k of kpis) {
  s0.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, k.left, 150, 252, 160)
    .setFillColor("#F8FAFC").setContentAlignment(SlidesApp.ContentAlignment.MIDDLE);
  const box = s0.insertTextBox(`${k.val}\n${k.label}`, k.left + 20, 172, 212, 116);
  box.getText().getRange(0, k.val.length).getTextStyle().setFontSize(32).setBold(true).setForegroundColor("#2563EB");
}
// In-place center-crop image swap (preserves Z-order, clip geometry, animations & Alt Text)
s0.getPageElementById("p256_s2")?.asImage().replace("assets/hero.png", true);
// Table update guarding [merged] slave cells (only head cells hold editable <a:tc> text)
const tbl = s0.getTables()[0];
if (tbl) {
  for (let r = 0; r < tbl.getNumRows(); r++) {
    for (let c = 0; c < tbl.getNumColumns(); c++) {
      const cell = tbl.getCell(r, c);
      if (cell.isMergedSlave()) continue;
      if (r === 0) cell.setFillColor("#0F172A").getText().getTextStyle().setBold(true).setForegroundColor("#FFFFFF");
    }
  }
}
JS
```

### B. From-Scratch / Hybrid Deck Build: Templates, Native Chart & OMML Formula
```bash
re-ppt build - --out pitch.pptx <<'JS'
console.log("Brands:", TemplateRegistry.list("brand").length);
const session = DeckBuilder.fromActive({
  canvas: "ppt169", brand: "anthropic", style: "product-launch", layout: "presentation_core",
});
session.addStructuredSlide("title_slide", {
  title: "2026 Agentic Runtime Architecture",
  subtitle: "PTC + Native DrawingML Compilation",
});
const dataSlide = session.addStructuredSlide("chart_insight", { title: "Quarterly Throughput & Scaling Law" });
session.insertNativeChart(
  dataSlide,
  {
    chartType: "COLUMN_CLUSTERED",
    title: "Requests / Sec (Thousands)",
    categories: ["Q1", "Q2", "Q3", "Q4"],
    series: [{ name: "PTC Engine", values: [120, 185, 260, 390], colorHex: "#D97757" }],
    showDataLabels: true,
  },
  { left: 60, top: 140, width: 500, height: 320 }
);
session.insertFormula(
  dataSlide,
  "\\text{Speedup} = \\frac{T_{\\text{legacy}}}{T_{\\text{PTC}}} \\ge 2.4\\times",
  { left: 600, top: 220, width: 300, height: 96 },
  { fontSizePt: 20, colorHex: "#1E293B" }
);
dataSlide.insertSvgFragment("<svg viewBox='0 0 300 80'><rect width='300' height='80' rx='12' fill='#F8FAFC'/></svg>", 600, 340, 300, 80);
JS
```

## 4. Hard Rules & Escape-Hatch Boundaries

- **Zero Temp Script/SVG Files**: Always pass scripts inline via `-e` or `-` (`stdin` heredoc), or MCP `script: string`. Never write `/tmp/*.js` or per-slide `svg_output/P*.svg` scratch files.
- **Global `pt` & Hex Colors**: All coordinates, sizes (`width > 0`, `height > 0`), and font sizes use `pt` (`960x540` for 16:9; `GROUP` children in `SlideTree` are pre-expanded to global `pt`). Pass `#RRGGBB` / `#RGB` hex or `SlidesApp.ThemeColorType`; never compute raw `EMU`.
- **Direct Atomic Commit & Tombstone Guard**: Omit `--dry-run` by default (use only to preview destructive multi-slide deletions); there is no separate `diff` command. Never wrap host mutations in `try/catch` to swallow errors (mid-write failures poison-lock `Workspace` and abort export), and never access a `Slide` / `PageElement` / `TextRange` after `.remove()`.
- **`doc` & `fallback` Boundaries**: Never `unzip` or regex-edit `.pptx` XML. Query unfamiliar methods via `re-ppt doc "<query>"`; route `UNSUPPORTED(CHART|SMARTART|...)` mutations or slide transitions (`morph`) to `re-ppt fallback <operation> --file deck.pptx --params '<json>'`.

> Attribution: Refactored from [`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master) (Copyright (c) 2025-2026 Hugo He, MIT License).
