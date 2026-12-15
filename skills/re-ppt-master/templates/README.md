# re-ppt-master · Template & Visualization Asset Catalog

`re-ppt-master` preserves `ppt-master`'s visual ceiling through orthogonal template contracts, shape-first visualization templates, and offline vector icons consumed by `TemplateRegistry`, `DeckBuilder`, and `@re-ppt-master/compiler-svg`—without dumping large markdown reference files into the Agent context window.

## Synced Asset Summary

| Collection | Count | Index / Schema | Purpose |
|---|---:|---|---|
| [`brands/`](./brands/) | **21** | [`brands_index.json`](./brands/brands_index.json) | Corporate & consulting brand identities (color palettes, typography pairings, logos, voice, icon guidance) |
| [`layouts/`](./layouts/) | **7** | [`layouts_index.json`](./layouts/layouts_index.json) | Brand-neutral page structure systems (`ppt169`, `ppt43`, `moments`, `story`, `xiaohongshu`), Master/Layout topology, and semantic slots |
| [`decks/`](./decks/) | **2** | [`decks_index.json`](./decks/decks_index.json) | Complete domain deck blueprints (`中国电信`, `中汽研`) combining identity, Master/Layout hierarchy, and authored SVG prototypes |
| [`styles/`](./styles/) | **14** | [`styles_index.json`](./styles/styles_index.json) | Communication & visual direction presets (`mbb-consulting`, `product-launch`, `technical-deepdive`, `investor-pitch`, etc.) |
| [`charts/`](./charts/) | **33** | [`charts_index.json`](./charts/charts_index.json) | Data-driven chart SVG templates + [`chart-vocabulary.md`](./charts/chart-vocabulary.md) selection rules |
| [`tables/`](./tables/) | **6** | [`tables_index.json`](./tables/tables_index.json) | Structured table grid SVG templates + [`table-vocabulary.md`](./tables/table-vocabulary.md) selection rules |
| [`icons/`](./icons/) | **5 packs** | [`icons_index.json`](./icons/icons_index.json) | Compact offline icon catalog indexing 12,027 upstream vectors across 5 packs (`tabler-outline`, `tabler-filled`, `phosphor-duotone`, `chunk-filled`, `simple-icons`) with 48 curated high-frequency presentation SVGs bundled offline |
| [`schemas/`](./schemas/) | **2** | `design_spec.schema.json` / `spec_lock.schema.json` | Declarative JSON schemas validating `design_spec` and `spec_lock` contracts |

## Querying Templates in PTC Slide Script

Query template summaries and slot contracts offline inside `re-ppt build` / `re-ppt exec` without reading raw directory trees into LLM context:

```javascript
// List available brands, layouts, decks, styles, charts, or tables
const brands = TemplateRegistry.list("brand");
const layouts = TemplateRegistry.list("layout");

// Inspect page prototypes & semantic slot contracts before building
const coreSpec = TemplateRegistry.inspectTemplate("layout", "presentation_core");
```

## License & Upstream Attribution

- **Template & Visualization Catalog**: Adapted from [`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master) — Copyright (c) 2025-2026 **Hugo He**, licensed under the **MIT License**.
- **Third-Party Vector Icons & Brand Marks**: Governed by their respective upstream licenses and trademark guidelines documented in [`icons/THIRD_PARTY_NOTICES.md`](./icons/THIRD_PARTY_NOTICES.md) (Tabler Icons — MIT, Paweł Kuna; Phosphor Icons — MIT, Phosphor Icons; CHUNK Icons — CC BY 4.0, Noah Jacobus; Simple Icons — CC0 1.0 + respective brand owner trademark policies).
