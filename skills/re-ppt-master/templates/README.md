# Three-Tier Template Catalog (`brand` / `layout` / `deck`)

`re-ppt-master` preserves `ppt-master`'s visual ceiling through three composable template tiers consumed by `@re-ppt-master/compiler-svg` and `SlidesApp.DeckBuilder`—without dumping large markdown reference files into the Agent context window:

1. `brand/`: Color palettes, semantic surface tokens, and heading/body font pairings (`BrandTemplateMeta`).
2. `layout/`: Page slot geometry in `pt` (`title`, `subtitle`, `body`, `metric`, `chart`, `media`, `table`) and grid alignment specs (`LayoutTemplateMeta`).
3. `deck/`: Domain-specific multi-slide blueprints binding a default `brand` with recommended `layout` sequences (`DeckTemplateMeta`).
