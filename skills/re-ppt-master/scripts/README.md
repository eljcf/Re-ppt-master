# Thin Skill Wrapper Scripts

Scripts placed in this directory must remain **ultra-thin entry points** that delegate directly to `@re-ppt-master/cli` (`re-ppt`).

## Hard Rule
Do **not** place OOXML manipulation, SVG compilation, or layout business logic here. All core logic belongs strictly in `packages/*` under the 4-layer architecture.
