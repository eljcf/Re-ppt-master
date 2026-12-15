# Thin Skill Wrapper Scripts

Scripts placed in this directory must remain **ultra-thin entry points** that delegate directly to `@re-ppt-master/cli` (`re-ppt`).

- `re-ppt.mjs`: Zero-logic executable ESM forwarder (`node <skillDir>/scripts/re-ppt.mjs ...` → `packages/cli/dist/bin.js`).

## Hard Rule
Do **not** place OOXML manipulation, SVG compilation, or layout business logic here. All core logic belongs strictly in `packages/*` under the 4-layer architecture.
