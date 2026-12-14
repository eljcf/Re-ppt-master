# Benchmark Fixtures

Place standardized source `.pptx` decks, `.md` outlines, and `.pdf` reference briefs here for repeatable side-by-side benchmarking between `re-ppt-master` and the read-only `upstream/ppt-master` baseline.

- Editing tasks must verify lossless preservation of untouched slides, speaker notes, master inheritance, and `UNSUPPORTED(...)` native objects (charts, SmartArt).
- Generation tasks evaluate visual aesthetics, native DrawingML editability, duration, token cost, and conversation turn count.
