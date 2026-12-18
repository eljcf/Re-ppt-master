# re-ppt-master · Real Coding Agent End-to-End Verification Report

- **Latest Final Run (Post-Fix)**: `2026-12-18T07:24:56Z` – `2026-12-18T07:25:11Z` (Run 2; pre-fix Run 1 executed at `2026-12-18T07:16Z`)
- **Baseline Run (Before `SKILL.md` Optimization)**: `2026-12-15T08:28:00Z` – `2026-12-15T08:31:32Z`
- **Real Coding Agent Harness**: Claude Code (`@anthropic-ai/claude-code 2.1.303` via `@tencent/tclaude 0.1.10`)
- **Model**: `claude-deepseek-v4.1-flash[1m]` (identical across baseline and both 2026-12-18 runs)
- **MCP Server Under Test**: `node packages/mcp-server/dist/bin.js` (`--strict-mcp-config`, strictly 5 meta-tools, all built-in filesystem/bash tools disabled via `--tools ""`, `--disable-slash-commands`, `--no-session-persistence`, `--dangerously-skip-permissions`, `--output-format stream-json --verbose`; `packages/mcp-server/src/` **unmodified**)
- **System Skill**: `skills/re-ppt-master/SKILL.md` — **114 lines** (`10,175` chars / `10,202` bytes; strictly `<= 120` lines; baseline was `103` lines / `6,316` bytes), injected via `--append-system-prompt-file`
- **Runtime Environment**: Zero Python (`REPPT_PYTHON_BIN=/nonexistent/python-disabled`), Zero Upstream (`REPPT_UPSTREAM_DIR=/nonexistent/upstream-disabled`), default `env: {}` Worker isolation (`REPPT_SANDBOX_ISOLATION=worker`), isolated workspace under `/tmp/reppt-e2e-run/`

---

## 1. Before vs After Summary

| Task | Run | Date (UTC) | Status | Agent Turns | MCP Calls | Wall-Clock (`duration_ms`) | Input Tokens (Uncached / Cached) | Output Tokens (incl. Thinking) | Temp Scripts | OPC Integrity | PowerPoint 16.110.2 | Apple QuickLook |
|---|---|---|---:|---:|---:|---:|---:|---:|---:|:---:|:---:|:---:|
| **Task A** (5-slide gen) | Baseline | 2026-12-15 | **PASS** | 30 | 29 | 118.4 s | 39,381 / 843,136 | 31,265 (17,379) | 0 | 100% VALID | Not tested | PASS (97 KB PNG) |
| **Task A** (5-slide gen) | After · Run 1 (pre-fix) | 2026-12-18 | **PASS*** | 2 | 1 | 8.8 s (`8,808 ms`) | 8,547 / 9,856 | 2,869 (1,673) | 0 | 100% VALID | Repair dialog* | PASS (54,298 B / 53 KB) |
| **Task A** (5-slide gen) | **After · Run 2 (final)** | 2026-12-18 | **PASS** | **2** (`-93.3%`) | **1** (`-96.6%`) | **7.0 s** (`7,033 ms`, `-94.1%`) | **2,094 / 15,488** (`-98.0%` total) | **1,923** (588, `-93.8%`) | **0** | **100% VALID** | **PASS (5 slides, 0 dialogs)** | **PASS (54,298 B / 53 KB)** |
| **Task B** (20-slide edit) | Baseline | 2026-12-15 | **PASS** | 25 | 24 | 69.9 s | 26,824 / 389,504 | 15,946 (10,050) | 0 | 100% VALID | Not tested | PASS (97 KB PNG) |
| **Task B** (20-slide edit) | After · Run 1 (pre-fix) | 2026-12-18 | **PASS*** | 5 | 4 | 7.4 s (`7,358 ms`) | 4,039 / 30,720 | 1,505 (363) | 0 | 100% VALID | Repair dialog* | PASS (55,700 B / 54 KB) |
| **Task B** (20-slide edit) | **After · Run 2 (final)** | 2026-12-18 | **PASS** | **3** (`-88.0%`) | **2** (`-91.7%`) | **8.0 s** (`7,976 ms`, `-88.6%`) | **2,961 / 23,168** (`-93.7%` total) | **2,015** (870, `-87.4%`) | **0** | **100% VALID** | **PASS (20 slides, 0 dialogs)** | **PASS (55,634 B / 54 KB)** |

> `*` **Run 1 vs Run 2 说明**：2026-12-18 首次复测（Run 1）在优化后的 `SKILL.md` 下已将 MCP 调用降至 Task A **1 次** / Task B **4 次**，且两份产物均通过 OPC 校验与 QuickLook 渲染；但在随后首次进行的 **真实 Microsoft PowerPoint 16.110.2** 实测中，两份带演讲者备注的 `.pptx` 均触发了「发现内容有问题 / 单击“修复”」弹窗。二分定位到唯一根因并修复 `packages/adapter-ooxml/src/blank-pptx.ts` 的 `ensureNotesMasterPart` 后（见 §5），重新构建 `@re-ppt-master/adapter-ooxml`、重建夹具并执行 Run 2（最终版），两份产物均在 PowerPoint 16.110.2 中 **零弹窗直接打开**。  
> **备注**：`SKILL.md` 从 103 行（6,316 B）增至 114 行（10,175 chars / 10,202 B）后，单次系统提示词体积略增，但因省去了 ~14 次 `search_api` / `fallback_op(list_ops|get_schema)` 探索、多余 `dry_run: true` 与成功后的重复 `inspect_deck` 回检，Task A 总输入 Token 从 `882,517` 降至 `17,582`（`-98.0%`），Task B 从 `416,328` 降至 `26,129`（`-93.7%`）；Run 1 为较冷缓存（Task A uncached `8,547`），Run 2 受益于较热缓存（Task A uncached `2,094`）。CLI 进程外围启动耗时分别约为 Task A 9 s（`duration_ms=7,033`）、Task B 10 s（`duration_ms=7,976`）。

---

## 2. Task A：从零生成 5 页 Anthropic 风格技术汇报稿

### 2.1 自然语言任务指令（无代码提示）
要求使用 `anthropic` 品牌与 `presentation_core` 版式生成 5 页 16:9 PPTX（保存至 `/tmp/reppt-e2e-run/agent_e2e_generated.pptx`）：
1. 第 1 页封面：《2026 云原生 Agent 平台演进》/《零 Python 原生编译与沙箱隔离》+ 演讲者备注；
2. 第 2 页核心指标看板：延迟降低 98%、Token 节省 99%、零 Python 依赖；
3. 第 3 页季度吞吐增长：原生簇状柱状图（Q1–Q4：「PTC 引擎」`[120, 195, 290, 420]` vs「传统基线」`[60, 68, 75, 82]`，开启数据标签和图例）；
4. 第 4 页技术原理页：含原生 LaTeX 缩放定律公式 `L(N) = (N_c / N)^{\alpha}` 与简要说明；
5. 第 5 页总结收尾页，并为第 1 页与第 5 页设置 `morph` 切换效果。

### 2.2 MCP 工具调用轨迹对比（29 次 → 1 次）
- **Baseline（2026-12-15，29 次 MCP 调用，30 轮，118.4 s）**：Steps 1–14 探索 `search_api` 与 `fallback_op(list_ops|get_schema)`；Steps 15–16 先 `build_deck(dry_run: true)` 再 `build_deck(dry_run: false)`（37 ms）；Steps 17–29 额外执行 `inspect_deck`、`execute_script` 微调、`fallback_op(update_slide_transition)`、`fallback_op(update_chart_data)` 与 `fallback_op(export_slide_previews)`。
- **After · Run 2（2026-12-18，1 次 MCP 调用，2 轮，7.0 s，`$0.0663`）**：
  1. `build_deck`（`brand="anthropic"`, `canvas="ppt169"`, `layout="presentation_core"`, `2,257` 字符内联脚本，默认 `dry_run: false`）：**单次提交 11 条高层变更（12 ms 原子落盘 + 回读校验）**，一次性生成 5 页、全部演讲者备注、原生簇状柱状图 + 内嵌 `.xlsx`、原生 OMML 公式与第 1/5 页 `morph` 转场。
  2. 模型直接根据 `isError: false` 与返回摘要收尾汇报（无 `search_api`、无 `dry_run: true`、无多余 `inspect_deck`）。
- *(对照 Run 1：同样仅 1 次 `build_deck`，2 轮，`8.8 s`，`1,965` 字符脚本，14 ms 提交。)*

### 2.3 独立产物验收结果（Run 2 · `agent_e2e_generated.pptx`，27,328 B）
- **OPC 完整性**：`valid = true`，`slideCount = 5`，0 损坏 XML / 0 缺失 ContentType / 0 悬空 `rId` / 0 重复 shape ID。
- **原生图表 + 内嵌 `.xlsx`**：`ppt/charts/chart_g1.xml`（`barDir="col"`, `grouping="clustered"`, 含 `<c:legend>` 与 `<c:dLbls><c:showVal val="1"/>`）+ `ppt/embeddings/workbook_g1.xlsx`；回读工作表数据精确匹配：
  - Header: `["Category", "PTC 引擎", "传统基线"]`
  - Data: `Q1 [120, 60]`, `Q2 [195, 68]`, `Q3 [290, 75]`, `Q4 [420, 82]`
- **原生 OMML 公式**：`slide4.xml` 含 1 处原生 `<m:oMath>`（`Cambria Math`，含 `L(N) = (N_c / N)^α` 结构）。
- **演讲者备注与独立主题 `notesMaster`**：`ppt/notesMasters/notesMaster1.xml` 存在且 5 张备注页（`notesSlide6.xml`–`notesSlide10.xml`）均正确链接至 `notesMaster1.xml`（第 1 页含非空中文备注）；`notesMaster1.xml.rels` 指向独立 `../theme/theme2.xml`（`[Content_Types].xml` 含 `Override`），与 `slideMaster1.xml` 的 `theme1.xml` 隔离。
- **平滑转场（`morph`）**：精确存在 `<p159:morph option="byObject"/>` 于 `slide1.xml` 与 `slide5.xml`（`slide2`–`slide4` 无 `morph`）。
- **临时文件**：工作目录 `/tmp/reppt-e2e-run/` 零 `.js` / `.svg` 残留。

---

## 3. Task B：20 页复杂存量稿无损批量编辑

### 3.1 自然语言任务指令（无代码提示）
输入为含 20 页与原生 SmartArt（`ppt/diagrams/data1.xml`）的存量 `.pptx`（`/tmp/reppt-e2e-run/agent_e2e_input_20slides.pptx`，第 1–18 页含 35 处 `2025 Q4`，第 19/20 页含 SmartArt 与附录且同样含 `2025 Q4` 与 XML 注释哨兵以检验严格隔离），输出至 `/tmp/reppt-e2e-run/agent_e2e_edited.pptx`，要求：
1. 第 1–18 页所有 `2025 Q4` 替换为 `2026 Q1`，第 2–16 页标题统一为 `26pt`、加粗、`#1D4ED8`；
2. 第 1 页 `CRITICAL:` 开头文本框前 9 个字符局部设为加粗、`18pt`、`#DC2626`，后半句保持不变；
3. 第 1 页现有图片原地居中裁剪替换为同目录 `_asset_replace_wide.png`（800×400，保留 `(620, 140) 280×280` 位置与 Alt Text `Original Hero Banner`）；
4. 第 1 页 `Ingestion Node` 与 `Compiler Node` 之间新增带实心箭头的连接线并绑定 `ConnectionSite`；
5. 严禁触碰第 19 页（SmartArt）与第 20 页（附录）。

### 3.2 MCP 工具调用轨迹对比（24 次 → 2 次）
- **Baseline（2026-12-15，24 次 MCP 调用，25 轮，69.9 s）**：Steps 1–14 多次 `inspect_deck` + `search_api` + `dry_run: true`；Step 15 提交 75 条变更（~40 ms）；Steps 16–24 额外 9 次 `inspect_deck` 抽检。
- **After · Run 2（2026-12-18，2 次 MCP 调用，3 轮，8.0 s，`$0.0768`）**：
  1. `inspect_deck`（`pages="0,18-19"`）：一次获取首页元素 ID、坐标与受保护页结构。
  2. `execute_script`（`1,725` 字符内联脚本，`allow_dirs` 指向同目录，默认 `dry_run: false`）：**单次提交 73 条变更（21 ms 原子落盘 + 回读校验）**，仅触及 `p256–p273`（第 1–18 页）。
  3. 模型直接汇总结果（无 `search_api`、无 `dry_run: true`、无多余 `inspect_deck`）。
- *(对照 Run 1：4 次 MCP 调用，5 轮，`7.4 s`：`inspect_deck("0-2")` → `inspect_deck("15-19")` + 1 次批量 `search_api(queries=[4 items])` → `execute_script`（73 条变更），随后直接汇报。)*

### 3.3 独立产物验收结果（Run 2 · `agent_e2e_edited.pptx`，32,734 B）
- **OPC 完整性**：`valid = true`，`slideCount = 20`；输入原文件 `agent_e2e_input_20slides.pptx` SHA-256 保持未修改。
- **跨页替换与标题样式**：第 1–18 页 `2025 Q4` 残留 **0 处**，替换为 `2026 Q1` 共 **35 处**；第 2–16 页 15 个标题全部应用 `sz="2600"`（26pt）、`b="1"`、`#1D4ED8`（0 错漏）。
- **局部富文本 `getRange`**：`slide1.xml` 精确切分为 2 个 `<a:r>`：
  - Run 1: `"CRITICAL:"`（`sz="1800"`, `b="1"`, `color="DC2626"`）
  - Run 2: `" Legacy pipeline deprecated after Q4 freeze."`（`sz="1400"`, `b=null`, `color="334155"`）
- **图片居中裁剪替换**：`ppt/media/image2.png` SHA-256（`0056070b2d42...`）与 `_asset_replace_wide.png` 一致；`slide1.xml` 写入 `<a:srcRect l="25000" r="25000"/>`，`off_pt=(620.0, 140.0)`、`ext_pt=(280.0, 280.0)`、`descr="Original Hero Banner"`、`title="Original Hero Banner"` 100% 保留。
- **连接点绑定**：`slide1.xml` 存在 `<a:stCxn id="4" idx="3"/>`（`Ingestion Node` 右侧）、`<a:endCxn id="5" idx="1"/>`（`Compiler Node` 左侧）、`<a:tailEnd type="triangle"/>`。
- **未触碰页面 & SmartArt SHA-256 零差异校验**（第 19/20 页内 `2025 Q4` 均原样保留）：
  - `ppt/slides/slide19.xml`：**100% 字节一致**（`ffa4b62fa081d32a8ce7a07d0b710286985c3a9535ca31aef69ca127465938d5`）
  - `ppt/slides/slide20.xml`：**100% 字节一致**（`d7d330c97f926c66c06bcd3103160f6642fb1fc617208f2f224a43f0e19df71b`）
  - `ppt/diagrams/data1.xml`（SmartArt）：**100% 字节一致**（`aecd9d39be23d2f2696568bf5db8785be707cbbe7044366ee88915ca7c725191`）
- **独立主题 `notesMaster`**：`ppt/notesMasters/notesMaster1.xml` 链接至独立 `../theme/theme2.xml`（含 `Override`）。

---

## 4. 真实客户端渲染校验（Microsoft PowerPoint + Apple QuickLook）

| 产物 | Microsoft PowerPoint `16.110.2` (macOS) | Apple QuickLook (`qlmanage -t -s 1280`) |
|---|---|---|
| `agent_e2e_generated.pptx` (Task A) | **PASS** — `open -g -a "Microsoft PowerPoint"` 打开 `slides=5`，无任何修复/报错弹窗（`dialog=''`） | **PASS** — 1280×722 RGBA PNG（54,298 B / 53 KB），人工目检封面排版清晰无重叠 |
| `agent_e2e_edited.pptx` (Task B) | **PASS** — 打开 `slides=20`，无任何修复/报错弹窗（`dialog=''`） | **PASS** — 1280×722 RGBA PNG（55,634 B / 54 KB），人工目检红字加粗、蓝色连接箭头与居中裁剪条纹图准确呈现 |

> 注：本机未通过 PowerPoint 额外导出 PDF（仅验证真实打开、页数读取与零修复弹窗）；PowerPoint 在校验结束后已确认 `count of presentations = 0` 并正常退出。QuickLook 缩略图仅渲染首页。

---

## 5. 真实 Agent 与 PowerPoint 实测反哺的工程优化

### 5.1 2026-12-18 优化与修复
1. **`skills/re-ppt-master/SKILL.md` 轮次压缩（103 行 → 114 行，严格 `<= 120` 行）**：新增「Minimum-Round Discipline（最少轮次纪律）」（默认直提不先跑 `dry_run`、成功时不重复 `inspect_deck`/预览、不重复查已列出 API/schema、一次批量提交），补齐经源码核验的 `DeckBuilder.fromActive`、`addStructuredSlide`（含 `presentation_core` `pageKey` 列表）、`insertNativeChart`、`insertFormula`、`setNotesText`、`setSlideTransition`、逐页 `slide.replaceAllText`、`TextRange.getRange`、`Image.replace`、`Line` 连接点（`0:TOP, 1:LEFT, 2:BOTTOM, 3:RIGHT`）及全部 `fallback_op` 参数 schema。**未修改 `packages/mcp-server/src/`**（保持严格 5 个元工具）。
2. **`notesMaster1.xml` 独立主题修复（真实 PowerPoint 实测暴露）**：修复 `packages/adapter-ooxml/src/blank-pptx.ts` 的 `ensureNotesMasterPart`——此前将 `notesMaster1.xml.rels` 复用到与 `slideMaster1.xml` 共享的 `../theme/theme1.xml`，QuickLook 忽略了该问题，但 Microsoft PowerPoint 16.110.2 对所有带备注的 `.pptx` 弹出「发现内容有问题 / 单击“修复”」弹窗。现改为通过 `allocatePartNumberedUri('ppt/theme', 'theme', 'xml')` 为 `notesMaster1.xml` 分配独立 `ppt/theme/themeN.xml`（优先克隆无 `.rels` 的现有主题，否则使用默认主题）并写入 `[Content_Types].xml` `Override`，同时清理目标不匹配的悬空 `notesMaster` 关系。已在 `tests/ooxml-integrity/ooxml-integrity.test.ts` 新增回归断言（含 `theme2.xml` 冲突规避、幂等性与悬空关系替换，5/5 通过）。

### 5.2 2026-12-15 基线期修复（历史记录）
1. **`fallback_op(get_schema)` 参数别名容错**：在 `packages/runtime/src/fallback.ts` 补齐 `params.op` 别名兼容。
2. **ECMA-376 `notesMaster1.xml` 补齐**：首次为含 `notesSlide` 的 `.pptx` 补齐 `ppt/notesMasters/notesMaster1.xml` 与 `notesMaster` 关系（本次 2026-12-18 进一步补齐了其独立 `themeN.xml`）。

---

## 6. 诚实边界与未覆盖项

- **与路线图 3–5 轮目标对比**：本次 Run 2 已达成 **Task A 2 轮（1 次 MCP 调用）/ Task B 3 轮（2 次 MCP 调用）**，Run 1 为 **2 轮（1 次）/ 5 轮（4 次）**，均已落入或优于 3–5 轮目标。需注意 LLM 单次采样存在随机波动（例如 Task B Run 1 多做了 1 次切片 `inspect_deck` 与 1 次批量 `search_api`），且 Run 2 受益于较热的提示词缓存；更复杂/多轮迭代任务仍可能超过 3–5 轮。
- **未实测上游 `ppt-master` 实机 `tclaude` 对照**：本报告的 Before/After 均为 `re-ppt-master` 自身在 `SKILL.md` 优化前后的对比；`upstream/ppt-master` 未在 `tclaude` 下进行实机对照运行。
- **其他 Agent 与客户端覆盖**：本机未安装 `Codex`、`Cursor`、`Windsurf`、`LibreOffice`（`soffice` / `pdftoppm`）及 `Apple Keynote`，因此未对上述客户端执行本机实机 E2E；本机虽安装有 Antigravity CLI（`agy`），但本次未作为独立 E2E harness 实测。LibreOffice 无头 PDF/PNG 渲染门禁已接入 `.github/workflows/ci.yml` 的 `verify-libreoffice-render`（Ubuntu CI）。
- **单模型样本**：当前全部实测均基于 `claude-deepseek-v4.1-flash[1m]`，尚未在同一脚本下横向复测其他模型（如 Claude Sonnet/Opus、GPT-5 等）。
