# re-ppt-master 开发规则、工程自验证纪律与分阶段重构路线图

- **适用范围**：`re-ppt-master` 全仓库所有人类开发者与 Coding Agents
- **上位宪章**：[`AGENTS.md`](../AGENTS.md)、[`docs/architecture.md`](./architecture.md)
- **关联架构规范**：
  - [`docs/adr/0001-upstream-audit-and-refactoring-map.md`](./adr/0001-upstream-audit-and-refactoring-map.md)
  - [`docs/adr/0002-tech-stack-and-progressive-bridge.md`](./adr/0002-tech-stack-and-progressive-bridge.md)
  - [`docs/adr/0003-unified-ptc-generation-and-editing.md`](./adr/0003-unified-ptc-generation-and-editing.md)
  - [`docs/specs/slidetree-spec.md`](./specs/slidetree-spec.md)
  - [`docs/specs/slide-script-and-mcp-spec.md`](./specs/slide-script-and-mcp-spec.md)

---

## 1. 四层架构解耦红线（静态依赖与边界铁律）

所有代码提交必须严格遵守单向分层依赖，严禁跨层反向引用或职责穿透：

```mermaid
flowchart TB
    subgraph L1["第 1 层 · Agent 接口层 (Skill + MCP + CLI 入口)"]
        SKILL["skills/re-ppt-master/SKILL.md (严格 <= 120 行)"]
        MCP["@re-ppt-master/mcp-server (严格 3~5 个 Code Mode 元工具)"]
        CLI["@re-ppt-master/cli (inspect / exec / doc / build / fallback)"]
    end

    subgraph L4["第 4 层 · 宿主与受控运行时层"]
        RT["@re-ppt-master/runtime (QuickJS-ng WASM + Worker SAB + Workspace 状态机)"]
    end

    subgraph SUPPORT["跨层支撑包 (纯离线 / 紧凑文本)"]
        TREE["@re-ppt-master/slidetree (零框线 2 空格缩进 / 全局 pt)"]
        DOC["@re-ppt-master/doc-index (AST 同源抽取 / 四路 RRF 检索)"]
    end

    subgraph L3["第 3 层 · 文档适配与编译双引擎层"]
        OOXML["@re-ppt-master/adapter-ooxml (原生无损 DOM 变更 / pt<->EMU / Rels)"]
        SVG["@re-ppt-master/compiler-svg (SvgCompilerPort: 一期 Python 桥 / 二期纯 TS)"]
    end

    subgraph L2["第 2 层 · Slide Script API 核心契约层 (零底层依赖基石)"]
        API["@re-ppt-master/script-api (SlidesApp / DeckBuilder / 前置校验 / 墓碑句柄拦截)"]
    end

    SKILL --> CLI
    MCP --> RT
    MCP --> TREE
    MCP --> DOC
    CLI --> RT
    CLI --> TREE
    CLI --> DOC
    RT --> API
    RT --> OOXML
    RT --> SVG
    RT --> TREE
    OOXML --> API
    SVG --> API
    DOC -.->|"构建期扫描 TS AST"| API
```

### 1.1 包级依赖白名单与 CI 阻断红线

| 核心包 / 目录 | 允许依赖的工作区包 | **绝对禁止引入的依赖或操作（命中即 CI 失败）** |
|---|---|---|
| `@re-ppt-master/script-api` | **无（`dependencies: {}`）** | 严禁出现 `node:fs`、`node:path`、`node:child_process`、`jszip`、`fflate`、`@xmldom/xmldom` 或任何 OOXML/EMU 字面量逻辑 |
| `@re-ppt-master/slidetree` | `@re-ppt-master/script-api`（仅共享基础枚举类型） | 严禁输出 `├──`、`│`、`└──` 等框线字符；严禁默认输出 JSON |
| `@re-ppt-master/adapter-ooxml` | `@re-ppt-master/script-api`、`@re-ppt-master/slidetree` | 严禁借道 `pptx → svg → pptx` 编辑存量稿；严禁用正则表达式直接篡改 XML 字符串 |
| `@re-ppt-master/compiler-svg` | `@re-ppt-master/script-api`、`@re-ppt-master/adapter-ooxml` | 严禁修改 `upstream/ppt-master/` 内部任何文件；一期桥接必须带 `python3 -B`（`PYTHONDONTWRITEBYTECODE=1`）并在 `os.tmpdir()` 执行，严禁引入带 `AGPL-3.0` 传染性的 `PyMuPDF` |
| `@re-ppt-master/runtime` | `script-api`、`adapter-ooxml`、`compiler-svg`、`slidetree` | 严禁使用 `node:vm` 裸跑不可信脚本；严禁向 Worker 透传宿主 `process.env`；严禁允许 `LOCKED_ABORTED` 状态的 `Workspace` 导出或写盘 |
| `@re-ppt-master/doc-index` | `@re-ppt-master/script-api`（构建期 AST 输入） | 严禁手工编写与代码脱节的独立 API 文档库；运行时严禁发起任何网络请求 |
| `@re-ppt-master/mcp-server` | `runtime`、`slidetree`、`doc-index` | 注册工具总数必须满足 **`3 <= tools.length <= 5`**（标准为 5 个元工具），严禁膨胀为细粒度原子工具集 |
| `skills/re-ppt-master/` | 通过 `scripts/` 薄转发 `@re-ppt-master/cli` | `SKILL.md` 实测 `wc -l` **严格 ≤ 120 行**；`scripts/` 下严禁堆砌业务逻辑 |
| `upstream/ppt-master/` | —（纯只读基线） | **100% 禁止写入、打补丁或生成 `__pycache__`**（上游 `attribution_guard.py` 校验失败会触发 `SystemExit(78)`，且只读基线用于 Benchmark 公平对照） |

---

## 2. 面向 Agent 的交互与上下文铁律

上游 `ppt-master` (`v7.0.0`) 单次默认生成任务需强制注入 37 个 Markdown 文件（逾 **29.1 万字符 / ~8 万 Input Tokens**），多轮工具往返下累积消耗数百万 Cached Input Tokens；而在面向 Agent 的 CLI / MCP 协议设计中，若沿用“默认 `--dry-run` + 独立 `diff` 确认 + 先写临时脚本文件再执行”的人类交互习惯，极易因多轮上下文重读抵消代码编排省下的收益。为此，全仓交互层必须死守以下五条铁律：

1. **入口极度克制（`SKILL.md ≤ 120` 行）**：
   - 行数预算分配：任务路由（生成 / 编辑 / 美化 / 建模板，~25 行）+ 核心三步工作流与高频 JS 代码配方（~60 行）+ 边界约束与 `doc`/`fallback` 按需检索指引（~30 行）。
   - 凡是模型已知的标准 GAS 语法不重复教；凡是低频长尾参数一律收进 `re-ppt doc` / `search_api` 按需拉取。
2. **默认直接提交 + 保存后自动回读校验（零确认税）**：
   - 严禁新增独立 `diff` 命令或改前快照缓存流程；
   - `exec` / `execute_script` 与 `build` / `build_deck` 默认一步完成「沙箱执行 → 同目录临时文件写出 → 自动 OPC/XML/`SlideTree` 回读核验 → `fs.renameSync` 原子落盘 → 返回单行摘要」；`--dry-run` 仅作可选参数。
3. **零临时脚本文件**：
   - CLI 的 `exec` 与 `build` 必须原生支持 `-`（`stdin` heredoc）与 `-e` 内联代码；MCP 元工具直接接收 `script: string` 字段。任何测试或示例文档中不得引导 Agent 先创建 `/tmp/*.js` 或逐页手写 `svg_output/P*.svg`。
4. **输出格式面向大模型 Token 效率而非人类终端审美**：
   - `SlideTree` 禁用框线符号，固定 2 空格缩进，全局 `pt` 坐标去除 `.0` 尾随零，`GROUP` 子节点必须预先展开为页面全局绝对坐标；
   - `--fields` 默认输出无重复 key、不截断正文的紧凑行文本；`--json` 仅在显式传参时生效。
5. **两阶段写入隔离（`VALIDATING` → `MUTATING`）**：
   - 每一个底层适配器方法必须将“纯参数/句柄/静态契约检查”与“实际 DOM/Rels/Media 变更”严格分开：前半段抛错不改变 `Workspace` 状态；一旦进入后半段临界区抛错，立即触发 `workspace.lock(err)` 毒化作废，彻底阻断外层脚本 `try/catch` 吞掉异常后的半成品脏落盘。

---

## 3. 防「认知投降」的四步工程纪律与五步自验证 Loop

在大规模 AI 协同软件工程实践中（参考 Addy Osmani 关于「认知投降」的工程警示与 Boris Cherny "Give the agent a way to verify its work" 自验证闭环原则），当 AI 生成代码的速度远超人类逐行阅读速度时，研发流程必须拒绝「把模糊需求直接甩给 AI → 盲点 Accept」的**认知投降（Cognitive Surrender）**，严格执行 **理解 → 拆解 → 五步自验证 Loop → 提审** 闭环：

### 3.1 第一步：理解（Understand First, Code Later）
- **先理清契约边界再写生产代码**：在重构任何 `upstream/ppt-master/skills/ppt-master/scripts/` 模块（如 `drawingml/text_baseline.py`、`native_objects/table.py`、`pptx_ooxml/`）或实现复杂 OOXML 继承逻辑前，必须先探明其输入/输出契约、单位换算与边缘反直觉结论（如“一条脚本语句联动多条 OPC Rels 变更”、“合并单元格文本仅驻留主格 `<a:tc>`”），沉淀为 `docs/adr/` 或 `docs/specs/` 中的明确条款。
- **可视化对齐复杂对象关系**：遇到跨越多层继承或包含数十个枚举的模块（如母版→版式→占位符字号继承链、187 种预设形状控制点、连接点 `ConnectionSite` 拓扑），优先生成轻量静态交互 HTML 图鉴或精确 Mermaid 图表辅助决策对齐，确保人类架构师完全掌控系统心智模型。

### 3.2 第二步：拆解（Grill Decisions & Slice Vertically）
- **分叉点前置拍板**：跨模块开发前先穷举边界分叉（如 `Image.replace(src, true)` 是否保留原 `descr` Alt Text 与圆角裁剪框、删页时关联备注页与孤儿媒体的回收时机），一次性拍板写入 Spec，严禁留给模型在编码中途自行猜测。
- **按垂直能力切小片（Vertical Slicing）**：严禁一次性提交横跨数千行的巨型黑盒 PR。必须按独立可验收的业务切片推进（如 `SlideTree 只读解析` → `Text/Shape 读写` → `Line/Group` → `Image/Table` → `PythonBridgeCompiler 模板生成` → `MCP/Skill 联调`），每片独立闭环。

### 3.3 第三步：开发——五步自验证 Loop（Give the Agent a Way to Verify Its Work）

任何能力切片在宣称完成前，必须自动化跑通以下 **五步自验证 Loop**，失败则携带现场日志自动回炉修复直至全绿：

```mermaid
flowchart LR
    S1["1. 规范与平台探针<br/>(GAS / PowerPoint XML 取证)"]
    S2["2. TDD 红绿循环<br/>(typecheck + test + build + CLI)"]
    S3["3. 保存重开集成校验<br/>(OPC Rels / 未改页零损耗 / SlideTree)"]
    S4["4. 真客户端渲染门禁<br/>(LibreOffice / Keynote / PowerPoint)"]
    S5["5. Agent 端到端实测<br/>(自然语言 -> 脚本 -> Benchmark)"]

    S1 --> S2 --> S3 --> S4 --> S5
    S2 -.->|"单测/类型失败回炉"| S2
    S3 -.->|"XML/Rels 损坏回炉"| S2
    S4 -.->|"弹窗报错/排版错位回炉"| S2
    S5 -.->|"轮次膨胀/任务未过回炉"| S2
```

1. **Step 1 · 文档与标准平台探针（Spec & Reference Probe）**：
   - 遇到 GAS 或 OOXML 规范未写明的边缘行为，直接对比 Google Apps Script 标准行为或用 PowerPoint / LibreOffice 构造最小标准样本解压取证 XML 真值，严禁凭主观臆测编码。
2. **Step 2 · 拆块 + TDD 红绿循环（Red-Green-Refactor）**：
   - 先编写失败的契约单元测试（必须同时覆盖：① 正常链式调用；② 非法宽高/色值/越界的前置拦截；③ 已 `remove()` 墓碑句柄访问报错；④ `MUTATING` 中途注入故障触发 `LOCKED_ABORTED` 且外层 `try/catch` 无法绕过导出）；
   - 写完实现后串行跑通 `pnpm typecheck && pnpm build && pnpm test` 以及独立子进程 CLI 调用测试。
3. **Step 3 · OOXML 结构与保存重开集成实验室（OPC Round-trip Lab）**：
   - 对编辑或生成的 `.pptx` 执行落盘 → 重新解包解析全套检查：
     - 所有 XML 部件良构无语法错误，`[Content_Types].xml` 与全部 `_rels/*.rels` 引用 100% 闭合无悬空 `rId`，同页 `<p:cNvPr id>` 无重复；
     - **无损回归断言**：存量 `.pptx` 中未触碰的 `slideN.xml`、`ppt/diagrams/*`（SmartArt）、`ppt/charts/*`、`ppt/notesSlides/*` 字节流与修改前完全一致；
     - 重新生成的 `SlideTree` 与预期变更断言精确匹配。
4. **Step 4 · 真实客户端实开与无头渲染门禁（Real Client & Visual Render Gate）**：
   - 自动化渲染门禁：调用 LibreOffice Headless（`soffice --headless --convert-to pdf` + 栅格化为 PNG）校验转换零报错，并对视觉基准用例计算结构相似度（SSIM）与布局碰撞检查；
   - 真机客户端抽检：在 macOS Keynote / Microsoft PowerPoint 实开产物，确认 **0“文件已损坏/需要修复”弹窗**、0 文本框溢出遮挡、0 编组坐标漂移。
5. **Step 5 · Agent 端到端真实任务闭环（Agent E2E Loop）**：
   - 通过 MCP Server 或 `SKILL.md` 接入真实 Coding Agent，喂入 `benchmarks/tasks/` 中的自然语言指令，端到端采集工具调用序列、总耗时、总 Token（含 Cached Input）与产物质量分。

### 3.4 第四步：提审——防「短视」与防「偷懒」专项 Review 清单

测试全绿不代表架构合格。人工与 Verifier 提审时必须逐条核查以下两类典型 AI 退化陷阱：

#### A. 防「短视（Myopia / Patch-over-Patch）」检查清单
- [x] **零构建胶水代码**：是否为了绕过某个 ESM/WASM 导入报错，引入了多余的预构建脚本、自定义 bundler 插件或数百行路径拼接胶水？（回退到最小原生 `tsconfig` / `tsup` / `pnpm` 配置解决根因）。（**已核验 2026-12-18**：仅使用原生 `tsc -b` 8 包引用构建与 `tsconfig.base.json`，无 `tsup`/webpack/自定义 bundler 插件；`scripts/prepare-dist.mjs` 仅 62 行，负责同步模板资产、拷贝 `LICENSE`/`NOTICE`（`--sync-legal`）与 `chmod 0o755` 可执行权限。）
- [x] **零补丁式特判**：是否在适配器中针对某一个测试 fixture 硬编码了 magic ID 或脆弱字符串替换，而非走统一的 `OpcRelationshipManager` 与主题继承求值器？（**已核验 2026-12-18**：静态检查 `packages/adapter-ooxml/src/`，关系与主题均统一走 `OpcRelationshipManager`（`rels.*` 共 80 处调用）、`theme-and-inheritance.ts` 与 `@xmldom/xmldom` DOM；未发现 fixture/任务名硬编码特判或面向 XML 节点的正则替换，`.replace(/.../)` 仅用于 hex/路径/换行/XML 转义与字符串规范化。）
- [x] **包体积与启动延迟守恒**：CLI 冷启动执行一次 `--version` 或 `doc` 检索是否保持在 `< 100 ms`？入口包体积是否轻量无冗余打包？（**已核验 2026-12-18**：5 次独立子进程实测 `node packages/cli/dist/bin.js --version` 中位数 **33.8 ms**（30.2–40.9 ms）、`doc Shape.setText` 中位数 **42.0 ms**（41.9–42.9 ms）、`doc "设置文本框垂直居中" --limit 2` 中位数 **44.3 ms**（43.2–58.1 ms），均 `< 100 ms`；入口包未压缩 `dist/` 为 `cli` **39.7 KiB**、`mcp-server` **47.3 KiB**；`compiler-svg` 含 `dist/` **1.49 MiB** 及零仓库离线模板/静态表 `assets/` **3.97 MiB**，其中 `templates/` **2.76 MiB**。）

#### B. 防「偷懒（Laziness / Legacy Copy-Catting）」检查清单
- [x] **未回退旧工作流**：是否受 `upstream/ppt-master` 旧文档影响，偷偷在新代码里让 Agent 先写临时 `.svg`/`.js` 文件，或复辟了 `pptx_to_svg --roundtrip` 的有损编辑路径？（**已核验 2026-12-18**：`packages/` 源码零 `pptx_to_svg` / `--roundtrip` 调用；`cli` / `mcp-server` / `runtime` 零临时 `.js`/`.svg` 写盘，CLI `exec` 与 `build` 原生支持 `-e`/`--eval` 与 `-`（`stdin`）；仅默认关闭的可选 `PythonBridgeCompiler`（`packages/compiler-svg/src/python-bridge.ts`）在 `os.tmpdir()` 内写临时桥接文件；`upstream/ppt-master/` `git status -s` 为空。）
- [x] **能力归位正确**：新增的高频批量编辑/生成能力是否按规范设计进了 `Slide Script`（`SlidesApp` 或 `DeckBuilder`）并同步到了 AST `doc-index`，而不是图省事直接往 `fallback_op` 或 MCP 顶层塞新的原子工具？（**已核验 2026-12-18**：`MCP_META_TOOLS` 严格锁定 5 个元工具；`fallback_op` 仅承接 5 个长尾原生操作及 `list_ops`/`get_schema`；`doc-index` `verifyCatalogFreshness` 返回 `{"fresh":true}`；`skills/re-ppt-master/scripts/re-ppt.mjs` 仅 225 B 单行 import 转发。）
- [x] **零跨层走私**：是否为了少写几行端口接口，在 `script-api` 或 `mcp-server` 里直接操作了文件系统或 XML DOM？（**已核验 2026-12-18**：`packages/script-api` 无 `dependencies`，`src/` 零 `node:*`、零 `jszip`/`fflate`/`xmldom` 与 EMU 换算逻辑（仅 JSDoc 注释提及 `<a:r>`/`<a:stCxn>`/`<a:endCxn>`）；`packages/mcp-server/src/` 仅导入 `@re-ppt-master/{doc-index,runtime,slidetree}`，零 `node:*`/FS/XML DOM；`packages/slidetree/src/` 零框线字符；`packages/` 零 `node:vm`；并由 `scripts/ci-gates.mjs` 持续门禁。）

---

## 4. 分阶段重构实施方案（Phase 0 ~ Phase 4 垂直切片路线图）

> **当前整体状态**：Phase 0–4 代码实现、138 项单测/集成用例门禁、macOS Microsoft PowerPoint `16.110.2` 零弹窗实开、Ubuntu GitHub Actions LibreOffice 无头渲染门禁及 5 平台直连 GitHub 插件封装（零 npm）均已完成；剩余外部环境待测项仅为其余 4 个 Agent（Antigravity / Codex / Cursor / Windsurf）实机联调与上游真实 LLM 对照。

```mermaid
flowchart TD
    P0["Phase 0: 架构契约、上游基线审计与 8 包原生脚手架<br/>(ADR 0001-0003 / Specs / Monorepo / SKILL.md <= 120 行)"]
    P1["Phase 1: SlideTree 全稿感知 + 核心文本/形状/线条无损编辑闭环<br/>(adapter-ooxml DOM 引擎 + QuickJS-ng 沙箱 + AST doc-index)"]
    P2["Phase 2: 图片/表格高级编辑 + PythonBridgeCompiler 模板生成合龙<br/>(Image.replace / 合并表格 / DeckBuilder + 三类模板 + SVG->DrawingML)"]
    P3["Phase 3: Code Mode MCP + 跨 Agent Skill 联调与 20+20 项 Benchmark 验收<br/>(5 元工具 / fallback_op 兜底 / LibreOffice & Keynote E2E 回归)"]
    P4["Phase 4: NativeTsSvgCompiler 纯 TS/WASM 重铸与零 Python 依赖分发<br/>(纯 TS DrawingML/表格/图表/OMML + pathkit/harfbuzz WASM 等价切换)"]

    P0 --> P1 --> P2 --> P3 --> P4
```

### Phase 0：架构契约、上游基线审计与 8 包原生脚手架（已完成）
- **交付范围**：
  - 只读克隆 `upstream/ppt-master` (`v7.0.0`) 并完成全量量化审计（`ADR-0001`）；
  - 锁定全栈 TS + 渐进编译桥接（`ADR-0002`）、生成与编辑双轨融合 + `Workspace` 毒化锁状态机（`ADR-0003`）、`SlideTree` 协议（`slidetree-spec.md`）与 `Slide Script` / `doc` / `MCP` 契约（`slide-script-and-mcp-spec.md`）；
  - 落盘 `pnpm` Monorepo 8 包极简原生骨架、`skills/re-ppt-master/SKILL.md`（`≤ 120` 行）、`benchmarks/` 与 `tests/` 契约骨架。
- **准出门禁**：`script-api` 零外部依赖；`mcp-server` 元工具数严格 `≤ 5`；`Workspace` 防吞异常锁定、墓碑句柄拦截、`pt ↔ EMU` 换算与 `SlideTree` 零框线输出契约单测 **`pnpm typecheck && pnpm build && pnpm test` 100% 全绿**。

### Phase 1：存量查看与高频文本/形状/线条无损编辑闭环（已完成）
- **核心垂直切片**：
  1. **`adapter-ooxml` 只读快照与继承求值**：基于 `fflate`/`jszip` + `@xmldom/xmldom` 解析 `.pptx`，实现母版→版式→单页背景/字号/主题色（`ppt/theme/theme1.xml`）继承解析、`GROUP` 递归全局 `pt` 坐标展开、连接线 `connector` 与 `UNSUPPORTED(CHART|SMARTART|...)` 识别。
  2. **`slidetree` 全模式序列化**：完整实现默认紧凑结构树、`--pages`/`--elements` 过滤与 `--fields text,style,geo,notes,theme` 紧凑行文本模式。
  3. **`runtime` 真沙箱与 `Text/Shape/Line` 原生写闭环**：集成 `quickjs-emscripten` WASM + Worker `SharedArrayBuffer`/`Atomics.wait` 白名单通道；打通 `Presentation.replaceAllText`、`Slide` 增删移复制、`Shape` 几何/填充/描边/垂直对齐、`TextRange.getRange()` 局部富文本 `<a:r>` 切分、`ListStyle.applyListPreset`、`Line` 创建与连接点绑定，以及保存后 OPC 自动回读校验。
  4. **`doc-index` 构建期 AST 检索**：上线 TS Compiler API 扫描器与四路（误猜纠偏 + BM25F + Trigram + 兜底路由）RRF 融合检索。
- **准出门禁**：多栏数据对比卡片动态重构与“跨 20 页批量改标题字号/替换季度文案”基准用例单次内联脚本跑通，原稿未触碰页与 SmartArt 100% 字节无损，真客户端打开零报错。

### Phase 2：图片/表格复杂编辑与一期高美感生成引擎双轨合龙（已完成）
- **核心垂直切片**：
  1. **`Image` 与 `Table` 深度无损编辑**：实现 `Image.replace(source, crop)` 原地换图（媒体流写入 `ppt/media/`、`.rels` 与 `[Content_Types].xml` 联动、`srcRect` 居中裁剪计算、保留原层级/动效/Alt Text）；实现 `Table` 行列增删与 `[merged]` 合并单元格（`gridSpan`/`rowSpan`/`hMerge`/`vMerge`）安全读写及 `--fields table` 拓扑输出。
  2. **`compiler-svg` 一期 `PythonBridgeCompiler` 上线**：通过 `python3 -B` + `os.tmpdir()` 隔离事务目录受控桥接 `upstream/ppt-master/skills/ppt-master/scripts/svg_quality_checker.py` 与 `svg_to_pptx.py`（含 `drawingml/`、22 种原生图表 + `.xlsx`、原生表格、OMML 公式、187 种预设形状、布尔运算与 203 种动画预设）。
  3. **模板库迁移与 `DeckBuilder` / `insertSvgFragment` 双轨合龙**：同步上游 `templates/`（21 个 `brands`、7 套 `layouts`、2 套 `decks`、14 种 `styles`、33 个 `charts`、6 个 `tables` 及 `icons` 检索），支持在同一段 PTC 脚本内混用模板批量建页、局部 SVG 片段注入与 `SlidesApp` 二次微调。
- **准出门禁**：单次 `re-ppt build -` 脚本可生成含原生可双击编辑图表、OMML 公式、原生表格与品牌主题色的 10+ 页汇报 PPTX，生成耗时与工具调用轮次较上游手工工作流下降 ≥ 50%。

### Phase 3：极简 Code Mode MCP、跨 Agent Skill 生态与全量 Benchmark 验收（已完成实现）
- **核心垂直切片**：
  1. **`@re-ppt-master/mcp-server` 与 `fallback_op` 完备化**：完备 5 个元工具（`inspect_deck`、`execute_script`、`search_api`、`build_deck`、`fallback_op`），补齐 `update_slide_transition`（含 `morph`）、`update_chart_data`、`export_slide_previews` 等低频兜底能力。
  2. **主流 Agent 开箱适配验证**：在 Claude Code、Codex、Cursor、Antigravity、Windsurf 等主流 Agent 环境中完成 `SKILL.md` 与 `stdio` MCP 零手工配置接入验证。
  3. **`benchmarks/` 自动化回归套件跑通**：构建 20 项存量编辑评测集（覆盖跨页批量样式、动态卡片布局重构、表格/图片无损替换等核心维度）+ 20 项从零生成/整稿美化评测集（对标 `upstream/ppt-master` 基线），产出自动化对比报告。
- **准出门禁**：全面达成第 5 节全部量化验收门槛。
- **当前状态说明**：5 个 MCP 元工具、`fallback_op`、40 项脚本化 Benchmark（候选真跑 / 上游基线与视觉分为公式与静态字符模型估算，见 [`benchmarks/reports/phase3-4-benchmark-report.md`](../benchmarks/reports/phase3-4-benchmark-report.md)）及 Claude Code（`tclaude`）真实 MCP E2E 抽测（见 [`benchmarks/reports/real-agent-e2e-report.md`](../benchmarks/reports/real-agent-e2e-report.md)，Run 2 实测 Task A 2 轮 / 1 次 MCP、Task B 3 轮 / 2 次 MCP，2 份产物均已通过 macOS Microsoft PowerPoint 16.110.2 零修复弹窗打开与 Apple QuickLook 首页缩略图校验）已完成；当前 `SKILL.md` 为 114 行 / 10,175 字符（~2,827 tokens，按 `chars / 3.6` 估算，严格 `≤ 120` 行；略高于第 5 节 `< 2,000` 静态 Token 目标，但通过内嵌高频配方将真实 Agent 总输入 Token 降低 93.7%–98.0%）。Codex / Cursor / Antigravity / Windsurf 已提供配置模板，待实机环境实测；上游 `ppt-master` 尚未在真实 LLM 端到端环境中对比实跑。

### Phase 4：`compiler-svg` 二期纯 TS/WASM 重铸与零 Python 依赖独立分发（已完成实现）
- **核心垂直切片**（严格在 `SvgCompilerPort` 内部按 4 个子切片替换，上层零改动）：
  - **Slice 4A**：纯 TS 移植 `pptx_shapes/`（187 种预设几何公式）与 `svg_to_pptx/drawingml/` 核心矢量/渐变/富文本基线编译器，复用 `adapter-ooxml` 直接建包（卸载 `python-pptx`）；
  - **Slice 4B**：纯 TS 移植 `native_objects/table.py`、LaTeX/mhchem → OMML 公式编译器、`pptx_animations.py` 与 `pptx_transitions.py`；
  - **Slice 4C**：纯 TS 移植 22 种原生图表 XML 生成器与轻量内嵌 `.xlsx` 写入器（卸载 `XlsxWriter` / `openpyxl`）；
  - **Slice 4D**：接入按需懒加载的 `pathkit-wasm` 与 `harfbuzzjs` WASM 模块替换 `skia-pathops` / `uharfbuzz`，纯 TS 收敛 `svg_quality` 排版碰撞/对比度校验规则。
- **准出门禁**：全量模板与评测集通过双引擎 Differential Gate（OPC 完整性 100%、原生可编辑对象不降级、渲染图像 **SSIM ≥ 0.99**），发布零 Python 运行时依赖的单 `npx @re-ppt-master/mcp-server` / `@re-ppt-master/cli` 正式版。
- **当前状态说明**：Slice 4A–4D 纯 TS 实现与双引擎 Differential Gate（OPC 100%、确定性 `SlideTree` 栅格 SSIM **0.9930**）已完成，`pathkit-wasm`（`"*"`）与 `harfbuzzjs`（`"*"`）以 `@re-ppt-master/compiler-svg` 的可选 `peerDependencies` 声明（默认纯 TS 零 WASM 下载）；采用**零 npm 直连 GitHub 多平台插件分发**（Antigravity / `dsh` / Claude Code / Codex / Cursor，首次启动由 `scripts/bootstrap-run.mjs` 自动安装构建）与 `.github/workflows/release.yml` GitHub Release 自动发布，Ubuntu CI `verify-libreoffice-render` 已实测通过。

---

## 5. Benchmark 量化验收门槛（Release Gate Metrics）

任何阶段性里程碑宣称达标前，必须在 `benchmarks/runner/` 下运行实测对比并附带原始日志与渲染截图证据（严禁无实测口头宣称完成）：

| 评测维度 | 对照基线（Baseline） | `re-ppt-master` 硬性验收门槛 | 备注与测量口径 |
|---|---|---|---|
| **端到端任务耗时** | `upstream/ppt-master` 标准工作流 / 细粒度原子 MCP 基线 | **中位数耗时降低 ≥ 50%**（存量批量编辑目标降幅 **≥ 60%**） | 含模型推理、工具执行、编译落盘与自动回读校验全链路墙钟时间 |
| **总 Token 消耗** | 同上（含每轮累加的 Cached Input + Uncached Input + Output） | **总 Token 降低 ≥ 50%**（存量编辑目标降幅 **≥ 60%**） | 重点监控静态上下文注入（从 ~8 万 Tokens 压至 < 2,000 Tokens）与轮次乘数 |
| **对话往返轮次** | 上游多轮逐页读写 / 传统 MCP 平均 ~23 轮/任务 | **往返轮次降低 ≥ 50%**（常规编辑任务 **≤ 3 ~ 5 轮**工具调用） | 理想编辑路径：`inspect_deck` (+ 并行 `search_api`) → `execute_script` 一步闭环 |
| **临时脚本落盘次数** | 传统先写 `/tmp/edit.js` 或逐页写 `P01..Pn.svg` | **常规任务临时脚本文件写入 = 0 次** | 100% 走 CLI `-e` / `-` (`stdin`) 或 MCP 内存 `script` 字符串 |
| **客户端健康度与弹窗率** | PowerPoint / Keynote / LibreOffice Headless 实开检查 | **损坏/修复弹窗率 = 0%**，OPC 关系与 Schema 校验通过率 **100%** | 由 `tests/ooxml-integrity/` 与 `tests/visual-e2e/` 自动门禁拦截 |
| **存量编辑无损保真度** | 含母版继承、SmartArt、原生图表、OMML 公式、备注、隐藏页的复杂 `.pptx` | **未触碰页面与原生对象存活率 = 100%**（未改页 XML 零差异，无退化散落图形） | 彻底消除上游 `--roundtrip` 的 `rebuilt` 表格/公式降级悬崖 |
| **生成视觉美感与原生可编辑率** | `upstream/ppt-master` (`v7.0.0`) 同题生成产物 | **视觉质量评分 ≥ 上游基线**；文字/形状/表格/图表/公式 **100% 原生可编辑** | 严禁整页或大块内容降级为不可编辑静态位图皮肤 |
