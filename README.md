# re-ppt-master

面向 AI Agents 的零 Python 原生 `.pptx` 演示文稿生成与无损编辑引擎。

`re-ppt-master` 对开源项目 [hugohe3/ppt-master](https://github.com/hugohe3/ppt-master)（MIT License）进行了底层架构重构：完整保留其高美感模板体系与规范化 SVG → 原生 DrawingML 视觉编译上限，同时引入 **PTC（Programmatic Tool Calling，程序化工具调用）**、**Google Apps Script（`SlidesApp`）风格受控脚本引擎**、**纯 TypeScript/WASM 零 Python 编译器（`NativeTsSvgCompiler`）**与**默认 `env: {}` Worker + QuickJS-ng WASM 强隔离沙箱**，通过同一套 TypeScript 内核提供 **CLI（`re-ppt`）**、**Code Mode MCP Server（严格 5 个元工具）** 与跨 Agent 通用 **Skill（114 行）**。

---

## 核心特性

- **紧凑全稿感知（`SlideTree`）**：借鉴 Accessibility Tree 设计，输出无框线字符、2 空格缩进、统一全局 `pt` 坐标（自动递归展开 `GROUP` 局部变换）的紧凑文本结构树；支持 `--pages` / `--elements` / `--fields` 按字段行文本下钻与 `UNSUPPORTED(TYPE)` 边界透明标注。
- **单次脚本批量编排（`Slide Script`）**：内置零外部依赖的 `SlidesApp` 同步链式 API（`Presentation → Slide → Shape / Image / Line / Table → TextRange`）与 `DeckBuilder` / `TemplateRegistry` 生成扩展命名空间。跨页循环排版、动态计算坐标、局部富文本 `<a:r>` 切分、`Image.replace` 居中裁剪、合并单元格防错与模板建页在单段 JavaScript 脚本内一步完成。
- **双轨零 Python 纯 TS/WASM 引擎**：
  - **存量编辑轨（`adapter-ooxml`）**：直接在内存 OPC 包副本上执行局部 W3C DOM 变更，100% 字节无损保留未触碰页面、母版继承链、SmartArt、内嵌图表工作簿与演讲者备注。
  - **视觉生成轨（`compiler-svg` · `NativeTsSvgCompiler`）**：默认零 Python 运行时，纯 TypeScript 实现覆盖 **187 种 OOXML 预设形状**、**22 种 Classic/ChartEx 原生图表 + 纯 TS 内嵌 `.xlsx` 写入器**、**LaTeX/mhchem → 原生 OMML 公式**、**原生 `<a:tbl>` 合并表格**、**203 种动画预设 + 48 种转场（含 `morph`）**、**6 种矢量布尔运算**与静态版面质量门禁；`pathkit-wasm`（`"*"`）与 `harfbuzzjs`（`"*"`）仅作为 `@re-ppt-master/compiler-svg` 的**可选 `peerDependencies`**（`peerDependenciesMeta.*.optional: true`）声明，默认走纯 TS 实现、**零 WASM 下载**（Monorepo 的 `pnpm-workspace.yaml` 同步设置 `autoInstallPeers: false`）。同时内置轻量化模板资产（21 个 `brands`、7 套 `layouts`、2 套 `decks`、14 种 `styles`、33 个 `charts`、6 个 `tables`、48 个离线精选图标），支持独立 `npx` 脱离仓库开箱运行（待 npm 发布后；完整 12,027 图标库可通过 `REPPT_TEMPLATES_DIR` 按需扩展）。保留 `PythonBridgeCompiler`（`REPPT_COMPILER_BACKEND=python-bridge`）用于双引擎 Differential Gate 回归对照。
- **默认 Worker + WASM 双重强隔离与类 Git 原子提交**：不可信脚本默认运行在 `env: {}` 隔离 `Worker` 线程内的 QuickJS-ng WASM 沙箱中，无宿主机环境变量、文件系统或网络直连；文件资源与模板查询通过主线程 `ResourceBroker` + `SharedArrayBuffer`/`Atomics.wait` 白名单同步桥接，并受主线程硬超时 `worker.terminate()` 看门狗保护（可通过 `REPPT_SANDBOX_ISOLATION=in-process` 显式切换）。每次执行在隔离 `Workspace` 状态机内完成：写入中途抛错立即毒化锁定（即便用户脚本 `try/catch` 吞掉异常亦强制拒绝落盘），全部成功后原子落盘并自动回读校验。
- **极简 Agent 接口与同源离线检索**：入口 `SKILL.md` 严格控制在 114 行（10,175 字符 / 约 2,827 tokens，按 `chars / 3.6` 估算，≤ 120 行硬限）；MCP Server 仅暴露 5 个 Code Mode 元工具；CLI 原生支持 `-`（`stdin`）与 `-e` 内联执行且默认直接提交；长尾接口通过构建期 TS AST 抽取的离线 `doc` 引擎（BM25F + RRF + 误猜纠偏）在 < 5 ms 内按需查询。

---

## 验收结果（脚本化 Benchmark、真实 Agent E2E & Phase 4 Gate）

> 完整方法论、逐任务矩阵与日志见 [`benchmarks/reports/phase3-4-benchmark-report.md`](./benchmarks/reports/phase3-4-benchmark-report.md) 与 [`benchmarks/reports/real-agent-e2e-report.md`](./benchmarks/reports/real-agent-e2e-report.md)。

### 1. 脚本化 40 项 Benchmark（候选真跑 / 上游基线与视觉分为公式与静态字符模型估算）

| 验收指标 | 上游 `ppt-master` 基线（模型估算） | `re-ppt-master` 候选（脚本化 MCP） | 降幅 / 对比 | 门槛 | 结果 |
|---|---:|---:|---:|---:|:---:|
| **任务通过率** | 100.0% | **100.0%（40/40）** | — | 100% | **PASS** |
| **总执行耗时（不含 LLM）** | 210,618 ms | **4,007 ms** | **-98.1%** | ≥ 50% | **PASS** |
| **总 Token 估算（`chars/3.6`）** | 35,946,610 | **226,973** | **-99.4%** | ≥ 50% | **PASS** |
| **总工具往返轮次** | 552 | **66** | **-88.0%** | ≥ 50% | **PASS** |
| **平均视觉/可编辑分（规则启发式）** | 87.9 | **97.8** | **+9.9** | ≥ 基线 | **PASS** |
| **临时脚本落盘次数** | 逐页 SVG | **0 次** | — | 0 | **PASS** |
| **OPC 校验失败率** | — | **0.0%（100% 通过）** | — | 0% | **PASS** |
| **未改页与 SmartArt 无损率** | 有损退化 | **100.0%** | — | 100% | **PASS** |

> 口径说明：候选侧 40 项任务（20 项存量编辑 + 20 项生成/美化）通过 `RePptMcpServer` 真实执行预置脚本（非 LLM 推理，`G01..G20` 并发度 3，单任务耗时之和 4,007 ms，套件墙钟 3.35 s）；Token 由 `computeMultiTurnTokens` 按 `ceil(chars / 3.6)` 前缀缓存模型估算；上游基线耗时/Token/轮次/视觉分及候选视觉分均由 `benchmarks/runner/run-benchmark.ts` 按实测静态提示词字符数、实测 Python 启动耗时（814.4 ms）与 OPC/原生特性规则估算，**非**上游 `ppt-master` 真实 LLM 端到端实跑；`0.0%` 对应 `verifyPptxBytesIntegrity`（ECMA-376 XML/关系/ID）校验失败率，非 40 份全部在桌面端打开。  
> 静态上下文对比：`upstream/ppt-master` 生成路径需加载 37 个文件 / 291,803 字符（~81,057 tokens）；`re-ppt-master` `SKILL.md` 在上述 `2026-12-15` 运行快照为 103 行 / 6,309 字符（~1,753 tokens），当前优化版为 **114 行 / 10,175 字符（~2,827 tokens，按 `chars / 3.6` 估算，≤ 120 行）**。

### 2. 真实 Coding Agent（Claude Code）MCP 端到端实测

在零 Python、零上游、默认 `env: {}` Worker 隔离且禁用内置文件/Bash 工具（仅开放 5 个 MCP 元工具）环境下，通过 `tclaude`（`@anthropic-ai/claude-code 2.1.303`，模型 `claude-deepseek-v4.1-flash[1m]`）对比 `SKILL.md` 优化前（`2026-12-15`）与优化后最终轮次（`2026-12-18` Run 2，含 `notesMaster` 独立主题修复）：

| 任务 | 轮次（前 → 后） | MCP 调用（前 → 后） | 墙钟耗时 `duration_ms` | 输入 Token（前 → 后） | 输出 Token（含 Thinking） | 客户端与完整性 |
|---|---:|---:|---:|---:|---:|---|
| **Task A**（5 页从零生成） | 30 → **2**（-93.3%） | 29 → **1**（-96.6%） | 118.4 s → **7.0 s**（-94.1%） | 882,517 → **17,582**（-98.0%） | 31,265 → **1,923**（588） | 0 临时脚本 / OPC 100% / PowerPoint 16.110.2 零弹窗（5 页） / QuickLook 通过 |
| **Task B**（20 页无损编辑） | 25 → **3**（-88.0%） | 24 → **2**（-91.7%） | 69.9 s → **8.0 s**（-88.6%） | 416,328 → **26,129**（-93.7%） | 15,946 → **2,015**（870） | 0 临时脚本 / OPC 100% / 未改页与 SmartArt SHA-256 零差异 / PowerPoint 16.110.2 零弹窗（20 页） / QuickLook 通过 |

> 说明：仅测单一模型，Run 2 受益于较热提示词缓存（Task A uncached 2,094 / cached 15,488；Task B uncached 2,961 / cached 23,168），且 LLM 轮次存在次间波动（修复前 Run 1 中 Task B 为 5 轮 / 4 次 MCP 调用）；上游 `ppt-master` 未在真实 LLM 端到端环境中对比实跑；PowerPoint 16.110.2 仅验证零弹窗打开与页数（未跑 PDF 导出），QuickLook 仅渲染首页缩略图。详见 [`benchmarks/reports/real-agent-e2e-report.md`](./benchmarks/reports/real-agent-e2e-report.md)。

### 3. Phase 4 双引擎 Differential Gate（`PythonBridgeCompiler` vs `NativeTsSvgCompiler`）

| 维度 | `PythonBridgeCompiler` | `NativeTsSvgCompiler`（默认） | 门禁 |
|---|---:|---:|:---:|
| 5 页复合稿编译耗时 | 1,128.6 ms | **11.6 ms（97.0x 提速）** | **PASS** |
| OPC 结构与 `.xlsx` 数值一致性 | 100% | **100%** | **PASS** |
| 5 页 `SlideTree` 栅格平均 SSIM | 1.0000（参考） | **0.9930**（单页均 ≥ 0.989） | **PASS（≥ 0.99）** |
| Python 运行时依赖 | 需要（CPython + `python-pptx` + `XlsxWriter`） | **零 Python（纯 TS，可选 WASM `peerDependencies`）** | **PASS** |

> 说明：本机 macOS 未安装 LibreOffice，上述 SSIM **0.9930** 基于确定性 `SlideTree` PNG 栅格化（`renderSlideTreePageToPngBytes` + `computeRgbSsim`）计算，**并非** LibreOffice / PowerPoint / Keynote 像素级渲染对比。Linux 无头 LibreOffice 渲染校验已配置在 `.github/workflows/ci.yml` 的 `verify-libreoffice-render` 任务中（运行 `node scripts/verify-libreoffice-render.mjs --require-soffice`，待 CI 首次运行）。

---

## 四层架构与目录结构

系统严格遵循单向四层解耦：`mcp-server / cli` → `runtime` → `script-api`（零外部依赖）← `adapter-ooxml / compiler-svg`。

```text
re-ppt-master/
├── AGENTS.md                         # 仓库级架构硬约束与协作总纲
├── LICENSE / NOTICE                  # MIT 开源许可证与上游归属声明
├── .github/workflows/
│   ├── ci.yml                        # 零 Python CI（verify-zero-python + Ubuntu verify-libreoffice-render）
│   └── release.yml                   # tag（v*.*.*）与 manual dry_run 触发的 8 包 npm 发布流水线
├── scripts/
│   ├── prepare-dist.mjs              # 同步内置模板资产、拷贝 LICENSE/NOTICE 与 chmod bin
│   ├── ci-gates.mjs                  # 架构、SKILL.md<=120、AST 新鲜度、npm pack 与可选 WASM peerDeps 门禁
│   └── verify-libreoffice-render.mjs # 无头 LibreOffice + pdftoppm 渲染门禁脚本
├── docs/
│   ├── architecture.md               # 目录职责与单向依赖边界
│   ├── agent-integration.md          # Claude Code / Codex / Cursor / Antigravity / Windsurf 接入指南
│   ├── development-rules-and-roadmap.md # 开发规则、五步自验证纪律与分阶段路线图
│   ├── adr/                          # 架构决策记录 (ADR-0001 ~ ADR-0003)
│   └── specs/                        # SlideTree 格式规范、Slide Script API 与 MCP 协议契约
├── packages/
│   ├── script-api/                   # [第 2 层] 零底层依赖的 SlidesApp & DeckBuilder API 与前置校验
│   ├── slidetree/                    # [支撑层] 紧凑文本 SlideTree 序列化与 --fields 切片器
│   ├── adapter-ooxml/                # [第 3 层·编辑] 原生 OOXML 读写、pt<->EMU 换算与无损 DOM 变更
│   ├── compiler-svg/                 # [第 3 层·生成] 零 Python NativeTsSvgCompiler、内置模板与可选 Python 桥
│   ├── runtime/                      # [第 4 层] 默认 env:{} Worker + QuickJS-ng WASM + SAB + Workspace 状态机
│   ├── doc-index/                    # [支撑层] TS AST 代码同源离线检索、误猜纠偏与兜底路由
│   ├── cli/                          # [宿主层] 统一命令行工具 re-ppt (inspect / exec / doc / build / fallback)
│   └── mcp-server/                   # [第 1 层·MCP] 严格 5 个 Code Mode 元工具 stdio 服务 (re-ppt-mcp)
├── skills/
│   └── re-ppt-master/                # [第 1 层·Skill] 精简 SKILL.md (114 行)、模板资产与薄转发脚本
├── benchmarks/                       # 20+20 项真实可执行评测集与实测报告 (benchmarks/reports/)
└── tests/                            # OPC/OOXML 完整性、Phase 4 双引擎 Differential Gate 与 SSIM 校验
```

核心架构与接入文档索引：
- [主流 Coding Agent 零手工配置接入指南（MCP + Skill + CLI）](./docs/agent-integration.md)
- [脚本化 40 项 Benchmark 与 Phase 4 Differential Gate 报告](./benchmarks/reports/phase3-4-benchmark-report.md)
- [真实 Coding Agent（Claude Code）MCP 端到端抽测报告（Step 5）](./benchmarks/reports/real-agent-e2e-report.md)
- [ADR-0001: 上游 `ppt-master` 源码基线审计与重构映射](./docs/adr/0001-upstream-audit-and-refactoring-map.md)
- [ADR-0002: 全栈 TypeScript 技术选型与 SVG 编译器渐进桥接路线](./docs/adr/0002-tech-stack-and-progressive-bridge.md)
- [ADR-0003: 生成与编辑双轨融合架构及隔离 `Workspace` 类 Git 状态机](./docs/adr/0003-unified-ptc-generation-and-editing.md)
- [SlideTree 紧凑结构快照协议规范](./docs/specs/slidetree-spec.md)
- [Slide Script API、同源离线检索与 Code Mode MCP 协议规范](./docs/specs/slide-script-and-mcp-spec.md)
- [开发规则、五步自验证纪律与分阶段路线图](./docs/development-rules-and-roadmap.md)

---

## 快速开始

### 环境要求

- **Node.js `>= 20.0.0`**（默认零 Python 运行，无需安装 Python、`python-pptx` 或 `XlsxWriter`）
- `pnpm`（仅源码开发构建时需要）
- 可选环境变量：
  - `REPPT_SANDBOX_ISOLATION=worker|in-process`（默认 `worker` 强隔离）
  - `REPPT_TEMPLATES_DIR=/path/to/templates`（按需覆盖内置模板或接入完整 12,027 图标库）
  - `REPPT_COMPILER_BACKEND=native-ts|python-bridge`（默认 `native-ts`）

### 源码构建（推荐，当前）与 `npx` / npm（待发布）

> **发布状态**：`0.1.0` 已通过 `.github/workflows/release.yml`（`v*.*.*` tag 触发或 `workflow_dispatch` `dry_run`）完成发布准备，但**尚未正式发布至 npm**。在正式发布前请使用下方本地源码构建路径。

```bash
# 当前推荐：从本仓库源码构建与全量验证
pnpm install
pnpm typecheck && pnpm build && pnpm test
node scripts/ci-gates.mjs

# 本地直连已构建入口
node packages/cli/dist/bin.js --version
node packages/mcp-server/dist/bin.js

# 待 0.1.0 正式发布至 npm 后，可独立使用（无需克隆仓库、无需 Python）
npx -y @re-ppt-master/cli --version
npx -y @re-ppt-master/mcp-server
```

### CLI 基本用法（`re-ppt`）

```bash
# 1. 读取紧凑 SlideTree 全稿快照或按字段切片
re-ppt inspect deck.pptx
re-ppt inspect deck.pptx --pages 0,2-4 --fields text,style,table

# 2. 离线检索 API 签名或触发误猜方法名自动纠偏
re-ppt doc Shape.setText
re-ppt doc "设置文本框垂直居中" --limit 2

# 3. 执行 Slide Script（原生支持 -e 内联与 - stdin，默认 Worker 强隔离 + 原子提交与回读校验）
re-ppt exec --file deck.pptx -e 'SlidesApp.getActivePresentation().replaceAllText("2025 Q4", "2026 Q1")'

re-ppt exec - --file deck.pptx <<'JS'
const slide = SlidesApp.getActivePresentation().getSlides()[0];
for (const shape of slide.getShapes()) {
  if (shape.getPlaceholderType() === "TITLE") {
    shape.getText().getTextStyle().setFontSize(32).setBold(true);
  }
}
JS

# 4. 零 Python 基于模板与单次脚本批量生成含原生图表/公式的 PPTX
re-ppt build - --out report.pptx --brand anthropic --layout presentation_core <<'JS'
const session = DeckBuilder.fromActive();
session.addStructuredSlide("cover", { title: "年度系统架构演进", subtitle: "季度技术复盘" });
const s2 = session.addStructuredSlide("chart_insight", { title: "季度吞吐增长" });
session.insertNativeChart(s2, {
  chartType: "COLUMN_CLUSTERED",
  title: "QPS (Thousands)",
  categories: ["Q1", "Q2", "Q3", "Q4"],
  series: [{ name: "PTC Engine", values: [120, 185, 260, 390], colorHex: "#D97757" }],
  showDataLabels: true
}, { left: 60, top: 150, width: 500, height: 300 });
JS
```

### Code Mode MCP Server（严格 5 个元工具）

stdio 双帧协议（NDJSON + `Content-Length`）与严格 5 个元工具均已通过单测/门禁验证。**Claude Code（`tclaude`）MCP E2E 已实测通过**；**OpenAI Codex CLI、Cursor、Google Antigravity 与 Windsurf** 已提供标准配置模板（待实机环境实测，详见 [`docs/agent-integration.md`](./docs/agent-integration.md)）：

| 元工具 | 职责 |
|---|---|
| `inspect_deck` | 读取 `SlideTree` 全稿快照或按页码、元素 ID、`fields` 紧凑切片 |
| `execute_script` | 在 `env: {}` 隔离 Worker + WASM 沙箱与 `Workspace` 中执行内联 JS 脚本，默认原子落盘并回读校验 |
| `search_api` | 批量离线检索 `Slide Script` API 签名、误猜纠偏提示与兜底操作路由 |
| `build_deck` | 绑定 `brand` / `layout` / `deck` / `style` 模板，零 Python 批量编译原生 `.pptx` |
| `fallback_op` | 承接 `UNSUPPORTED(...)` 标注对象与长尾原生操作（`morph` 转场、图表数据 + `.xlsx` 热更新、SmartArt 文本、媒体提取、预览导出） |

---

## 分阶段路线图（Roadmap）

> **当前整体状态**：Phase 0–4 代码实现与 138 项单测/集成用例门禁已完成，待 `0.1.0` npm 正式发布与部分外部环境实测（其余 4 个 Agent / 真实 PowerPoint 全量 / LibreOffice CI 首次运行），详见 [`docs/development-rules-and-roadmap.md`](./docs/development-rules-and-roadmap.md)。

- [x] **Phase 0**：完成上游基线审计、ADR/Specs 架构契约体系、8 包 TypeScript Monorepo 原生骨架、精简 `SKILL.md`（≤ 120 行，当前 114 行）与核心状态机/边界契约单测。
- [x] **Phase 1**：打通 `adapter-ooxml` 真 ZIP/DOM 无损加载、母版继承求值、`GROUP` 全局 `pt` 展开、QuickJS-ng WASM + Worker `SharedArrayBuffer` 运行时及 `Text / Shape / Line` 原生写闭环。
- [x] **Phase 2**：完成 `Image.replace` 原地换图、合并单元格 `Table` 安全读写、模板库迁移与 `DeckBuilder` 双轨生成合龙。
- [x] **Phase 3（代码与脚本化门禁已完成）**：完成 5 元工具 Code Mode MCP Server、`fallback_op`、脚本化 40 项 Benchmark（候选真跑 / 基线模型估算：耗时 -98.1%、Token -99.4%、轮次 -88.0%）及 Claude Code 真实 MCP E2E 抽测（Task A 1 次 MCP / Task B 2 次 MCP，PowerPoint 16.110.2 零弹窗打开）；其余 4 个 Agent 配置模板待实机实测，上游 `ppt-master` 待真实 LLM 对比实跑。
- [x] **Phase 4（代码与发布准备已完成）**：在 `SvgCompilerPort` 内完成 `NativeTsSvgCompiler` 纯 TS 重铸（`pathkit-wasm` / `harfbuzzjs` 声明为可选 `peerDependencies`，默认零 WASM 下载；覆盖 187 预设形状 / 22 原生图表+`.xlsx` / OMML / `<a:tbl>` / 203 动画 / 48 转场 / 布尔运算与质量门禁），通过双引擎 Differential Gate（97.0x 提速、`SlideTree` 栅格 SSIM 0.9930），默认启用 `env: {}` Worker 强隔离，并就绪 `0.1.0` 发布包（含 `LICENSE`/`NOTICE`）与 GitHub Actions CI/Release 工作流；待 npm 正式发布、LibreOffice CI 首次运行及真实 PowerPoint 全量抽检。

---

## License & Acknowledgements（开源协议与致谢）

本项目基于 **[MIT License](./LICENSE)** 开源发布。

特别致谢 **[Hugo He](https://github.com/hugohe3)** 及其开源项目 **[hugohe3/ppt-master](https://github.com/hugohe3/ppt-master)**（`Copyright (c) 2025-2026 Hugo He`，MIT License）。`re-ppt-master` 的三类模板资产分类（`brand` / `layout` / `deck`）、规范化 SVG → 原生 DrawingML 视觉编译映射以及静态版面质量契约均源自 `ppt-master` 的卓越工程积累。有关上游代码与设计资产的完整版权归属与架构重构边界说明，请参阅根目录下的 [`LICENSE`](./LICENSE) 与 [`NOTICE`](./NOTICE)。
