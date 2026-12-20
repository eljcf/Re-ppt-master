# 项目文件夹架构规划

> **说明**：本文件定义 `re-ppt-master` 的目录结构、模块职责与单向依赖边界。全仓采用 **TypeScript + `pnpm` workspace** 统一内核与 CLI / MCP / Skill 三位一体交付；Phase 4 已完成零 Python 纯 TypeScript/WASM 编译器（`NativeTsSvgCompiler`）与默认 `env: {}` Worker 强隔离宿主，并内置 5 平台直连 GitHub 插件清单与首次自动引导脚本，**无需 npm 发包即可开箱安装**。

---

## 1. 目录树

```text
re-ppt-master/
├── AGENTS.md                         # Agent 工程总纲与硬约束
├── README.md / README_EN.md          # 中英双语主页文档
├── CHANGELOG.md                      # 版本变更记录
├── LICENSE / NOTICE                  # MIT 许可与上游归属声明
├── package.json / pnpm-workspace.yaml
├── plugin.json / mcp_config.json     # Antigravity 插件与 MCP 清单
├── .mcp.json / .claude-plugin/       # Claude Code 插件与 marketplace 清单
├── .codex-plugin/ / .agents/         # OpenAI Codex 插件与 marketplace 清单
├── .cursor-plugin/                   # Cursor 插件与 marketplace 清单
├── cordis.patch.yml / locale/        # DeepSeek Harness (dsh) 插件清单与中英本地化
├── assets/
│   └── logo.svg                      # 仓库与多平台插件统一 SVG Logo
├── examples/
│   └── the-future-of-humanity/       # 实产 16 页实例 .pptx 及 PowerPoint 渲染预览图（README 展示）
├── .github/
│   └── workflows/
│       ├── ci.yml                    # 零 Python CI（verify-zero-python + Ubuntu verify-libreoffice-render）
│       └── release.yml               # tag（v*.*.*）触发的校验与 GitHub Release 自动发布流水线（零 npm）
├── scripts/
│   ├── bootstrap-run.mjs             # 插件首次启动零配置自动引导器（stdout 零污染，支持 mcp / cli）
│   ├── prepare-dist.mjs              # 构建期同步内置模板资产、拷贝 LICENSE/NOTICE 与校验可执行权限
│   ├── ci-gates.mjs                  # 校验 SKILL.md<=120、script-api 零依赖、MCP 5 工具、AST 新鲜度、5 平台插件清单、文档链接锚点与可选 WASM peerDeps
│   └── verify-libreoffice-render.mjs # 无头 LibreOffice + pdftoppm 渲染门禁脚本（生成+编辑各 4 页；缺 soffice 默认跳过）
├── docs/
│   ├── assets/                       # README 中英双主题架构图与实测图（architecture_* / benchmark_*，含 _dark.svg）
│   ├── architecture.md               # 本文件：项目文件夹架构与依赖规范
│   ├── agent-integration.md          # Claude Code / Codex / Cursor / Antigravity / Windsurf 接入指南
│   ├── development-rules-and-roadmap.md # 开发规则、五步自验证纪律与分阶段重构路线图
│   ├── adr/                          # 架构决策记录（ADR-0001 ~ ADR-0003）
│   └── specs/                        # SlideTree 格式规范、GAS API 契约、MCP 元工具定义
│
├── upstream/
│   └── ppt-master/                   # git clone 的 hugohe3/ppt-master 最新版（gitignored 只读基线，禁止修改）
│
├── packages/                         # 核心四层引擎（严格单向依赖，全部配置 publishConfig.access=public）
│   ├── script-api/                   # 【第 2 层】零外部/Node 依赖的 GAS 风格 Slide Script API（SlidesApp / DeckBuilder）
│   ├── slidetree/                    # 【支撑层】紧凑结构树生成器（全局 pt 坐标、2 空格缩进、--fields 切片、UNSUPPORTED）
│   ├── adapter-ooxml/                # 【第 3 层·编辑】原生 .pptx/OOXML 无损 DOM 读写、pt↔EMU、母版继承、.xlsx 读写与 fallback
│   ├── compiler-svg/                 # 【第 3 层·生成】默认零 Python NativeTsSvgCompiler (src/native/)、静态表与内置模板 (assets/) 及可选 PythonBridgeCompiler
│   ├── runtime/                      # 【第 4 层】默认 env:{} 隔离 Worker 池 + QuickJS-ng WASM + SAB/Atomics.wait 桥 + ResourceBroker + Workspace 原子状态机
│   ├── doc-index/                    # 【支撑层】构建期 TS AST 抽取 + 离线四路 RRF 检索（运行时零 typescript 依赖）
│   ├── cli/                          # 【第 1 层·CLI】统一宿主 CLI re-ppt（inspect / exec 支持 stdin 与 -e / doc / build / fallback）
│   └── mcp-server/                   # 【第 1 层·MCP】严格 5 个 Code Mode 元工具 stdio 服务 re-ppt-mcp（兼容 NDJSON 与 Content-Length 帧）
│
├── skills/
│   └── re-ppt-master/                # 【第 1 层·Skill】对外发布的跨 Agent 通用 Skill 包
│       ├── SKILL.md                  # 精简入口手册（114 行，严格 ≤ 120 行）
│       ├── templates/                # 源模板资产（21 brands / 7 layouts / 2 decks / 14 styles / 33 charts / 6 tables / 48 离线图标；构建时同步进 compiler-svg/assets/templates）
│       └── scripts/                  # 极薄入口脚本 re-ppt.mjs（直接转发 packages/cli，不堆业务逻辑）
│
├── benchmarks/                       # 20+20 项真实可执行评测闭环
│   ├── fixtures/                     # 标准测试 .pptx 与源文档（PDF/MD）
│   ├── tasks/                        # 20 项存量编辑 (E01..E20) + 20 项生成/美化 (G01..G20)
│   ├── runner/                       # 自动化评测器与 Vitest 门禁套件
│   └── reports/                      # 实测评测报告（phase3-4-benchmark-report.md 与真实 Agent 抽测记录）
│
└── tests/
    ├── ooxml-integrity/              # OPC 保存重开校验、Phase 2/4 门禁、双引擎 Differential Gate 与零 Python 校验
    └── visual-e2e/                   # 纯 TS PNG 解码 + 王-Bovik SSIM 像素比对与视觉端到端回归
```

---

## 2. 关键架构设计点

1. **依赖方向严格单向**：`mcp-server / cli` → `runtime` → `script-api`（零外部依赖）← `adapter-ooxml / compiler-svg`；所有包级白名单由 `scripts/ci-gates.mjs` 与 `.github/workflows/ci.yml` 强制门禁。
2. **双轨零 Python 统一运行时**：存量编辑走 `adapter-ooxml` 原生无损 DOM；从零生成与局部矢量合成默认走 `compiler-svg` 内的纯 TypeScript/WASM `NativeTsSvgCompiler`（187 预设形状、22 类 Classic/ChartEx 原生图表 + `.xlsx`、LaTeX/mhchem → OMML、原生 `<a:tbl>`、203 动画、48 转场、布尔路径与版面质量校验）；`PythonBridgeCompiler` 仅在显式指定 `backend: 'python-bridge'` 或 `REPPT_COMPILER_BACKEND=python-bridge` 时用于双引擎 Differential Gate 回归。
3. **默认 Worker + WASM 强隔离与温池复用**：`runDeckScriptSession` 默认通过 `env: {}` 隔离 `Worker` 线程运行 QuickJS-ng WASM，并通过 `SharedArrayBuffer` + `Atomics.wait` 同步桥接主线程 `ResourceBroker`、`TemplateRegistry` 与 `allocateId`；空闲 Worker 自动 `unref()` 复用以压低冷启动损耗，超时由主线程硬 `worker.terminate()` 兜底（可通过 `isolation: 'in-process'` 或 `REPPT_SANDBOX_ISOLATION=in-process` 显式回切主线程模式）。
4. **零 npm 直连 GitHub 多平台插件分发**：`packages/compiler-svg/src/paths.ts` 无任何本机硬编码路径，按「显式参数 → `REPPT_TEMPLATES_DIR` → 包内 `assets/templates` → 源码仓 `skills/re-ppt-master/templates` → `upstream`」顺序发现模板；根仓内置 Antigravity / `dsh` / Claude Code / Codex / Cursor 五平台插件清单，通过 `scripts/bootstrap-run.mjs` 在首次启动时自动执行 `pnpm install --frozen-lockfile && pnpm run build`（日志全部重定向至 `stderr` 保护 MCP `stdout`），无需 npm 发布即可直接从 GitHub 安装使用。
5. **新增文件归属原则**：新增模块或文件时必须按四层职责落入对应目录，禁止在仓库根目录或 `skills/re-ppt-master/scripts/` 堆砌业务逻辑；若新增顶层目录或跨包职责变更，需同步更新本文件。
