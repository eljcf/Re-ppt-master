# 项目文件夹架构规划

> **说明**：本文件定义 `re-ppt-master` 的目录结构、模块职责与依赖边界。推荐采用 **TypeScript + `pnpm` workspace** 统一内核与 CLI/MCP，初期可通过适配桥复用 `ppt-master` 的 Python 视觉编译器，再逐步下沉提速。

---

## 1. 目录树

```text
re-ppt-master/
├── AGENTS.md                         # Agent 工程总纲与硬约束
├── package.json / pnpm-workspace.yaml
├── docs/
│   ├── architecture.md               # 本文件：项目文件夹架构与依赖规范
│   ├── development-rules-and-roadmap.md # 开发规则、五步自验证纪律与分阶段重构路线图
│   ├── adr/                          # 架构决策记录（技术选型、OOXML 边界、SVG 编译策略等）
│   └── specs/                        # SlideTree 格式规范、GAS API 契约、MCP 元工具定义
│
├── upstream/
│   └── ppt-master/                   # git clone 的 hugohe3/ppt-master 最新版（只读基线，禁止直接修改）
│
├── packages/                         # 核心四层引擎（严格单向依赖）
│   ├── script-api/                   # 【第 2 层】引擎无关的 GAS 风格 Slide Script API（SlidesApp / pt 单位 / 前置校验）
│   ├── slidetree/                    # 紧凑结构树生成器（全局 pt 坐标、2 空格缩进、按字段切片、UNSUPPORTED 标注）
│   ├── adapter-ooxml/                # 【第 3 层·编辑引擎】原生 .pptx/OOXML 读写、pt→EMU、母版继承、Mutation 收集
│   ├── compiler-svg/                 # 【第 3 层·生成引擎】重构 ppt-master 的 SVG→DrawingML 编译、原生图表/表格/公式/动画、质量校验
│   ├── runtime/                      # 【第 4 层】QuickJS-ng WASM 沙箱、Worker 同步桥接、隔离 Workspace + 类 Git 原子提交
│   ├── doc-index/                    # 代码同源的 AST 扫描器 + 离线 API 检索（BM25F + 误猜纠偏 + 兜底路由）
│   ├── cli/                          # 统一宿主 CLI（inspect / exec 支持 stdin 与 -e / doc / build / fallback）
│   └── mcp-server/                   # 【第 1 层·MCP】3~5 个 Code Mode 元工具（薄封装 CLI/Runtime，stdio 启动）
│
├── skills/
│   └── re-ppt-master/                # 【第 1 层·Skill】对外发布的跨 Agent 通用 Skill 包
│       ├── SKILL.md                  # 精简入口手册（严格 ≤ 120 行，含任务路由与高频配方）
│       ├── templates/                # 继承 ppt-master 三类模板体系（brand / layout / deck）
│       └── scripts/                  # 极薄入口脚本（直接调用 packages/cli，不堆业务逻辑）
│
├── benchmarks/                       # 评测与自验证闭环（生成与存量编辑标准评测集）
│   ├── fixtures/                     # 标准测试 .pptx 与源文档（PDF/MD）
│   ├── tasks/                        # 生成 + 编辑评测集（耗时、Token、轮次、通过率、视觉分）
│   └── runner/                       # 自动化对比脚本（re-ppt-master vs upstream/ppt-master）
│
└── tests/
    ├── ooxml-integrity/              # 保存重开校验、XML Schema 与关系完整性测试
    └── visual-e2e/                   # LibreOffice / Keynote 渲染与端到端回归
```

---

## 2. 关键架构设计点

1. **依赖方向严格单向**：`mcp-server / cli` → `runtime` → `script-api`（零底层依赖）← `adapter-ooxml / compiler-svg`。任何底层引擎替换不得破坏上层 API 与单元测试。
2. **生成与编辑分轨、宿主与校验统一**：存量编辑走 `adapter-ooxml` 保证原生无损；高美感从零生成走 `compiler-svg` + `templates/` 保留 `ppt-master` 视觉上限；两者共享同一套 `runtime` 沙箱、原子提交与 `SlideTree` 检查。
3. **`upstream/ppt-master/` 只读隔离**：方便随时 `git pull` 同步上游新模板与动画能力，同时用 `benchmarks/` 直接量化重构后的提速与降 Token 收益。
4. **新增文件归属原则**：新增模块或文件时必须按四层职责落入对应目录，禁止在仓库根目录或 `skills/re-ppt-master/scripts/` 堆砌业务逻辑；若新增顶层目录或跨包职责变更，需同步更新本文件。
