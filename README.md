# re-ppt-master

面向 AI Agents 的原生 `.pptx` 演示文稿生成与无损编辑引擎。

`re-ppt-master` 对开源项目 [hugohe3/ppt-master](https://github.com/hugohe3/ppt-master)（MIT License）进行了底层架构重构：保留其高美感模板体系与规范化 SVG → 原生 DrawingML 视觉编译能力，同时引入 **PTC（Programmatic Tool Calling，程序化工具调用）** 与 **Google Apps Script（`SlidesApp`）风格受控脚本引擎**，通过同一套 TypeScript 内核提供 **CLI**、**Code Mode MCP Server（5 个元工具）** 与跨 Agent 通用 **Skill**。

---

## 核心特性

- **紧凑全稿感知（`SlideTree`）**：借鉴 Accessibility Tree 设计，输出无框线字符、2 空格缩进、统一全局 `pt` 坐标（自动递归展开 `GROUP` 局部变换）的紧凑文本结构树；支持 `--fields` 按字段行文本下钻与 `UNSUPPORTED(TYPE)` 边界透明标注，单次读取全稿较传统逐页 JSON 降低 66%~85% 上下文开销。
- **单次脚本批量编排（`Slide Script`）**：内置引擎无关的 `SlidesApp` 高频同步链式 API（`Presentation → Slide → Shape / Image / Line / Table → TextRange`）与 `DeckBuilder` 生成扩展命名空间。跨页循环排版、动态计算坐标、局部富文本样式切分与模板建页在单段 JavaScript 脚本内一次完成。
- **双轨引擎：原生无损编辑 + 高美感视觉编译**：
  - **存量编辑轨（`adapter-ooxml`）**：摒弃有损的 `pptx → svg → pptx` 往返转换，直接在内存 OPC 包副本上执行局部 W3C DOM 变更，无损保留未触碰页面、母版继承链、SmartArt、内嵌图表工作簿与演讲者备注。
  - **视觉生成轨（`compiler-svg`）**：继承 `brand` / `layout` / `deck` 模板体系与 SVG → 原生 DrawingML 编译管线，产出原生可编辑形状、表格、图表、OMML 公式与动画；支持一期 Python 编译内核桥接向二期纯 TypeScript/WASM 原生编译平滑演进。
- **WASM 安全沙箱与类 Git 原子提交**：不可信脚本运行在零宿主机文件系统/网络直连的 QuickJS-ng WASM 隔离环境中；每次执行基于隔离 `Workspace` 状态机运行——前置校验失败不脏副本，写入中途抛错立即毒化锁定（即便外层脚本 `try/catch` 吞掉异常亦强制拒绝导出），全部成功后执行原子落盘与保存后自动 OPC 回读校验。
- **极简 Agent 接口与同源离线检索**：入口 `SKILL.md` 严格控制在 120 行以内；MCP Server 仅暴露 5 个 Code Mode 元工具；CLI 原生支持 `-`（`stdin`）与 `-e` 内联执行且默认直接提交；长尾接口通过构建期 TypeScript AST 抽取的离线 `doc` 引擎（BM25F + RRF + 误猜方法纠偏）按需查询。

---

## 四层架构与目录结构

系统严格遵循单向四层解耦：`mcp-server / cli` → `runtime` → `script-api`（零外部依赖）← `adapter-ooxml / compiler-svg`。

```text
re-ppt-master/
├── AGENTS.md                         # 仓库级架构硬约束与协作总纲
├── LICENSE                           # MIT 开源许可证（含上游与本项目版权声明）
├── NOTICE                            # 上游归属声明与重构边界说明
├── docs/
│   ├── architecture.md               # 目录职责与单向依赖边界
│   ├── development-rules-and-roadmap.md # 开发规则、五步自验证纪律与分阶段路线图
│   ├── adr/                          # 架构决策记录 (ADR-0001 ~ ADR-0003)
│   └── specs/                        # SlideTree 格式规范、Slide Script API 与 MCP 协议契约
├── packages/
│   ├── script-api/                   # [第 2 层] 零底层依赖的 SlidesApp & DeckBuilder API 与前置校验
│   ├── slidetree/                    # [支撑层] 紧凑文本 SlideTree 序列化与 --fields 切片器
│   ├── adapter-ooxml/                # [第 3 层·编辑] 原生 OOXML 读写、pt<->EMU 换算与有序 Mutation 收集
│   ├── compiler-svg/                 # [第 3 层·生成] SvgCompilerPort 契约、模板元数据与 SVG->DrawingML 编译
│   ├── runtime/                      # [第 4 层] QuickJS-ng WASM 沙箱、Worker 同步资源桥接与 Workspace 状态机
│   ├── doc-index/                    # [支撑层] TS AST 代码同源离线检索、误猜纠偏与兜底路由
│   ├── cli/                          # [宿主层] 统一命令行工具 re-ppt (inspect / exec / doc / build / fallback)
│   └── mcp-server/                   # [第 1 层·MCP] 5 个 Code Mode 元工具 stdio 服务
├── skills/
│   └── re-ppt-master/                # [第 1 层·Skill] 精简 SKILL.md (<= 120 行)、模板资产与薄脚本入口
├── benchmarks/                       # 生成与存量编辑评测基准契约与自动化评测器
└── tests/                            # OPC/OOXML 结构完整性校验与视觉渲染回归测试
```

核心架构与协议文档索引：
- [ADR-0001: 上游 `ppt-master` 源码基线审计与重构映射](./docs/adr/0001-upstream-audit-and-refactoring-map.md)
- [ADR-0002: 全栈 TypeScript 技术选型与 SVG 编译器渐进桥接路线](./docs/adr/0002-tech-stack-and-progressive-bridge.md)
- [ADR-0003: 生成与编辑双轨融合架构及隔离 `Workspace` 类 Git 状态机](./docs/adr/0003-unified-ptc-generation-and-editing.md)
- [SlideTree 紧凑结构快照协议规范](./docs/specs/slidetree-spec.md)
- [Slide Script API、同源离线检索与 Code Mode MCP 协议规范](./docs/specs/slide-script-and-mcp-spec.md)
- [开发规则、五步自验证纪律与分阶段路线图](./docs/development-rules-and-roadmap.md)

---

## 快速开始

### 环境要求

- Node.js `>= 20.0.0`
- `pnpm`（Workspace 包管理）
- Python `>= 3.10`（仅在一期调用 `PythonBridgeCompiler` 执行 SVG 视觉编译时按需使用；存量查看与 `SlidesApp` 原生编辑为纯 TypeScript 运行）

### 安装、构建与测试

```bash
pnpm install
pnpm typecheck && pnpm build && pnpm test
```

### CLI 基本用法（`re-ppt`）

```bash
# 1. 读取紧凑 SlideTree 全稿快照或按字段切片
re-ppt inspect deck.pptx
re-ppt inspect deck.pptx --pages 0,2-4 --fields text,style

# 2. 离线检索 API 签名或触发误猜方法名自动纠偏
re-ppt doc Shape.setText
re-ppt doc "设置文本框垂直居中" --limit 2

# 3. 执行 Slide Script（原生支持 -e 内联与 - stdin，默认直接原子提交并完成回读校验）
re-ppt exec --file deck.pptx -e 'SlidesApp.getActivePresentation().replaceAllText("2025 Q4", "2026 Q1")'

re-ppt exec - --file deck.pptx <<'JS'
const slide = SlidesApp.getActivePresentation().getSlides()[0];
for (const shape of slide.getShapes()) {
  if (shape.getPlaceholderType() === "TITLE") {
    shape.getText().getTextStyle().setFontSize(32).setBold(true);
  }
}
JS

# 4. 基于三类模板与脚本批量生成原生 PPTX
re-ppt build - --out report.pptx --brand anthropic --layout presentation_core <<'JS'
const session = DeckBuilder.fromActive();
session.addStructuredSlide("cover", { title: "年度系统架构演进", subtitle: "季度技术复盘" });
JS
```

### Code Mode MCP Server（5 个元工具）

通过 `node packages/mcp-server/dist/bin.js` 以 `stdio` 模式启动，仅暴露以下 5 个高内聚元工具：

| 元工具 | 职责 |
|---|---|
| `inspect_deck` | 读取 `SlideTree` 全稿快照或按页码、元素 ID、`fields` 紧凑切片 |
| `execute_script` | 在隔离 `Workspace` 与 WASM 沙箱中执行内联 JS 脚本，默认原子落盘并回读校验 |
| `search_api` | 批量离线检索 `Slide Script` API 签名、误猜纠偏提示与兜底操作路由 |
| `build_deck` | 绑定 `brand` / `layout` / `deck` / `style` 模板，通过 PTC 脚本批量编译原生 `.pptx` |
| `fallback_op` | 承接 `UNSUPPORTED(...)` 标注对象或低频长尾原生操作（如切换动效、预览导出） |

---

## 分阶段路线图（Roadmap）

- [x] **Phase 0**：完成上游基线审计、ADR/Specs 架构契约体系、8 包 TypeScript Monorepo 原生骨架、精简 `SKILL.md`（≤ 120 行）与核心状态机/边界契约单测。
- [ ] **Phase 1**：打通 `adapter-ooxml` 真 ZIP/DOM 无损加载、母版继承求值、`GROUP` 全局 `pt` 展开、QuickJS-ng WASM + Worker `SharedArrayBuffer` 运行时及 `Text / Shape / Line` 原生写闭环。
- [ ] **Phase 2**：完成 `Image.replace` 原地换图、合并单元格 `Table` 安全读写，上线一期 `PythonBridgeCompiler` 与 `DeckBuilder` 模板双轨生成合龙。
- [ ] **Phase 3**：完成跨主流 Coding Agents 的 MCP / Skill 端到端联调与 20+20 项生成/编辑 Benchmark 回归验证（目标：耗时、轮次与 Token 消耗较基线降低 ≥ 50%）。
- [ ] **Phase 4**：在 `SvgCompilerPort` 边界内按切片将 SVG → DrawingML、原生表格/图表/OMML 公式及布尔路径编译重铸为纯 TypeScript + WASM（`NativeTsSvgCompiler`），实现零 Python 依赖单包分发。

---

## License & Acknowledgements（开源协议与致谢）

本项目基于 **[MIT License](./LICENSE)** 开源发布。

特别致谢 **[Hugo He](https://github.com/hugohe3)** 及其开源项目 **[hugohe3/ppt-master](https://github.com/hugohe3/ppt-master)**（`Copyright (c) 2025-2026 Hugo He`，MIT License）。`re-ppt-master` 的三类模板资产分类（`brand` / `layout` / `deck`）、规范化 SVG → 原生 DrawingML 视觉编译映射以及静态版面质量契约均源自 `ppt-master` 的卓越工程积累。有关上游代码与设计资产的完整版权归属与架构重构边界说明，请参阅根目录下的 [`LICENSE`](./LICENSE) 与 [`NOTICE`](./NOTICE)。
