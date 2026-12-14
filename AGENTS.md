# re-ppt-master · Agent 工程指南

> **项目定位**：基于 **PTC（Programmatic Tool Calling）+ Slide Script（Google Apps Script `SlidesApp` 风格脚本引擎）** 架构，对 `https://github.com/hugohe3/ppt-master`（MIT License）最新源码进行底层重构，打造一个**适配主流 Agent 的通用 CLI / MCP / Skill**——同时实现 **ppt-master 级的顶级视觉质量** 与 **PTC 级的极速低 Token 执行**。

---

## 1. 核心参考与基线

- **架构规范与决策体系**：[`docs/adr/`](./docs/adr/)、[`docs/specs/`](./docs/specs/) 与 [`docs/development-rules-and-roadmap.md`](./docs/development-rules-and-roadmap.md)
- **开源许可与上游归属**：严格遵守 MIT License，完整保留上游 `Hugo He`（`hugohe3/ppt-master`）版权声明（见 [`LICENSE`](./LICENSE) 与 [`NOTICE`](./NOTICE)）
- **重构基线源码**：`upstream/ppt-master/`（`git clone https://github.com/hugohe3/ppt-master` 最新版，**只读参考，禁止直接在其上打补丁**）
- **文件夹架构索引**：[`docs/architecture.md`](./docs/architecture.md)（**按需读取**：仅在需要查看目录结构、新增文件确定归属路径或调整架构时读取并按需同步更新，**其余时间不要读取**以节省上下文）

### 为什么重构（吸收什么 vs 替换什么）

| 维度 | 保留 `ppt-master` 的核心优势（保质量） | 引入 PTC + Slide Script 底层架构（提速度） |
|---|---|---|
| **从零生成** | 三类模板体系（`brand` / `layout` / `deck`）、视觉设计规范、SVG → 原生 DrawingML 编译（可编辑形状/原生图表/表格/OMML 公式/动画） | 用 **PTC 批处理脚本 + 高层组件/布局 API** 替代逐页手写冗长 SVG 与多轮文件读写，合并校验与编译为单次执行 |
| **存量编辑** | 原生 `.pptx` 读写、母版/版式/主题色/动画语义认知 | 废弃 `pptx → svg → pptx` 损耗链路，改为 **SlideTree 快照 + GAS 风格 Slide Script** 直操原生 OOXML 隔离副本，一次提交 |
| **Agent 交互** | 清晰的任务路由（生成 / 美化 / 编辑 / 建模板） | 砍掉冗长 `references/` 全量注入，改为 **~100 行精简 `SKILL.md` + 代码同源离线 `doc` 检索**；默认直接提交（`--dry-run` 可选）；支持 `stdin` / `-e` 内联执行 |
| **输出格式** | 精准的元素级可编辑产物 | 面向 Agent 优化的紧凑文本 **SlideTree**（2 空格缩进、全局 `pt` 坐标、隐藏属性标记、`UNSUPPORTED(TYPE)` 标注），禁用框线字符与冗余 JSON |
| **交付形态** | 跨 Agent 通用 Skill 规范 | **CLI + 极简 MCP Server（3~5 个元工具）+ Skill** 三位一体，适配 Claude Code / Codex / Cursor / Antigravity / Windsurf |

---

## 2. 四层架构硬约束

所有核心代码必须严格遵守四层解耦，禁止跨层穿透：

1. **Agent 接口层（Skill + MCP）**
   - `SKILL.md` 严格控制在 **~120 行以内**，只放路由、高频配方与边界规则；长尾 API 统一通过离线 `doc` 命令按需检索。
   - MCP Server 遵循 Code Mode / Keynote MCP 范式，只暴露极简元工具（如 `inspect_deck`、`execute_script`、`search_api`、`build_deck`、`fallback_op`），**禁止退化为几十个细粒度原子工具**。
2. **Slide Script API 层（引擎无关）**
   - 借鉴 **Google Apps Script（`SlidesApp`）** 对象模型：`Presentation → Slide → Shape / Image / Line / Table → TextRange`，统一使用 `pt` 单位，隐藏 `<p:sp>`、EMU、主题色引用与母版继承。
   - 同步链式 API，内置前置参数校验（拦非法宽高/色值/已删除句柄访问）；**严禁依赖底层 OOXML/Python/Node 具体读写库**。
   - 高频扩展能力以显式命名空间挂载（如布局组件、原生图表、动画、品牌 Token），长尾能力在 SlideTree 标出 `UNSUPPORTED(...)` 并路由给兜底工具。
3. **文档适配与编译层（OOXML + SVG-DrawingML 双引擎）**
   - **原生编辑适配器**：将高层 API 调用翻译为有序 OOXML/DrawingML 变更（`pt → EMU`、富文本切分、关系表/媒体资源管理、母版继承解析）。
   - **高美感生成编译器**：重构吸收 `ppt-master` 的 `svg_to_pptx`、三类模板与质量校验，支持脚本直接调用布局/SVG 片段编译为原生 DrawingML，实现生成与编辑共用底层校验。
4. **宿主与受控运行时层（沙箱 + 原子提交）**
   - **安全隔离**：JS 脚本在受控沙箱（如 QuickJS-ng WASM / 隔离 Worker）运行，无宿主机文件系统与网络直连，资源读取走宿主白名单桥接。
   - **类 Git 原子提交**：每次执行先克隆隔离 `Workspace`；单步校验失败不污染副本，写入中途报错立即锁定作废并拒绝导出（即使用户脚本 `try/catch` 吞掉异常），全部成功才一次性落盘并自动回读校验。
   - **单次闭环**：默认直接保存 + 回读校验 + 返回精简摘要，禁止强加多轮 `--dry-run` / 独立 `diff` 往返。

---

## 3. 工程与协作规范

### 3.1 禁止事项（防“短视”与“偷懒”）
- **禁止**把旧的 `ppt-master` 逐页手工脚本逻辑原封不动搬进新架构。
- **禁止**为绕过构建/类型/打包报错堆砌临时胶水代码；先回到最小原生配置。
- **禁止**在默认输出中给 Agent 返回带框线符号（`├──`）或未压缩的大段 JSON；机器解析 JSON 仅在显式传 `--json` 时输出。
- **禁止**要求 Agent 先写临时 `.js` 文件再执行；CLI 与 MCP 必须原生支持 `stdin`（`-`）和内联脚本（`-e`）。
- **禁止**未经实测就宣称完成；所有性能与质量声明必须附带 Benchmark 证据。

### 3.2 四步研发闭环
1. **理解**：修改或重构任何 `ppt-master` 模块前，先梳理其输入/输出契约与 OOXML 边界，沉淀到 `docs/adr/` 或 `docs/specs/`。
2. **拆解**：按垂直能力切片（如 `SlideTree` → `Text/Shape` → `Image/Table` → `Template/SVG Compiler` → `MCP/Skill`），每片独立可测。
3. **自验证 Loop**：每个切片必须跑通：
   - 单元测试（TDD：API 契约 + 异常/回滚边界）
   - OOXML 结构与保存重开完整性校验（无损坏 XML、关系 ID 完整）
   - 真实客户端/渲染校验（LibreOffice / Keynote / PowerPoint 无弹窗、无排版错位）
   - Benchmark 回归（对比 `upstream/ppt-master` 基线的**耗时、Token、轮次、视觉质量分**）
4. **提审**：提交前对照本文件检查：是否跨层耦合、是否引入多余往返、是否新增了不必要的上下文开销。

---

## 4. 核心验收指标

- **速度**：同等生成/编辑任务下，相对 `upstream/ppt-master` 端到端耗时降低 **≥ 50%**，对话往返轮次与 Token 消耗降低 **≥ 50%**。
- **质量**：生成产物视觉美感与原生可编辑性（形状、文字、表格、原生图表、公式、动画）**不低于** `upstream/ppt-master`；存量 `.pptx` 编辑做到**原生无损保真**（不丢失母版、SmartArt、备注、未触碰页面）。
- **兼容性**：同一套 Core Engine 同时支持 **CLI**、**MCP Server（stdio）** 与主流 Agent **Skill（`SKILL.md`）**，零手工配置即可开箱使用。
