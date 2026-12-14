# ADR-0002: 全栈 TypeScript 技术选型、QuickJS-ng 受控运行时与 SVG 编译器渐进桥接路线

- **状态**：已采纳（Accepted）
- **日期**：2026-12-14
- **关联文档**：`AGENTS.md`、`docs/architecture.md`、`docs/adr/0001-upstream-audit-and-refactoring-map.md`、`docs/adr/0003-unified-ptc-generation-and-editing.md`

---

## 1. 背景与问题陈述（Context）

`re-ppt-master` 的核心工程目标是将 **PTC（Programmatic Tool Calling，程序化工具调用）+ Slide Script 极速执行范式** 与 **`upstream/ppt-master` 的顶级视觉生成上限（规范化 SVG → 原生 DrawingML）** 合二为一，交付一套跨主流 Agent（Claude Code、Codex、Cursor、Antigravity、Windsurf）零配置开箱即用的 **CLI + stdio MCP Server + Skill** 引擎。

在确定底层技术栈时，我们面临四个相互关联的架构约束：

1. **生态分发与多入口同构性**：MCP Server（`@modelcontextprotocol/sdk`）、构建期 TypeScript AST 同源接口索引抽取（`doc-index`）、轻量 WASM JS 沙箱托管以及跨平台 `npx` 分发，均天然以 Node.js / TypeScript 生态为第一公民；而上游 `upstream/ppt-master/skills/ppt-master/scripts/` 全部基于 Python 3 及多个含原生 C 扩展的第三方包（`python-pptx`、`XlsxWriter`、`skia-pathops`、`uharfbuzz`、`Pillow`）。
2. **不可信 AI 脚本的安全隔离与同步语义**：Agent 编写的 JS 脚本属于不可信输入，必须阻断宿主机文件系统、环境变量凭据与任意网络逃逸；同时 Google Apps Script（`SlidesApp`）规范是**全同步链式调用**（如 `image.replace(source, true)`），不能强迫模型编写易遗漏的 `async/await`。
3. **存量 `.pptx` 的原生无损读写**：`.pptx` 本质是遵循 OPC（Open Packaging Conventions）规范的 ZIP 容器，内含几十至上百个相互引用的 XML 与二进制部件。任何全量反序列化再重生成的库都会破坏未触碰页面的 SmartArt、母版继承链、嵌入工作簿、命名空间前缀与属性顺序，导致 PowerPoint 弹出“文件需要修复”警告。
4. **视觉编译器的质量保底与演进节奏**：`upstream/ppt-master` 的 `svg_to_pptx` 与 `svg_quality` 积累了极其精细的 DrawingML 映射（文本基线补偿、原生图表 + 内嵌 `.xlsx`、LaTeX → OMML 公式、布尔形状合并、字形轮廓、动效时间轴）。若第一天强行从零重写全部编译器，工期长且极易损失视觉还原精度；若永远停留在 Python 脚本拼凑，又无法消除环境安装门槛与进程间序列化损耗。

---

## 2. 核心架构决策（Decision）

### 2.1 主干技术栈：全栈 TypeScript Monorepo（`pnpm` workspace）与最小原生构建

- **运行时与语言基线**：**Node.js ≥ 20 LTS + TypeScript 5.x（Strict Mode，ESM 优先）**，采用原生 `pnpm` workspace 管理 `packages/*` 下的 8 个核心包（统一命名空间 `@re-ppt-master/<name>`）。
- **最小原生工具链（防“短视”胶水代码铁律）**：
  - 类型检查与跨包依赖编译：原生 `tsc -b`（TypeScript Project References + 根目录 `tsconfig.base.json`）；
  - 产物打包：仅在 `cli` / `mcp-server` 入口按需使用极简原生 ESM 构建（如 `tsup` / 原生 `esbuild` `splitting: true` 或纯 `tsc` 编译输出），**严禁引入自定义 Rspack 预构建、AST 魔改插件或运行时路径胶水代码**；
  - 单元与契约测试：原生 `vitest`。
- **四层单向依赖分工**：
  - **纯 TypeScript 一步到位实现**：第 1 层（`@re-ppt-master/mcp-server`）、宿主 CLI（`@re-ppt-master/cli`）、第 4 层（`@re-ppt-master/runtime`）、第 2 层（`@re-ppt-master/script-api`，**零外部依赖、零 Node `fs`/OOXML 库依赖**）、结构快照（`@re-ppt-master/slidetree`）、同源文档检索（`@re-ppt-master/doc-index`）以及第 3 层编辑引擎（`@re-ppt-master/adapter-ooxml`）。
  - **渐进双期实现**：第 3 层生成引擎（`@re-ppt-master/compiler-svg`）通过统一的 `SvgCompilerPort` 抽象接口隔离，**一期采用受控 Python 子进程桥接上游编译内核，二期按模块纯 TS 重铸实现零 Python 依赖分发**。

### 2.2 受控沙箱选型：QuickJS-ng WASM（弃用 `node:vm` 与原生 C++ `isolated-vm`）

我们对三种 JS 沙箱方案进行了对比评估：

| 评估维度 | `node:vm` | `isolated-vm`（V8 Isolate C++ Addon） | **QuickJS-ng WASM（`quickjs-emscripten`）**（选定） |
|---|---|---|---|
| **安全隔离边界** | **不合格**：与宿主共享 V8 实例，极易沿原型链、构造器或异常对象逃逸获取 `process`/`fs` | 强（独立 V8 Isolate） | **极强**：独立 WASM 线性内存，默认无任何 `fs`/`net`/`process` 系统调用能力 |
| **跨平台分发成本** | 零依赖 | **高**：依赖 `node-gyp` 本地 C++ 编译，与 Node ABI 版本强绑定，升级 Node 即崩 | **零原生编译依赖**：WASM 字节码可直接内联打包，跨 macOS/Linux/Windows/云端一致运行 |
| **资源管控与生命周期** | 仅支持粗粒度超时，内存无法硬隔离 | 支持内存上限与超时 | **精细可控**：支持 `setMemoryLimit`（默认 `64 MB`）、`setMaxStackSize`、指令周期中断回调 `setInterruptHandler`，每次执行新建 `QuickJSContext` 并在 `finally` 中 `dispose()` 即毁 |
| **JS 标准支持** | 跟随宿主 V8 | 跟随宿主 V8 | 基于活跃维护的 `quickjs-ng` 分支，原生支持 ES2023 语法 |

**沙箱对象暴露契约**：
- 真实 OOXML DOM 文档与宿主机文件句柄**绝不进入 WASM 内存**；
- 沙箱全局仅注入受控句柄代理：`SlidesApp`、显式生成扩展命名空间（`DeckBuilder`、`TemplateRegistry`）以及捕获缓冲版 `console`（`log`/`warn`/`error` 输出限长截断，不污染 stdio MCP 协议流）；
- 宿主捕获沙箱抛出的异常后，剥离宿主机内部堆栈路径，仅将沙箱内脚本行号、违规 API 签名与修复建议（关联 `doc-index` 纠偏提示）脱敏抛回 Agent。

### 2.3 同步执行与资源白名单通道：Worker 线程 + `SharedArrayBuffer` / `Atomics.wait`

为了保持 Google Apps Script 的全同步链式编程体验，同时允许沙箱按需安全读取外部图片字节、模板资产或触发 SVG 片段编译，`@re-ppt-master/runtime` 采用 **隔离 Worker 线程 + 共享内存同步阻塞桥接**：

```mermaid
sequenceDiagram
    participant Host as "Main Thread (Runtime + ResourceBroker)"
    participant SAB as "SharedArrayBuffer (Ctrl Int32 + Data Uint8)"
    participant Worker as "Isolated Worker Thread (env: {})"
    participant QJS as "QuickJS-ng WASM Context"

    Host->>Worker: spawn Worker (清空 process.env, 启动硬超时看门狗)
    Worker->>QJS: 初始化独立 QuickJSContext 并注入 SlidesApp Proxy
    QJS->>Worker: 同步调用 image.replace("assets/hero.png", true)
    Worker->>SAB: 写入请求头并置 ctrl[0] = STATE_PENDING (1)
    Worker->>Host: port.postMessage({ op: "READ_RESOURCE", path: "assets/hero.png" })
    Worker->>SAB: Atomics.wait(ctrl, 0, STATE_PENDING, timeoutMs) 同步挂起
    Host->>Host: ResourceBroker 校验白名单路径、防 .. 穿越、校验 MIME 与体积上限
    Host->>SAB: 写入资源字节/分块句柄，Atomics.store(ctrl, 0, STATE_OK)
    Host->>SAB: Atomics.notify(ctrl, 0, 1) 唤醒 Worker
    SAB-->>Worker: 解除阻塞并读取响应载荷
    Worker-->>QJS: 同步返回资源句柄并记入 Workspace Mutation
    QJS-->>Worker: 脚本全部执行完毕
    Worker-->>Host: 返回序列化变更集或锁定状态，销毁 QuickJSContext
```

**三重安全兜底**：
1. **凭据零暴露**：创建 `node:worker_threads` `Worker` 时显式传入 `env: {}`，彻底隔离宿主机环境变量中的各类 LLM API Key 与云端凭据。
2. **硬超时强杀**：除 QuickJS 指令中断回调外，主线程持有看门狗定时器（默认 `10,000 ms`，可通过 `--timeout` 配置），一旦出现极端阻塞直接调用 `await worker.terminate()` 并将 `Workspace` 标记为作废。
3. **严格白名单 `ResourceBroker`**：沙箱脚本请求任何文件路径时，均由主线程 `ResourceBroker` 统一执行 `fs.realpath` 规范化，仅放行：**当前目标 `.pptx` 所在受控工作区目录**、**显式 `--allow-dir` 授权目录**以及**内置只读 `skills/re-ppt-master/templates/` 资产目录**；拒绝一切符号链接逃逸、`..` 目录穿越及未授权内网 URL（防 SSRF）。

### 2.4 原生 OOXML 无损处理选型（`@re-ppt-master/adapter-ooxml`）

针对存量 `.pptx` 无损编辑，我们在 TypeScript 生态中做出如下分层选型：

| 子职责 | 否决方案及原因 | **选定方案及工程依据** |
|---|---|---|
| **OPC / ZIP 容器层** | 全量解压到磁盘临时目录（多轮磁盘 I/O 慢、崩溃易留垃圾文件） | **`fflate`（或 `jszip`）内存按需懒解压**：加载 `.pptx` 时仅索引 ZIP Central Directory；**未被修改的部件（未触碰的 `slideN.xml`、`ppt/diagrams/*` SmartArt、`ppt/embeddings/*.xlsx`、`ppt/media/*`、嵌入字体与二进制流）字节级原样直通重打包**，实现物理级零损耗。 |
| **XML 解析与序列化层** | `pptxgenjs`（仅支持单向生成，不支持解析编辑存量文件）；`fast-xml-parser` JS 对象树往返（JSON 化再转回 XML 易打乱属性顺序、丢失未知扩展命名空间前缀如 `p14:`/`a16:`/`asvg:` 及混合文本空白） | **`@xmldom/xmldom`（标准 W3C DOM Level 2 + Namespaces）**：将命中的目标 XML 解析为精确保留命名空间声明、兄弟顺序与未知标签的 W3C `Document` DOM 树；`Mutation` 只对目标 `<p:sp>` / `<p:pic>` / `<a:tbl>` 子树做原地节点增删改，未触碰的兄弟 `<p:graphicFrame>`（如图表、SmartArt）及扩展列表 `<p:extLst>` 原封不动序列化写回。 |
| **单位与关系完整性** | 浮点 `pt` 中途截断导致累积误差；手工拼接 `rId` 字符串导致 ID 冲突 | **整数 EMU 运算（`1 pt = 12,700 EMU`，`Math.round(pt * 12700)`）** + 集中式 `OpcRelationshipManager`（统一分配页内唯一 `rId<N>` 与文档级单调递增 `<p:cNvPr id>`，自动同步 `[Content_Types].xml`，删除元素时按引用计数清理孤儿关系）。 |

### 2.5 `@re-ppt-master/compiler-svg` 双期渐进路线：`SvgCompilerPort` 契约

为了第一天就 100% 保留 `upstream/ppt-master` 的视觉设计水准与原生对象能力，同时锁定未来零 Python 依赖的目标形态，我们在 `@re-ppt-master/compiler-svg` 中定义引擎无关的编译端口 `SvgCompilerPort`：

```typescript
export interface SvgCompilerPort {
  /** 执行项目规范化 SVG 静态质量契约检查（对应 svg_quality） */
  validateSvg(input: SvgValidateRequest): Promise<SvgQualityReport>;

  /** 将单页或多页规范化 SVG + 模板上下文编译为原生 OOXML 幻灯片部件集 */
  compileSlides(input: SvgCompileSlidesRequest): Promise<CompiledOoxmlPayload>;

  /** 将局部 SVG 片段编译为可注入既有 Slide 的原生 DrawingML 节点与关联媒体/关系载荷 */
  compileFragment(input: SvgCompileFragmentRequest): Promise<CompiledFragmentPayload>;
}
```

#### 一期（Phase 1 ~ Phase 2）：`PythonBridgeCompiler` 受控子进程协议桥接
- **桥接机制与只读字节码防护红线**：
  - 在主线程受控托管下（沙箱绝不直连子进程），通过 `child_process.spawn(pythonBin, ["-B", ...], { shell: false, env: { ...sanitizedEnv, PYTHONDONTWRITEBYTECODE: "1" } })` 调用只读基线 `upstream/ppt-master/skills/ppt-master/scripts/` 的核心确定性模块；
  - **上游完整性守卫兼容（对齐 `ADR-0001` 实测发现）**：上游 `scripts/attribution_guard.py` 会在 `svg_to_pptx.py`、`svg_quality_checker.py` 等入口启动时强校验 `upstream/ppt-master/skills/ppt-master/` 的文件与脚本 AST 完整性（违者 `SystemExit(78)`）。因此桥接层**必须强制开启 `-B` / `PYTHONDONTWRITEBYTECODE=1` 阻止在只读基线内生成 `__pycache__`，且所有输入 `svg_output/` 组装与输出 `.pptx` 接收均在宿主机 `os.tmpdir()` 隔离事务目录中完成**，确保 `upstream/ppt-master` 永远 100% 干净只读，同时完整保留上游 MIT 版权声明；
  - **许可证洁净边界**：一期桥接严格限定在 MIT/BSD/Apache-2.0 许可的编译与校验内核，**绝不调用或依赖** `scripts/source_to_md/pdf_to_md.py`（上游唯一引入 `AGPL-3.0` `PyMuPDF` 的外围脚本）。
- **桥接的核心确定性模块清单**：
  1. **静态质量门禁**：桥接 `svg_quality_checker.py`（底层 `svg_quality/checker.py` 的 `SVGQualityChecker`、`svg_quality/svg_contracts.py`、`svg_quality/slot_capacity.py` 及 `text_measure.py`），在提交前拦截非法标签、越界槽位与排版碰撞；
  2. **SVG → DrawingML 矢量、187 种预设形状与排版内核**：桥接 `svg_to_pptx.py`、`svg_to_pptx/drawingml/`（`converter.py`、`elements.py`、`paths.py`、`styles.py`、`text_baseline.py`、`text_properties.py`、`theme_colors.py`、`theme_fonts.py`）、`pptx_shapes/`（187 种 Office 预设几何形状定义）及 `pptx_gradients.py`、`pptx_effects.py`；
  3. **高阶原生对象与动效**：桥接 `svg_to_pptx/native_objects/` 下的 22 种 Classic/ChartEx 原生图表（`chart_xml.py`、`chartex.py`、`workbook.py` 依赖 `XlsxWriter`）、原生语义表格（`table.py`）、纯离线 LaTeX/mhchem → OMML 公式（`formula_compiler.py`、`formula_omml.py`、`inline_formula.py`）、6 种布尔路径运算（`svg_to_pptx/shape_boolean.py` 依赖 `skia-pathops`）、字形轮廓（`svg_to_pptx/text_outline.py` 依赖 `uharfbuzz`）以及 203 种对象动画与 48 种切换（`pptx_animations.py`、`pptx_transitions.py`）。
- **相对上游工作流的质变提速**：彻底**废弃**上游要求 Agent 逐页调写文件工具落盘 `svg_output/P01.svg ... P20.svg`、多轮串行执行 `project_manager.py` → `svg_quality_checker.py` → `finalize_svg.py` → `svg_to_pptx.py` 的高延迟链路。Agent 在一次 PTC 脚本执行中用 JS 循环批量生成全部页面或模板槽位数据，宿主在单次原子提交流程内合并完成质量预检与批量编译，进程启动次数从 $O(N)$ 降至 $O(1)$。

#### 二期（Phase 3 ~ Phase 4）：`NativeTsSvgCompiler` 纯 TS 重铸与平滑切换
依托 `SvgCompilerPort` 边界，按依赖复杂度分四批将 Python 内核重铸为纯 TypeScript + 轻量 WASM，上层 `script-api`、`runtime`、`mcp-server` 与测试用例**零代码改动**：

| 重铸批次 | 对应 `upstream/ppt-master` 源模块 | 纯 TS / WASM 目标技术方案 |
|---|---|---|
| **Batch 1：预处理与质量校验** | `svg_quality/*`、`svg_to_pptx/tspan_flattener.py`、`use_expander.py`、`canvas_contract.py` | 纯 TypeScript + `@xmldom/xmldom` AST 规则引擎 |
| **Batch 2：核心 DrawingML 编译器** | `svg_to_pptx/drawingml/*`、`geometry_properties.py`、`pptx_gradients.py`、`pptx_effects.py` | 纯 TypeScript SVG Path 解析器 → `<a:prstGeom>` / `<a:custGeom>`、基线对齐算法与渐变/阴影 XML 生成器 |
| **Batch 3：原生表格/图表/公式/动效** | `svg_to_pptx/native_objects/{table,chart_*,workbook,formula_*}`、`pptx_animations.py`、`pptx_transitions.py` | 纯 TS `<a:tbl>` / `<c:chartSpace>` 生成器 + 极简纯 TS OOXML `.xlsx` 打包器 + 纯 TS LaTeX→OMML 编译器 |
| **Batch 4：高阶布尔几何与字形塑造** | `svg_to_pptx/shape_boolean.py`（`skia-pathops`）、`svg_to_pptx/text_outline.py`（`uharfbuzz`） | 按需懒加载 WASM 模块（`pathkit-wasm` / `harfbuzzjs`），零本机 C/Python 依赖 |

**双引擎等价切换门禁（Differential Gate）**：在二期切换默认编译器前，CI 必须针对全量模板库（`brands/`、`layouts/`、`decks/`、`charts/`、`tables/`）同时运行 `PythonBridgeCompiler` 与 `NativeTsSvgCompiler`，要求：
1. OPC 包完整性与 XML Schema 100% 通过；
2. 关键 DrawingML 节点类型（可编辑 `<p:sp>`、`<a:tbl>`、`<c:chart>`、`<m:oMath>`）不降级为静态位图；
3. LibreOffice / Keynote 渲染页面结构相似度 **SSIM ≥ 0.99**。

---

## 3. 决策影响与风险缓解（Consequences）

### 正向收益
- **零上下文膨胀与极速响应**：纯 TS 内核启动耗时 < 50ms，配合 QuickJS-ng WASM 内存级执行与单次提交协议，彻底消除传统多轮 CLI / MCP 往返开销。
- **架构严格正交**：`@re-ppt-master/script-api` 零外部依赖，`@re-ppt-master/adapter-ooxml` 专注原生无损 DOM 变更，`@re-ppt-master/compiler-svg` 专注高视觉生成，职责边界清晰且可独立单测。
- **平滑演进无断档**：一期零妥协继承 `ppt-master` 全部视觉能力，二期在不破坏任何上层契约的前提下平滑卸载 Python 运行时依赖。

### 风险与缓解措施
- **一期 Python 环境可用性风险**：用户机器可能未安装 Python 3 或缺少 `skia-pathops` / `uharfbuzz` 等可选 C 扩展。
  - **缓解**：存量 PPT 查看（`inspect_deck`）与原生无损编辑（`execute_script` 标准 `SlidesApp` 路径）**一期即 100% 纯 TypeScript 运行，完全不依赖 Python**！仅当调用 `build_deck` 或 `insertSvgFragment` 触发 `PythonBridgeCompiler` 时才按需探测 Python 环境；若缺失可选扩展，返回精准依赖诊断（区分核心编译依赖与布尔合并/字形轮廓可选依赖），不阻塞核心编辑主链路。
- **`SharedArrayBuffer` 跨线程死锁或大文件溢出风险**：
  - **缓解**：`Atomics.wait` 强制传入超时毫秒数，主线程同时设有硬 `worker.terminate()` 兜底；大于共享内存单帧窗口（如 `4 MB`）的媒体资源仅在 `SharedArrayBuffer` 中传递主线程托管的 `ResourceHandleId`，实际二进制字节直接在主线程 `adapter-ooxml` 写入 ZIP 副本，避免大体积字节流无谓进出 WASM 线性内存。
