# ADR-0003: 从零生成与存量编辑的 PTC 双轨融合架构及隔离 Workspace 类 Git 原子状态机

- **状态**：已采纳（Accepted）
- **日期**：2026-12-14
- **关联文档**：`AGENTS.md`、`docs/adr/0002-tech-stack-and-progressive-bridge.md`、`docs/specs/slidetree-spec.md`、`docs/specs/slide-script-and-mcp-spec.md`

---

## 1. 背景与痛点剖析（Context）

演示文稿 Agent 的真实需求横跨**从零生成（Generate）**、**整页视觉重排（Beautify）**与**存量局部编辑（Edit Native）**三大场景。在既有开源与商业方案中，生成与编辑往往处于割裂或失衡状态：

1. **上游 `upstream/ppt-master` 的痛点（高视觉质量，但交互重、编辑链路有损）**：
   - **生成侧多轮 I/O 膨胀**：Agent 需要加载大量 `references/*.md` 规范，逐页调用写文件工具生成 `svg_output/P01.svg ... Pn.svg`，再分多轮命令串行调用 `svg_quality_checker.py`、`finalize_svg.py` 与 `svg_to_pptx.py`。生成一套 15 页演示文稿往往伴随数十次工具往返与海量重复 Cached Input Token。
   - **存量编辑侧 `pptx → svg → pptx` 语义损耗与复杂度过高**：上游 `edit-native-pptx` 工作流通过 `pptx_to_svg.py --roundtrip` 与 `authoring_roundtrip.py` 将 `.pptx` 拆为扁平 `authoring-svg-flat/`，改完再由 `svg_to_pptx.py --roundtrip` 导回。平面 SVG 天然难以无损表达母版多层样式继承、SmartArt（`ppt/diagrams/*`）、复杂动画触发链、嵌入音视频以及跨元素动态排版联动；做一次“把 20 页所有副标题字号调大并重算卡片间距”的简单批量编辑，反向转 SVG 再导回的代价极高且易退化原生语义。
2. **纯细粒度 MCP 原子工具或裸 `python-pptx` 的痛点（保真但碎裂，或抽象过低）**：
   - 暴露几十个 MCP 原子工具迫使 Agent 陷入“创建对象 → 等服务端返回随机 ID → 再发下一轮 JSON 调样式”的接力循环；
   - 裸写 `python-pptx` 缺乏复制幻灯片、原地换图、富文本局部区间切片等高层抽象，极易诱发模型直接操作 `._element` XML 与 `EMU` 底层单位，重试率高且没有事务回滚保护。

我们需要一套统一架构：**对 Agent 只暴露唯一的 PTC 脚本执行心智与统一的 `pt` 坐标系**，在底层让原生编辑引擎与 SVG 视觉编译引擎各司其职、无缝合流，并由同一个隔离 `Workspace` 保证绝对的事务原子性。

---

## 2. 决策一：同一 PTC Runtime 内的生成与编辑双轨融合

### 2.1 双轨融合整体拓扑

无论是打开存量 `.pptx` 做精细修改，还是从零构建整套高颜值演示文稿，全部统一进入 **`@re-ppt-master/runtime`（QuickJS-ng WASM 沙箱 + 隔离 `Workspace`）**：

```mermaid
flowchart TD
    Agent["Agent (CLI stdin/-e 或 MCP execute_script / build_deck)"]
    Sandbox["QuickJS-ng WASM 沙箱 (单次同步 JS 脚本执行)"]

    subgraph API["第 2 层: @re-ppt-master/script-api (统一 pt 单位 / 零底层依赖)"]
        GAS["标准编辑接口: SlidesApp / Presentation / Slide / Shape / Image / Line / Table / TextRange"]
        EXT["显式生成扩展命名空间: DeckBuilder / TemplateRegistry / slide.insertSvgFragment()"]
    end

    subgraph ENGINES["第 3 层: 双引擎文档适配与编译"]
        OOXML["轨道 A · 原生无损编辑引擎 (@re-ppt-master/adapter-ooxml)<br/>W3C DOM 局部变更 / 母版继承解析 / OpcRelationshipManager"]
        SVG["轨道 B · 高美感视觉编译引擎 (@re-ppt-master/compiler-svg)<br/>三类+Style模板 (brand/layout/deck/style) + svg_quality + SVG->DrawingML"]
    end

    subgraph HOST["第 4 层: @re-ppt-master/runtime (隔离 Workspace 类 Git 状态机)"]
        WS["隔离内存 Workspace (OPC ZIP 副本 + 有序 Mutation 日志 + 毒化锁检测)"]
        VERIFY["POSIX 原子落盘 + 保存后自动回读校验 (OPC Rels / XML Schema / SlideTree 核验)"]
    end

    Agent --> Sandbox
    Sandbox --> GAS
    Sandbox --> EXT
    GAS -->|"HostMutationPort"| OOXML
    EXT -->|"SvgCompilerPort"| SVG
    OOXML -->|"增量 DOM / Rels Mutation"| WS
    SVG -->|"编译产出原生 DrawingML (<p:sp>/<a:tbl>/<c:chart>/<m:oMath>) 合入包副本"| WS
    WS -->|"校验 state !== LOCKED_ABORTED"| VERIFY
    VERIFY -->|"单次返回紧凑变更摘要"| Agent
```

### 2.2 度量衡大一统：`pt` ↔ `svg_px` ↔ `EMU` 精确零误差恒等式

双轨之所以能在同一画布上无缝混排，核心在于建立了**零浮点舍入损耗的整数换算体系**：

- **公开脚本与 `SlideTree` 唯一标准单位**：**`pt`（Point，$1\text{ inch} = 72\text{ pt}$）**；
- **OOXML 底层存储单位**：**`EMU`（English Metric Unit，$1\text{ inch} = 914,400\text{ EMU}$）**；
- **`ppt-master` 规范化 SVG `viewBox` 单位**：**`svg_px`（96 DPI CSS Pixel，$1\text{ inch} = 96\text{ px}$）**。

三者存在严格的精确整数比例关系：

$$1\text{ pt} = 12,700\text{ EMU}, \qquad 1\text{ svg\_px} = 9,525\text{ EMU} = 0.75\text{ pt}, \qquad 3\text{ pt} = 4\text{ svg\_px} = 38,100\text{ EMU}$$

以最常用的 16:9 标准宽屏画布（`ppt169`）为例：
- 在 `SlideTree` 与 `SlidesApp` 中：`960 × 540 pt`；
- 在 `ppt-master` 模板与 SVG `viewBox` 中：`0 0 1280 720`（`1280 × 720 svg_px`）；
- 在底层 `ppt/presentation.xml` `<p:sldSz>` 中：`cx="12192000" cy="6858000"`（`EMU`）。
三者在数学上 **100% 精确相等**（$960 \times 12,700 = 1280 \times 9,525 = 12,192,000$），跨轨插入组件时不会产生哪怕 `1 EMU` 的对齐偏移。

### 2.3 两轨职责边界与混合编排能力

| 维度 | 轨道 A：存量原生无损编辑轨（`SlidesApp` → `adapter-ooxml`） | 轨道 B：高美感生成与局部编译轨（`DeckBuilder` / `insertSvgFragment` → `compiler-svg`） |
|---|---|---|
| **核心适用任务** | 存量 `.pptx` 改字、局部富文本调样式、批量坐标对齐、列表设预设、`image.replace` 原地换图、表格增删改、幻灯片复制/重排/删页、演讲者备注更新 | 从零生成整套 PPT、`beautify-pptx` 1:1 保留文案重做排版、套用企业 `brand`/`layout`/`deck` 模板、在单页注入复杂矢量图表/图示/OMML 公式 |
| **底层执行机制** | **严禁经过 SVG 转换**；直接在内存 OPC 副本上对命中的 `slideN.xml` 执行局部 W3C DOM 节点修改，未触碰元素与页面字节级直通 | 脚本用循环/模板槽位填充或拼装规范化 SVG，一次性经 `svg_quality` 预检后编译为原生 DrawingML（`<p:sp>`、`<a:tbl>`、`<c:chart>`+`.xlsx`、`<m:oMath>`）注入 `Workspace` |
| **原生保真度** | **100% 无损**：SmartArt、母版继承链、未改动图表工作簿、嵌入字体、音视频、页码占位符与备注完好保留 | **100% 原生可编辑**：产出的文字、几何形状、表格、图表、公式均为 PowerPoint 原生对象，禁止整页栅格化截图充数 |

**同一事务内的混合编排（Hybrid Composition）**：
因为轨道 A 与轨道 B 最终都将产物收敛为同一个 `Workspace` 内的原生 OOXML 部件变更，Agent 可以在**同一段 PTC 脚本**中自由组合两轨：
- **示例 1（存量稿增补高视觉页）**：先用 `SlidesApp.getActivePresentation().replaceAllText("2025", "2026")` 无损更新既有 10 页汇报，再调用 `DeckBuilder.fromActive().addSlideFromTemplate("comparison_matrix", payload)` 或 `slide.insertSvgFragment(...)` 在第 6 页插入一张原生对比矩阵图表，一次提交落盘。
- **示例 2（生成后二次程序化微调）**：先用 `DeckBuilder` 批量编译生成 8 页初稿，紧接着在同一脚本末尾通过 `prs.getSlides()` 遍历生成的原生 `Shape` 对象统一追加页脚编号或动态调整特定文本框对齐，无需落盘后再开第二轮会话。

### 2.4 上游模板体系（`brand` / `layout` / `deck` + `style`）在 PTC 中的脚本化升级

保留 `upstream/ppt-master/skills/ppt-master/templates/` 的四段正交所有权设计（详见 `templates-architecture.md`），但将其从“多轮人工复制 Markdown + 逐页手写 SVG 文件”升级为 **`DeckBuilder` 声明式组合 + 脚本循环填充**：

1. **`brand`（`templates/brands/<id>/`）**：提供身份段（Color Scheme 主题色真值、Typography 字体家族、Logo 资产与 Icon 风格），编译映射为 `.pptx` 的 `ppt/theme/theme1.xml` 与母版固定身份层；
2. **`layout`（`templates/layouts/<id>/`）**：提供品牌中立的结构段（Canvas 画布规格、Master/Layout 拓扑、Page Roster 与顶层语义槽位 `slot` 容量约束）；
3. **`deck`（`templates/decks/<id>/`）**：提供一体化身份 + 结构 + 特定沟通场景原型；
4. **`style`（`templates/styles/<id>/`）与组件库（`charts/`、`tables/`、`icons/`）**：提供平面自由创作页的视觉默认参数及开箱即用的可视化 SVG 骨架函数，供 PTC 脚本在 `for` 循环中参数化调用。

---

## 3. 决策二：隔离 `Workspace` 类 Git 原子提交状态机

### 3.1 为什么要防止 `try / catch` 吞异常导致的“半成品脏写回”？

在底层 OOXML 模型中，**一条脚本 API 语句绝不等价于单个原子文件写入**。例如调用一次 `slide.insertImage(...)` 或注入原生图表，适配器必须依次更新：
1. `ppt/media/imageN.png`（或 `ppt/charts/chartN.xml` + `ppt/embeddings/workbookN.xlsx`）；
2. `ppt/slides/_rels/slideK.xml.rels`（分配新 `rId`）；
3. `[Content_Types].xml`（注册 MIME 扩展名或 Override）；
4. `ppt/slides/slideK.xml`（挂载 `<p:pic>` 或 `<p:graphicFrame>` DOM 节点）。

倘若步骤 1~2 已写入内存副本，而步骤 4 因内部 XML 序列化异常、资源损坏或沙箱内存超限中途失败，内存副本便处于引用悬空的损坏状态。更致命的是，大模型生成的 JS 代码经常习惯性包裹如下防御块：

```javascript
// 危险模式：模型自行 try/catch 吞掉报错，导致沙箱 evalCode 表面返回 exit 0！
try {
  riskyBatchMutate(slide);
} catch (err) {
  console.log("ignore error:", err.message);
}
```

如果没有宿主侧状态机兜底，外层 `evalCode` 会认为脚本“执行成功”，进而把已经写坏一半的脏副本导出覆盖用户的原始 `.pptx`！

### 3.2 `Workspace` 类 Git 状态流转图与严格不变量

`@re-ppt-master/runtime` 为每次脚本执行创建一次性隔离 `Workspace`，其生命周期严格遵循如下有限状态机：

```mermaid
stateDiagram-v2
    [*] --> CLEAN: clone(sourcePptx | blankTemplate)

    CLEAN --> VALIDATING: 收到首条写 API 调用
    COMMITTED --> VALIDATING: 收到下一条写 API 调用

    VALIDATING --> CLEAN: 前置参数校验失败 (此前无提交, 副本零改动)
    VALIDATING --> COMMITTED: 前置参数校验失败 (保留此前已闭合提交, 副本仍一致)
    VALIDATING --> MUTATING: 前置参数/句柄/静态 SVG 契约全部通过

    MUTATING --> COMMITTED: 关联 DOM + Rels + Media 变更全部闭合, 追加 MutationRecord
    MUTATING --> LOCKED_ABORTED: 写入中途抛错 / 不变量破坏 / 超时 / WASM OOM (不可逆毒化锁定!)

    CLEAN --> LOCKED_ABORTED: 沙箱顶层未捕获异常 / 运行时崩溃
    COMMITTED --> LOCKED_ABORTED: 沙箱顶层未捕获异常 / 运行时崩溃

    CLEAN --> DRY_RUN_DONE: 脚本正常结束 (--dry-run 或 0 变更)
    COMMITTED --> DRY_RUN_DONE: 脚本正常结束 (--dry-run)

    COMMITTED --> PUSHED: 脚本正常结束 (默认提交: 写出同目录 .tmp.pptx)
    PUSHED --> READBACK_VERIFIED: 自动回读校验通过 -> fs.renameSync 原子替换原文件
    PUSHED --> LOCKED_ABORTED: 自动回读校验失败 -> 删除 .tmp.pptx, 保护原稿

    LOCKED_ABORTED --> [*]: 强制拒绝 exportMutations()/push(), 彻底丢弃副本并报 WorkspaceAbortedError
    DRY_RUN_DONE --> [*]: 返回预览摘要, 销毁副本
    READBACK_VERIFIED --> [*]: 返回提交摘要, 销毁副本
```

### 3.3 核心状态契约与安全边界

1. **`VALIDATING`（无副作用前置拦截）vs `MUTATING`（有副作用临界区）严格二分**：
   - 所有参数范围检查（宽高 $>0$、合法 HEX 色值、索引边界、已 `remove()` 墓碑句柄检查、SVG 片段的 `svg_quality` 静态语法检查）**必须 100% 在进入 `MUTATING` 之前完成**。
   - 在 `VALIDATING` 阶段抛出的 `ScriptValidationError` 发生时，内存 OPC 副本尚未写入任何字节。若用户脚本显式对此类纯参数探测做了 `try/catch` 降级，副本依然处于 `CLEAN` 或上一个完整的 `COMMITTED` 一致态，允许继续执行。
2. **`LOCKED_ABORTED` 不可逆毒化锁（Poisoned Lock，防吞异常铁律）**：
   - 一旦执行流跨入 `MUTATING` 临界区并在闭合 `commitStep()` 前抛出任何异常，`Workspace` 的 `try/catch` 钩子在向沙箱重抛错误前，**立即在宿主侧将内部状态单向锁死为 `LOCKED_ABORTED` 并封存首条 `fatalCause`**。
   - **单向不可逆性**：沙箱内没有任何 API 可以解除 `LOCKED_ABORTED`。后续任何针对 `SlidesApp` 或 `DeckBuilder` 的调用都会立即短路抛出 `WorkspaceAbortedError`。
   - **出口硬门禁**：当 `vm.evalCode()` 返回后，即使沙箱内 `try { ... } catch (e) {}` 吞掉了异常使脚本表面正常返回，宿主调用 `workspace.push()` 或 `workspace.exportMutations()` 时仍会第一优先级检查：
     - 若 `workspace.state === 'LOCKED_ABORTED'` → **无条件拒绝落盘**，丢弃内存副本，直接向 CLI/MCP 返回失败与 `fatalCause` 根因；
     - 若沙箱存在未捕获的顶层 Runtime Error → 同样转入 `LOCKED_ABORTED`，**拒绝将部分执行的前半段 `COMMITTED` 变更落盘**（保证整段脚本的全有或全无事务原子性）。
3. **`PUSHED` → `READBACK_VERIFIED` 保存后自动回读校验闭环**：
   - 摒弃传统工具“先 `--dry-run` → 再调独立 `diff` 工具 → 再 `--save` → 再调 `inspect` 核对”的四轮冗余交互，将安全核验直接内聚进单次 `push` 阶段：
     1. **写临时文件**：将打包后的 `.pptx` 字节流写入目标路径同文件系统下的 `<target>.tmp.<pid>-<nonce>.pptx`；
     2. **自动回读校验（Readback Verify）**：使用独立的只读加载器重新打开该临时文件，执行三项硬性核验（吸收上游 `pptx_opc_validation.py` 与 `pptx_delivery_check.py` 核心契约）：
        - **ZIP & XML 良构性**：所有被修改或新生成的 XML 部件可被严格 XML 解析器无错解析；
        - **OPC 关系与 ID 闭合性**：`[Content_Types].xml` 覆盖全部部件扩展名，所有 `_rels/*.rels` 的 `Target` 真实存在于包内、无悬空 `rId`、同页内无重复 `<p:cNvPr id>`、`<p:sldIdLst>` 顺序与页数合法；
        - **快照一致性回读**：从回读包提取轻量 `SlideTree` 摘要，确认页数、新增/删除节点存在性与累计 `Mutation` 预期一致；
     3. **原子替换**：回读校验全部通过后，执行 `fs.renameSync(tmpPath, targetPath)` 原子替换原文件并输出单行紧凑回执；若任一校验失败，立即 `fs.unlinkSync(tmpPath)` 清理临时文件并报告内部校验错误，**确保用户磁盘上的原稿在任何故障场景下 100% 完好无损**。

---

## 4. 决策后果（Consequences）

- **往返轮次与 Token 断崖式下降**：生成与编辑均收敛为“（按需看一次 `SlideTree` / 查一次 `doc`）→ 跑一次内联 PTC 脚本直接提交并完成回读校验”，彻底砍掉逐页写 SVG 与多轮 `--dry-run`/`diff` 确认税。
- **杜绝原稿损坏与静默丢数据**：存量编辑彻底告别 `pptx → svg → pptx` 损耗，配合 `Workspace` 毒化锁与同目录临时文件原子 `rename`，即使脚本崩溃、超时或恶意 `try/catch` 吞错也绝不会污染用户文件。
- **架构约束要求**：所有第 3 层适配器（`adapter-ooxml` 与 `compiler-svg`）在实现每一个写操作时，必须严格遵守“先完成全部纯函数校验，再进入 `workspace.beginMutationStep()` 修改 DOM/ZIP”的两阶段编码契约（详见 `docs/development-rules-and-roadmap.md`）。
