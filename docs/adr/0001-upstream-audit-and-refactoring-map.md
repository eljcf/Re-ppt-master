# ADR-0001: 上游 `ppt-master` (v7.0.0) 真实源码基线审计与 PTC 重构映射

- **状态**：已采纳（Accepted）
- **日期**：2026-12-14
- **基线仓库**：`https://github.com/hugohe3/ppt-master`（本地只读路径：`upstream/ppt-master/`）
- **基线版本**：`v7.0.0`（`HEAD` Commit `b158aa03624783107ba77c812383b29f6b9c3505`，`2026-12-14`）
- **关联文档**：[`AGENTS.md`](../../AGENTS.md)、[`docs/architecture.md`](../architecture.md)、[`docs/development-rules-and-roadmap.md`](../development-rules-and-roadmap.md)

---

## 1. 背景与审计目标

`re-ppt-master` 的核心目标是将 **`ppt-master` 顶级的原生 DrawingML 视觉生成上限** 与 **PTC（Programmatic Tool Calling）+ Google Apps Script (`SlidesApp`) 受控脚本引擎架构** 深度融合，同时交付 CLI、极简 Code Mode MCP Server（≤ 5 个元工具）与跨 Agent 通用 `SKILL.md`（≤ 120 行）。

遵循「先理解、不编造」的工程准则，本 ADR 对克隆落盘的 `upstream/ppt-master` 最新 `v7.0.0` 源码进行了全量实测审计（行数按标准 `wc -l` 换行符统计，字符数按 UTF-8 字符统计），量化其上下文 Token 负担、Python 编译器内核边界及 `pptx → svg → pptx` 存量编辑痛点，并确立向 `packages/` 下 8 个 TypeScript 核心包演进的重构映射契约。

---

## 2. 上游仓库全局目录与体量实测

`upstream/ppt-master` 全仓共包含 **13,203** 个受控文件，核心代码与资产全部收敛在 `skills/ppt-master/` 目录下：

| 顶层/核心路径 | 文件总数 | 关键构成 | 总体积（Bytes） | 职责说明 |
|---|---:|---|---:|---|
| `AGENTS.md` / `CLAUDE.md` | 2 | `28` 行 + `5` 行 | `4,779` | 上游仓库级 Agent 路由锚点 |
| `README.md` / `README_CN.md` | 2 | `441` 行 + `446` 行 | `63,428` | 中英文项目说明与展示画廊 |
| `requirements.txt`（根目录） | 1 | `14` 行 | `724` | 顶层依赖指引 |
| `docs/` | 64 | `docs/rules/` (7), `docs/zh/` (15), `docs/assets/` (27) | `36,731,716` | 上游技术设计、模板架构文档与演示图片资产 |
| `skills/ppt-master/` | **13,118** | `230` `.md` + `402` `.py` + `12,167` `.svg` + 媒体/JSON | **`40,524,506`** | **上游核心 Skill 发行包（含提示词、Python 工具链、模板与图标库）** |

### 2.1 `skills/ppt-master/` 内部细分统计

| 子路径（相对于 `skills/ppt-master/`） | 文件数 | `.md` 行数 (`wc -l`) | `.md` 字符数 | `.py` 行数 (`wc -l`) | 总字节数（Bytes） |
|---|---:|---:|---:|---:|---:|
| `SKILL.md` | 1 | `94` | `9,551` | — | `9,631` |
| `workflows/` | 23 | `2,568` | `279,012` | — | `280,407` |
| `references/` | 165（含 `117` `.md`） | `7,579` | `655,920` | — | `2,875,373`（`.md` 占 `664,006`） |
| `scripts/docs/` + `scripts/*.md` | 24（`docs/` 22 + 其余 2） | `7,916` | `553,499` | — | `555,500` |
| `templates/`（文档 + 资产） | 12,450（含 `63` `.md`） | `5,183` | `376,464` | — | `25,624,998` |
| `scripts/`（生产 Python 源码，不含 `tests/`） | 256 `.py` | — | — | **`195,922`** | `7,213,530` |
| `scripts/tests/`（Python 单元测试） | 146 `.py` | — | — | **`38,332`** | `1,861,082` |
| 其余顶层元数据（`LICENSE`, `SPONSORS*.md`, `requirements.txt`, `.env.example`） | 6 | `110`（2 个 `SPONSORS`） | `6,746` | — | `32,439` |
| **合计（Markdown 文档池 / Python 代码池）** | **`230` `.md` / `402` `.py`** | **`23,450` 行** | **`1,881,192` 字符** | **`234,254` 行** | `40,524,506` |

---

## 3. 上下文注入与 Token 负担量化审计

尽管 `v7.0.0` 将入口 `skills/ppt-master/SKILL.md` 压缩到了 `94` 行（`9,551` 字符），但它仅充当一级路由器，随即通过 `Mandatory Load Order` 强制要求 Agent 在会话内批量 `Read` 大量 `workflows/*.md` 与 `references/*.md`：

1. **全量提示词文档池规模**：`SKILL.md` + `workflows/` + `references/` + `scripts/docs/` + `templates/**/*.md` 共 **230 个 Markdown 文件、23,450 行、1,881,192 字符（约 1.91 MB）**。
2. **单次默认生成任务（Default Generate PPTX）强制注入量实测**：
   - **入口路由（3 文件）**：`SKILL.md` (`94` 行) + `workflows/routing.md` (`71` 行) + `workflows/generate-pptx.md` (`241` 行) = **`406` 行 / `38,523` 字符**；
   - **Step 4 Strategist 必读批次（12 文件）**：`references/strategist.md` (`111` 行) + `plan-core.md` (`124` 行) + `canvas-formats.md` (`46` 行) + Stage-2 能力批次（`strategist-image.md`、`modes/_index.md`、`visual-styles/_index.md`、`image-renderings/_index.md`、`templates/icons/README.md`、`chart-vocabulary.md`、`table-vocabulary.md`）+ `design_spec_reference.md` (`191` 行) + `spec_lock_reference.md` (`92` 行) = **`1,016` 行 / `87,053` 字符**；
   - **Step 6 Executor 强制 20 文件捆绑包**：`workflows/generate-pptx.md` 第 145–170 行明确要求在写第 1 页 SVG 前一次性 `Read` 20 个 Executor 规范文件（`executor-base.md`、`shared-standards-core.md`、`semantic-svg.md`、`preset-shape-vocabulary.md`、`native-shape-authoring.md`、`svg-effects.md`、`native-data-interface.md`、`image-layout-patterns.md` 等）= **`1,612` 行 / `160,127` 字符**，外加选定的 `modes/<id>.md` 与 `visual-styles/<id>.md`（约 `79` 行 / `5,927` 字符）；
   - **单次会话静态指令基线合计**：尚未读取任何用户源文档、尚未写出第 1 页 SVG，仅必读规则就达 **37 个文件、3,113 行、291,630 字符（293,527 Bytes，折合约 7.3 万 ~ 8.5 万 Input Tokens）**。若触发 AI 配图（`image-generator.md` `16,346` 字符）、结构化母版（`executor-structured.md` `12,846` 字符 + `pptx-structure-interface.md` `12,724` 字符）及自定义动画（`animations.md` `24,555` 字符），单轮规则上下文即突破 **35.8 万字符（~9 万+ Tokens）**。
   - **多轮累积放大效应**：生成一份 12 页 PPT 需逐页发起文件写入、执行命令与网关确认（往往 20~35 轮工具调用），上述 ~8 万 Tokens 的静态提示词在每一轮都作为 Cached Input 反复重扫，单任务仅规则重读就消耗 **160 万 ~ 300 万 Cached Input Tokens**。
3. **Quick Generate 与 Edit Native PPTX 实测注入量**：
   - `workflows/profiles/quick-generate.md` 虽跳过 Strategist 确认弹窗，仍强制加载 8 个规划文件 + 20 个 Executor 捆绑包，静态注入达 **33+ 个文件、~24.7 万字符（~6.2 万+ Tokens）**；
   - `workflows/edit-native-pptx.md` 至少加载 6 个核心规范文件（**`667` 行 / `71,876` 字符，~1.8 万 Tokens**），随后还需读取 `authoring_summary.json` 及整页冗长的 `authoring-svg-flat/slide_NN.svg` XML 源码。

---

## 4. 核心 Python 工具链与模板体系拆解

上游 `skills/ppt-master/scripts/` 共包含 **256 个生产 `.py` 文件（195,922 行）** 与 **146 个测试 `.py` 文件（38,332 行）**，按职责可拆解为六大子系统：

### 4.1 `svg_to_pptx` 原生 DrawingML 编译器内核（核心高价值资产）
位于 `scripts/svg_to_pptx/`（**52 个 `.py` 文件，61,388 行，2,279,407 字符**）及顶层入口 `scripts/svg_to_pptx.py`（`31` 行），细分为四个子层：
- **`drawingml/`（12 文件，16,528 行）**：将受控 SVG 节点直接编译为原生可编辑 DrawingML XML（而非插入 SVG 图片）：
  - `elements.py` (`5,795` 行) & `converter.py` (`2,619` 行) & `utils.py` (`4,163` 行)：处理 `<rect>`/`<circle>`/`<ellipse>`/`<line>`/`<path>`/`<polygon>`/`<image>`/`<text>`/`<g>` 转换、坐标矩阵变换、`clipPath` 单轮廓裁剪、9 宫格 `meet`/`slice` 图片对齐裁剪；
  - `styles.py` (`792` 行)：纯色/通道透明度、线性与焦点径向渐变、54 种 DrawingML 预设图案填充（`data-pptx-pattern`）、10 种系统虚线、5 种原生箭头端点（`triangle`/`stealth`/`arrow`/`diamond`/`oval`）、外阴影与发光滤镜；
  - `text_properties.py` (`862` 行) & `text_baseline.py` (`127` 行) & `theme_colors.py` (`285` 行) & `theme_fonts.py` (`485` 行) & `hyperlinks.py` (`162` 行)：混排 `<tspan>` 富文本、上下标、渐变/图片纹理文字填充、原生项目符号、`<a href>` 外部与 `#slide-N` 页内超链接。
- **`native_objects/`（20 文件，18,147 行）**：高级 Office 原生语义对象编译：
  - **原生图表 + 内嵌 Excel 工作簿**：`chart_style.py` (`2,406` 行)、`chart_data.py` (`2,131` 行)、`chart_xml.py` (`1,700` 行)、`chart_patch.py` (`464` 行)、`chartex.py` (`344` 行)、`workbook.py` (`216` 行)，支持 **22 种 Classic + ChartEx 原生图表**（含双轴组合图、瀑布图、层级图及可双击编辑的内嵌 `.xlsx`）；
  - **原生表格**：`table.py` (`2,353` 行) + 顶层 `scripts/semantic_table.py` (`530` 行)，基于 `ppt-master.semantic-table.v2` 编译为原生 `<a:tbl>`（支持行列合并、单边边框、富文本段落与斑马纹）；
  - **原生 Office Math (OMML) 公式**：`formula_parser.py` (`2,181` 行)、`formula_omml.py` (`1,049` 行)、`formula_profile.py` (`739` 行)、`formula_ast.py` (`592` 行)、`formula.py` (`321` 行)、`inline_formula.py` (`312` 行) 等，将 Microsoft 365 LaTeX 与 `mhchem` 化学式纯离线编译为原生可编辑 OMML，零外部 TeX 依赖。
- **`pptx_package/`（11 文件，20,050 行）**：OPC 打包与母版结构组装：
  - `builder.py` (`8,752` 行) & `cli.py` (`4,215` 行)：管理 `flat`（全页局部元素）与 `structured`（编译 `p:sldMaster` / `p:sldLayout` / `p:ph` 占位符拓扑）两种打包模式；
  - `template_structure.py` (`3,759` 行) & `template_validation.py` (`1,536` 行)：母版与版式槽位继承校验；
  - `narration.py` (`820` 行) & `notes.py` (`344` 行)：演讲者备注与旁白音轨打包。
- **几何布尔运算、预设形状与动画扩展**：
  - `svg_to_pptx/shape_boolean.py` (`2,166` 行) + `svg_to_pptx/text_outline.py` (`1,121` 行) + `scripts/shape_boolean_svg.py` (`300` 行)：实现 PowerPoint 风格的 6 种布尔几何运算（`union`/`combine`/`fragment`/`intersect`/`subtract`/`partition`）及文字字形镂空；
  - `scripts/pptx_shapes/`（**9 文件，2,366 行** + `data/presetShapeDefinitions.xml` `538,970` Bytes / `presetShapeSemantics.json` `56,073` Bytes）+ `scripts/preset_shape_svg.py` (`637` 行)：支持 **187 种 Office 预设几何形状**及控制点参数（`deg`/`%`）求值；
  - `scripts/pptx_animations.py` (`3,906` 行) + `svg_to_pptx/animation_config.py` (`2,063` 行) + `scripts/pptx_transitions.py` (`3,283` 行)：支持 **203 种对象动画预设**（进入/强调/路径/退出、`trigger_shape` 点击触发）与 **48 种原生页面切换**（含确定性 `morph` 平滑配对）。

### 4.2 模板与视觉资产体系（`skills/ppt-master/templates/`，12,450 文件，25.62 MB）
上游 `v7.0.0` 采用正交模板契约（除项目基线要求的 `brand` / `layout` / `deck` 三类核心资产模板外，还抽离出纯表达方法论的 `style` 维度）：
- **`templates/brands/`（21 个品牌，44 文件，1.53 MB）**：内置 `accenture`、`alibaba`、`anthropic`、`aws`、`bain`、`bcg`、`deloitte`、`google`、`huawei`、`ibm`、`jpmorgan`、`mckinsey`、`microsoft`、`nvidia`、`pwc`、`tencent`、`xiaomi`、`zcare-rescue`、`中国电信`、`中国电建`、`中汽研`，管理色彩 Token、字体排印、Logo 与图标风格；
- **`templates/layouts/`（7 套版式包，95 文件 / 86 个原型 SVG，254.7 KB）**：`presentation_core`、`presentation_core_43`、`report_core`、`editorial_bleed`、`moments_square`、`story_vertical`、`xiaohongshu_post`，管理品牌中立的画布规格、`Master/Layout` 拓扑图与页面槽位；
- **`templates/decks/`（2 套整包模板，22 文件 / 10 个原型 SVG，517.5 KB）**：`中国电信`、`中汽研`，融合品牌视觉识别与固定业务场景版式；
- **`templates/styles/`（14 种叙事/视觉风格规范，16 文件，159.6 KB）**：如 `mbb-consulting`、`investor-pitch`、`product-launch`、`technical-deepdive`、`academic-research` 等，仅产出设计规范而不绑定具体母版；
- **组件目录与矢量库**：`templates/charts/`（33 个图表 SVG 范式）、`templates/tables/`（6 个表格 SVG 范式）、`templates/icons/`（5 套图标库共 **12,027 个矢量 SVG**，10.18 MB，由 `scripts/icon_sync.py` `372` 行检索同步）、`templates/sounds/`（186 个 `.wav` 音效，12.54 MB）；
- **模板管理工具链**：`apply_template.py` (`721` 行)、`register_template.py` (`1,581` 行)、`mirror_template_materialize.py` (`3,663` 行)、`pptx_template_import.py` (`391` 行) 及 `template_import/` (`1,022` 行)。

### 4.3 质量校验与交付门禁（`svg_quality/` + `pptx_delivery_check.py`）
- **`scripts/svg_quality/`（6 文件，13,155 行）**：其中 `checker.py` 单文件达 **`11,372` 行（461,368 字符）**，`svg_contracts.py` `1,146` 行，`slot_capacity.py` `231` 行；配合 `scripts/text_measure.py` (`1,041` 行) 做字宽校准、越界/重叠/对比度/结构化槽位容量/原生标记完整性静态检查；
- **`scripts/pptx_delivery_check.py`（1,171 行）** 与 **`scripts/pptx_opc_validation.py`（346 行）**：导出后校验 `.pptx` ZIP/OPC 包关系完整性、XML 合法性与悬空引用。

### 4.4 存量 `.pptx` 逆向导入与 `--roundtrip` 编辑链路（重度冗余与有损痛点）
上游为支持 `Edit Native PPTX` 编写了庞大的双向转换层：**`scripts/pptx_to_svg/`（27 文件，21,859 行）** + **`scripts/svg_authoring_view.py`（3,112 行）** + **`scripts/authoring_roundtrip.py`（2,484 行）** + **`scripts/pptx_workspace.py`（1,022 行）** + **`scripts/pptx_ooxml/`（9 文件，2,986 行）**，合计高达 **31,463 行 Python 代码**。

然而审计 `workflows/edit-native-pptx.md` 与 `scripts/docs/svg-pipeline.md` 可知，即便投入逾 3.1 万行代码打补丁，`pptx → svg → pptx` 路线在存量编辑场景仍存在**结构性有损悬崖与效率瓶颈**：
1. **触碰即降级的有损边界（`rebuilt` Cliff）**：
   - **复杂表格退化为散落图形**（`edit-native-pptx.md` §5 L115）：被导入器标记为 `unsupported-table-*` 的原生表格在 SVG 中被拍平为网格线与定位文本，一旦修改其中文字，导出时即退化为散落普通 Shape 而丢失原生 `<a:tbl>`；
   - **文本框改尺寸或改字导致原生 OMML 公式退化为纯文本**（`svg-pipeline.md` L130–143）：只要修改文本框宽高、非平移变换或触发未带完整公式标记的 `txBody` 重建，编译器即发出 `native-formula-to-text` 警告，将原稿中的原生 Office Math 公式降级为不可编辑纯文本，同时丢失原生 `autofit`、域代码与自动编号语义；
   - **SmartArt / OLE / 复杂特效沦为不可编辑黑盒代理**（`edit-native-pptx.md` §3 L52, §5 L119）：被转为 `<image data-pptx-source-proxy="native-restore">`，既不能修改内部文本，也不能跨页迁移（`--adopt-object` 显式禁止），甚至修改其父编组的透明度或变换也会导致导出直接报错失败；
   - **母版与版式继承元素被冻结**（`edit-native-pptx.md` §5 L107, §8 L175）：带有 `master:` / `layout:` 引用的继承对象既不可编辑也不可删除，且不支持修改幻灯片尺寸；
   - **跨页复用丢失原生身份与文稿级元数据丢失**（`edit-native-pptx.md` §4.1 L76–78）：`--adopt-object` 会拍平继承属性并剥离对象原生身份；一旦使用 `page_plan.json` 删改或重排页面，原稿的节（Sections）、自定义放映（Custom Shows）会被直接丢弃；删除带源动画的目标元素会直接阻断导出（`Edited slide removed source animation target(s)`）。
2. **极重的磁盘 I/O 与二次编辑重导入惩罚**：
   - 哪怕只是跨 20 页批量替换一个词或统一放大标题字号，也必须走完 `pptx_to_svg.py --roundtrip` 全量解包落盘 → `⛔ BLOCKING` 人工确认 → 逐页打开并修改 20 个 `slide_NN.svg` 文件 → `svg_authoring_view.py --refresh-summary` → `svg_quality_checker.py --roundtrip` → `svg_to_pptx.py --roundtrip` 重打包 → `pptx_delivery_check.py` + `ppt_to_md.py` 回读；
   - **二次修改必须全量重建工作区**（`edit-native-pptx.md` §7 L159）：由于所有计数均绑定 `sources/source.pptx` 初始指纹，对已导出文稿做第二轮微调时，必须把刚导出的 `.pptx` 重新执行 `pptx_to_svg.py --roundtrip` 导入为一个全新项目目录。

### 4.5 辅助外围模块（交互 Web UI、多源文档转 MD、配图与音视频合成）
- **阻塞式本地 Web 服务**：`confirm_ui/` (`2,996` 行，两阶段浏览器确认弹窗)、`svg_editor/` (`2,052` 行，Flask 本地 SVG 预览与标注服务)、`spec_review/` (`719` 行)；
- **源文档采集与媒体管线**：`source_to_md/` (`12` 文件 `9,110` 行 + `source_to_md.py` `619` 行，其中 `pdf_to_md.py` 依赖 **AGPL-3.0** 的 `PyMuPDF`)、`image_backends/` (`17` 文件 `5,334` 行) + `image_gen.py` (`1,795` 行) + `image_search.py` (`2,932` 行) + `slice_images.py` (`1,485` 行)、`tts_backends/` (`8` 文件 `2,006` 行) + `narration_sync.py` (`1,971` 行) + `video_sound_mix.py` (`1,667` 行)。

---

## 5. Agent 操作视角对比：原 `ppt-master` 工作流 vs PTC + Slide Script 架构

| 对比维度 | 上游 `ppt-master` (v7.0.0) 真实工作流 | `re-ppt-master` (PTC + Slide Script) 目标工作流 | 预期收益 |
|---|---|---|---|
| **入口上下文开销** | 路由后强制批量 `Read` 33~37+ 个 `.md`（**24.7 万 ~ 35.8 万字符 / 6~9 万+ Tokens**），每轮对话重复计入 Cached Input | **`SKILL.md` 严格 ≤ 120 行**（~3,000 字符）；长尾接口通过代码同源离线 `doc`（BM25F + 误猜纠偏 + RRF）按需检索单条签名 | 静态提示词上下文降低 **> 95%** |
| **存量 `.pptx` 感知方式** | 解包生成整套 `authoring-svg-flat/*.svg` + `authoring_summary.json` 或调 `ppt_to_md.py`，坐标、层级与隐藏属性割裂 | 单次 `inspect` 输出无框线（禁 `├──`）、2 空格缩进、全局整数 `pt` 坐标的紧凑 **`SlideTree`**，支持 `--fields` 行文本切片 | 页面感知字符量减少 **66% ~ 85%**，1 次拉通全稿 |
| **存量 `.pptx` 编辑执行** | `pptx → svg → pptx` 往返解包，逐页读写 `.svg` 文件；复杂表格/公式/SmartArt/母版触碰即有损或报错；二轮编辑需重导入全新目录 | 在 QuickJS-ng WASM 沙箱内执行一段 **GAS `SlidesApp` 同步 JS 脚本**（`for` 循环动态算 `pt` 坐标、链式改样式），`adapter-ooxml` 直操隔离副本收集原生 OOXML `Mutation` | **原生无损保真**；跨 20 页批量修改从几十次文件/工具调用压至 **1 次内联 `-e` / `stdin` 执行** |
| **从零高美感生成** | Agent 在主上下文逐页手写 `01_cover.svg` … `NN_ending.svg`（N 次写文件 I/O）+ 多次确认网关 + 独立 `svg_quality_checker` + `finalize_svg` + `svg_to_pptx` 串行命令 | Agent 在单段 PTC 脚本中通过扩展命名空间（`DeckBuilder` / `Brand` / `Layout` / `slide.insertSvgFragment()`）编程组装模板与 SVG 片段，提交时单次触发 `compiler-svg` 内联校验与 DrawingML 编译 | 保留 100% `ppt-master` 视觉与原生图表/公式/动画上限，砍掉逐页落盘与多轮串行 CLI 往返 |
| **事务安全与提交协议** | 直接改工作区磁盘上的 `.svg` 与 `page_plan.json`，中途报错需靠 Agent 读 `failure-recovery.md` 手工清理修复 | **隔离 `Workspace` + 类 Git 原子提交**：前置校验失败不脏副本；写入中途抛错立即 `lock()` 作废（外层 `try/catch` 吞异常亦拒绝导出）；默认直接保存 + 自动回读校验，无强制 `--dry-run` / 独立 `diff` 往返 | 杜绝半成品脏写回，省去 3~4 轮试跑确认往返 |

---

## 6. 保留吸收清单 vs 废弃替换清单

### 6.1 保留吸收清单（保视觉上限与原生可编辑性）
1. **SVG → 原生 DrawingML 编译算法体系**：完整保留 `scripts/svg_to_pptx/drawingml/`（形状、路径、混排富文本、渐变、54 种图案填充、阴影发光、裁剪与超链接）与 `pptx_package/template_structure.py`（`flat` 与 `structured` 母版/版式编译）。
2. **高阶 Office 原生语义对象编译器**：完整保留 `native_objects/` 中的 22 种 Classic/ChartEx 原生图表（含内嵌 Excel 工作簿）、`ppt-master.semantic-table.v2` 原生表格、纯离线 LaTeX/`mhchem` → OMML 原生公式编译器。
3. **187 种 Office 预设几何与 6 种布尔形状运算**：保留 `scripts/pptx_shapes/`（及 `data/presetShapeDefinitions.xml` Apache-2.0/MIT 数据表）与 `shape_boolean.py` / `text_outline.py`。
4. **原生动效与切换引擎**：保留 `pptx_animations.py`（203 种对象动画预设）与 `pptx_transitions.py`（48 种切换与确定性 `morph`）。
5. **模板与视觉资产库**：保留并迁移 `templates/brands/`（21 品牌）、`templates/layouts/`（7 版式包）、`templates/decks/`（2 整包）、`templates/styles/`（14 视觉风格的设计 Token 精粹）、`templates/charts/`（33 图表范式）、`templates/tables/`（6 表格范式）及 `templates/icons/`（按需检索同步机制）。
6. **静态视觉质量与 OPC 完整性规则**：吸收 `svg_quality/checker.py`、`text_measure.py` 的排版碰撞/越界/对比度检查算法，以及 `pptx_delivery_check.py` / `pptx_opc_validation.py` 的保存后自动回读校验逻辑。

### 6.2 废弃替换清单（砍低效往返、重上下文与有损链路）
1. **废弃 `pptx → svg → pptx` 存量编辑链路**：彻底在存量编辑主路径中弃用 `pptx_to_svg/` (`21,859` 行)、`authoring_roundtrip.py` (`2,484` 行)、`svg_authoring_view.py` (`3,112` 行) 的“解包成 SVG 改完再重编译”模式，替换为 `SlideTree` + `SlidesApp` JS 脚本 + `adapter-ooxml` 原生 OOXML 无损编辑。
2. **废弃 `references/` 与 `workflows/` 大包批量注入（37 文件 / 29 万+ 字符）**：将设计约束下沉为代码前置校验与模板默认参数，Agent 侧仅保留 `≤ 120` 行 `SKILL.md` + 离线 AST 同源 `doc` 按需检索。
3. **废弃逐页手写临时 `.svg` / `.js` 文件的磁盘接力流程**：由 `packages/cli`（支持 `-` `stdin` heredoc 与 `-e` 内联脚本）及 `packages/mcp-server` `execute_script` / `build_deck` 内存批处理替代。
4. **废弃阻塞式守护进程 Web UI 网关**：砍掉 `confirm_ui/server.py` (`2,995` 行)、`svg_editor/server.py` (`1,687` 行)、`spec_review/server.py` (`352` 行) 等阻塞 Agent 自动化闭环的常驻 HTTP 服务。
5. **剥离重型外围采集与音视频合成依赖**：不在核心引擎内捆绑 `source_to_md/`（特别是带 **AGPL-3.0** 传染风险的 `PyMuPDF`）、17 个第三方 `image_backends/` 及 8 个 `tts_backends/`，保持核心 PPT 引擎纯净、零许可证污染。

---

## 7. 8 个目标 TypeScript 包与上游模块逐一映射关系

严格对齐 [`docs/architecture.md`](../architecture.md) 的四层单向依赖约束（`mcp-server / cli` → `runtime` → `script-api` ← `adapter-ooxml / compiler-svg`）：

| 目标包 / 目录 | 所属架构层 | 核心职责 | 对应的上游 `upstream/ppt-master` 模块及处置策略 |
|---|---|---|---|
| `packages/script-api`<br>(`@re-ppt-master/script-api`) | 第 2 层：Slide Script API 层 | **零外部依赖**；定义 `SlidesApp` 核心对象模型（`Presentation`/`Slide`/`Shape`/`Image`/`Line`/`Table`/`TextRange`）、`pt` 坐标与色值前置校验、已 `remove()` 句柄访问拦截、`HostMutationPort` 契约，以及生成扩展命名空间契约（`DeckBuilder`/`Brand`/`Layout`/`SvgFragment`） | **全新纯 TS 设计**（借鉴 GAS `SlidesApp`）；仅在生成扩展命名空间的参数类型上吸收上游 `templates/schemas/`、`canvas_contract.py`、`pptx_animations.py` 与 `native-data-interface.md` 的高层语义枚举，严禁耦合任何 Python/OOXML 细节 |
| `packages/slidetree`<br>(`@re-ppt-master/slidetree`) | 跨层支撑（快照序列化） | 生成面向 Agent 优化的紧凑文本 `SlideTree`（2 空格缩进、禁 `├──` 框线、全局去冗余小数 `pt` 坐标、`[notes]`/`[list]`/`[merged]`/`alt`/connector 标记、`UNSUPPORTED(TYPE)` 标注、`--fields` 紧凑行文本与 `--json` 可选开关） | **替代** 上游 `authoring_summary.json`、`source_to_md/ppt_to_md.py` (`1,658` 行) 与整页 SVG 阅读；参考 `pptx_ooxml/analyzer.py` (`331` 行) 与 `pptx_to_svg/color_resolver.py` (`894` 行) 的主题色/占位符角色识别逻辑，纯 TS 重写 |
| `packages/adapter-ooxml`<br>(`@re-ppt-master/adapter-ooxml`) | 第 3 层：文档适配层（存量编辑引擎） | 实现 `HostMutationPort`：原生 `.pptx` OPC ZIP 解包/重打包、`1 pt = 12700 EMU` 精确换算、母版→版式→单页继承解析、富文本局部 `TextRange` 切分、媒体与 `.rels` 关系表维护、按序 `Mutation` 应用与落盘后自动回读校验 | **重构吸收** `scripts/pptx_ooxml/`（`package.py`、`ooxml.py`、`clone.py`、`edit_safety.py`）、`pptx_opc_validation.py` (`346` 行)、`pptx_delivery_check.py` (`1,171` 行) 及 `pptx_to_svg/emu_units.py` (`258` 行) 的 OOXML 规范知识，**纯 TS 原生实现**，彻底绕开 `pptx_to_svg` 有损中间层 |
| `packages/compiler-svg`<br>(`@re-ppt-master/compiler-svg`) | 第 3 层：文档编译层（高美感生成引擎） | 定义统一 `SvgCompilerPort` 契约：接收模板配置与脚本生成的页面/片段 SVG + 原生图表/表格/公式/动画描述，执行排版质量校验并编译输出原生 DrawingML `.pptx` 或可注入单页的 DrawingML 片段 | **核心承接上游视觉编译资产**：一期通过 `PythonBridgeCompiler` 受控子进程桥接 `scripts/svg_to_pptx/` (`61,388` 行)、`svg_quality/` (`13,155` 行)、`pptx_shapes/` (`2,366` 行)、`pptx_animations.py` (`3,906` 行)、`pptx_transitions.py` (`3,283` 行)、`text_measure.py` (`1,041` 行)、`icon_sync.py` (`372` 行)、`apply_template.py` (`721` 行)；二期在同一 `SvgCompilerPort` 下纯 TS 重铸（详见第 8 节） |
| `packages/runtime`<br>(`@re-ppt-master/runtime`) | 第 4 层：宿主与受控运行时层 | QuickJS-ng WASM 安全沙箱、Worker 线程 + `SharedArrayBuffer`/`Atomics.wait` 同步白名单资源桥接、**隔离 `Workspace` 类 Git 原子提交状态机**（`clean → committed → locked/aborted → pushed` + 保存后自动回读校验，拦截 `try/catch` 吞异常脏导出） | **全新纯 TS 实现**；取代上游散落在 `pptx_workspace.py` (`1,022` 行)、`project_management/` (`4,389` 行) 与 `workflows/governance/failure-recovery.md` 中依赖磁盘目录与人工恢复的脆弱状态管理 |
| `packages/doc-index`<br>(`@re-ppt-master/doc-index`) | 跨层支撑（代码同源文档检索） | 构建期扫描 `packages/script-api` TypeScript AST，生成离线分片索引；提供精确直达、`--batch` 与四路融合检索（BM25F + 符号与误猜纠偏如 `Shape.setText → getText().setText()` + Trigram + 兜底工具路由 + RRF 精排） | **全新纯 TS 实现**；彻底替代上游 `references/` (`117` `.md`) + `scripts/docs/` (`22` `.md`) 的手工维护文档与 `prompt_audit.py` (`2,395` 行) 静态提示词同步检查 |
| `packages/cli`<br>(`@re-ppt-master/cli`) | 第 1/4 层交界：统一 CLI 宿主 | 提供 `inspect`（输出 `SlideTree`）、`exec`（支持 `-` `stdin`、`-e` 内联脚本与文件，默认直接提交保存+回读校验，`--dry-run` 可选）、`doc`（离线 API 检索）、`build`（模板驱动整稿编译）、`fallback`（长尾原子兜底操作） | **收编精简** 上游原本分散的 30+ 个 Python CLI 入口（`project_manager.py`、`svg_quality_checker.py`、`finalize_svg.py`、`svg_to_pptx.py`、`pptx_delivery_check.py` 等），将多步串行命令收敛为单次闭环命令 |
| `packages/mcp-server`<br>(`@re-ppt-master/mcp-server`) | 第 1 层：Agent 接口层（MCP） | 基于 `stdio` 的极简 Code Mode MCP Server，严格只暴露 **5 个元工具**：`inspect_deck`、`execute_script`、`search_api`、`build_deck`、`fallback_op`，薄封装 `runtime` / `slidetree` / `doc-index` | **全新纯 TS 实现**（上游无 MCP Server，仅靠 Agent 反复调 Bash 执行 Python 脚本与读写本地文件） |
| `skills/re-ppt-master/` | 第 1 层：Agent 接口层（Skill） | `SKILL.md`（**严格 ≤ 120 行**，含生成/编辑/美化/建模板路由、高频配方与边界规则）+ `templates/`（继承 `brand`/`layout`/`deck` 模板资产）+ `scripts/`（极薄 CLI 转发入口） | **提纯重写** 上游 `skills/ppt-master/SKILL.md` + `workflows/` + `references/`，复用 `skills/ppt-master/templates/` 下的 `brands/`、`layouts/`、`decks/`、`charts/`、`tables/`、`icons/` 核心视觉资产 |

---

## 8. `compiler-svg` 演进路线：一期 Python 子进程桥接 → 二期纯 TS 重铸迁移边界

对 `upstream/ppt-master/skills/ppt-master/scripts/` 全量 AST `import` 扫描表明，上游视觉编译内核的第三方依赖高度收敛，这为分阶段无损演进提供了清晰的技术边界：

### 8.1 上游编译内核真实第三方依赖扫描结果

| 上游模块簇 | 代码行数 | 真实非标准库依赖（AST 实测） | 许可证与可移植性评估 |
|---|---:|---|---|
| `pptx_shapes/`（含 187 种预设形状几何公式） | `2,366` | **零第三方依赖**（纯 Python 标准库 + `data/*.xml/.json`） | Apache-2.0 / MIT，可直接纯 TS 移植 |
| `pptx_ooxml/` & `pptx_opc_validation.py` | `3,332` | **零第三方依赖**（纯 `xml.etree.ElementTree` + `zipfile`） | MIT，直接在 `adapter-ooxml` 纯 TS 实现 |
| `pptx_animations.py` & `pptx_transitions.py` | `7,189` | 仅 `pptx_transitions.py` 可选引用 `lxml`（其余纯标准库） | MIT，纯 XML 树构造，易纯 TS 移植 |
| `svg_quality/` & `text_measure.py` | `14,196` | `Pillow` (`PIL`，仅读图片宽高/通道)、`PyYAML`（解析 Frontmatter） | MIT，TS 侧可用轻量图片头解析与 YAML 解析器替代 |
| `svg_to_pptx/drawingml/` & `native_objects/`（除工作簿外） | `34,459` | `Pillow`（`elements.py` 读图尺寸）、`skia-pathops`（`paths.py` / `marker_common.py` 路径规范化）；其余图表 XML、表格 XML、LaTeX→OMML 公式解析器**全部为纯 Python 标准库** | MIT，XML 与公式编译逻辑无原生 C 绑定 |
| `svg_to_pptx/pptx_package/builder.py` & `workbook.py` & `media.py` | `9,128` | `python-pptx`（仅 `builder.py` 1 处用于建包壳）、`XlsxWriter` + `openpyxl`（仅 `workbook.py` `216` 行生成图表内嵌 `.xlsx`）、可选 `cairosvg`/`svglib`/`reportlab`（仅 `media.py` `160` 行兜底栅格化） | MIT/BSD，均集中在单一边界文件 |
| `svg_to_pptx/shape_boolean.py` & `text_outline.py` | `3,287` | `skia-pathops`（C++ Skia 布尔路径运算）、`uharfbuzz`（C++ HarfBuzz OpenType 字形轮廓提取） | MIT/BSD，唯一重度原生 C++ 几何依赖，TS 侧需对标 WASM 方案 |

*(注：上游 `requirements.txt` 中唯一带 **AGPL-3.0** 许可证的 `PyMuPDF` 仅被 `scripts/source_to_md/pdf_to_md.py` 导入，`svg_to_pptx` 与 `svg_quality` 完全不依赖它。)*

### 8.2 一期边界：受控 Python 协议桥接（`PythonBridgeCompiler`）
1. **契约先行**：`packages/compiler-svg` 对上层 `runtime` 只暴露纯 TypeScript 的 `SvgCompilerPort`（输入内存态 `CompileDeckRequest` / `CompileSvgFragmentRequest`，返回 `.pptx` `Uint8Array` 或原生 DrawingML XML + 结构化 `QualityDiagnostic[]`），上层 `script-api`、`runtime`、`cli`、`mcp-server` 对 Python 零感知。
2. **只读隔离与字节码防护**：
   - 上游 `scripts/attribution_guard.py` (`223` 行) 会在 `svg_to_pptx.py`、`svg_quality_checker.py` 等 10 个入口启动时强校验 `upstream/ppt-master/skills/ppt-master/` 下的 `SKILL.md`、`LICENSE`、`SPONSORS*.md` 及脚本 AST 完整性（校验失败直接 `SystemExit(78)`）。
   - 因此一期桥接**严禁修改或裁剪 `upstream/ppt-master/` 内部任何文件**；子进程调用必须固定携带 `python3 -B`（或环境变量 `PYTHONDONTWRITEBYTECODE=1`），并在宿主机系统临时隔离目录（`os.tmpdir()` 下的事务目录）组装输入 `svg_output/` 与接收 `exports/*.pptx`，确保 `upstream/ppt-master` 永远无 `__pycache__` 污染、`git status` 100% 干净，同时在 `re-ppt-master` 发行说明中完整保留上游 MIT 版权声明（`Copyright (c) 2025-2026 Hugo He`）。
3. **单次批处理闭环**：Agent 在单段 PTC 脚本中完成整套页面的数据循环与模板组装，`runtime` 在脚本执行完毕提交阶段仅唤起 **1 次** `PythonBridgeCompiler` 完成 `svg_quality` 校验 + `svg_to_pptx` 原生编译 + `adapter-ooxml` 回读核验，彻底消除原工作流中 Agent 逐页写 SVG 与多轮调 Bash 的开销。

### 8.3 二期边界：纯 TypeScript 原生重铸（`NativeTsSvgCompiler`）
在不改动任何第 1、2、4 层代码与测试用例的前提下，于 `packages/compiler-svg` 内部按 4 个子切片逐步替换 `PythonBridgeCompiler`，最终达成**零 Python 运行时依赖**的单包分发：
1. **Slice A（几何与基础 DrawingML）**：移植 `pptx_shapes/`（直接复用 `presetShapeDefinitions.xml` + `formula.py` `336` 行纯数学求值）与 `svg_to_pptx/drawingml/`，底层复用 `@re-ppt-master/adapter-ooxml` 的 OPC ZIP/XML 写入器，直接淘汰 `python-pptx`；
2. **Slice B（原生表格、OMML 公式与动画/切换）**：移植纯标准库实现的 `native_objects/table.py`、`formula_parser.py` + `formula_omml.py`、`pptx_animations.py` 与 `pptx_transitions.py`；
3. **Slice C（原生图表与内嵌 `.xlsx`）**：移植 `native_objects/chart_*.py` 与 `chartex.py`，用轻量纯 JS OOXML Spreadsheet 生成器替换 `216` 行的 `workbook.py`（淘汰 `XlsxWriter` / `openpyxl`）；
4. **Slice D（WASM 布尔路径运算、字形轮廓与静态质量检查）**：用 `pathkit-wasm`（Skia PathOps WASM）+ `harfbuzzjs`（HarfBuzz WASM）替换 `shape_boolean.py` / `text_outline.py` 中的 `skia-pathops` 与 `uharfbuzz`，并将 `svg_quality` 核心排版规则收敛进 TS 编译器前置校验管线。
