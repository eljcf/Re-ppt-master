# Slide Script API、代码同源离线检索与极简 Code Mode MCP 协议规范（v1.0）

- **适用模块**：`@re-ppt-master/script-api`、`@re-ppt-master/doc-index`、`@re-ppt-master/cli`、`@re-ppt-master/mcp-server`
- **关联决策**：`AGENTS.md`、`docs/adr/0002-tech-stack-and-progressive-bridge.md`、`docs/adr/0003-unified-ptc-generation-and-editing.md`、`docs/specs/slidetree-spec.md`

---

## 1. Slide Script API 核心契约（`@re-ppt-master/script-api`）

### 1.1 架构边界与三大硬约束

1. **零底层依赖铁律**：`@re-ppt-master/script-api` 的 `package.json` 必须保持**零运行时第三方依赖**，源码中严禁 `import` 任何 `node:fs`、`node:child_process`、ZIP/XML 解析库或 Python 桥接模块。所有画布读写统一通过构造函数注入的抽象端口 `HostMutationPort` 与 `HostResourcePort` 委派给下层适配器。
2. **全同步链式编程模型**：严格对齐 Google Apps Script（`SlidesApp`）同步风格，所有公开 API 均同步返回对象句柄或标量值（无 `Promise` / `async` / `await`）；写方法优先返回 `this` 或新建子元素句柄，支持同一循环内创建对象后下一行立即设置富文本与局部字号。
3. **统一的物理单位与色彩表示**：
   - **长度、坐标、宽高、线宽、字号、段落间距**：统一使用 **`pt`（Point，`1 pt = 12,700 EMU`）**；
   - **旋转角度**：顺时针角度 **`deg`（`0 ~ 360` 浮点数）**；
   - **颜色**：标准十六进制字符串 `#RRGGBB`（兼容 `#RGB` 自动展开）或显式 `SlidesApp.ThemeColorType` 枚举（如 `ACCENT1`、`DARK1`、`LIGHT1`），透明度通过可选参数 `alpha`（`0.0 ~ 1.0`）传入。

### 1.2 核心对象模型层次（GAS `SlidesApp` 高频子集）

```text
SlidesApp (全局单例 + 标准枚举命名空间)
 └── Presentation
      └── Slide (含 PageBackground / NotesPage)
           └── PageElement (抽象基类: 全局 pt 坐标 / 旋转 / 层级 / remove / duplicate)
                ├── Shape ──> TextRange ──> TextStyle / ParagraphStyle / ListStyle
                ├── Image (支持原地无损 replace)
                ├── Line  (支持 STRAIGHT / BENT / CURVED 与 ConnectionSite 连接点绑定)
                ├── Table ──> TableRow / TableColumn / TableCell ──> TextRange
                └── Group ──> PageElement[]
```

#### 核心类方法签名契约

```typescript
/** 全局入口单例 */
export interface SlidesAppGlobal {
  getActivePresentation(): Presentation;
  readonly ShapeType: typeof ShapeTypeEnum;
  readonly LineCategory: typeof LineCategoryEnum;
  readonly ContentAlignment: typeof ContentAlignmentEnum;       // TOP | MIDDLE | BOTTOM
  readonly ParagraphAlignment: typeof ParagraphAlignmentEnum;   // START | LEFT | CENTER | RIGHT | END | JUSTIFIED
  readonly ListPreset: typeof ListPresetEnum;                   // DISC_CIRCLE_SQUARE | DIGIT_ALPHA_ROMAN | ...
  readonly PredefinedLayout: typeof PredefinedLayoutEnum;       // BLANK | TITLE | TITLE_AND_BODY | SECTION_HEADER | ...
  readonly PlaceholderType: typeof PlaceholderTypeEnum;         // TITLE | SUBTITLE | BODY | FOOTER | SLIDE_NUMBER | ...
  readonly ThemeColorType: typeof ThemeColorTypeEnum;           // DARK1 | LIGHT1 | ACCENT1..ACCENT6 | ...
  readonly DashStyle: typeof DashStyleEnum;                     // SOLID | DOT | DASH | LONG_DASH | ...
  readonly ArrowStyle: typeof ArrowStyleEnum;                   // NONE | STEALTH_ARROW | FILL_ARROW | OPEN_ARROW | ...
}

export interface Presentation {
  getId(): string;
  getPageWidth(): number;   // 单位: pt (16:9 标准为 960)
  getPageHeight(): number;  // 单位: pt (16:9 标准为 540)
  getSlides(): Slide[];
  getSlideById(id: string): Slide | null;
  getPageElementById(id: string): PageElement | null;
  appendSlide(layoutOrSourceSlide?: PredefinedLayoutName | Slide): Slide;
  insertSlide(insertionIndex: number, layoutOrSourceSlide?: PredefinedLayoutName | Slide): Slide;
  /** 跨全稿所有文本框与表格单元格批量替换文本，返回命中替换总次数 */
  replaceAllText(findText: string, replaceText: string, matchCase?: boolean): number;
}

export interface Slide {
  getObjectId(): string;
  getBackground(): PageBackground;
  getPageElements(): PageElement[];
  getPageElementById(id: string): PageElement | null;
  getShapes(): Shape[];
  getImages(): Image[];
  getTables(): Table[];
  getLines(): Line[];
  getGroups(): Group[];
  getPlaceholder(placeholderType: PlaceholderTypeName): PageElement | null;

  insertTextBox(text: string, left?: number, top?: number, width?: number, height?: number): Shape;
  insertShape(shapeType: ShapeTypeName, left?: number, top?: number, width?: number, height?: number): Shape;
  insertImage(imageSource: ImageSource, left?: number, top?: number, width?: number, height?: number): Image;
  insertLine(category: LineCategoryName, startLeft: number, startTop: number, endLeft: number, endTop: number): Line;
  insertTable(numRows: number, numColumns: number, left?: number, top?: number, width?: number, height?: number): Table;

  replaceAllText(findText: string, replaceText: string, matchCase?: boolean): number;
  getNotesPage(): NotesPage;
  isSkipped(): boolean;
  setSkipped(skipped: boolean): this;
  duplicate(): Slide;
  move(index: number): this;
  remove(): void;

  /** 【生成扩展挂载点】将规范化 SVG 片段编译为原生 DrawingML 元素并注入当前页 */
  insertSvgFragment(
    svgMarkup: string,
    leftPt?: number,
    topPt?: number,
    widthPt?: number,
    heightPt?: number,
    options?: SvgFragmentCompileOptions,
  ): PageElement[];
}

export interface PageElement {
  getObjectId(): string;
  getPageElementType(): 'SHAPE' | 'IMAGE' | 'TABLE' | 'LINE' | 'GROUP' | 'UNSUPPORTED';
  getLeft(): number;        setLeft(leftPt: number): this;
  getTop(): number;         setTop(topPt: number): this;
  getWidth(): number;       setWidth(widthPt: number): this;
  getHeight(): number;      setHeight(heightPt: number): this;
  getRotation(): number;    setRotation(angleDeg: number): this;
  getTitle(): string;       setTitle(title: string): this;
  getDescription(): string; setDescription(altText: string): this;
  bringToFront(): this;     bringForward(): this;
  sendBackward(): this;     sendToBack(): this;
  duplicate(): PageElement;
  remove(): void;

  asShape(): Shape;
  asImage(): Image;
  asTable(): Table;
  asLine(): Line;
  asGroup(): Group;
}

export interface Shape extends PageElement {
  getShapeType(): string;
  getPlaceholderType(): PlaceholderTypeName | null;
  getText(): TextRange;
  getFill(): SolidOrGradientFill;
  getBorder(): Border;
  setContentAlignment(alignment: 'TOP' | 'MIDDLE' | 'BOTTOM'): this;
  getConnectionSites(): ConnectionSite[];
}

export interface Image extends PageElement {
  /**
   * 原地无损替换图片媒体：保持原元素 Z-order 层级、圆角/裁剪形状、边框、动画绑定与已有 Alt Text。
   * @param imageSource 受控白名单相对路径或 data URI
   * @param crop 为 true 时按原框宽高比居中裁剪填充（Center-Crop），不拉伸变形
   */
  replace(imageSource: ImageSource, crop?: boolean): this;
  getBorder(): Border;
}

export interface Line extends PageElement {
  getLineCategory(): 'STRAIGHT' | 'BENT' | 'CURVED';
  getStart(): { left: number; top: number };
  setStart(leftPt: number, topPt: number): this;
  getEnd(): { left: number; top: number };
  setEnd(leftPt: number, topPt: number): this;
  setStartConnection(site: ConnectionSite): this;
  setEndConnection(site: ConnectionSite): this;
  getLineFill(): LineFill;
  setWeight(weightPt: number): this;
  setDashStyle(style: DashStyleName): this;
  setStartArrow(style: ArrowStyleName): this;
  setEndArrow(style: ArrowStyleName): this;
}

export interface Table extends PageElement {
  getNumRows(): number;
  getNumColumns(): number;
  getCell(rowIndex: number, columnIndex: number): TableCell;
  appendRow(): TableRow;
  insertRow(index: number): TableRow;
  removeRow(index: number): void;
  appendColumn(): TableColumn;
  insertColumn(index: number): TableColumn;
  removeColumn(index: number): void;
}

export interface TextRange {
  asString(): string;
  isEmpty(): boolean;
  setText(newText: string): this;
  appendText(text: string): TextRange;
  insertText(startOffset: number, text: string): TextRange;
  clear(startOffset?: number, endOffset?: number): this;
  /** 提取 UTF-16 [startOffset, endOffset) 子区间以单独设置局部字号、粗体或颜色（底层自动切分 DrawingML <a:r> Run） */
  getRange(startOffset: number, endOffset: number): TextRange;
  replaceAllText(findText: string, replaceText: string, matchCase?: boolean): number;
  getTextStyle(): TextStyle;
  getParagraphStyle(): ParagraphStyle;
  getListStyle(): ListStyle;
}
```

### 1.3 前置参数校验规则与已 `remove()` 墓碑句柄拦截（Tombstone Guard）

所有校验均在 `@re-ppt-master/script-api` 层同步拦截（处于 `Workspace` 的 `VALIDATING` 阶段，失败抛结构化异常，绝不弄脏内存副本）：

| 拦截类别 | 触发条件 | 抛出错误类型与自解释提示信息 |
|---|---|---|
| **已删除句柄访问（Tombstone）** | 对已调用 `.remove()` 的 `Slide` / `PageElement`（或其父 `Slide`/`Group` 已被 `.remove()` 的子孙句柄，含其派生出的 `TextRange`/`TableCell`）做任何读写操作 | `StaleHandleError`: `Element [p256_s3] has already been removed and cannot be accessed or modified.` |
| **非法几何尺寸** | `Shape` / `Image` / `Table` 的 `width <= 0` 或 `height <= 0`；任何坐标或角度为 `NaN` / `±Infinity`（注：`Line` 允许水平/垂直单维跨度为 `0`，但禁止起点与终点完全重合为 `0x0`） | `ScriptValidationError`: `Invalid dimensions (width=-20, height=50): width and height must be finite positive numbers in pt.` |
| **非法字号或线宽** | `fontSize <= 0` 或 `fontSize > 4000`；`borderWeight < 0`；`alpha < 0` 或 `alpha > 1` | `ScriptValidationError`: `Invalid fontSize (0): expected 0 < pt <= 4000.` |
| **非法颜色格式** | 非 `#RGB` / `#RRGGBB` 十六进制且不属于 `ThemeColorType`（例如直接传 CSS 颜色名 `"red"` 或 `"rgb(255,0,0)"`） | `ScriptValidationError`: `Invalid color "red": use "#RRGGBB" hex (e.g. "#EF4444") or SlidesApp.ThemeColorType.` |
| **富文本 / 表格越界与合并格保护** | `getRange(start, end)` 不满足 `0 <= start <= end <= length`；`getCell(r, c)` 越界，或对被合并吞并的从属单元格（`isMergedSlave === true`）直接调用 `getText().setText(...)` | `ScriptValidationError`: `Cell [0,1] is merged into head cell [0,0]; mutate table.getCell(0, 0) instead.` |
| **元素类型强转不匹配** | 对 `IMAGE` 调用 `.asShape()`，或对 `UNSUPPORTED(CHART)` 调用 `.asTable()` | `TypeMismatchError`: `Element [p256_s4] is IMAGE, cannot cast via asShape().` |
| **未实现冷门 GAS 方法** | 访问未纳入子集的方法（通过 `Proxy` 拦截，绝不静默返回 `undefined` 后报晦涩的 `is not a function`） | `UnsupportedApiError`: `Shape.setText is not supported. Fix: call shape.getText().setText(...) instead.` |

### 1.4 从零生成与模板美化扩展命名空间（`DeckBuilder` & `TemplateRegistry`）

为承接 `upstream/ppt-master` 的三类核心资产模板（`brand` / `layout` / `deck`）、视觉方向（`style`）及原生图表/表格/公式/动画编译器，沙箱全局提供显式扩展命名空间 `DeckBuilder` 与 `TemplateRegistry`：

```typescript
export interface TemplateRegistryGlobal {
  /** 离线查询内置与本地已注册的模板资产（brands / layouts / decks / styles / charts / tables） */
  list(kind?: 'brand' | 'layout' | 'deck' | 'style' | 'chart' | 'table'): TemplateSummary[];
  /** 读取指定 layout 或 deck 的页面原型清单与语义槽位（slot）容量契约 */
  inspectTemplate(kind: 'layout' | 'deck' | 'brand' | 'style', id: string): TemplateContractDetail;
}

export interface DeckBuilderGlobal {
  /** 初始化新演示文稿构建会话（绑定画布规格与正交模板组合） */
  create(config?: {
    canvas?: 'ppt169' | 'ppt43' | 'a4_landscape' | 'a4_portrait' | 'xiaohongshu' | { widthPt: number; heightPt: number };
    brand?: string;   // 如 'anthropic' | 'tencent' | 'mckinsey'
    style?: string;   // 如 'mbb-consulting' | 'product-launch'
    layout?: string;  // 如 'presentation_core' | 'report_core'
    deck?: string;    // 如 '中国电信' | '中汽研'
  }): DeckBuildSession;

  /** 在当前已打开的存量文稿上挂载生成扩展会话（用于存量稿混合增补高视觉页面） */
  fromActive(): DeckBuildSession;
}

export interface DeckBuildSession {
  getPresentation(): Presentation;
  /** 基于已绑定 layout/deck 的结构化原型页填充槽位，编译为带 Master/Layout 拓扑的原生 Slide */
  addStructuredSlide(pageKey: string, slots: Record<string, string | SlotPayload>, options?: SlideBuildOptions): Slide;
  /** 提交整页项目规范化 SVG（960x540pt 或 1280x720 viewBox 自动对齐），经 svg_quality 校验后编译为原生 DrawingML Slide */
  addSvgSlide(svgMarkup: string, options?: SlideBuildOptions): Slide;
  /** 向指定 Slide 插入原生可编辑图表（含内嵌 Excel .xlsx 数据表，支持 22 种 Classic/ChartEx 图表） */
  insertNativeChart(slide: Slide, spec: NativeChartSpec, boxPt: BoxPt): PageElement;
  /** 向指定 Slide 插入纯离线编译的原生 Office Math (OMML) LaTeX/mhchem 公式 */
  insertFormula(slide: Slide, latex: string, boxPt: BoxPt, style?: FormulaStyleOptions): Shape;
  /** 配置对象级进入/强调/退出动画预设（对齐 pptx_animations 203 种预设）与页面切换（含 morph） */
  setSlideAnimations(slide: Slide, animations: ObjectAnimationSpec[]): this;
  setSlideTransition(slide: Slide, transition: SlideTransitionSpec): this;
}
```

---

## 2. 代码同源 AST 离线 `doc` 检索协议（`@re-ppt-master/doc-index`）

### 2.1 构建期代码同源抽取（Single Source of Truth）

严禁手工维护容易与源码脱节的长篇 API Markdown。`@re-ppt-master/doc-index` 在构建期直接通过 TypeScript Compiler API 扫描：
1. `packages/script-api/src/**/*.ts` 的全部公开接口、方法签名、枚举成员与结构化 JSDoc 标签（`@category`、`@via`、`@pitfall`、`@keywords`）；
2. `packages/doc-index/src/misguess-catalog.ts`（常见 GAS / `python-pptx` / DOM 误猜映射表）；
3. `packages/cli` / `packages/mcp-server` 的 `fallback_op` 长尾兜底工具 Schema 注册表。

扫描产物编译为纯静态离线索引分片（体积 < 80 KB），查询耗时 **< 5 ms**、**100% 纯离线零网络请求**，且 CI 中运行 `doc-index --verify-freshness` 确保源码改动与文档索引强一致。

### 2.2 四路粗排召回 + RRF（Reciprocal Rank Fusion）融合精排

面对 Agent 传入的符号名（如 `Shape.setText`）、英文关键词（`vertical align`）或中文自然语言（`"设置文本框垂直居中"`），检索引擎并行执行四路通道：

1. **通道 1 · 精确符号与误猜纠偏通道（Exact & Misguess Short-Circuit）**：
   - 大小写不敏感匹配 `ClassName.methodName` 或 `EnumName`；
   - **误猜纠偏拦截（内置高频易错映射，命中即短路置顶）**：

| 常见大模型误猜写法 | 来源习惯 | 自动纠偏输出（`Fix`） |
|---|---|---|
| `Shape.setText(str)` / `Shape.getTextString()` | DOM / 臆测简写 | `call shape.getText().setText(str) / shape.getText().asString() instead` |
| `Shape.setFontSize(n)` / `Shape.setFontColor(c)` | 扁平样式误猜 | `call shape.getText().getTextStyle().setFontSize(pt) / .setForegroundColor(hex) instead` |
| `TableCell.setText(str)` | 扁平表格误猜 | `call cell.getText().setText(str) instead` |
| `Slide.addShape(...)` / `slide.shapes.add_textbox(...)` | `python-pptx` 串味 | `call slide.insertShape(type, l, t, w, h) / slide.insertTextBox(text, l, t, w, h) instead` |
| `Image.setUrl(...)` / `Image.setSource(...)` | HTML `<img>` 串味 | `call image.replace(imageSource, crop?) instead` |
| `Shape.delete()` / `Slide.deleteSlide()` | 通用 CRUD 误猜 | `call element.remove() / slide.remove() instead` |
| `Presentation.save()` / `Presentation.saveAndClose()` | GAS 显式保存习惯 | `no-op needed: host commits, saves & readback-verifies automatically on script exit` |

2. **通道 2 · 分字段加权 BM25F 检索通道（Field-weighted BM25F）**：
   - 中英文双语分词（英文按 `camelCase` 拆词 + 词干归一化，中文按领域词典 + 二元切分）；
   - 字段权重：`symbol` ($w=4.0$)、`keywords/aliases` ($w=3.0$)、`signature/enumValues` ($w=2.0$)、`summary` ($w=1.8$)、`pitfall` ($w=1.2$)，超参数 $k_1 = 1.2, b = 0.75$。
3. **通道 3 · 字符 Trigram 模糊容错通道（3-gram Similarity）**：
   - 计算查询串与符号名/别名的字符 3-gram 余弦相似度，兜住拼写近似（如 `setContentAlign` → `Shape.setContentAlignment`）。
4. **通道 4 · 兜底工具路由通道（Fallback Op Router）**：
   - 匹配超出标准 `SlidesApp` 脚本边界的长尾原子能力（如页面平滑切换 `morph` 转场微调、存量原生图表序列热更新、导出 PDF/PNG 渲染图、母版底层属性覆写），直接路由至 `fallback_op`。

**RRF 融合公式**（未触发精确/误猜短路时）：

$$\text{Score}_{\text{RRF}}(d) = \sum_{c \in \{\text{symbol}, \text{bm25f}, \text{trigram}, \text{fallback}\}} \frac{\alpha_c}{60 + \text{rank}_c(d)}$$

### 2.3 面向 Agent 的极简输出格式（严禁吐大段废话）

支持单条查询与 `--batch "<q1>" "<q2>" ...` 单次批量合并查询，每条命中严格控制在 **2 ~ 5 行紧凑纯文本**：

```text
# 场景 A：自然语言命中标准 API（自动展开关联枚举取值）
Shape.setContentAlignment [style]
  via: slide.getPageElementById(id).asShape()
  sig: setContentAlignment(alignment: ContentAlignmentName): this
  ContentAlignmentName (SlidesApp.ContentAlignment): TOP | MIDDLE | BOTTOM

# 场景 B：命中误猜方法名直接纠偏
Unsupported: Shape.setText
  Fix: call shape.getText().setText(newText) instead

# 场景 C：超出标准脚本边界，精准路由至兜底元工具
[fallback_op] update_slide_transition
  desc: 设置幻灯片页面切换效果（含 morph 平滑切换与持续时长）
  cli:  re-ppt fallback update_slide_transition --file deck.pptx --schema
```

---

## 3. 统一宿主 CLI 与极简 Code Mode MCP 协议

### 3.1 面向 Agent 的三大交互铁律（防轮次与 Token 回潮）

1. **默认直接提交 + 保存后自动回读校验**：
   - **砍掉独立的 `diff` 子命令或元工具**，禁止缓存改前快照逼迫 Agent 多走一轮 diff 确认；
   - `exec` / `execute_script` 与 `build` / `build_deck` **默认直接落盘保存并自动执行回读校验（Readback Verify）**，一次往返直接返回变更摘要；
   - `--dry-run` / `dry_run: true` 仅作为可选开关供跨页高风险删改预演。
2. **原生支持 `stdin`（`-`）与 `-e` 内联执行**：
   - 彻底消灭“先调 `write_file` 写 `/tmp/edit.js` → 再调 CLI 执行 → 遗留临时垃圾文件”的固定两轮损耗；
   - 单行操作直接 `-e '...'`，几十行多步循环用 `- <<'JS' ... JS` heredoc 一次跑完，超长复杂生成脚本仍兼容传 `<script.js>` 文件路径。
3. **回执紧凑无冗余**：
   - 成功回执仅包含：提交状态、耗时、触碰页码与 `Mutation` 分类计数、限长 `console.log` 输出（默认上限 `4,000` 字符）以及回读校验结果（`readback=OK`）。

### 3.2 统一 CLI 命令契约（`@re-ppt-master/cli`，二进制名 `re-ppt`）

```bash
# 1. 读取紧凑 SlideTree 快照或按字段切片（可与 doc 查询在同一回合并行执行）
re-ppt inspect deck.pptx
re-ppt inspect deck.pptx --pages 0,3-5 --fields text,style

# 2. 按需离线查 API 签名、误猜纠偏或批量查长尾接口
re-ppt doc Shape.setText
re-ppt doc --batch "设置文本框垂直居中" "原地替换图片保持裁剪" --limit 2

# 3. 执行 Slide Script（默认直接原子保存 + 自动回读校验！）
# 方式 A：-e 单行内联执行
re-ppt exec --file deck.pptx -e 'SlidesApp.getActivePresentation().replaceAllText("2025 Q3", "2026 Q1")'

# 方式 B：- (stdin heredoc) 多行批量循环执行（可选 --out 另存为，可选 --dry-run 仅预演）
re-ppt exec - --file deck.pptx <<'JS'
const slide = SlidesApp.getActivePresentation().getSlides()[3];
for (const shape of slide.getShapes()) {
  if (shape.getPlaceholderType() === "TITLE") {
    shape.getText().getTextStyle().setFontSize(32).setBold(true);
  }
}
JS

# 4. 从零生成或基于三类模板构建高颜值原生 PPTX
re-ppt build - --out pitch.pptx --brand anthropic --layout presentation_core <<'JS'
const session = DeckBuilder.fromActive();
session.addStructuredSlide("cover", { title: "AI Agent 架构演进", subtitle: "2026 年度技术复盘" });
JS

# 5. 长尾低频能力兜底操作
re-ppt fallback update_slide_transition --file deck.pptx --params '{"pages":[0,1],"effect":"morph","durationSec":0.8}'
```

**标准紧凑执行回执格式**：
```text
OK [COMMITTED+VERIFIED] file=deck.pptx slides=12 touched=[Page 3] mutations=14 (insertShape=6, setText=6, setStyle=2) time=48ms readback=OK
```

### 3.3 极简 Code Mode MCP Server 协议（`@re-ppt-master/mcp-server`）

MCP Server 采用标准 `stdio` 传输，遵循 Anthropic PTC / Cloudflare Code Mode / Apple Keynote MCP 极简范式，**全服严格只暴露以下 5 个元工具**（单元测试强制断言 `registeredTools.length === 5`，严禁退化扩充为细粒度原子工具集）：

| 序号 | 元工具名称 | 核心职责 | 关键输入参数（JSON Schema 摘要） | 默认行为与返回格式 |
|---:|---|---|---|---|
| 1 | `inspect_deck` | 读取存量 `.pptx` 的 `SlideTree` 结构树或按页/节点/字段紧凑下钻 | `file_path: string` (必填)<br>`pages?: string` (如 `"0,2-4"`)<br>`element_ids?: string[]`<br>`fields?: Array<"text"\|"style"\|"geo"\|"table"\|"notes"\|"theme">`<br>`format?: "text" \| "json"` (默认 `"text"`) | 单次拉通全稿或切片，默认返回零框线 2 空格缩进 `SlideTree` 紧凑行文本 |
| 2 | `execute_script` | 在 QuickJS-ng WASM 沙箱与隔离 `Workspace` 内对 `.pptx` 执行同步 JS 脚本（支持 `SlidesApp` + 生成扩展混合编排） | `file_path: string` (必填)<br>`script: string` (必填，直接传 JS 源码字符串，零临时文件)<br>`output_path?: string` (缺省原地原子覆盖 `file_path`)<br>`dry_run?: boolean` (默认 `false`)<br>`return_touched_tree?: boolean` (默认 `true`)<br>`allow_dirs?: string[]` | **默认直接原子落盘 + 自动回读校验**；返回紧凑执行摘要、`console` 日志及被修改页面的最新紧凑 `SlideTree`（省去再调一次 `inspect_deck`） |
| 3 | `search_api` | 离线同源检索 `Slide Script` 接口签名、纠偏误猜方法名、查询可用模板清单或路由兜底操作 | `queries: string[]` (必填，支持一次批量查 1~10 个关键词或符号)<br>`limit?: number` (每条查询返回上限，默认 `2`) | 纯离线 < 5ms 返回紧凑签名、枚举取值、`Fix` 纠偏提示或 `fallback_op` 路由 |
| 4 | `build_deck` | 从零创建演示文稿或基于 `brand`/`layout`/`deck`/`style` 模板与 PTC 脚本批量编译生成高美感原生 `.pptx` | `output_path: string` (必填)<br>`script: string` (必填，调用 `DeckBuilder` / `SlidesApp` 批量构建)<br>`canvas?: string` (默认 `"ppt169"`)<br>`brand?: string`<br>`style?: string`<br>`layout?: string`<br>`deck?: string`<br>`dry_run?: boolean` (默认 `false`) | 自动在同一个隔离 `Workspace` 内合并完成 `svg_quality` 质量门禁、SVG→原生 DrawingML 编译、原子落盘、OPC 回读校验，并直接返回整稿 `SlideTree` 概览 |
| 5 | `fallback_op` | 承接 `SlideTree` 标注为 `UNSUPPORTED(...)` 的对象或低频长尾原生操作 | `operation: "list_ops" \| "get_schema" \| "update_slide_transition" \| "update_chart_data" \| "export_slide_previews" \| "extract_media"`<br>`file_path?: string`<br>`output_path?: string`<br>`params?: Record<string, unknown>` | 执行同样受隔离临时文件与保存后 OPC 回读校验保护；当某 `operation` 调用频次升高后，按演进规范收编至 `Slide Script` 扩展命名空间 |
