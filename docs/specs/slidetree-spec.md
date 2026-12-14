# SlideTree 紧凑结构快照协议规范（v1.0）

- **适用模块**：`@re-ppt-master/slidetree`、`@re-ppt-master/adapter-ooxml`、`@re-ppt-master/cli`（`inspect`）、`@re-ppt-master/mcp-server`（`inspect_deck`）
- **关联决策**：`AGENTS.md`、`docs/adr/0003-unified-ptc-generation-and-editing.md`

---

## 1. 设计目标与反模式禁令

`SlideTree` 借鉴浏览器 Agent 的 **Accessibility Tree（无障碍树）** 思想，是 `re-ppt-master` 面向大模型提供的唯一标准演示文稿感知视图，用于替代高成本易误判的“页面渲染截图”与高冗余易算偏的“逐页原始 JSON”。

所有实现必须遵守以下 **四条硬性格式禁令**：

1. **严禁任何框线字符**：输出中**绝对禁止**出现 `├──`、`│`、`└──`、`┌`、`─` 等任何 Unicode 制表框线符号（实测 14 页 PPT 仅框线符号即浪费约 18% 字节与大量分词 Token）。
2. **严格 2 空格 ASCII 缩进**：层级关系**仅通过前导 2 个 ASCII 空格（`0x20`）的整数倍**表达，单行一条节点记录，换行统一为 `\n`（LF）。
3. **统一全局 `pt` 坐标与去冗余小数**：所有坐标与尺寸统一换算为相对于幻灯片左上角 `(0,0)` 的**全局画布绝对 `pt` 坐标**（包括任意深度的 `GROUP` 子元素），并强制去除 `.0` 冗余尾随小数。
4. **默认紧凑行文本，`--json` 显式开启**：无论全稿树还是 `--fields` 按字段切片，**默认一律输出无重复字段名的紧凑行文本**；机器解析 JSON 仅在调用方显式传入 `--json`（或 MCP `format: "json"`）时输出。

---

## 2. 坐标系、单位换算与数值格式化规则

### 2.1 精确单位换算公式

底层 OOXML 使用 `EMU`（$1\text{ inch} = 914,400\text{ EMU}$），`SlideTree` 公开输出统一使用 `pt`（$1\text{ inch} = 72\text{ pt}$）：

$$\text{pt} = \frac{\text{emu}}{12700}$$

### 2.2 编组（`GROUP`）子元素全局坐标递归展开公式

OOXML 编组（`<p:grpSp>`）的子元素在 XML 中存储的是相对于组内局部坐标系 `<a:chOff x="cx0" y="cy0"/>` 与 `<a:chExt cx="cw" cy="ch"/>` 的局部坐标，直接暴露会导致大模型对齐计算大面积偏移。`@re-ppt-master/adapter-ooxml` 在生成 `SlideTree` 快照时，**必须自顶向下递归乘算父编组仿射变换**，将任意嵌套子元素的 `(x, y, w, h)` 展开为幻灯片全局坐标：

设父编组已展开的全局边界为 $(G_x, G_y, G_w, G_h)$，其组内子空间定义为 $(\text{chOff}_x, \text{chOff}_y, \text{chExt}_w, \text{chExt}_h)$（当 $\text{chExt}_w = 0$ 时比例系数取 $1$），子元素在 XML 中的原始局部框为 $(x_{\text{raw}}, y_{\text{raw}}, w_{\text{raw}}, h_{\text{raw}})$，则子元素全局 `EMU` 坐标为：

$$s_x = \frac{G_w}{\text{chExt}_w}, \quad s_y = \frac{G_h}{\text{chExt}_h}$$

$$X_{\text{global}} = G_x + (x_{\text{raw}} - \text{chOff}_x) \cdot s_x, \quad Y_{\text{global}} = G_y + (y_{\text{raw}} - \text{chOff}_y) \cdot s_y$$

$$W_{\text{global}} = w_{\text{raw}} \cdot s_x, \quad H_{\text{global}} = h_{\text{raw}} \cdot s_y$$

最后再统一除以 `12700` 转为 `pt`。

### 2.3 去冗余小数格式化算法（`formatPt`）

为兼顾排版对齐精度与最小字符开销，所有长度、坐标、字号与旋转角度数值统一执行如下确定性格式化：

1. 四舍五入保留最多 **1 位小数**：`const rounded = Math.round(value * 10) / 10`；
2. 消除负零：`const normalized = Object.is(rounded, -0) ? 0 : rounded`；
3. **整数去小数点**：`Number.isInteger(normalized) ? String(normalized) : normalized.toFixed(1)`。

> 示例：`48.000 -> "48"`，`180.04 -> "180"`，`36.52 -> "36.5"`，`0.0 -> "0"`。
> 几何四元组统一拼装为 `(<x>,<y> <w>x<h>)`，逗号后无空格，`x,y` 与 `wxh` 之间有且仅有 1 个空格，例如 `(48,36 864x48)`。

---

## 3. 稳定 ID 编码规范（Deterministic Handle IDs）

`SlideTree` 中方括号 `[<id>]` 内的标识符必须可直接传入 `SlidesApp` 的 `prs.getSlideById(id)`、`prs.getPageElementById(id)` 与 `slide.getPageElementById(id)`，因此**严禁每次读取随机生成 UUID**：

1. **页面 ID（`slideId`）**：由 `ppt/presentation.xml` 中 `<p:sldId id="256" r:id="rId2"/>` 的原生整数 ID 确定性编码生成（如 `p256` 或按稳定映射表保持既有短 ID；新建页单调递增分配永不复用已删 ID）。
2. **元素 ID（`elementId`）**：由所属页面稳定前缀与页内 `<p:cNvPr id="4"/>` 组合生成全局唯一确定性句柄（如 `p256_s4`；若底层原稿自带全局唯一十六进制对象 ID 如 `0000b4` 则原样保留）。
3. **跨轮稳定性契约**：只要某元素未被删除重建，任意次调用 `inspect_deck` 返回的 `[<id>]` 与 `execute_script` 运行时内存中的 `getObjectId()` **100% 字节级一致**。

---

## 4. 标准结构树语法规范（Default Tree Mode）

### 4.1 EBNF 语法定义

```ebnf
SlideTree      ::= PresHeader "\n" { PageBlock }
PresHeader     ::= "Presentation (slideCount=" Int ", size=" Num "x" Num "pt" [ ", theme=" QuotedStr ] ")"
PageBlock      ::= "  Page " PageIndex " [" SlideId "]" [ " layout=" Token ] " bg=" BgToken " (" ChildCount ")" { " " PageFlag } "\n"
                   { ElementLines }
PageFlag       ::= "[notes]" | "[hidden]"
ElementLines   ::= Indent ElementBody "\n" { ChildElementLines }
Indent         ::= "    " { "  " }   (* 顶层页面元素 4 空格；每层 GROUP 子节点递增 2 空格；单页无头切片时整体左移 2 空格 *)
ElementBody    ::= ShapeLine | ImageLine | TableLine | LineLine | GroupLine | UnsupportedLine
```

### 4.2 全稿紧凑快照标准示例

```text
Presentation (slideCount=12, size=960x540pt)
  Page 0 [p256] bg=#FFFFFF (4) [notes]
    SHAPE [p256_s2] TITLE (48,36 864x48) "核心架构升级概览"
    SHAPE [p256_s3] (72,180 252x280) [list] "低延迟推理引擎\n端到端响应延迟下降55%，P99稳定在80ms..."
    IMAGE [p256_s4] (356,180 252x180) alt="集群拓扑实景"
    TABLE [p256_s5] 4x3 (640,180 252x180) [merged]
  Page 1 [p257] bg=#F7F6F2 (3)
    LINE [p257_s2] STRAIGHT connector p257_s3#2->p257_s4#0 (120,90 240x0) arrow=end
    GROUP [p257_g5] (72,140 252x320) (2)
      SHAPE [p257_s6] ROUND_RECTANGLE (72,140 252x320) "核心指标卡"
      IMAGE [p257_s7] (92,160 48x48) [crop] alt="盾牌图标"
    UNSUPPORTED(CHART) [p257_s8] (360,140 520x320)
```

### 4.3 各节点类型字段与标记详解

#### （1）页面行（`Page`）
- `Page <index>`：`0-based` 连续页序号（与 `prs.getSlides()[index]` 严格对齐）。
- `bg=<BgToken>`：按“单页显式 `<p:bg>` → 版式 `<p:bg>` → 母版 `<p:bg>`”继承链解析后的有效背景：
  - 纯色：`bg=#FFFFFF`（主题色引用自动结合 `ppt/theme/theme1.xml` 解析为最终 `#RRGGBB` 十六进制色值）；
  - 渐变：`bg=gradient(#1E293B->#0F172A)`；
  - 图片填充：`bg=image`；
- `(<childCount>)`：当前页顶层画布元素数量（不含 `GROUP` 内部嵌套计数，帮模型一眼判断空页或复杂页）。
- **页面隐藏标记**：
  - `[notes]`：关联的 `ppt/notesSlides/notesSlideN.xml` 中存在非空演讲者备注正文（非纯页码占位符）；
  - `[hidden]`：页面带 `show="0"` 隐藏标记（对应 `slide.isSkipped() === true`）。

#### （2）形状与文本框（`SHAPE`）
`SHAPE [<id>] [<ROLE>] [<GEOM>] (<x>,<y> <w>x<h>) [rot=<deg>] [<flags>...] ["<textSummary>"]`
- `<ROLE>`（可选，仅占位符输出）：解析 `<p:nvSpPr><p:nvPr><p:ph type="..."/></p:nvPr></p:nvSpPr>` 映射为标准角色词：`TITLE`、`CENTER_TITLE`、`SUBTITLE`、`BODY`、`OBJECT`、`HEADER`、`FOOTER`、`SLIDE_NUMBER`、`DATE_AND_TIME`。
- `<GEOM>`（可选，减少视觉噪音）：当 `<a:prstGeom prst="rect">`（普通矩形或无框文本框）时**默认省略**；非矩形预设几何输出标准大写名（如 `ROUND_RECTANGLE`、`ELLIPSE`、`CHEVRON`、`RIGHT_ARROW`、`CUSTOM_PATH`）。
- `rot=<deg>`（可选）：仅当顺时针旋转角非 `0` 时输出（如 `rot=90`）。
- `<flags>`（隐藏语义透出，防止误改丢特性）：
  - `[list]`：文本框内含任一项目符号（`<a:buChar>`）或自动编号（`<a:buAutoNum>`）段落；
  - `[link]`：形状自身或内部文本 Run 绑定了超链接（`<a:hlinkClick>`）；
  - `[formula]`：段落内嵌原生 Office Math 公式节点（`<a14:m>` / `<m:oMath>`）。
- `"<textSummary>"`：
  - 清洗与转义：剥离纯空白占位控制符，段落间换行统一表示为字面量 `\n`，内部双引号转义为 `\"`，反斜杠转义为 `\\`；
  - 默认树模式下，单个形状文本超过 **80 个 Unicode 字符**时截断并在引号内末尾追加 `...`（如 `"低延迟推理引擎\n端到端响应延迟下降55%..."`）；无文本的纯几何装饰块直接省略末尾字符串。

#### （3）图片（`IMAGE`）
`IMAGE [<id>] (<x>,<y> <w>x<h>) [rot=<deg>] [crop] [link] [alt="<altText>"]`
- `[crop]`：`<a:blipFill><a:srcRect>` 存在非零裁剪偏移（`l`/`t`/`r`/`b` 任一 $\neq 0$）；
- `alt="<altText>"`：当 `<p:cNvPr descr="...">`（或回退 `title`）非空时输出，最多保留 60 字符，提醒模型该图的业务语义。

#### （4）表格（`TABLE`）
`TABLE [<id>] <rows>x<cols> (<x>,<y> <w>x<h>) [merged] ["<firstRowPreview>"]`
- `<rows>x<cols>`：物理网格行数 `×` 列数（如 `4x3`）；
- `[merged]`：只要表内任意 `<a:tc>` 含有 `gridSpan > 1`、`rowSpan > 1`、`hMerge="1"` 或 `vMerge="1"`，**必须**标记 `[merged]`，警示模型在读写单元格前用 `--fields table` 查看合并拓扑；
- `"<firstRowPreview>"`（可选）：首行非空表头以 `|` 拼接的简短预览（上限 60 字符，如 `"模块|吞吐量|可用性"`）。

#### （5）线条与连接线（`LINE`）
`LINE [<id>] <CATEGORY> [connector <srcId>#<srcSite>-><dstId>#<dstSite>] (<x>,<y> <w>x<h>) [arrow=<start|end|both>]`
- `<CATEGORY>`：`STRAIGHT`（直线）| `BENT`（折线连接符 `bentConnector*`）| `CURVED`（曲线连接符 `curvedConnector*`）；
- `connector <srcId>#<srcSite>-><dstId>#<dstSite>`：当 `<p:cxnSp>` 含有 `<a:stCxn id="..." idx="..."/>` 或 `<a:endCxn>` 时输出绑定的目标元素句柄与连接点索引（仅单端绑定时未绑定端用 `?` 表示，如 `connector p257_s3#2->?`）；
- `arrow=<start|end|both>`：仅在首尾存在箭头装饰（`<a:headEnd>` / `<a:tailEnd>` `type != "none"`）时输出。

#### （6）编组（`GROUP`）
`GROUP [<id>] (<x>,<y> <w>x<h>) (<childCount>)`
- 编组内直接子元素另起新行、缩进增加 2 个空格，且子元素的 `(<x>,<y> <w>x<h>)` 已按 §2.2 展开为全局 `pt` 坐标。

#### （7）暂不直编原生对象的透明标注（`UNSUPPORTED(<TYPE>)`）
`UNSUPPORTED(<NATIVE_TYPE>) [<id>] (<x>,<y> <w>x<h>) [title="<name>"]`
- 对超出 `SlidesApp` 标准对象模型写边界的复杂 OOXML 载荷，**严禁静默隐藏或伪装为普通 `SHAPE`**，必须精准识别其 URI / 标签并标注如下标准枚举类型：
  - `UNSUPPORTED(CHART)`：DrawingML 标准图表（`.../drawingml/2006/chart`）或 Office 2016+ 扩展图表（`.../2014/chartex`）；
  - `UNSUPPORTED(SMARTART)`：SmartArt 关系图示（`.../drawingml/2006/diagram`）；
  - `UNSUPPORTED(VIDEO)` / `UNSUPPORTED(AUDIO)`：嵌入或外链音视频媒体帧；
  - `UNSUPPORTED(OLE_OBJECT)`：嵌入 Excel/Visio/MathType 等 OLE 对象（`<p:oleObj>`）；
  - `UNSUPPORTED(MODEL_3D)` / `UNSUPPORTED(INK)`：3D 模型或数字墨迹。
- **行为契约**：Agent 看到 `UNSUPPORTED(CHART)` 后，在 `SlidesApp` 中仍可通过 `slide.getPageElementById(id)` 安全读取其全局坐标、移动位置或避开遮挡（未修改时 100% 无损保留），若需修改图表内部序列数据则通过 `doc` / `search_api` 自动路由至专用扩展或 `fallback_op`。

---

## 5. 按页、按节点与 `--fields` 紧凑行文本切片规范

当 Agent 需要读取全稿完整未截断正文、精细字号色值、表格完整单元格矩阵或演讲者备注时，使用切片参数按需下钻，无需拉取全量 DOM。

### 5.1 切片过滤参数

| 参数（CLI / MCP） | 取值格式 | 过滤语义 |
|---|---|---|
| `--pages` / `pages` | `"0,2,4-6"` | 仅输出指定 `0-based` 页码集合（支持单页与闭区间） |
| `--elements` / `element_ids` | `"p256_s3,p256_s5"` | 仅定位输出指定元素句柄（若命中 `GROUP` 则含其子树） |
| `--fields` / `fields` | `"text"` 或 `"text,style"` 等逗号组合 | 切换至**按字段紧凑行文本模式**，可选域：`text`、`style`、`geo`、`table`、`notes`、`theme` |
| `--json` / `format: "json"` | 布尔开关（默认 `false`） | 显式关闭行文本，输出结构化 JSON |

### 5.2 `--fields` 各域的紧凑行文本格式（严禁默认输出 JSON）

在 `--fields` 模式下，为极致压缩重复 key（实测较 JSON 数组减少 **68% ~ 85%** 字符）：
- 顶层以 `Page <index> [<slideId>]` 分组（0 空格缩进），内部元素每行 2 空格缩进：`<elementId> <TYPE> <fieldTokens...>`；
- **当 `--fields` 包含 `text` 时，绝对禁止对正文做 80 字符截断**，完整输出全部段落文本！

#### （1）`--fields text`（全稿或指定页完整正文提取）
仅输出含非空文本的元素（纯背景装饰块自动过滤，信噪比最高）：

```text
Page 0 [p256]
  p256_s2 SHAPE "核心架构升级概览"
  p256_s3 SHAPE "低延迟推理引擎\n端到端响应延迟下降55%，单节点并发吞吐提升至3.2倍"
  p256_s5 TABLE "模块|吞吐量|可用性\n网关层|120k QPS|99.99%\n计算层|45k QPS|99.95%"
Page 2 [000010]
  0000b4 SHAPE "01"
  0000b5 SHAPE "季度业务进展"
  0000b6 SHAPE "全球活跃节点突破1200个"
```

#### （2）`--fields style`（有效计算样式快照，已解析母版/版式继承链）
输出经“元素显式属性 → 版式占位符 → 母版对应样式 → 主题默认”完整继承链求值后的有效样式（缺省透明/无边框项自动省略，不输出 `fill=none` 噪音）：

```text
Page 0 [p256] bg=#FFFFFF
  p256_s2 SHAPE TITLE fill=none font="PingFang SC" size=28 bold color=#1A1A1A align=LEFT valign=MIDDLE
  p256_s3 SHAPE fill=#F5F7FA stroke=#E5E7EB/1 font="PingFang SC" size=14 lineSpacing=1.3 color=#333333 align=LEFT valign=TOP [list]
  p256_s4 IMAGE stroke=#CBD5E1/1.5 [crop]
```
> 注：`stroke=#E5E7EB/1` 表示描边颜色 `#E5E7EB`、线宽 `1pt`；若同一个文本框内存在多种局部字号（混排 Run），主行输出首段主导样式并附加 `runs=[0..3:size=34,bold,#2563EB; 3..4:size=14,#64748B]`。

#### （3）`--fields table`（表格完整单元格与合并拓扑展开）
针对表格元素按 `[r,c]` 逐格输出（被合并覆盖的从属格标注 `->[headR,headC]`，主格标注 `span=<rowSpan>x<colSpan>`）：

```text
Page 0 [p256]
  p256_s5 TABLE 4x3 (640,180 252x180) cols=[84,84,84] rows=[36,48,48,48]
    [0,0] span=1x3 fill=#1E293B color=#FFFFFF bold "核心子系统性能基准对比"
    [0,1] ->[0,0]
    [0,2] ->[0,0]
    [1,0] "网关接入层" | [1,1] "120k QPS" | [1,2] "99.99%"
    [2,0] "推理计算层" | [2,1] "45k QPS" | [2,2] "99.95%"
    [3,0] "向量检索层" | [3,1] "85k QPS" | [3,2] "99.98%"
```

#### （4）`--fields notes`（完整演讲者备注）
```text
Page 0 [p256] [notes]
  "各位下午好，这一页重点展示本季度核心架构在网关接入、推理计算与向量检索三个维度的性能提升。"
```

#### （5）`--fields theme`（文稿级母版主题色板与字体映射）
```text
Theme "Office Theme"
  colors dk1=#000000 lt1=#FFFFFF dk2=#1F497D lt2=#EEECE1 accent1=#4F81BD accent2=#C0504D accent3=#9BBB59 accent4=#8064A2 accent5=#4BACC6 accent6=#F79646
  fonts major="Calibri Light" (ea="PingFang SC") minor="Calibri" (ea="PingFang SC")
  layouts ["TITLE", "TITLE_AND_BODY", "SECTION_HEADER", "TWO_COLUMNS", "BLANK"]
```

---

## 6. `--json` 显式机器解析模式 Schema

仅当命令行传入 `--json` 或程序化测试套件请求结构化对象时，序列化输出满足以下 TypeScript 接口的 UTF-8 JSON（紧凑单行或 2 空格缩进可选，字段单位同样严格为全局 `pt`）：

```typescript
export interface SlideTreeJson {
  version: '1.0';
  presentation: {
    slideCount: number;
    widthPt: number;
    heightPt: number;
    themeName?: string;
    themeColors?: Record<string, string>;
  };
  slides: SlideNodeJson[];
}

export interface SlideNodeJson {
  index: number;
  id: string;
  layoutName?: string;
  background: string;
  hidden: boolean;
  hasNotes: boolean;
  notesText?: string;
  elements: PageElementNodeJson[];
}

export interface PageElementNodeJson {
  id: string;
  kind: 'SHAPE' | 'IMAGE' | 'TABLE' | 'LINE' | 'GROUP' | 'UNSUPPORTED';
  unsupportedType?: 'CHART' | 'SMARTART' | 'VIDEO' | 'AUDIO' | 'OLE_OBJECT' | 'MODEL_3D' | 'INK' | string;
  placeholderRole?: string;
  geometryType?: string;
  boxPt: { x: number; y: number; w: number; h: number };
  rotationDeg?: number;
  flags?: Array<'list' | 'link' | 'merged' | 'crop' | 'formula' | 'locked'>;
  text?: string;
  alt?: string;
  connector?: {
    category: 'STRAIGHT' | 'BENT' | 'CURVED';
    start?: { elementId: string; siteIndex: number };
    end?: { elementId: string; siteIndex: number };
    arrow?: 'start' | 'end' | 'both';
  };
  tableMeta?: {
    rows: number;
    cols: number;
    merged: boolean;
    cells?: Array<{
      r: number;
      c: number;
      rowSpan: number;
      colSpan: number;
      mergedInto?: [number, number];
      text: string;
    }>;
  };
  style?: Record<string, unknown>;
  children?: PageElementNodeJson[];
}
```
