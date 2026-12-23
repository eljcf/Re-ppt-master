<div align="center">

<h1 align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="./assets/wordmark_dark.svg" />
    <source media="(prefers-color-scheme: light)" srcset="./assets/wordmark.svg" />
    <img src="./assets/wordmark.svg" alt="Re-ppt-master" width="356" />
  </picture>
</h1>

[![CI](https://img.shields.io/github/actions/workflow/status/eljcf/Re-ppt-master/ci.yml?branch=main&style=flat-square&label=CI)](https://github.com/eljcf/Re-ppt-master/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/eljcf/Re-ppt-master?style=flat-square&color=EA580C&label=Release)](https://github.com/eljcf/Re-ppt-master/releases)
[![Node.js 20+](https://img.shields.io/badge/Node.js-20%2B-334155?style=flat-square&logo=nodedotjs&logoColor=white)](https://nodejs.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-10B981?style=flat-square)](./LICENSE)

**无损批改与零 Python 原生生成 `.pptx` 的 AI Agent 引擎**

**简体中文** | [English](./README_EN.md)

[安装](#安装) · [实例](#实例) · [核心差异](#核心差异) · [快速开始](#快速开始) · [实测数据](#实测数据) · [兼容性与安全](#兼容性与安全) · [文档](#文档)

</div>

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="./docs/assets/architecture_zh_dark.svg" />
    <source media="(prefers-color-scheme: light)" srcset="./docs/assets/architecture_zh.svg" />
    <img src="./docs/assets/architecture_zh.svg" alt="re-ppt-master 双轨架构：存量 .pptx 经 inspect_deck 进入 Track A execute_script 无损批改，生成需求直接进入 Track B build_deck 零 Python 编译，共用 Worker + QuickJS-ng WASM 沙箱并原子提交输出合规 .pptx" width="100%" />
  </picture>
</p>

## 安装

环境要求：**Node.js 20+** 与 [`pnpm`](https://pnpm.io/)。直接从 GitHub 安装（无需 npm 发包），首次启动自动完成依赖安装与构建；运行期无需 Python、PowerPoint 或 LibreOffice。

### 一句话交给 AI Agent 安装

```text
帮我安装 https://github.com/eljcf/Re-ppt-master ，根据你当前的平台自动配置好插件或 MCP 服务。
```

### 手动安装

| 平台 | 命令 |
| :--- | :--- |
| **Antigravity** | `agy plugin install https://github.com/eljcf/Re-ppt-master` |
| **DeepSeek Harness (`dsh`)** | 桌面端填 `https://github.com/eljcf/Re-ppt-master`；CLI：`dsh plugin --profile web add https://github.com/eljcf/Re-ppt-master` |
| **Claude Code** | `claude plugin marketplace add eljcf/Re-ppt-master` → `claude plugin install re-ppt-master@re-ppt-master` |
| **OpenAI Codex** | `codex plugin marketplace add https://github.com/eljcf/Re-ppt-master.git` → `codex plugin add re-ppt-master@re-ppt-master` |
| **Cursor** | `git clone https://github.com/eljcf/Re-ppt-master.git ~/.cursor/plugins/local/re-ppt-master` |

> 当前仅 Claude Code 完成实机 E2E，其余 4 个平台已内置清单、待实机验证；完整配置见 [`docs/agent-integration.md`](./docs/agent-integration.md)。

<details>
<summary>独立接入 MCP Server、仅加载 Skill 或检查更新</summary>

- **Claude Code MCP**：`claude mcp add re-ppt-master -- node /ABSOLUTE/PATH/TO/re-ppt-master/scripts/bootstrap-run.mjs mcp`
- **Codex MCP**：`codex mcp add re-ppt-master -- node /ABSOLUTE/PATH/TO/re-ppt-master/scripts/bootstrap-run.mjs mcp`
- **仅加载 Skill**：复制 [`skills/re-ppt-master`](./skills/re-ppt-master/SKILL.md) 到 `~/.agents/skills/` 或目标 Agent 的 skills 目录
- **通用 `mcp.json`**：

```json
{
  "mcpServers": {
    "re-ppt-master": {
      "command": "node",
      "args": ["/ABSOLUTE/PATH/TO/re-ppt-master/scripts/bootstrap-run.mjs", "mcp"]
    }
  }
}
```

- **版本检查与更新提示词**：

```text
检查我本地安装的 re-ppt-master 版本（re-ppt --version 或插件目录 plugin.json），对比 https://github.com/eljcf/Re-ppt-master 最新版本号；如版本落后，按当前平台方式更新到最新版。
```

</details>

## 实例

### 《人类的未来 · 2026–2100》— 16 页全原生可编辑演示文稿

一份由 AI Agent 仅通过 `re-ppt-master` MCP 工具（`build_deck` + 2 次极简 `execute_script` 图层精修）零 Python 直接生成的综合实例：融合瑞士网格、彭博暗黑数据新闻、毛玻璃顶帽卡、极简建筑灰阶与太空极简等 10 种风格语言，经 macOS Microsoft PowerPoint 逐页导出实测 **零弹窗、零重叠**。

- **直接下载**：[`examples/the-future-of-humanity/人类的未来_The_Future_of_Humanity.pptx`](./examples/the-future-of-humanity/人类的未来_The_Future_of_Humanity.pptx)（`3.23 MB` · `16 页` · `16:9`）
- **原生对象构成**：`5` 张带内嵌 Excel `.xlsx` 的可编辑原生图表（P05/P06/P07/P09/P11）· `1` 处原生 Office Math 公式（P12 卡尔达肖夫指数）· `1` 张原生样式化 4×5 路线图表格（P14）· 全稿 `morph` 平滑转场 · `16` 页完整中文演讲者备注
- **真实数据与影像**：统计数据核实自 Stanford HAI《2026 AI Index Report》、WEF《Future of Jobs 2025》、IEA 2026、FIA《2026 Global Fusion Report》、UN《WPP 2024》及 NASA Ames / NowSky（2026）；影像取自 NASA 公共领域实拍（`ISS023E057948` / `Black Marble` / `PIA17172` / `JWST Carina Nebula`）

<p align="center">
  <img src="./examples/the-future-of-humanity/preview_overview.png" alt="《人类的未来 · 2026–2100》16 页渲染总览（Microsoft PowerPoint 导出）" width="100%" />
</p>

| 封面 · 地球黎明地平线（P01） | 原生 Excel 图表（P05） | 原生 OMML 公式 · 宇宙悬崖（P12） |
| :---: | :---: | :---: |
| <img src="./examples/the-future-of-humanity/slide_01_cover.png" alt="P01 封面" width="100%" /> | <img src="./examples/the-future-of-humanity/slide_05_chart.png" alt="P05 原生 Excel 图表" width="100%" /> | <img src="./examples/the-future-of-humanity/slide_12_omml.png" alt="P12 原生 OMML 公式" width="100%" /> |

## 核心差异

传统 AI 演示稿工具常依赖 `pptx → svg → pptx` 损耗式转换、逐页临时文件与 Python 环境，容易破坏 SmartArt、母版或触发 PowerPoint 修复弹窗。`re-ppt-master` 基于 [hugohe3/ppt-master](https://github.com/hugohe3/ppt-master) 的视觉规范与模板体系进行底层重构，改用 **PTC（程序化工具调用）+ 沙箱化 `SlidesApp` 脚本引擎**，将感知、编辑、生成与校验收敛为单次闭环。

| 维度 | 上游 `ppt-master` | `re-ppt-master` |
| :--- | :--- | :--- |
| **执行范式** | 逐页生成 SVG + 多轮文件读写 | 单段内联 JS 批处理（`stdin` / `-e`），零临时脚本 |
| **存量编辑** | `pptx → svg → pptx` 往返重绘 | 直操内存 OOXML DOM；未改页与 SmartArt 字节级无损 |
| **运行时依赖** | Python + `python-pptx` / `XlsxWriter` 等 | 纯 TypeScript（`NativeTsSvgCompiler`），默认零 Python |
| **Agent 上下文** | 多份规范文档全量注入 | 114 行精简 `SKILL.md` + 离线 TS AST `doc` 检索 |
| **交付形态** | Skill + 脚本工具集 | 同一内核同时提供 CLI、5 工具 MCP Server 与 Agent 插件 |

## 五个核心工具

MCP Server 遵循 Code Mode 范式，仅暴露严格 5 个元工具，与 CLI 子命令一一对应：

| 职责 | MCP 元工具 | CLI 子命令 | 说明 |
| :--- | :--- | :--- | :--- |
| **感知** | `inspect_deck` | `re-ppt inspect` | 零框线、2 空格缩进的紧凑 `SlideTree`（全局 `pt` 坐标、展开 `GROUP`、按页/字段切片） |
| **编辑** | `execute_script` | `re-ppt exec` | 沙箱内单段 JS 批改文本、样式、图片、表格与连接线，默认原子提交 |
| **生成** | `build_deck` | `re-ppt build` | 纯 TS 编译模板、原生图表（内嵌 `.xlsx`）、表格、OMML 公式与转场 |
| **检索** | `search_api` | `re-ppt doc` | 构建期 TS AST 离线检索（预热 `< 1 ms` / 冷查询 `~10 ms`），含误猜纠偏 |
| **兜底** | `fallback_op` | `re-ppt fallback` | 原生无损处理 `morph` 转场、图表 `.xlsx` 热更新、SmartArt、媒体与预览导出 |

## 快速开始

### CLI 端到端闭环

```bash
git clone https://github.com/eljcf/Re-ppt-master.git && cd Re-ppt-master
pnpm install && pnpm build
# macOS / Linux 交互 shell；Windows 请直接运行 node skills/re-ppt-master/scripts/re-ppt.mjs
alias re-ppt="node $PWD/skills/re-ppt-master/scripts/re-ppt.mjs"

# 1. 模板驱动生成含原生柱状图（内嵌 .xlsx）与演讲者备注的 .pptx
re-ppt build - --out report.pptx --brand anthropic --layout presentation_core <<'JS'
const session = DeckBuilder.fromActive();
session.addStructuredSlide(
  "title_slide",
  { title: "年度系统架构演进", subtitle: "季度技术复盘" },
  { notes: "开场备注" },
);
const s1 = session.addStructuredSlide("chart_insight", {
  title: "季度吞吐增长",
  key_message: "Q1–Q4 吞吐持续增长",
});
session.insertNativeChart(s1, {
  chartType: "COLUMN_CLUSTERED",
  title: "QPS (Thousands)",
  categories: ["Q1", "Q2", "Q3", "Q4"],
  series: [{ name: "Throughput", values: [120, 185, 260, 390], colorHex: "#D97757" }],
  showDataLabels: true,
}, { left: 54, top: 132, width: 540, height: 340 });
JS
# -> Committed 4 mutation(s) and verified readback
#    (2 slide(s) intact; pages: [p256, p257]; 10ms).

# 2. 按页/字段读取紧凑 SlideTree 结构树
re-ppt inspect report.pptx --pages 0-1 --fields text,geo,notes

# 3. 离线检索 API 签名与误猜纠偏
re-ppt doc Shape.setText

# 4. 内联执行无损编辑（默认原子落盘并回读校验；支持 -e 与 stdin -）
re-ppt exec --file report.pptx --out report-edited.pptx -e \
  'SlidesApp.getActivePresentation().getSlides()[0]
    .replaceAllText("年度系统架构演进", "2026 架构演进")'
# -> Committed 1 mutation(s) and verified readback
#    (2 slide(s) intact; pages: [p256]; 10ms).
```

上述 `inspect` 与 `doc` 的真实输出如下（`...` 省略装饰形状；显式标出 `UNSUPPORTED(CHART)` 供 `fallback_op` 路由）：

```text
Page 0 [p256] [notes]
  "开场备注"
  ...
  p256_s8 SHAPE "年度系统架构演进" (66,142 333x52.2)
  p256_s9 SHAPE "季度技术复盘" (66,197.75 116.33x23.93)
Page 1 [p257]
  ...
  p257_s3 SHAPE "季度吞吐增长" (48,25.5 174.49x35.89)
  ...
  p257_s11 SHAPE "Q1–Q4 吞吐持续增长" (661.5,156 139.27x18.49)
  p257_s12 SHAPE "2 / 2" (886.74,510 25.26x13.05)
  p257_s13 UNSUPPORTED(CHART) (54,132 540x340)
```

```text
$ re-ppt doc Shape.setText
Unsupported: Shape.setText
Fix: call getText().setText() instead
```

### Slide Script 批改示例

```js
const slides = SlidesApp.getActivePresentation().getSlides();

// 仅改第 1–18 页，第 19 页（SmartArt）与第 20 页保持 100% SHA-256 字节一致
for (let i = 0; i < 18; i++) {
  slides[i].replaceAllText("2025 Q4", "2026 Q1");
}
for (let i = 1; i < 16; i++) {
  slides[i].getShapes()[0]?.getText().getTextStyle()
    .setFontSize(26).setBold(true).setForegroundColor("#1D4ED8");
}

// 局部富文本切分（<a:r>）+ 图片原地居中裁剪替换（保留坐标、层级与 Alt Text）
const s0 = slides[0];
s0.getShapes().find((sh) => sh.getText().asString().startsWith("CRITICAL:"))
  ?.getText().getRange(0, 9).getTextStyle()
  .setBold(true).setFontSize(18).setForegroundColor("#DC2626");
s0.getImages()[0]?.replace("assets/hero.png", true);
```

## 实测数据

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="./docs/assets/benchmark_zh_dark.svg" />
    <source media="(prefers-color-scheme: light)" srcset="./docs/assets/benchmark_zh.svg" />
    <img src="./docs/assets/benchmark_zh.svg" alt="真实 Claude Code 端到端实测对比：优化前基线与优化后最终版的墙钟耗时、MCP 调用次数与总输入 Tokens 对比" width="100%" />
  </picture>
</p>

| 任务 | 轮次 | MCP | 耗时 (s) | 输入 Tokens | 独立验收 |
| :--- | :---: | :---: | :---: | :---: | :--- |
| **Task A · 5 页生成** | 30→**2** | 29→**1** | 118.4→**7.0** | 882.5k→**17.6k** | OPC 100% · PowerPoint `16.110.2` 零弹窗 · QuickLook PASS |
| **Task B · 20 页批改** | 25→**3** | 24→**2** | 69.9→**8.0** | 416.3k→**26.1k** | OPC 100% · 未改页与 SmartArt SHA-256 一致 · 零弹窗 |

完整轨迹与环境参数见 [`real-agent-e2e-report.md`](./benchmarks/reports/real-agent-e2e-report.md)（零临时脚本，均以 `SKILL.md` 优化前为基线）。

<details>
<summary>40 项脚本化回归与 Phase 4 双引擎 Differential Gate</summary>

- **40 项脚本化回归**（20 编辑 + 20 生成/美化，详见 [`phase3-4-benchmark-report.md`](./benchmarks/reports/phase3-4-benchmark-report.md)）：40/40 通过，候选侧实跑 `4,007 ms` 累计耗时（wall-clock `3.35 s`）、66 次工具调用、0 临时脚本、OPC 100%、未改页与 SmartArt 100% 字节无损。*报告中的上游基线耗时、Token 与视觉分基于静态字符数和规则公式估算，非真实 LLM 实跑。*
- **双引擎 Differential Gate**（`NativeTsSvgCompiler` vs `PythonBridgeCompiler`）：5 页复合稿编译 `11.6 ms` vs `1,128.6 ms`（**97.0x**），OPC 与内嵌 `.xlsx` 数值 100% 一致，确定性 `SlideTree` 栅格平均 SSIM `0.9930`。*真实 Linux LibreOffice 无头 PDF/PNG 渲染由 CI `verify-libreoffice-render` 自动校验。*

</details>

## 能力概览

完整高频配方与参数契约见 [`skills/re-ppt-master/SKILL.md`](./skills/re-ppt-master/SKILL.md)（严格 `≤ 120` 行）。

| 能力域 | 支持范围 |
| :--- | :--- |
| **存量无损编辑** (`adapter-ooxml`) | 跨页替换、`getRange` 局部富文本切分、列表预设、`ConnectionSite` 连接线绑定、`Image.replace` 居中裁剪、合并 `<a:tbl>` 安全读写、演讲者备注 |
| **原生对象编译** (`compiler-svg`) | 187 预设形状、25 种原生图表变体（18 类基础图型，含 7 类 ChartEx）+ 内嵌 `.xlsx`、LaTeX/mhchem → 原生 OMML、原生表格、203 动画预设、48 转场（含 `morph`）、6 矢量布尔运算 |
| **内置模板资产** | 21 品牌 · 7 版式 · 2 套母稿 · 14 样式 · 33 图表 · 6 表格 · 48 离线图标（可通过 `REPPT_TEMPLATES_DIR` 接入完整 12,027 图标库） |

## 兼容性与安全

- **ECMA-376 零弹窗合规**：编辑期不重绘未触碰页面；含备注页时自动补齐 `notesMaster1.xml` 及独立 `ppt/theme/themeN.xml`（已验证 macOS PowerPoint 零修复弹窗），每次推送由 Ubuntu CI 自动执行 LibreOffice Impress 无头 PDF/PNG 渲染门禁。
- **双重强隔离与原子提交**：不可信脚本运行在 `env: {}` 隔离 Worker 池内的 QuickJS-ng WASM 沙箱中，经白名单 `SharedArrayBuffer` / `Atomics.wait` 桥接资源与超时硬终止；写入中途报错立即 poison-lock `Workspace` 并拒绝落盘（即便外层 `try/catch` 吞掉异常），全部成功后自动回读校验并原子替换。
- **按需扩展与环境变量**：`pathkit-wasm` 与 `harfbuzzjs` 声明为 `@re-ppt-master/compiler-svg` 的可选 `peerDependencies`（默认纯 TS 零下载）。支持 `REPPT_SANDBOX_ISOLATION=worker|in-process`（默认 `worker`）、`REPPT_COMPILER_BACKEND=native-ts|python-bridge`（默认 `native-ts`）与 `REPPT_TEMPLATES_DIR`。
- **实测覆盖范围**：Claude Code MCP E2E、macOS PowerPoint 与 Ubuntu LibreOffice CI 已实测通过；其余多平台清单待逐一实机验证。

## 文档

| 文档 | 内容 |
| :--- | :--- |
| [`skills/re-ppt-master/SKILL.md`](./skills/re-ppt-master/SKILL.md) | Agent 入口手册与高频脚本配方 |
| [`docs/architecture.md`](./docs/architecture.md) | 四层单向架构、目录索引与依赖白名单 |
| [`docs/agent-integration.md`](./docs/agent-integration.md) | 多平台插件清单、stdio 协议兼容与 MCP 接入细则 |
| [`docs/adr/`](./docs/adr/) · [`docs/specs/`](./docs/specs/) | 架构决策记录（ADR-0001–0003）与 `SlideTree` / `Slide Script` 规范 |
| [`benchmarks/reports/`](./benchmarks/reports/) | 真实 Agent 端到端验证与 40 项回归报告 |
| [`CHANGELOG.md`](./CHANGELOG.md) | 版本变更记录 |

## 开发与测试

```bash
pnpm install
pnpm typecheck && pnpm build && pnpm test
node scripts/ci-gates.mjs
```

## 致谢与许可

本项目在架构上重构自 [Hugo He](https://github.com/hugohe3) 的开源项目 [`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master)（MIT License），完整上游归属与继承范围见 [`NOTICE`](./NOTICE)。

以 [MIT License](./LICENSE) 发布。
