<div align="center">

<img src="assets/logo.svg" alt="re-ppt-master logo" width="72" height="72" />

# re-ppt-master

**无损批量修改 `.pptx` · 零 Python 原生生成 `.pptx` · PowerPoint / LibreOffice 打开零报错**

[![CI](https://github.com/eljcf/re-ppt-master/actions/workflows/ci.yml/badge.svg)](https://github.com/eljcf/re-ppt-master/actions/workflows/ci.yml)
[![Node.js 20+](https://img.shields.io/badge/Node.js-20%2B-339933?logo=node.js&logoColor=white)](https://nodejs.org/)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-4B5563)](#安装为-agent-插件)
[![License: MIT](https://img.shields.io/badge/License-MIT-10B981)](./LICENSE)

**简体中文** | [English](./README_EN.md)

[能做什么](#能做什么) · [安装为 Agent 插件](#安装为-agent-插件) · [快速开始](#快速开始) · [能力与实测速查](#能力与实测速查) · [兼容性与边界](#兼容性与边界)

</div>

<p align="center">
  <img src="./docs/assets/architecture_zh.svg" alt="re-ppt-master 架构：读取 SlideTree -> 无损脚本批改 / 零 Python 生成 -> PowerPoint 与 LibreOffice 合规原子落盘" width="100%" />
</p>

---

## 能做什么

基于 **PTC（程序化工具调用）+ `SlidesApp` 风格沙箱脚本引擎** 重构自 [hugohe3/ppt-master](https://github.com/hugohe3/ppt-master)，围绕 `.pptx` 的**感知、批改、生成、检索、兜底**提供严格 5 个 Code Mode 元工具：

| 场景 | MCP 元工具 | CLI 子命令 | 说明 |
| :--- | :--- | :--- | :--- |
| **读结构** | `inspect_deck` | `re-ppt inspect` | 输出零框线、2 空格缩进的紧凑 `SlideTree`（全局 `pt` 坐标、自动展开 `GROUP`、支持按页/字段切片） |
| **无损批改** | `execute_script` | `re-ppt exec` | 在隔离沙箱内用单段 JS 批量修改文本、样式、图片、表格与连接线；未触碰页面与 SmartArt 字节级一致 |
| **零 Python 生成** | `build_deck` | `re-ppt build` | 纯 TypeScript 编译品牌模板、原生可编辑图表（含内嵌 `.xlsx`）、表格、OMML 公式与转场，单次落盘 |
| **离线查 API** | `search_api` | `re-ppt doc` | 基于构建期 TS AST 的离线接口检索（< 5 ms），带常见误猜方法纠偏与兜底路由 |
| **长尾兜底** | `fallback_op` | `re-ppt fallback` | 原生无损处理 `morph` 转场、图表数据热更新、SmartArt 文本改写、媒体提取与预览导出 |

---

## 安装为 Agent 插件

> 依赖 **Node.js 20+** 与 [`pnpm`](https://pnpm.io/)，默认**零 Python 运行时**，跨 Windows / macOS / Linux 开箱即用；**无需 npm 发包**，直接从 GitHub 安装，首次启动自动完成依赖安装与构建，运行期无需本机安装 PowerPoint 或 LibreOffice。

### 一句话交给 AI Agent 自动安装

```text
帮我安装 https://github.com/eljcf/re-ppt-master ，根据你当前的平台自动配置好插件或 MCP 服务。
```

### 一句话检查版本与更新

已安装旧版时，把下面这句话发给 AI Agent 即可自动比对本地版本与 GitHub 最新版本并升级：

```text
检查我本地安装的 re-ppt-master 版本（运行 re-ppt --version 或查看插件目录的 plugin.json），对比 https://github.com/eljcf/re-ppt-master 的最新版本号；如果本地版本落后，按当前平台方式帮我更新到最新版。
```

### 手动安装

| 平台 | 安装命令 |
| :--- | :--- |
| **Antigravity** | `agy plugin install https://github.com/eljcf/re-ppt-master` |
| **DeepSeek Harness (`dsh`)** | 桌面端填 `https://github.com/eljcf/re-ppt-master`；CLI 用 `dsh plugin --profile web add https://github.com/eljcf/re-ppt-master` |
| **Claude Code** | `claude plugin marketplace add eljcf/re-ppt-master` → `claude plugin install re-ppt-master@re-ppt-master` |
| **OpenAI Codex** | `codex plugin marketplace add https://github.com/eljcf/re-ppt-master.git` → `codex plugin add re-ppt-master@re-ppt-master` |
| **Cursor** | `git clone https://github.com/eljcf/re-ppt-master.git ~/.cursor/plugins/local/re-ppt-master` |

<details>
<summary>展开查看：独立接入 MCP Server 或仅复制 Skill</summary>

- **Claude Code MCP**：`claude mcp add re-ppt-master -- node /ABSOLUTE/PATH/TO/re-ppt-master/scripts/bootstrap-run.mjs mcp`
- **Codex MCP**：`codex mcp add re-ppt-master -- node /ABSOLUTE/PATH/TO/re-ppt-master/scripts/bootstrap-run.mjs mcp`
- **仅加载 Skill**：将 [`skills/re-ppt-master`](./skills/re-ppt-master/SKILL.md)（114 行）复制到 `~/.agents/skills/` 或对应 Agent 的 skills 目录
- **通用 `mcp.json` 配置**（无需 npm，首次运行自动引导构建）：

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

</details>

---

## 快速开始

### CLI 命令行

```bash
git clone https://github.com/eljcf/re-ppt-master.git && cd re-ppt-master
pnpm install && pnpm build

# 1. 读取紧凑 SlideTree 结构树或按页/字段切片
node skills/re-ppt-master/scripts/re-ppt.mjs inspect deck.pptx --pages 0,2-4 --fields text,style,table

# 2. 离线检索 API 签名与误猜纠偏
node skills/re-ppt-master/scripts/re-ppt.mjs doc Shape.setText

# 3. 内联执行无损批量编辑（支持 -e 与 stdin -，默认原子提交并自动回读校验）
node skills/re-ppt-master/scripts/re-ppt.mjs exec --file deck.pptx -e 'SlidesApp.getActivePresentation().replaceAllText("2025 Q4", "2026 Q1")'

# 4. 零 Python 基于模板与单次脚本生成含原生图表/公式的 .pptx
node skills/re-ppt-master/scripts/re-ppt.mjs build - --out report.pptx --brand anthropic --layout presentation_core <<'JS'
const session = DeckBuilder.fromActive();
session.addStructuredSlide("title_slide", { title: "年度系统架构演进", subtitle: "季度技术复盘" }, { notes: "开场备注" });
const s1 = session.addStructuredSlide("chart_insight", { title: "季度吞吐增长", key_message: "PTC 引擎提速 3.5x" });
session.insertNativeChart(s1, {
  chartType: "COLUMN_CLUSTERED",
  title: "QPS (Thousands)",
  categories: ["Q1", "Q2", "Q3", "Q4"],
  series: [{ name: "PTC Engine", values: [120, 185, 260, 390], colorHex: "#D97757" }],
  showDataLabels: true,
}, { left: 54, top: 132, width: 540, height: 340 });
JS
```

### Slide Script 批改示例

```js
const slides = SlidesApp.getActivePresentation().getSlides();

// 仅修改第 1–18 页，第 19 页（SmartArt）与第 20 页保持 100% 字节无损
for (let i = 0; i < 18; i++) {
  slides[i].replaceAllText("2025 Q4", "2026 Q1");
}
for (let i = 1; i < 16; i++) {
  slides[i].getShapes()[0]?.getText().getTextStyle().setFontSize(26).setBold(true).setForegroundColor("#1D4ED8");
}

// 局部富文本切分 + 图片原地居中裁剪替换（保留坐标、层级与 Alt Text）
const s0 = slides[0];
s0.getShapes().find((sh) => sh.getText().asString().startsWith("CRITICAL:"))
  ?.getText().getRange(0, 9).getTextStyle().setBold(true).setFontSize(18).setForegroundColor("#DC2626");
s0.getImages()[0]?.replace("assets/hero.png", true);
```

---

## 能力与实测速查

完整高频配方与全部参数见 [`skills/re-ppt-master/SKILL.md`](./skills/re-ppt-master/SKILL.md)（114 行，严格 ≤ 120 行）。

- **存量无损编辑（`adapter-ooxml`）**：直接操作内存 OPC W3C DOM——支持跨页替换、`TextRange.getRange` 局部富文本 `<a:r>` 切分、列表预设、`Line` 连接点绑定（`ConnectionSite`）、`Image.replace` 原地居中裁剪、合并单元格 `<a:tbl>` 安全读写与演讲者备注，未改页面与 SmartArt 保持 SHA-256 一致。
- **零 Python 原生生成（`compiler-svg` · `NativeTsSvgCompiler`）**：纯 TypeScript 覆盖 **187 种预设形状**、**22 种原生图表 + 内嵌 `.xlsx`**、**LaTeX/mhchem → 原生 OMML 公式**、**原生表格**、**203 种动画预设 + 48 种转场（含 `morph`）**、**6 种矢量布尔运算**与版面质量校验；内置 **21 品牌 / 7 版式 / 2 套母稿 / 14 样式 / 33 图表 / 6 表格 / 48 离线图标**。
- **真实 Coding Agent 端到端实测**（Claude Code 仅开放 5 个 MCP 元工具、零 Python、默认 Worker 沙箱、0 临时脚本；详见 [`benchmarks/reports/real-agent-e2e-report.md`](./benchmarks/reports/real-agent-e2e-report.md)）：

| 实测任务 | 轮次 | MCP 调用 | 墙钟耗时 | 总输入 Tokens | 客户端实开校验 |
| :--- | ---: | ---: | ---: | ---: | :--- |
| **Task A · 从零生成 5 页复合稿**（含图表+`.xlsx`/OMML/备注/`morph`） | **2** | **1** | **7.0 s** | 17,582 | OPC 100% · PowerPoint `16.110.2` **零弹窗** · QuickLook PASS |
| **Task B · 20 页复杂稿无损批改**（替换/富文本/换图/连接线 + 保护 SmartArt） | **3** | **2** | **8.0 s** | 26,129 | OPC 100% · 未改页/SmartArt **SHA-256 一致** · PowerPoint **零弹窗** |

<details>
<summary>展开查看：40 项脚本化 Benchmark 与 Phase 4 双引擎对比（含方法口径说明）</summary>

- **40 项脚本化回归**（20 项存量编辑 + 20 项生成/美化，详见 [`benchmarks/reports/phase3-4-benchmark-report.md`](./benchmarks/reports/phase3-4-benchmark-report.md)）：40/40 全部通过，候选侧真实执行 MCP 调用总计 `4,007 ms`（wall-clock `3.35 s`）、`66` 次工具调用、0 临时脚本、OPC 100%、未改页与 SmartArt 100% 字节无损。*注：报告中的上游基线耗时/Token/视觉分与候选视觉分基于实测静态字符数与规则公式估算，非上游真实 LLM 实跑。*
- **Phase 4 双引擎 Differential Gate**（`NativeTsSvgCompiler` vs `PythonBridgeCompiler`）：5 页复合稿编译耗时 `11.6 ms` vs `1,128.6 ms`（**97.0x** 提速），OPC 与内嵌 `.xlsx` 数值 100% 一致，5 页 `SlideTree` 栅格平均 SSIM `0.9930`。*注：SSIM 采用确定性 `SlideTree` 栅格比对；真实 LibreOffice 无头 PDF/PNG 渲染已在 GitHub Actions CI `verify-libreoffice-render` 中每次提交自动校验。*

</details>

---

## 兼容性与边界

- **PowerPoint & LibreOffice 零报错设计**：
  - **只动改过的部分**：编辑期不重绘未触碰页面，完整保留母版继承链、SmartArt、内嵌图表工作簿与演讲者备注。
  - **严格 ECMA-376 合规**：含备注页时自动补齐 `notesMaster1.xml` 及独立 `ppt/theme/themeN.xml`（经 macOS Microsoft PowerPoint `16.110.2` 实开零弹窗验证），每次推送由 Ubuntu CI 自动执行 LibreOffice Impress 无头 PDF/PNG 渲染门禁。
  - **默认双重强隔离与原子落盘**：不可信脚本运行在 `env: {}` 隔离 Worker 池内的 QuickJS-ng WASM 沙箱中，白名单资源桥接（`SharedArrayBuffer` / `Atomics.wait`）+ 超时硬终止；写入中途异常立即毒化锁定 `Workspace` 并拒绝落盘（即便外层 `try/catch` 吞掉异常），全部成功后自动回读校验并原子替换。
- **使用边界**：
  - **零 WASM 默认下载**：`pathkit-wasm` 与 `harfbuzzjs` 声明为 `@re-ppt-master/compiler-svg` 的可选 `peerDependencies`，默认走纯 TypeScript 实现；如需接入完整 12,027 图标库可通过环境变量 `REPPT_TEMPLATES_DIR` 覆盖内置资产。
  - **多平台实测说明**：Claude Code MCP 端到端与 macOS PowerPoint `16.110.2` / Ubuntu LibreOffice CI 均已实测通过；Antigravity、DeepSeek Harness (`dsh`)、Codex、Cursor、Windsurf 已提供标准插件清单与配置模板，待各实机环境逐一实测。
  - 可选环境变量：`REPPT_SANDBOX_ISOLATION=worker|in-process`（默认 `worker`）、`REPPT_COMPILER_BACKEND=native-ts|python-bridge`（默认 `native-ts`）。

---

## 开发与测试

```bash
pnpm install
pnpm typecheck && pnpm build && pnpm test
node scripts/ci-gates.mjs
```

架构说明见 [`docs/architecture.md`](./docs/architecture.md) · 接入指南见 [`docs/agent-integration.md`](./docs/agent-integration.md) · 更新记录见 [`CHANGELOG.md`](./CHANGELOG.md) · 上游归属见 [`NOTICE`](./NOTICE)（致谢 [Hugo He](https://github.com/hugohe3) / [`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master)） · [MIT License](./LICENSE)
