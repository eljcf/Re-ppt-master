# 主流 Coding Agent 插件与 MCP 接入指南（零 npm）

`re-ppt-master` 通过同一套四层内核同时提供 **Code Mode stdio MCP Server（严格 5 个元工具）**、**统一 CLI（`re-ppt`）** 与 **通用 Agent Skill（`skills/re-ppt-master/SKILL.md`，114 行）**。全仓库已内置 5 大主流平台插件清单，**无需发布或依赖 npm**，直接从 GitHub 安装即可由 [`scripts/bootstrap-run.mjs`](../scripts/bootstrap-run.mjs) 在首次启动时自动完成依赖安装与构建。

---

## 1. 5 个 Code Mode MCP 元工具

| 元工具 | 核心能力 |
| :--- | :--- |
| `inspect_deck` | 单次读取紧凑 2 空格 `SlideTree`（全局 `pt` 坐标、零框线、`--pages`/`--elements`/`--fields` 下钻） |
| `execute_script` | 在 `env: {}` Worker + QuickJS-ng WASM 沙箱与隔离 `Workspace` 内执行同步 `SlidesApp` + `DeckBuilder` 脚本，默认原子落盘并回读校验 |
| `search_api` | 纯离线（< 5 ms）同源 AST API 检索、GAS 误猜纠偏（如 `Shape.setText` → `getText().setText()`）与兜底路由 |
| `build_deck` | 基于 `brand`/`layout`/`deck`/`style` 模板与单次脚本零 Python 编译原生可编辑 `.pptx` |
| `fallback_op` | 原生无损长尾兜底：`update_slide_transition`（含 `morph`）、`update_chart_data`（同步 `.xlsx`）、`update_smartart_text`、`extract_media`、`export_slide_previews` |

> 协议兼容：stdio 入口 `scripts/bootstrap-run.mjs mcp` → `packages/mcp-server/dist/bin.js` 自动识别 **NDJSON 换行帧**与 **LSP/MCP `Content-Length` 帧**；首次启动的依赖安装与构建日志全部输出到 `stderr`，不污染 JSON-RPC `stdout`。

### 兼容性与实测状态矩阵

| 平台 | 插件清单 / 配置文件 | 当前验证状态 | 说明 |
| :--- | :--- | :--- | :--- |
| **Claude Code** | `.claude-plugin/` + `.mcp.json` | **已实测通过** | 已通过 `tclaude` MCP E2E 实测（详见 [`benchmarks/reports/real-agent-e2e-report.md`](../benchmarks/reports/real-agent-e2e-report.md)） |
| **Antigravity** | `plugin.json` + `mcp_config.json` | 待实机环境实测 | 已内置清单并通过 JSON / 版本一致性门禁 |
| **DeepSeek Harness (`dsh`)** | `package.json` (`dsh`) + `cordis.patch.yml` + `locale/` | 待实机环境实测 | 已内置清单并通过门禁 |
| **OpenAI Codex** | `.codex-plugin/` + `.agents/plugins/marketplace.json` | 待实机环境实测 | 已内置清单并通过门禁 |
| **Cursor** | `.cursor-plugin/` | 待实机环境实测 | 已内置清单并通过门禁 |
| **Windsurf** | `~/.codeium/windsurf/mcp_config.json` | 待实机环境实测 | 可直接复用下方通用 `mcp.json` 配置 |

---

## 2. 一键插件安装（直接从 GitHub，零 npm）

| 平台 | 安装命令 |
| :--- | :--- |
| **Antigravity** | `agy plugin install https://github.com/eljcf/Re-ppt-master` |
| **DeepSeek Harness (`dsh`)** | 桌面端填 `https://github.com/eljcf/Re-ppt-master`；CLI 用 `dsh plugin --profile web add https://github.com/eljcf/Re-ppt-master` |
| **Claude Code** | `claude plugin marketplace add eljcf/Re-ppt-master` → `claude plugin install re-ppt-master@re-ppt-master` |
| **OpenAI Codex** | `codex plugin marketplace add https://github.com/eljcf/Re-ppt-master.git` → `codex plugin add re-ppt-master@re-ppt-master` |
| **Cursor** | `git clone https://github.com/eljcf/Re-ppt-master.git ~/.cursor/plugins/local/re-ppt-master` |

---

## 3. 独立接入 MCP Server 或仅复制 Skill

先克隆仓库（可选提前 `pnpm install && pnpm build`；未提前构建时 `bootstrap-run.mjs` 也会在首次启动自动完成）：

```bash
git clone https://github.com/eljcf/Re-ppt-master.git
```

### Claude Code / Cursor / Antigravity / Windsurf（JSON）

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

### OpenAI Codex CLI（`~/.codex/config.toml`）

```toml
[mcp_servers."re-ppt-master"]
command = "node"
args = ["/ABSOLUTE/PATH/TO/re-ppt-master/scripts/bootstrap-run.mjs", "mcp"]
```

### 仅使用 CLI 或 Skill

- **Skill CLI 入口**：`node /ABSOLUTE/PATH/TO/re-ppt-master/skills/re-ppt-master/scripts/re-ppt.mjs <inspect|exec|doc|build|fallback>`
- **Skill 目录**：将 [`skills/re-ppt-master/`](../skills/re-ppt-master/SKILL.md) 符号链接或复制到对应 Agent 的 skills 目录（`SKILL.md` 为 114 行 / 10,175 字符，静态注入约 2,827 Tokens，严格 ≤ 120 行）。
