# 主流 Coding Agent 零手工配置接入指南（MCP + Skill + CLI）

`re-ppt-master` 通过同一套四层内核同时支持 **Code Mode stdio MCP Server（严格 5 个元工具）**、**统一 CLI（`re-ppt`）** 与 **通用 Agent Skill（`skills/re-ppt-master/SKILL.md`，114 行）**，提供面向 Claude Code（已实测通过）及 Codex、Cursor、Antigravity、Windsurf（已提供配置模板，待实机环境实测）的标准接入配置。

---

## 1. 5 个 Code Mode MCP 元工具

| 元工具 | 核心能力 |
|---|---|
| `inspect_deck` | 单次读取紧凑 2 空格 `SlideTree`（全局 `pt` 坐标、零框线、`--pages`/`--elements`/`--fields` 下钻） |
| `execute_script` | 在 QuickJS-ng WASM 沙箱与隔离 `Workspace` 内执行同步 `SlidesApp` + `DeckBuilder` JS 脚本，默认直接原子落盘并自动回读校验 |
| `search_api` | 纯离线（< 5 ms）同源 AST API 检索、GAS 误猜纠偏（如 `Shape.setText` → `getText().setText()`）与兜底路由 |
| `build_deck` | 基于 `brand`/`layout`/`deck`/`style` 模板与单次批处理脚本编译高颜值原生可编辑 PPTX |
| `fallback_op` | 原生无损长尾兜底：`update_slide_transition`（含 `morph`）、`update_chart_data`（同步更新 `.xlsx`）、`update_smartart_text`、`extract_media`、`export_slide_previews` |

> 协议兼容：stdio 入口 `packages/mcp-server/dist/bin.js`（二进制名 `re-ppt-mcp`）自动识别 **NDJSON 换行帧** 与 **LSP/MCP `Content-Length` 帧**，支持 `initialize`、`notifications/initialized`、`ping`、`tools/list`、`tools/call`、`resources/list`、`prompts/list`；上述双帧协议与严格 5 个元工具均已通过单测与 CI 门禁验证。

### 兼容性与实测状态矩阵

| Agent | 配置文件路径 | 当前验证状态 | 说明 |
|---|---|---|---|
| **Claude Code** | 项目级 `.mcp.json` | **已实测通过** | 通过 `tclaude` MCP E2E 验证（详见 [`benchmarks/reports/real-agent-e2e-report.md`](../benchmarks/reports/real-agent-e2e-report.md)） |
| **OpenAI Codex CLI** | `~/.codex/config.toml` | 待实机环境实测 | 已提供配置模板，本机未执行实机联调 |
| **Cursor** | `.cursor/mcp.json` | 待实机环境实测 | 已提供配置模板，本机未执行实机联调 |
| **Google Antigravity** | `~/.gemini/antigravity/mcp_config.json` | 待实机环境实测 | 已提供配置模板，本机未执行实机联调 |
| **Windsurf** | `~/.codeium/windsurf/mcp_config.json` | 待实机环境实测 | 已提供配置模板，本机未执行实机联调 |

---

## 2. 主流 Agent 配置清单

> **发布状态提示**：`@re-ppt-master/mcp-server`（`0.1.0`）已完成发布打包与 `.github/workflows/release.yml` 工作流准备，**尚未正式发布至 npm**。下方 `npx -y @re-ppt-master/mcp-server` 配置需待 npm 包发布后方可直接使用；当前请先参考 [第 3 节 · 本地源码工作区直连](#3-本地源码工作区直连开发态免发布) 指向本地构建产物。

### Claude Code（项目级 `.mcp.json`）

```json
{
  "mcpServers": {
    "re-ppt-master": {
      "command": "npx",
      "args": ["-y", "@re-ppt-master/mcp-server"]
    }
  }
}
```

### OpenAI Codex CLI（`~/.codex/config.toml`）

```toml
[mcp_servers."re-ppt-master"]
command = "npx"
args = ["-y", "@re-ppt-master/mcp-server"]
```

### Cursor（`.cursor/mcp.json`）

```json
{
  "mcpServers": {
    "re-ppt-master": {
      "command": "npx",
      "args": ["-y", "@re-ppt-master/mcp-server"]
    }
  }
}
```

### Google Antigravity（`~/.gemini/antigravity/mcp_config.json`）

```json
{
  "mcpServers": {
    "re-ppt-master": {
      "command": "npx",
      "args": ["-y", "@re-ppt-master/mcp-server"]
    }
  }
}
```

### Windsurf（`~/.codeium/windsurf/mcp_config.json`）

```json
{
  "mcpServers": {
    "re-ppt-master": {
      "command": "npx",
      "args": ["-y", "@re-ppt-master/mcp-server"]
    }
  }
}
```

---

## 3. 本地源码工作区直连（开发态免发布）

未发布 npm 前，可将 `command` / `args` 指向本仓库已构建的 ESM 入口：

- **MCP Server**：`"command": "node"`, `"args": ["/path/to/re-ppt-master/packages/mcp-server/dist/bin.js"]`
- **Skill 零安装 CLI**：`node skills/re-ppt-master/scripts/re-ppt.mjs <inspect|exec|doc|build|fallback>`
- **Skill 安装**：将 `skills/re-ppt-master/` 整体符号链接或复制到对应 Agent 的 skills 目录（`SKILL.md` 为 114 行 / 10,175 字符，静态注入约 2,827 Tokens，按 `chars / 3.6` 估算，严格 `≤ 120` 行）。
