# 主流 Coding Agent 零手工配置接入指南（MCP + Skill + CLI）

`re-ppt-master` 通过同一套四层内核同时支持 **Code Mode stdio MCP Server（严格 5 个元工具）**、**统一 CLI（`re-ppt`）** 与 **通用 Agent Skill（`skills/re-ppt-master/SKILL.md`，103 行）**，可在 Claude Code、Codex、Cursor、Antigravity 与 Windsurf 中零手工胶水配置开箱使用。

---

## 1. 5 个 Code Mode MCP 元工具

| 元工具 | 核心能力 |
|---|---|
| `inspect_deck` | 单次读取紧凑 2 空格 `SlideTree`（全局 `pt` 坐标、零框线、`--pages`/`--elements`/`--fields` 下钻） |
| `execute_script` | 在 QuickJS-ng WASM 沙箱与隔离 `Workspace` 内执行同步 `SlidesApp` + `DeckBuilder` JS 脚本，默认直接原子落盘并自动回读校验 |
| `search_api` | 纯离线（< 5 ms）同源 AST API 检索、GAS 误猜纠偏（如 `Shape.setText` → `getText().setText()`）与兜底路由 |
| `build_deck` | 基于 `brand`/`layout`/`deck`/`style` 模板与单次批处理脚本编译高颜值原生可编辑 PPTX |
| `fallback_op` | 原生无损长尾兜底：`update_slide_transition`（含 `morph`）、`update_chart_data`（同步更新 `.xlsx`）、`update_smartart_text`、`extract_media`、`export_slide_previews` |

> 协议兼容：stdio 入口 `packages/mcp-server/dist/bin.js`（二进制名 `re-ppt-mcp`）自动识别 **NDJSON 换行帧** 与 **LSP/MCP `Content-Length` 帧**，支持 `initialize`、`notifications/initialized`、`ping`、`tools/list`、`tools/call`、`resources/list`、`prompts/list`。

---

## 2. 主流 Agent 配置清单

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
- **Skill 安装**：将 `skills/re-ppt-master/` 整体符号链接或复制到对应 Agent 的 skills 目录（`SKILL.md` 仅 103 行，静态注入 < 1,600 Tokens）。
