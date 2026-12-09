# PPT 质检台 · MCP 服务器

这套工具原本是 **DSH 插件**（DeepSeek Harness 专用格式，`dsh.bundle.patch`）。
ChatGPT、Claude、Cursor 等客户端不认这个格式，只认 **MCP**（Model Context Protocol）。
这个目录就是那层桥：复用 `dsh-plugin/lib/tools.js` 里的工具定义，把同样的 10 个工具用 MCP 暴露出来。

## 两种传输

| 模式 | 命令 | 适用 |
|---|---|---|
| stdio | `node mcp-server/server.mjs` | Claude Desktop、Cursor、Claude Code 等本地客户端 |
| HTTP  | `node mcp-server/server.mjs --http` | 远程 MCP / ChatGPT 连接器；`POST /mcp`，`GET /health` |

## 环境变量

| 变量 | 作用 | 默认 |
|---|---|---|
| `PPTX_PYTHON` | Python 解释器（需装 `python-pptx` 与 `Pillow`） | 自动探测 |
| `PPTX_TOOLS` | 脚本目录 | 仓库内 `pptx_lint/tools` |
| `PPTX_MCP_PORT` | HTTP 端口 | `8790` |

## 客户端配置

Claude Desktop（`claude_desktop_config.json`）：

```json
{
  "mcpServers": {
    "pptx-lint": {
      "command": "node",
      "args": ["D:/path/to/sottovoce/mcp-server/server.mjs"],
      "env": { "PPTX_PYTHON": "D:/python/python.exe" }
    }
  }
}
```

Cursor（`.cursor/mcp.json`）同结构。

ChatGPT：先在 ChatGPT 设置的 Connectors 里添加 MCP 服务器，需要 **公网 HTTPS 地址**。
本机启动 `node mcp-server/server.mjs --http` 后，用隧道工具（如 cloudflared / ngrok）把
`http://127.0.0.1:8790/mcp` 映射成 HTTPS 地址，再填进去。

## 自检

```bash
PPTX_PYTHON=<python> node mcp-server/smoke.mjs
```

期望输出：`tools/list : 10 个工具`，并列出全部工具名。

HTTP 模式：

```bash
PPTX_MCP_PORT=8790 node mcp-server/server.mjs --http
curl -s http://127.0.0.1:8790/health
# {"ok":true,"tools":10}
```

## 10 个工具

| 工具 | 作用 | 动文件 |
|---|---|---|
| `pptx_doctor` | 解释器、依赖、脚本目录自检 | 否 |
| `pptx_audit` | 图片拉伸、占位图、标题结论性、字体种类 | 否 |
| `pptx_score` | 0–100 分，8 项可测指标 | 否 |
| `pptx_qc` | 溢出、遮挡、越界、残留占位文字 | 否 |
| `pptx_variety` | 空洞页、相邻页雷同（可选重排） | 另存 |
| `pptx_titles` | 标题是否写成结论 | 否 |
| `pptx_contrast` | WCAG 对比度 | 否 |
| `pptx_build` | 按 spec 生成 pptx | 新建 |
| `pptx_retitle` | 批量改标题 | 另存 |
| `pptx_footer` | 补页脚页码 | 另存 |

## 注意

- 工具参数里传的是 **绝对路径**；Windows 下用 `D:/...` 或转义的反斜杠。
- 写回类工具一律另存，不改原文件。
- `pptx_build` 只保证结构合规（字数、字号、出血、页码），不保证好看。
