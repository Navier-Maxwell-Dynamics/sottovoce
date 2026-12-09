# PPT 质检台（云端部署与 MCP 版）

对 `.pptx` 文件执行渲染前静态体检（文字溢出、图片遮挡、越界、占位文字）与 0–100 综合评分（字号级差、颜色数、单页文字、留白率、WCAG 对比度、图文分布、对齐、页脚层级、硬缺陷），并支持内容与素材审计。

本服务零第三方 Node 依赖，单一进程同时提供：
- **MCP Stdio**：本地接入 Claude Desktop、Cursor、Antigravity 等 MCP 客户端。
- **MCP Streamable HTTP（`POST /mcp`）**：云端接入 ChatGPT 连接器（Connectors）及支持 HTTP MCP 的客户端。
- **OpenAPI 3.1 REST（`GET /openapi.json`、`POST /api/inspect`）**：一键导入 ChatGPT Custom GPT Actions。
- **内置免安装网页端（`GET /`）**：浏览器拖入 `.pptx` 即可体检，无外部 CDN 引用。

---

## 目录结构

- `tools/`：Python 质检与评分引擎（核心入口 `ppt_inspect.py`、`ppt_qc.py`、`ppt_score.py`、`ppt_audit.py` 等 13 个脚本）
- `lib/`：
  - `python.js`：解释器自动探测（支持环境变量 `PPTX_PYTHON` 与便携运行时 `runtime/python.exe`）
  - `file_input.js`：远程 URL / Base64 / 二进制输入解析与 SSRF 防护
  - `sanitize.js`：响应与错误信息路径脱敏
  - `security.js`：Bearer Token 鉴权、按 IP 限流、CORS 白名单、安全响应头
  - `tools.js`：7 个 MCP 工具定义（旗舰工具 `pptx_inspect`）
- `mcp-server/`：
  - `server.mjs`：MCP + REST + 网页端统一入口
  - `smoke.mjs`：Stdio 冒烟测试
  - `test_http.mjs`：HTTP、鉴权、SSRF 拦截、30 页性能、幂等性与零路径泄露全量测试
- `Dockerfile` / `docker-compose.yml` / `render.yaml` / `railway.json` / `fly.toml`：云端一键部署配置

---

## 隐私与网络安全设计

1. **SSRF 防护**：`file_url` 默认仅允许 `https://`，发起请求前做 DNS 预解析，拦截所有私网（`10/8`、`172.16/12`、`192.168/16`）、回环（`127/8`、`::1`）、链路本地与云元数据地址（`169.254.169.254`）；手动校验最多 3 次重定向。
2. **文件安全**：校验 ZIP/OOXML 文件头、压缩包体积上限（默认 50 MB）、条目数上限（2500）及解压总大小上限（200 MB），防 ZIP Bomb 与路径穿越。
3. **零留存**：远程/上传文件写入独立临时目录（权限 `0600`），解析结束在 `finally` 中立即删除；日志仅记录方法、路由、状态码与耗时，不记录文件名、URL 或正文内容。
4. **访问控制**：支持 `PPTX_API_TOKEN`（`timingSafeEqual` 校验）与 `PPTX_REQUIRE_AUTH=1`；容器模式默认设置 `PPTX_ALLOW_LOCAL_PATHS=0` 禁用本地文件读取；默认启用按 IP 限流（30 次/分钟）与严格安全响应头（`CSP`、`X-Frame-Options: DENY`、`Cache-Control: no-store`）。
5. **零本机路径泄露**：所有接口输出、错误提示与 `/health` 均经过脱敏，不暴露盘符、临时目录或解释器路径。

---

## 本地运行与测试

```bash
# 1. 启动 HTTP 服务（默认仅监听 127.0.0.1:8765）
node mcp-server/server.mjs --http --port 8765

# 2. 运行 Stdio 冒烟测试
node mcp-server/smoke.mjs

# 3. 运行全量 HTTP / 安全 / 性能 / 幂等测试
node mcp-server/test_http.mjs
```

如需指定 Python 解释器（例如便携运行时或虚拟环境）：

```powershell
$env:PPTX_PYTHON = "D:\path\to\python.exe"
node mcp-server/test_http.mjs
```

详细云端部署与 ChatGPT 接入步骤见 `部署与ChatGPT接入指南.md`。
