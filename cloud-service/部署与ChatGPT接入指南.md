# 云端部署与 ChatGPT 接入指南

本指南将服务部署到公网 HTTPS 域名，并接入 ChatGPT（支持 **ChatGPT 连接器 MCP** 与 **Custom GPT Actions** 两种方式）。

---

## 一、一键部署到云端（三选一）

### 方案 A：Render（最省事，自带 HTTPS 与随机 Token）
1. 将本目录推送到你的 GitHub 私有仓库。
2. 登录 Render → **New → Blueprint**，选择该仓库，Render 会自动识别 `render.yaml`。
3. 部署完成后，在环境变量中复制系统自动生成的 `PPTX_API_TOKEN`（用于 ChatGPT 鉴权）。
4. 访问 `https://<你的域名>/health`，返回 `{"status":"ok", ...}` 即就绪。

### 方案 B：Railway / Fly.io
- **Railway**：新建项目 → 连接仓库（自动识别 `railway.json` + `Dockerfile`）→ 在 Variables 中设置：
  - `PPTX_ALLOW_LOCAL_PATHS=0`
  - `PPTX_REQUIRE_AUTH=1`
  - `PPTX_API_TOKEN=<32位以上随机密钥>`
- **Fly.io**：
  ```bash
  fly launch --no-deploy
  fly secrets set PPTX_API_TOKEN="$(openssl rand -hex 24)"
  fly deploy
  ```

### 方案 C：自有服务器（Docker Compose）
1. 在同目录新建 `.env` 文件，写入：`PPTX_API_TOKEN=你的高强度随机密钥`
2. 执行 `docker compose up -d --build`
3. 使用 Nginx / Caddy 反代 `127.0.0.1:8765` 并配置 HTTPS 证书。

---

## 二、接入 ChatGPT

### 方式 1：ChatGPT 连接器（MCP，推荐）
1. 在 ChatGPT 网页版打开 **设置 → 连接器（Connectors）→ 添加自定义连接器**。
2. 填写：
   - **MCP 服务器 URL**：`https://<你的域名>/mcp`
   - **认证方式**：Bearer Token，填入 `PPTX_API_TOKEN`
3. 启用后，在对话中上传 `.pptx` 并说：「帮我体检这份 PPT」，模型会调用 `pptx_inspect` 返回逐页问题清单、0–100 评分与 8 项实测指标。

### 方式 2：Custom GPT Actions（OpenAPI 3.1）
1. 在 ChatGPT 打开 **Explore GPTs → Create → Configure → Actions → Create new action**。
2. 点击 **Import from URL**，填入：`https://<你的域名>/openapi.json`。
3. 在 **Authentication** 选择 **API Key → Bearer**，填入 `PPTX_API_TOKEN`。
4. 在 **Instructions** 中加入：
   > 当用户上传 .pptx 并要求体检或打分时，调用 `inspectPptx` 接口，直接向用户呈现逐页问题清单、0-100 综合得分与 8 项指标实测值，并给出按优先级排序的修改建议。

---

## 三、环境变量一览

| 变量名 | 默认值 | 说明 |
| --- | --- | --- |
| `HOST` | `127.0.0.1` | 监听地址；容器内设为 `0.0.0.0` |
| `PORT` | `8765` | 监听端口 |
| `PPTX_API_TOKEN` | 空 | Bearer Token 鉴权密钥（公网部署强烈建议设置） |
| `PPTX_REQUIRE_AUTH` | `0` | 设为 `1` 时未配置 Token 拒绝启动 |
| `PPTX_ALLOW_LOCAL_PATHS` | `1`（容器中 `0`） | 设为 `0` 禁止通过 `file` 参数读取服务器本地文件 |
| `PPTX_ALLOW_HTTP_URL` | `0` | 默认仅允许 `https://` 远程文件链接 |
| `PPTX_CORS_ORIGINS` | `https://chatgpt.com,https://chat.openai.com` | 允许跨域访问的来源白名单（逗号分隔） |
| `PPTX_RATE_LIMIT_PER_MIN` | `30` | 单 IP 每分钟最大请求数 |
| `PPTX_MAX_UPLOAD_MB` | `50` | 单个 `.pptx` 文件大小上限（MB） |
| `PPTX_PYTHON` | 自动探测 | 指定 Python 解释器路径 |
