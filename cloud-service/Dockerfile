FROM python:3.12-slim

# 安装 Node.js 20（轻量运行 MCP/HTTP 网关，零额外 npm 依赖）
RUN apt-get update && apt-get install -y --no-install-recommends curl ca-certificates gnupg \
    && mkdir -p /etc/apt/keyrings \
    && curl -fsSL https://deb.nodesource.com/gpgkey/nodesource-repo.gpg.key | gpg --dearmor -o /etc/apt/keyrings/nodesource.gpg \
    && echo "deb [signed-by=/etc/apt/keyrings/nodesource.gpg] https://deb.nodesource.com/node_20.x nodistro main" > /etc/apt/sources.list.d/nodesource.list \
    && apt-get update && apt-get install -y --no-install-recommends nodejs \
    && apt-get purge -y gnupg && apt-get autoremove -y && rm -rf /var/lib/apt/lists/*

WORKDIR /app

RUN pip install --no-cache-dir python-pptx Pillow

COPY package.json ./
COPY lib ./lib
COPY mcp-server ./mcp-server
COPY tools ./tools

# 使用非 root 用户运行，降低容器权限面
RUN useradd -m -u 10001 appuser && chown -R appuser:appuser /app
USER appuser

ENV NODE_ENV=production \
    HOST=0.0.0.0 \
    PORT=8765 \
    PPTX_ALLOW_LOCAL_PATHS=0 \
    PPTX_PYTHON=python3

EXPOSE 8765

HEALTHCHECK --interval=30s --timeout=5s --start-period=10s --retries=3 \
  CMD curl -fsS http://127.0.0.1:8765/health || exit 1

CMD ["node", "mcp-server/server.mjs", "--http"]
