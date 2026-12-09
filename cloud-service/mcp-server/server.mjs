#!/usr/bin/env node
/**
 * server.mjs —— PPT 质检台服务端（MCP Stdio + Streamable HTTP MCP + REST/OpenAPI + 内置网页端）
 *
 * 启动方式：
 *   node mcp-server/server.mjs                           # stdio 模式（本地 MCP 客户端）
 *   node mcp-server/server.mjs --http --port 8765        # HTTP 模式（默认仅监听 127.0.0.1）
 *   HOST=0.0.0.0 PORT=8765 PPTX_API_TOKEN=xxx node mcp-server/server.mjs --http
 *
 * 隐私与安全默认策略：
 *   - 默认监听 127.0.0.1；云端容器内通过 HOST=0.0.0.0 暴露
 *   - 支持 Bearer Token / X-API-Key 鉴权（timingSafeEqual）
 *   - 所有接口启用限流、体积上限、安全响应头与 CORS 白名单
 *   - 临时文件即用即删，日志不记录文件内容、文件名或远程 URL（防止泄露预签名链接）
 */

import http from 'node:http';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createTools } from '../lib/tools.js';
import { checkEnvironment } from '../lib/python.js';
import { sanitizeObject, sanitizeText } from '../lib/sanitize.js';
import {
  applySecurityHeaders,
  createRateLimiter,
  verifyBearerToken,
} from '../lib/security.js';

const __dirname = dirname(fileURLToPath(import.meta.url));
const PROJECT_ROOT = resolve(__dirname, '..');
const TOOLS_DIR = process.env.PPTX_TOOLS_DIR || resolve(PROJECT_ROOT, 'tools');
const PYTHON_EXE = process.env.PPTX_PYTHON || process.env.DSH_PPTX_PYTHON || undefined;

const SUPPORTED_PROTOCOL_VERSIONS = ['2025-03-26', '2024-11-05'];
const SERVER_INFO = { name: 'pptx-qa-service', version: '2.0.0' };
const MAX_BODY_BYTES = Number(process.env.PPTX_MAX_BODY_MB || 70) * 1024 * 1024; // Base64 约膨胀 1.34x

const tools = createTools({ toolsDir: TOOLS_DIR, pythonExe: PYTHON_EXE });
const toolByName = new Map(tools.map((t) => [t.name, t]));

async function handleRpc(msg) {
  const { id, method, params } = msg || {};
  if (method === 'initialize') {
    const requested = params?.protocolVersion;
    const protocolVersion = SUPPORTED_PROTOCOL_VERSIONS.includes(requested)
      ? requested
      : SUPPORTED_PROTOCOL_VERSIONS[0];
    return {
      jsonrpc: '2.0',
      id,
      result: {
        protocolVersion,
        capabilities: { tools: {} },
        serverInfo: SERVER_INFO,
      },
    };
  }
  if (method === 'notifications/initialized' || method === 'ping') {
    return id !== undefined ? { jsonrpc: '2.0', id, result: {} } : null;
  }
  if (method === 'tools/list') {
    return {
      jsonrpc: '2.0',
      id,
      result: {
        tools: tools.map((t) => ({
          name: t.name,
          description: t.description,
          inputSchema: t.inputSchema,
        })),
      },
    };
  }
  if (method === 'tools/call') {
    const t = toolByName.get(params?.name);
    if (!t) {
      return {
        jsonrpc: '2.0',
        id,
        error: { code: -32602, message: `未知工具: ${sanitizeText(String(params?.name || ''))}` },
      };
    }
    try {
      const r = await t.execute(params?.arguments || {});
      return {
        jsonrpc: '2.0',
        id,
        result: {
          content: [{ type: 'text', text: sanitizeText(r.text || '') }],
          isError: Boolean(r.isError),
        },
      };
    } catch (e) {
      return {
        jsonrpc: '2.0',
        id,
        result: {
          content: [{ type: 'text', text: `执行出错：${sanitizeText(e?.message || String(e))}` }],
          isError: true,
        },
      };
    }
  }
  if (id === undefined) return null;
  return {
    jsonrpc: '2.0',
    id,
    error: { code: -32601, message: `不支持的方法: ${sanitizeText(String(method || ''))}` },
  };
}

function buildOpenApiSchema(baseUrl) {
  return {
    openapi: '3.1.0',
    info: {
      title: 'PPT 质检台 API',
      version: SERVER_INFO.version,
      description: '对 .pptx 文件进行静态硬缺陷体检（逐页问题清单）与 0~100 综合评分（8 项实测指标）。上传文件即用即删，不留存用户内容。',
    },
    servers: [{ url: baseUrl }],
    components: {
      securitySchemes: {
        bearerAuth: { type: 'http', scheme: 'bearer' },
      },
    },
    paths: {
      '/api/inspect': {
        post: {
          operationId: 'inspectPptx',
          summary: '一键体检 PPT（逐页问题 + 0~100 评分 + 8 项实测指标）',
          requestBody: {
            required: true,
            content: {
              'application/json': {
                schema: {
                  type: 'object',
                  properties: {
                    file_url: { type: 'string', format: 'uri', description: '可下载的 .pptx HTTPS 链接' },
                    file_base64: { type: 'string', description: '.pptx 文件的 Base64 编码' },
                    filename: { type: 'string', description: '原始文件名（仅用于报告标题展示）' },
                    include_audit: { type: 'boolean', default: false, description: '是否附带图片质量/标题结论性/字体审计' },
                    verbose: { type: 'boolean', default: false, description: '是否附带逐页字数与覆盖率明细' },
                  },
                },
              },
            },
          },
          responses: {
            200: {
              description: '体检结果（含结构化指标与 Markdown 报告）',
              content: { 'application/json': { schema: { type: 'object' } } },
            },
          },
        },
      },
      '/health': {
        get: {
          operationId: 'healthCheck',
          summary: '服务健康检查',
          responses: {
            200: {
              description: '运行状态',
              content: { 'application/json': { schema: { type: 'object' } } },
            },
          },
        },
      },
    },
  };
}

const WEB_UI_HTML = `<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width,initial-scale=1" />
<title>PPT 质检台</title>
<style>
  :root { --bg:#f6f7f9; --card:#fff; --ink:#171a1f; --muted:#5c6573; --line:#e3e6eb; --accent:#1f5eff; --ok:#15803d; --bad:#b91c1c; }
  * { box-sizing:border-box; }
  body { margin:0; font-family:system-ui,-apple-system,"Segoe UI","Microsoft YaHei",sans-serif; background:var(--bg); color:var(--ink); }
  .wrap { max-width:920px; margin:32px auto; padding:0 16px; }
  .card { background:var(--card); border:1px solid var(--line); border-radius:12px; padding:24px; margin-bottom:16px; }
  h1 { margin:0 0 8px; font-size:22px; }
  .sub { margin:0; color:var(--muted); font-size:14px; }
  .drop { margin-top:18px; border:2px dashed #cbd5e1; border-radius:10px; padding:32px 16px; text-align:center; cursor:pointer; transition:.15s; background:#fafbfc; }
  .drop.over { border-color:var(--accent); background:#eff6ff; }
  .row { display:flex; gap:12px; flex-wrap:wrap; align-items:center; margin-top:14px; font-size:14px; color:var(--muted); }
  input[type=password] { padding:6px 10px; border:1px solid var(--line); border-radius:6px; font-size:13px; width:220px; }
  button { background:var(--accent); color:#fff; border:none; border-radius:8px; padding:9px 18px; font-size:14px; cursor:pointer; }
  button:disabled { opacity:.5; cursor:not-allowed; }
  pre { background:#0f172a; color:#e2e8f0; padding:16px; border-radius:8px; overflow:auto; font-size:13px; line-height:1.55; white-space:pre-wrap; }
  .badge { display:inline-block; padding:2px 8px; border-radius:999px; font-size:12px; font-weight:600; }
  .ok { background:#dcfce7; color:var(--ok); }
  .bad { background:#fee2e2; color:var(--bad); }
  table { width:100%; border-collapse:collapse; margin-top:12px; font-size:14px; }
  th, td { text-align:left; padding:8px 10px; border-bottom:1px solid var(--line); }
  th { color:var(--muted); font-weight:600; }
</style>
</head>
<body>
<div class="wrap">
  <div class="card">
    <h1>PPT 质检台</h1>
    <p class="sub">拖入 .pptx 文件，自动输出逐页硬缺陷清单、0–100 综合评分与 8 项实测指标。文件仅在内存/临时目录解析，完成后立即删除，不留存内容。</p>
    <div id="drop" class="drop">点击选择或将 .pptx 拖拽到此处</div>
    <input id="file" type="file" accept=".pptx" hidden />
    <div class="row">
      <label><input id="audit" type="checkbox" /> 附带素材与标题审计</label>
      <label><input id="verbose" type="checkbox" /> 附带逐页字数明细</label>
      <input id="token" type="password" placeholder="若服务开启鉴权，请填 Token" />
      <button id="run" disabled>开始体检</button>
    </div>
  </div>
  <div id="out" class="card" style="display:none"></div>
</div>
<script>
const drop = document.getElementById('drop');
const fileInput = document.getElementById('file');
const runBtn = document.getElementById('run');
const out = document.getElementById('out');
let picked = null;

function setFile(f) {
  if (!f || !f.name.toLowerCase().endsWith('.pptx')) { alert('请选择 .pptx 文件'); return; }
  picked = f;
  drop.textContent = '已选择：' + f.name + '（' + (f.size / 1024 / 1024).toFixed(2) + ' MB）';
  runBtn.disabled = false;
}
drop.onclick = () => fileInput.click();
fileInput.onchange = () => setFile(fileInput.files[0]);
drop.ondragover = (e) => { e.preventDefault(); drop.classList.add('over'); };
drop.ondragleave = () => drop.classList.remove('over');
drop.ondrop = (e) => { e.preventDefault(); drop.classList.remove('over'); setFile(e.dataTransfer.files[0]); };

runBtn.onclick = async () => {
  if (!picked) return;
  runBtn.disabled = true;
  out.style.display = 'block';
  out.innerHTML = '<p>正在体检，请稍候…</p>';
  try {
    const qs = new URLSearchParams();
    if (document.getElementById('audit').checked) qs.set('include_audit', '1');
    if (document.getElementById('verbose').checked) qs.set('verbose', '1');
    const headers = {
      'Content-Type': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      'X-Filename': encodeURIComponent(picked.name),
    };
    const tok = document.getElementById('token').value.trim();
    if (tok) headers['Authorization'] = 'Bearer ' + tok;
    const resp = await fetch('/api/inspect?' + qs.toString(), { method: 'POST', headers, body: picked });
    const data = await resp.json();
    if (!resp.ok || data.error) {
      out.innerHTML = '<p class="badge bad">体检失败</p><p>' + esc(data.error || ('HTTP ' + resp.status)) + '</p>';
      return;
    }
    const badge = data.passed ? '<span class="badge ok">通过</span>' : '<span class="badge bad">需修改</span>';
    let html = '<h2>' + esc(data.file) + ' ' + badge + '</h2>';
    html += '<p>页数：<b>' + data.slides + '</b>　｜　总分：<b>' + data.score + '/100</b>　｜　硬缺陷：<b>' + data.qc.total_issues + ' 处</b></p>';
    html += '<table><thead><tr><th>指标</th><th>实测</th><th>标准</th><th>判定</th><th>得分</th></tr></thead><tbody>';
    for (const m of data.metrics) {
      const st = m.pass === true ? '通过' : (m.pass === null ? '无法判定' : '不通过');
      html += '<tr><td>' + esc(m.name) + '</td><td>' + esc(m.value) + '</td><td>' + esc(m.threshold) + '</td><td>' + st + '</td><td>' + m.points + '</td></tr>';
    }
    html += '</tbody></table>';
    html += '<h3>完整报告（Markdown）</h3><pre>' + esc(data.markdown || '') + '</pre>';
    out.innerHTML = html;
  } catch (err) {
    out.innerHTML = '<p class="badge bad">请求异常</p><p>' + esc(err.message) + '</p>';
  } finally {
    runBtn.disabled = false;
  }
};
function esc(s) { return String(s).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c])); }
</script>
</body>
</html>`;

function readBodyBuffer(req, limitBytes) {
  return new Promise((resolveBuf, rejectBuf) => {
    const chunks = [];
    let total = 0;
    req.on('data', (chunk) => {
      total += chunk.length;
      if (total > limitBytes) {
        rejectBuf(Object.assign(new Error('请求体超过大小限制'), { statusCode: 413 }));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => resolveBuf(Buffer.concat(chunks)));
    req.on('error', rejectBuf);
  });
}

function sendJson(res, statusCode, payload) {
  const safePayload = sanitizeObject(payload);
  res.writeHead(statusCode, { 'Content-Type': 'application/json; charset=utf-8' });
  res.end(JSON.stringify(safePayload));
}

function startStdio() {
  let buf = '';
  process.stdin.setEncoding('utf-8');
  process.stdin.on('data', async (chunk) => {
    buf += chunk;
    let nl;
    while ((nl = buf.indexOf('\n')) >= 0) {
      const line = buf.slice(0, nl).trim();
      buf = buf.slice(nl + 1);
      if (!line) continue;
      let msg;
      try { msg = JSON.parse(line); } catch { continue; }
      const resp = await handleRpc(msg);
      if (resp) process.stdout.write(JSON.stringify(resp) + '\n');
    }
  });
}

function startHttp({ host, port }) {
  const configuredToken = (process.env.PPTX_API_TOKEN || process.env.PPTX_MCP_TOKEN || '').trim();
  if (process.env.PPTX_REQUIRE_AUTH === '1' && !configuredToken) {
    process.stderr.write('[FATAL] PPTX_REQUIRE_AUTH=1 但未配置 PPTX_API_TOKEN，拒绝启动。\n');
    process.exit(1);
  }
  if (host !== '127.0.0.1' && host !== 'localhost' && !configuredToken) {
    process.stderr.write('[SECURITY WARN] 服务监听非本机地址但未配置 PPTX_API_TOKEN，建议在公网部署时设置鉴权令牌。\n');
  }

  const checkRate = createRateLimiter({
    windowMs: 60_000,
    maxRequests: Number(process.env.PPTX_RATE_LIMIT_PER_MIN || 30),
  });

  const server = http.createServer(async (req, res) => {
    const startMs = Date.now();
    const urlObj = new URL(req.url || '/', `http://${req.headers.host || 'localhost'}`);
    const pathname = urlObj.pathname;

    applySecurityHeaders(req, res, { isHtml: pathname === '/' });

    if (req.method === 'OPTIONS') {
      res.writeHead(204);
      res.end();
      return;
    }

    // 健康检查与 OpenAPI 文档公开可见（不含敏感信息）
    if (req.method === 'GET' && pathname === '/health') {
      const env = checkEnvironment({ pythonExe: PYTHON_EXE, toolsDir: TOOLS_DIR });
      sendJson(res, env.ok ? 200 : 503, {
        status: env.ok ? 'ok' : 'degraded',
        service: SERVER_INFO.name,
        version: SERVER_INFO.version,
        python_version: env.python_version,
        python_pptx: env.python_pptx,
        pillow: env.pillow,
        auth_enabled: Boolean(configuredToken),
      });
      return;
    }

    if (req.method === 'GET' && pathname === '/') {
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
      res.end(WEB_UI_HTML);
      return;
    }

    if (req.method === 'GET' && pathname === '/openapi.json') {
      const proto = req.headers['x-forwarded-proto'] || 'http';
      const baseUrl = `${proto}://${req.headers.host || `${host}:${port}`}`;
      sendJson(res, 200, buildOpenApiSchema(baseUrl));
      return;
    }

    // 限流校验
    const rate = checkRate(req);
    res.setHeader('X-RateLimit-Remaining', String(rate.remaining));
    if (!rate.allowed) {
      sendJson(res, 429, { error: `请求过于频繁，请在 ${rate.resetInSec} 秒后重试` });
      return;
    }

    // 鉴权校验（保护 /mcp 与 /api/*）
    if (!verifyBearerToken(req, configuredToken)) {
      sendJson(res, 401, { error: '未授权访问：缺少或无效的 Bearer Token' });
      return;
    }

    try {
      // MCP Streamable HTTP 入口
      if (pathname === '/mcp' && req.method === 'POST') {
        const raw = await readBodyBuffer(req, MAX_BODY_BYTES);
        let msg;
        try {
          msg = JSON.parse(raw.toString('utf-8'));
        } catch {
          sendJson(res, 400, { jsonrpc: '2.0', error: { code: -32700, message: '无效 JSON' } });
          return;
        }
        const resp = await handleRpc(msg);
        if (!resp) {
          res.writeHead(202);
          res.end();
          return;
        }
        sendJson(res, 200, resp);
        logAccess(req.method, pathname, 200, startMs);
        return;
      }

      // REST 一键体检入口（支持 JSON 与二进制直传）
      if (pathname === '/api/inspect' && req.method === 'POST') {
        const ct = (req.headers['content-type'] || '').toLowerCase();
        const raw = await readBodyBuffer(req, MAX_BODY_BYTES);
        let input;
        if (ct.includes('application/json')) {
          try {
            input = JSON.parse(raw.toString('utf-8'));
          } catch {
            sendJson(res, 400, { error: '请求体不是合法 JSON' });
            return;
          }
        } else {
          const rawName = req.headers['x-filename'] ? decodeURIComponent(String(req.headers['x-filename'])) : 'upload.pptx';
          input = {
            buffer: raw,
            filename: rawName,
            include_audit: urlObj.searchParams.get('include_audit') === '1',
            verbose: urlObj.searchParams.get('verbose') === '1',
          };
        }
        const inspectTool = toolByName.get('pptx_inspect');
        const r = await inspectTool.execute({ ...input, format: 'json' });
        if (r.isError || !r.structured) {
          sendJson(res, 400, { error: sanitizeText(r.text || '体检失败') });
          logAccess(req.method, pathname, 400, startMs);
          return;
        }
        sendJson(res, 200, r.structured);
        logAccess(req.method, pathname, 200, startMs);
        return;
      }

      sendJson(res, 404, { error: '接口不存在' });
    } catch (err) {
      const code = err?.statusCode || 500;
      sendJson(res, code, { error: sanitizeText(err?.message || '服务内部错误') });
      logAccess(req.method, pathname, code, startMs);
    }
  });

  server.requestTimeout = 60_000;
  server.listen(port, host, () => {
    process.stderr.write(`[pptx-qa-service] listening on http://${host}:${port} (auth=${configuredToken ? 'on' : 'off'})\n`);
  });
}

function logAccess(method, pathname, status, startMs) {
  // 隐私保护：仅记录方法、路径、状态码与耗时，不记录任何文件名、URL 或内容
  process.stderr.write(`[http] ${method} ${pathname} ${status} ${Date.now() - startMs}ms\n`);
}

const args = process.argv.slice(2);
const isHttp = args.includes('--http') || Boolean(process.env.PORT);
if (isHttp) {
  const pi = args.indexOf('--port');
  const hi = args.indexOf('--host');
  const port = pi >= 0 ? Number(args[pi + 1]) : Number(process.env.PORT || 8765);
  const host = hi >= 0 ? String(args[hi + 1]) : (process.env.HOST || '127.0.0.1');
  startHttp({ host, port });
} else {
  startStdio();
}
