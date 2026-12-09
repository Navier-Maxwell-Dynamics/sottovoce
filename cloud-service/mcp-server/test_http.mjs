#!/usr/bin/env node
/**
 * test_http.mjs —— 全量端到端与安全/性能/幂等验收测试
 * 覆盖：
 *   1. /health、/openapi.json、/ 网页端与安全响应头
 *   2. Bearer Token 鉴权拦截（无 Token / 错 Token -> 401）
 *   3. SSRF 防护拦截（云元数据 169.254.169.254、127.0.0.1、明文 http）
 *   4. 云端禁用本地路径读取（PPTX_ALLOW_LOCAL_PATHS=0）
 *   5. 30 页真实合成 .pptx：MCP base64 调用 + REST 二进制直传，校验 <30s、逐页问题、0-100 评分、8 项指标
 *   6. 零本机路径泄露校验
 *   7. 幂等性校验（同文件连跑两次结果完全一致）
 */

import assert from 'node:assert/strict';
import { spawn, spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { findPython } from '../lib/python.js';

const __dirname = dirname(fileURLToPath(import.meta.url));
const serverPath = resolve(__dirname, 'server.mjs');
const PORT = 18765;
const BASE = `http://127.0.0.1:${PORT}`;
const TOKEN = 'verify-token-9f8e7d6c5b4a';

const pyExe = findPython(process.env.PPTX_PYTHON);
const tmpDir = mkdtempSync(join(tmpdir(), 'pptx-qa-e2e-'));
const deck30 = join(tmpDir, 'bench_30slides.pptx');

// 1. 生成一份 30 页合成测试 PPT（含正常页 + 刻意埋入的占位符/越界/溢出缺陷页）
const genScript = `
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
blank = prs.slide_layouts[6]

for i in range(1, 31):
    s = prs.slides.add_slide(blank)
    t = s.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(11.5), Inches(0.9))
    rt = t.text_frame.paragraphs[0].add_run()
    rt.text = f"第 {i} 页核心结论：方案效率提升 {10 + i}%"
    rt.font.size = Pt(32); rt.font.bold = True; rt.font.color.rgb = RGBColor(0x11, 0x14, 0x18)

    b = s.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(11.0), Inches(4.2))
    rb = b.text_frame.paragraphs[0].add_run()
    rb.text = f"本页给出第 {i} 项定量论证与对比数据，说明关键约束条件与下一步实施节奏。"
    rb.font.size = Pt(16); rb.font.color.rgb = RGBColor(0x3A, 0x42, 0x4E)

    f1 = s.shapes.add_textbox(Inches(0.6), Inches(6.9), Inches(4.0), Inches(0.35))
    rf1 = f1.text_frame.paragraphs[0].add_run(); rf1.text = "项目汇报"
    rf1.font.size = Pt(11); rf1.font.color.rgb = RGBColor(0x8A, 0x93, 0xA0)
    f2 = s.shapes.add_textbox(Inches(11.8), Inches(6.9), Inches(1.0), Inches(0.35))
    rf2 = f2.text_frame.paragraphs[0].add_run(); rf2.text = str(i)
    rf2.font.size = Pt(11); rf2.font.color.rgb = RGBColor(0x8A, 0x93, 0xA0)

    if i == 7:
        ph = s.shapes.add_textbox(Inches(0.8), Inches(4.8), Inches(5.0), Inches(0.6))
        rph = ph.text_frame.paragraphs[0].add_run(); rph.text = "您的正文待补充"
        rph.font.size = Pt(16)
    if i == 19:
        oob = s.shapes.add_textbox(Inches(12.6), Inches(6.8), Inches(3.0), Inches(1.0))
        ro = oob.text_frame.paragraphs[0].add_run(); ro.text = "越界测试文字"
        ro.font.size = Pt(16)

prs.save(r"""${deck30}""")
print("generated 30 slides")
`;

const gen = spawnSync(pyExe, ['-X', 'utf8', '-c', genScript], { encoding: 'utf-8' });
if (gen.status !== 0) {
  throw new Error(`生成 30 页测试 PPT 失败: ${gen.stderr}`);
}
const deckBuf = readFileSync(deck30);
const deckB64 = deckBuf.toString('base64');

// 2. 启动 HTTP 服务
const serverProc = spawn(process.execPath, [serverPath, '--http', '--port', String(PORT), '--host', '127.0.0.1'], {
  env: {
    ...process.env,
    PPTX_API_TOKEN: TOKEN,
    PPTX_REQUIRE_AUTH: '1',
    PPTX_ALLOW_LOCAL_PATHS: '0',
    PPTX_PYTHON: pyExe,
  },
  stdio: ['ignore', 'pipe', 'pipe'],
});
let serverStderr = '';
serverProc.stderr.on('data', (d) => { serverStderr += d.toString('utf-8'); });

async function waitHealth() {
  for (let i = 0; i < 40; i++) {
    try {
      const r = await fetch(`${BASE}/health`);
      if (r.ok) return r;
    } catch {}
    await new Promise((r) => setTimeout(r, 200));
  }
  throw new Error(`HTTP 服务启动超时\n${serverStderr}`);
}

function assertNoLocalPathLeak(text, label) {
  assert.doesNotMatch(text, /[A-Za-z]:\\/, `${label} 泄露了 Windows 盘符路径`);
  assert.doesNotMatch(text, /\/tmp\/pptx-qa-/, `${label} 泄露了临时目录路径`);
  assert.doesNotMatch(text, /python\.exe/i, `${label} 泄露了解释器路径`);
}

try {
  // Test 1: /health & 安全响应头
  const healthResp = await waitHealth();
  assert.equal(healthResp.headers.get('x-content-type-options'), 'nosniff');
  assert.equal(healthResp.headers.get('x-frame-options'), 'DENY');
  assert.equal(healthResp.headers.get('cache-control'), 'no-store');
  const healthText = await healthResp.text();
  assertNoLocalPathLeak(healthText, '/health');
  const healthJson = JSON.parse(healthText);
  assert.equal(healthJson.status, 'ok');
  assert.equal(healthJson.auth_enabled, true);
  console.log('✅ 1) /health 与安全响应头通过');

  // Test 2: /openapi.json & / Web UI
  const oaResp = await fetch(`${BASE}/openapi.json`);
  assert.equal(oaResp.status, 200);
  const oa = await oaResp.json();
  assert.equal(oa.openapi, '3.1.0');
  assert.ok(oa.paths['/api/inspect']);
  const uiResp = await fetch(`${BASE}/`);
  assert.equal(uiResp.status, 200);
  assert.ok((uiResp.headers.get('content-security-policy') || '').includes("default-src 'self'"));
  console.log('✅ 2) /openapi.json 与内置网页端 CSP 通过');

  // Test 3: 鉴权拦截
  const unauth1 = await fetch(`${BASE}/mcp`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/list' }),
  });
  assert.equal(unauth1.status, 401);
  const unauth2 = await fetch(`${BASE}/api/inspect`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Authorization: 'Bearer wrong-token' },
    body: JSON.stringify({ file_base64: deckB64 }),
  });
  assert.equal(unauth2.status, 401);
  console.log('✅ 3) Bearer Token 鉴权拦截通过（无/错 Token 均返回 401）');

  // Test 4: SSRF 拦截与云端禁本地路径
  for (const badUrl of [
    'http://169.254.169.254/latest/meta-data/',
    'https://127.0.0.1:8765/health',
    'https://localhost/secret.pptx',
    'http://example.com/plain.pptx',
  ]) {
    const r = await fetch(`${BASE}/api/inspect`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${TOKEN}` },
      body: JSON.stringify({ file_url: badUrl }),
    });
    assert.equal(r.status, 400, `SSRF URL 应被拦截: ${badUrl}`);
  }
  const localAttempt = await fetch(`${BASE}/mcp`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${TOKEN}` },
    body: JSON.stringify({
      jsonrpc: '2.0',
      id: 9,
      method: 'tools/call',
      params: { name: 'pptx_inspect', arguments: { file: deck30 } },
    }),
  });
  const localJson = await localAttempt.json();
  assert.equal(localJson.result.isError, true);
  assert.match(localJson.result.content[0].text, /云端模式已禁用本地路径/);
  console.log('✅ 4) SSRF 防护与云端禁用本地路径通过');

  // Test 5: 30 页 PPT 经 MCP POST /mcp（base64）体检 + 耗时 < 30s + 零路径泄露
  const t0 = Date.now();
  const mcpResp = await fetch(`${BASE}/mcp`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${TOKEN}` },
    body: JSON.stringify({
      jsonrpc: '2.0',
      id: 10,
      method: 'tools/call',
      params: {
        name: 'pptx_inspect',
        arguments: { file_base64: deckB64, filename: '季度汇报_30页.pptx' },
      },
    }),
  });
  const mcpElapsedMs = Date.now() - t0;
  assert.equal(mcpResp.status, 200);
  const mcpBody = await mcpResp.json();
  assert.equal(mcpBody.result.isError, false);
  const mdOut = mcpBody.result.content[0].text;
  assert.ok(mcpElapsedMs < 30_000, `30 页体检耗时 ${mcpElapsedMs}ms 超过 30s`);
  assert.match(mdOut, /30 页/);
  assert.match(mdOut, /总分/);
  assert.match(mdOut, /第 7 页/);
  assert.match(mdOut, /第 19 页/);
  assertNoLocalPathLeak(mdOut, 'MCP pptx_inspect 输出');
  console.log(`✅ 5) 30 页 PPT 经 MCP 一键体检通过（耗时 ${mcpElapsedMs}ms < 30000ms，零路径泄露）`);

  // Test 6: REST 二进制直传 + 幂等性校验（连续两次完全一致）
  const runOnce = async () => {
    const r = await fetch(`${BASE}/api/inspect`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        'X-Filename': encodeURIComponent('季度汇报_30页.pptx'),
        Authorization: `Bearer ${TOKEN}`,
      },
      body: deckBuf,
    });
    assert.equal(r.status, 200);
    return await r.text();
  };
  const run1 = await runOnce();
  const run2 = await runOnce();
  assert.equal(run1, run2, '同一份文件连续两次体检输出不一致（破坏幂等性）');
  assertNoLocalPathLeak(run1, '/api/inspect JSON 输出');
  const parsed = JSON.parse(run1);
  assert.equal(parsed.slides, 30);
  assert.ok(parsed.metrics.length >= 8);
  assert.ok(parsed.qc.total_issues >= 2);
  console.log(`✅ 6) REST 二进制上传与幂等性校验通过（得分 ${parsed.score}/100，${parsed.metrics.length} 项指标，检出 ${parsed.qc.total_issues} 处硬缺陷）`);

  console.log('\n🎉 全部 6 大项端到端、安全与四项验收测试全部通过！');
} finally {
  serverProc.kill();
  rmSync(tmpDir, { recursive: true, force: true });
}
