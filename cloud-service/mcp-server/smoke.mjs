#!/usr/bin/env node
/**
 * smoke.mjs —— MCP Stdio 冒烟测试（initialize -> tools/list -> pptx_doctor + 零路径泄露断言）
 */

import { spawn } from 'node:child_process';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = dirname(fileURLToPath(import.meta.url));
const serverPath = resolve(__dirname, 'server.mjs');

const child = spawn(process.execPath, [serverPath], {
  stdio: ['pipe', 'pipe', 'inherit'],
  env: { ...process.env },
});

const lines = [];
let buf = '';
child.stdout.setEncoding('utf-8');
child.stdout.on('data', (c) => {
  buf += c;
  let nl;
  while ((nl = buf.indexOf('\n')) >= 0) {
    const l = buf.slice(0, nl).trim();
    buf = buf.slice(nl + 1);
    if (l) lines.push(JSON.parse(l));
  }
});

const send = (obj) => child.stdin.write(JSON.stringify(obj) + '\n');
const waitFor = (n, timeoutMs = 15000) => new Promise((res, rej) => {
  const start = Date.now();
  const t = setInterval(() => {
    if (lines.length >= n) { clearInterval(t); res(lines[n - 1]); }
    else if (Date.now() - start > timeoutMs) { clearInterval(t); rej(new Error(`等待第 ${n} 条响应超时`)); }
  }, 50);
});

try {
  send({ jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2025-03-26', capabilities: {}, clientInfo: { name: 'smoke', version: '1.0' } } });
  const r1 = await waitFor(1);
  if (!r1.result?.serverInfo?.name) throw new Error('initialize 响应异常');

  send({ jsonrpc: '2.0', id: 2, method: 'tools/list', params: {} });
  const r2 = await waitFor(2);
  const names = r2.result.tools.map((t) => t.name);
  if (!names.includes('pptx_inspect') || !names.includes('pptx_doctor')) {
    throw new Error(`工具列表缺少核心工具: ${names.join(', ')}`);
  }

  send({ jsonrpc: '2.0', id: 3, method: 'tools/call', params: { name: 'pptx_doctor', arguments: {} } });
  const r3 = await waitFor(3);
  const docText = r3.result.content[0].text;
  if (/[A-Za-z]:\\/.test(docText) || /\/Users\/|\/home\/|python\.exe/i.test(docText)) {
    throw new Error(`pptx_doctor 泄露了本机路径:\n${docText}`);
  }

  console.log('1) initialize:', r1.result.serverInfo.name, r1.result.protocolVersion);
  console.log('2) tools/list:', names.length, '个工具 ->', names.join(', '));
  console.log('3) pptx_doctor:\n' + docText);
  console.log('\n✅ Stdio 冒烟测试全部通过');
} finally {
  child.kill();
}
