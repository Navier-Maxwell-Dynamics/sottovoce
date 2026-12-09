/**
 * file_input.js —— 安全解析 .pptx 输入（远程 HTTPS URL、Base64、二进制 Buffer 与本地路径）
 * 网络安全与隐私保护措施：
 *   1. SSRF 防护：默认仅允许 https；DNS 预解析并拦截全部私网/回环/链路本地/云元数据 IP；手动校验最多 3 次重定向。
 *   2. 体积与格式校验：严格限制上传与下载体积（默认 <= 50 MB），校验 ZIP/OOXML 文件头。
 *   3. 零留存：写入独立随机临时目录，处理完毕在 finally 中立即彻底删除。
 */

import { lookup } from 'node:dns/promises';
import { existsSync } from 'node:fs';
import { mkdtemp, rm, stat, writeFile } from 'node:fs/promises';
import { isIP } from 'node:net';
import { tmpdir } from 'node:os';
import { basename, join } from 'node:path';

const MAX_BYTES = Number(process.env.PPTX_MAX_UPLOAD_MB || 50) * 1024 * 1024;
const DOWNLOAD_TIMEOUT_MS = Number(process.env.PPTX_DOWNLOAD_TIMEOUT_MS || 20000);
const MAX_REDIRECTS = 3;

function safeFilename(raw, fallback = 'deck.pptx') {
  const base = basename(String(raw || fallback).replace(/\\/g, '/')).replace(/[^\w.\u4e00-\u9fa5 -]/g, '_');
  if (!base) return fallback;
  return base.toLowerCase().endsWith('.pptx') ? base : `${base}.pptx`;
}

function assertZipMagic(buf) {
  if (!buf || buf.length < 4 || buf[0] !== 0x50 || buf[1] !== 0x4b) {
    throw new Error('上传内容不是有效的 .pptx 文件（缺少 ZIP/OOXML 文件头）');
  }
}

function isPrivateOrReservedIPv4(ip) {
  const parts = ip.split('.').map(Number);
  if (parts.length !== 4 || parts.some((n) => Number.isNaN(n) || n < 0 || n > 255)) return true;
  const [a, b] = parts;
  if (a === 0) return true;                          // 0.0.0.0/8
  if (a === 10) return true;                         // 10.0.0.0/8
  if (a === 100 && b >= 64 && b <= 127) return true; // 100.64.0.0/10 CGNAT
  if (a === 127) return true;                        // 127.0.0.0/8 loopback
  if (a === 169 && b === 254) return true;           // 169.254.0.0/16 link-local & cloud metadata
  if (a === 172 && b >= 16 && b <= 31) return true;  // 172.16.0.0/12
  if (a === 192 && b === 168) return true;           // 192.168.0.0/16
  if (a === 192 && b === 0) return true;             // 192.0.0.0/16
  if (a === 198 && (b === 18 || b === 19)) return true;
  if (a >= 224) return true;                         // multicast / reserved
  return false;
}

function isPrivateOrReservedIPv6(ip) {
  const norm = ip.toLowerCase();
  if (norm === '::' || norm === '::1') return true;
  if (norm.startsWith('fc') || norm.startsWith('fd')) return true; // fc00::/7 ULA
  if (norm.startsWith('fe8') || norm.startsWith('fe9') || norm.startsWith('fea') || norm.startsWith('feb')) return true; // fe80::/10
  if (norm.startsWith('ff')) return true; // multicast
  if (norm.startsWith('::ffff:')) {
    const v4 = norm.slice(7);
    if (isIP(v4) === 4) return isPrivateOrReservedIPv4(v4);
  }
  return false;
}

export function isBlockedIp(ip) {
  const ver = isIP(ip);
  if (ver === 4) return isPrivateOrReservedIPv4(ip);
  if (ver === 6) return isPrivateOrReservedIPv6(ip);
  return true;
}

async function assertSafeRemoteUrl(rawUrl) {
  let parsed;
  try {
    parsed = new URL(rawUrl);
  } catch {
    throw new Error('file_url 不是合法的 URL');
  }
  const allowHttp = process.env.PPTX_ALLOW_HTTP_URL === '1';
  const allowedProtocols = allowHttp ? ['https:', 'http:'] : ['https:'];
  if (!allowedProtocols.includes(parsed.protocol)) {
    throw new Error('出于网络安全考虑，file_url 仅支持 https 协议');
  }
  if (parsed.username || parsed.password) {
    throw new Error('file_url 不允许包含内嵌凭据');
  }
  const host = parsed.hostname.toLowerCase();
  if (!host || host === 'localhost' || host.endsWith('.local') || host.endsWith('.internal') || host.endsWith('.localhost')) {
    throw new Error('安全策略拦截：禁止访问本地或内网主机');
  }
  if (isIP(host)) {
    if (isBlockedIp(host)) {
      throw new Error('安全策略拦截：禁止访问私网、回环或元数据 IP 地址');
    }
    return parsed;
  }
  let records;
  try {
    records = await lookup(host, { all: true });
  } catch {
    throw new Error('无法解析远程域名');
  }
  if (!records.length || records.some((r) => isBlockedIp(r.address))) {
    throw new Error('安全策略拦截：目标域名解析到内网或保留 IP 地址');
  }
  return parsed;
}

async function safeDownload(rawUrl) {
  let currentUrl = rawUrl;
  for (let hop = 0; hop <= MAX_REDIRECTS; hop++) {
    const parsed = await assertSafeRemoteUrl(currentUrl);
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), DOWNLOAD_TIMEOUT_MS);
    try {
      const resp = await fetch(parsed.toString(), {
        signal: ctrl.signal,
        redirect: 'manual',
        headers: { 'User-Agent': 'PPTX-QA-Service/1.0' },
      });
      if (resp.status >= 300 && resp.status < 400) {
        const loc = resp.headers.get('location');
        if (!loc) throw new Error('远程服务器返回无效重定向');
        currentUrl = new URL(loc, parsed).toString();
        continue;
      }
      if (!resp.ok) {
        throw new Error(`下载远程文件失败（HTTP ${resp.status}）`);
      }
      const len = Number(resp.headers.get('content-length') || 0);
      if (len > MAX_BYTES) {
        throw new Error(`远程文件超过大小限制（最大 ${Math.round(MAX_BYTES / 1024 / 1024)} MB）`);
      }
      // 流式读取并实时限流，防止 chunked 传输绕过 content-length
      const chunks = [];
      let received = 0;
      for await (const chunk of resp.body) {
        received += chunk.length;
        if (received > MAX_BYTES) {
          ctrl.abort();
          throw new Error(`远程文件超过大小限制（最大 ${Math.round(MAX_BYTES / 1024 / 1024)} MB）`);
        }
        chunks.push(chunk);
      }
      return { buf: Buffer.concat(chunks), finalUrl: parsed };
    } finally {
      clearTimeout(timer);
    }
  }
  throw new Error('远程文件重定向次数过多');
}

export async function withPptxInput(input, fn) {
  const allowLocal = process.env.PPTX_ALLOW_LOCAL_PATHS !== '0';

  if (input.buffer && Buffer.isBuffer(input.buffer)) {
    if (input.buffer.length > MAX_BYTES) {
      throw new Error(`文件超过大小限制（最大 ${Math.round(MAX_BYTES / 1024 / 1024)} MB）`);
    }
    assertZipMagic(input.buffer);
    const dir = await mkdtemp(join(tmpdir(), 'pptx-qa-'));
    const displayName = safeFilename(input.filename);
    const tempPath = join(dir, 'input.pptx');
    try {
      await writeFile(tempPath, input.buffer, { mode: 0o600 });
      return await fn({ path: tempPath, displayName });
    } finally {
      await rm(dir, { recursive: true, force: true }).catch(() => {});
    }
  }

  if (input.file_base64 && typeof input.file_base64 === 'string') {
    const cleaned = input.file_base64.replace(/^data:[^;]+;base64,/, '').trim();
    const buf = Buffer.from(cleaned, 'base64');
    if (buf.length > MAX_BYTES) {
      throw new Error(`文件超过大小限制（最大 ${Math.round(MAX_BYTES / 1024 / 1024)} MB）`);
    }
    assertZipMagic(buf);
    const dir = await mkdtemp(join(tmpdir(), 'pptx-qa-'));
    const displayName = safeFilename(input.filename);
    const tempPath = join(dir, 'input.pptx');
    try {
      await writeFile(tempPath, buf, { mode: 0o600 });
      return await fn({ path: tempPath, displayName });
    } finally {
      await rm(dir, { recursive: true, force: true }).catch(() => {});
    }
  }

  if (input.file_url && typeof input.file_url === 'string') {
    const { buf, finalUrl } = await safeDownload(input.file_url);
    assertZipMagic(buf);
    const urlName = decodeURIComponent(finalUrl.pathname.split('/').pop() || '');
    const displayName = safeFilename(input.filename || urlName || 'deck.pptx');
    const dir = await mkdtemp(join(tmpdir(), 'pptx-qa-'));
    const tempPath = join(dir, 'input.pptx');
    try {
      await writeFile(tempPath, buf, { mode: 0o600 });
      return await fn({ path: tempPath, displayName });
    } finally {
      await rm(dir, { recursive: true, force: true }).catch(() => {});
    }
  }

  if (input.file && typeof input.file === 'string') {
    if (!allowLocal) {
      throw new Error('云端模式已禁用本地路径读取，请提供 file_url 或 file_base64');
    }
    if (!existsSync(input.file)) {
      throw new Error(`找不到指定文件：${safeFilename(input.file)}`);
    }
    const st = await stat(input.file);
    if (!st.isFile()) {
      throw new Error('指定路径不是普通文件');
    }
    if (st.size > MAX_BYTES) {
      throw new Error(`文件超过大小限制（最大 ${Math.round(MAX_BYTES / 1024 / 1024)} MB）`);
    }
    return await fn({ path: input.file, displayName: safeFilename(input.filename || input.file) });
  }

  throw new Error('缺少 .pptx 输入：请提供 file_url、file_base64 或 file（本地模式）之一');
}
