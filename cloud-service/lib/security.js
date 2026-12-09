/**
 * security.js —— HTTP 安全中间件（鉴权、限流、CORS 白名单、安全响应头）
 */

import { timingSafeEqual } from 'node:crypto';

const DEFAULT_CORS_ORIGINS = [
  'https://chatgpt.com',
  'https://chat.openai.com',
];

export function getAllowedOrigins() {
  const raw = process.env.PPTX_CORS_ORIGINS;
  if (!raw) return DEFAULT_CORS_ORIGINS;
  return raw.split(',').map((s) => s.trim()).filter(Boolean);
}

export function applySecurityHeaders(req, res, { isHtml = false } = {}) {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('X-Frame-Options', 'DENY');
  res.setHeader('Referrer-Policy', 'no-referrer');
  res.setHeader('Permissions-Policy', 'geolocation=(), microphone=(), camera=()');
  res.setHeader('Cache-Control', 'no-store');
  if (isHtml) {
    res.setHeader(
      'Content-Security-Policy',
      "default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; connect-src 'self'; frame-ancestors 'none'; base-uri 'none';"
    );
  }

  const origin = req.headers.origin;
  if (origin) {
    const allowed = getAllowedOrigins();
    if (allowed.includes('*') || allowed.includes(origin)) {
      res.setHeader('Access-Control-Allow-Origin', origin);
      res.setHeader('Vary', 'Origin');
      res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
      res.setHeader('Access-Control-Allow-Headers', 'Content-Type, Authorization, X-API-Key, X-Filename, Mcp-Session-Id');
    }
  }
}

export function verifyBearerToken(req, configuredToken) {
  if (!configuredToken) return true;
  const auth = req.headers.authorization || '';
  const apiKey = req.headers['x-api-key'] || '';
  let candidate = '';
  if (auth.startsWith('Bearer ')) {
    candidate = auth.slice(7).trim();
  } else if (typeof apiKey === 'string' && apiKey.trim()) {
    candidate = apiKey.trim();
  }
  if (!candidate) return false;
  const a = Buffer.from(candidate, 'utf-8');
  const b = Buffer.from(configuredToken, 'utf-8');
  if (a.length !== b.length) return false;
  return timingSafeEqual(a, b);
}

export function createRateLimiter({ windowMs = 60_000, maxRequests = 30 } = {}) {
  const buckets = new Map();

  // 定期清理过期桶，避免内存增长
  const timer = setInterval(() => {
    const now = Date.now();
    for (const [key, entry] of buckets.entries()) {
      if (now >= entry.resetAt) buckets.delete(key);
    }
  }, windowMs);
  if (timer.unref) timer.unref();

  return function checkLimit(req) {
    const forwarded = req.headers['x-forwarded-for'];
    const ip = (typeof forwarded === 'string' ? forwarded.split(',')[0].trim() : '')
      || req.socket?.remoteAddress
      || 'unknown';
    const now = Date.now();
    let entry = buckets.get(ip);
    if (!entry || now >= entry.resetAt) {
      entry = { count: 0, resetAt: now + windowMs };
      buckets.set(ip, entry);
    }
    entry.count += 1;
    const remaining = Math.max(0, maxRequests - entry.count);
    return {
      allowed: entry.count <= maxRequests,
      remaining,
      resetInSec: Math.ceil((entry.resetAt - now) / 1000),
    };
  };
}
