/**
 * sanitize.js —— 路径脱敏工具
 * 确保工具返回文本与错误信息中不暴露任何本机绝对路径（Windows 盘符、/tmp、用户目录等）。
 */

import { basename } from 'node:path';

// 匹配 Windows 盘符路径与常见 Unix 绝对路径
const WIN_ABS_PATH = /\b[A-Za-z]:[\\/](?:[^\s"'`<>|()[\]{},;]+)?/g;
const UNIX_SENSITIVE_PATH = /(?:\/(?:tmp|var|home|Users|root|opt|app|mnt|etc|usr|srv)\/[^\s"'`<>|()[\]{},;]+)/g;

export function sanitizeText(input) {
  if (typeof input !== 'string' || !input) return input ?? '';
  let out = input.replace(WIN_ABS_PATH, (match) => {
    const base = basename(match.replace(/\\/g, '/'));
    return base ? `<file:${base}>` : '<redacted-path>';
  });
  out = out.replace(UNIX_SENSITIVE_PATH, (match) => {
    const base = basename(match);
    return base ? `<file:${base}>` : '<redacted-path>';
  });
  return out;
}

export function sanitizeObject(value) {
  if (typeof value === 'string') return sanitizeText(value);
  if (Array.isArray(value)) return value.map(sanitizeObject);
  if (value && typeof value === 'object') {
    const res = {};
    for (const [k, v] of Object.entries(value)) {
      res[k] = sanitizeObject(v);
    }
    return res;
  }
  return value;
}
