/**
 * tools.js —— PPT 质检台工具定义（MCP / REST 共用）
 * 特点：
 *   - 支持远程 file_url、file_base64 以及本地 file（可通过 PPTX_ALLOW_LOCAL_PATHS=0 在云端禁用）
 *   - 旗舰工具 pptx_inspect 一次调用同时返回：逐页问题清单 + 0~100 评分 + 8 项实测指标
 *   - 所有输出均经过严格路径脱敏，绝不暴露本机绝对路径或解释器路径
 */

import { checkEnvironment, runScript } from './python.js';
import { withPptxInput } from './file_input.js';
import { sanitizeObject, sanitizeText } from './sanitize.js';

const FILE_INPUT_PROPERTIES = {
  file_url: {
    type: 'string',
    description: '可公开下载的 .pptx 文件 HTTPS 链接（云端 / ChatGPT 推荐）。',
  },
  file_base64: {
    type: 'string',
    description: '.pptx 文件的 Base64 编码内容（适合中小文件直接传输）。',
  },
  filename: {
    type: 'string',
    description: '可选：原始文件名（仅用于报告标题展示，例如 汇报.pptx）。',
  },
  file: {
    type: 'string',
    description: '本地 .pptx 文件路径（仅本地 stdio 模式可用，云端模式已禁用）。',
  },
};

function composeOutput(result) {
  const parts = [];
  if (result.stdout && result.stdout.trim()) parts.push(sanitizeText(result.stdout.trim()));
  if (result.stderr && result.stderr.trim()) parts.push(`[stderr]\n${sanitizeText(result.stderr.trim())}`);
  if (!parts.length) parts.push(result.ok ? '执行完成（无输出）' : `执行失败（退出码 ${result.code}）`);
  return parts.join('\n\n');
}

export function createTools({ toolsDir, pythonExe } = {}) {
  const ctx = { toolsDir, pythonExe };

  return [
    {
      name: 'pptx_inspect',
      description:
        '【推荐一键体检】对 .pptx 一次完成静态硬缺陷体检（逐页问题：页码+位置+违反规则）与 0~100 评分及 8 项实测指标；可选附带内容与素材审计。支持 file_url、file_base64 或本地 file。',
      inputSchema: {
        type: 'object',
        properties: {
          ...FILE_INPUT_PROPERTIES,
          include_audit: { type: 'boolean', description: '是否附带图片质量/标题结论性/字体/叙事审计，默认 false。' },
          verbose: { type: 'boolean', description: '是否附带逐页字数与覆盖率明细，默认 false。' },
          format: { type: 'string', enum: ['markdown', 'json'], description: '输出格式，默认 markdown。' },
        },
      },
      async execute(input = {}) {
        try {
          return await withPptxInput(input, async ({ path, displayName }) => {
            const args = [path, '--name', displayName];
            if (input.include_audit) args.push('--audit');
            if (input.verbose) args.push('--verbose');
            if (input.format === 'json') args.push('--json');
            const r = await runScript({ ...ctx, script: 'ppt_inspect.py', args });
            return {
              text: composeOutput(r),
              isError: r.code >= 2,
              structured: input.format === 'json' ? tryParseJson(r.stdout) : undefined,
            };
          });
        } catch (err) {
          return { text: `输入校验失败：${sanitizeText(err.message)}`, isError: true };
        }
      },
    },
    {
      name: 'pptx_qc',
      description: 'PPT 渲染前静态体检：逐页查文字溢出、图片被上层遮挡、越界、占位文字残留。',
      inputSchema: {
        type: 'object',
        properties: { ...FILE_INPUT_PROPERTIES },
      },
      async execute(input = {}) {
        try {
          return await withPptxInput(input, async ({ path }) => {
            const r = await runScript({ ...ctx, script: 'ppt_qc.py', args: [path] });
            return { text: composeOutput(r), isError: r.code >= 2 };
          });
        } catch (err) {
          return { text: `输入校验失败：${sanitizeText(err.message)}`, isError: true };
        }
      },
    },
    {
      name: 'pptx_score',
      description: '给 PPT 自动打分（0~100）：字号级差、颜色数、单页文字、留白率、WCAG 对比度、图文分布、对齐、页脚层级、硬缺陷。',
      inputSchema: {
        type: 'object',
        properties: {
          ...FILE_INPUT_PROPERTIES,
          verbose: { type: 'boolean', description: '为 true 时输出逐页字数与覆盖率明细。' },
        },
      },
      async execute(input = {}) {
        try {
          return await withPptxInput(input, async ({ path }) => {
            const args = [path];
            if (input.verbose) args.push('--verbose');
            const r = await runScript({ ...ctx, script: 'ppt_score.py', args });
            return { text: composeOutput(r), isError: r.code >= 2 };
          });
        } catch (err) {
          return { text: `输入校验失败：${sanitizeText(err.message)}`, isError: true };
        }
      },
    },
    {
      name: 'pptx_audit',
      description: 'PPT 内容与素材审计：图片拉伸/低分辨率/纯色占位、标题结论性、字体一致性、叙事结构。',
      inputSchema: {
        type: 'object',
        properties: {
          ...FILE_INPUT_PROPERTIES,
          verbose: { type: 'boolean', description: '为 true 时输出全部明细。' },
        },
      },
      async execute(input = {}) {
        try {
          return await withPptxInput(input, async ({ path }) => {
            const args = [path];
            if (input.verbose) args.push('--verbose');
            const r = await runScript({ ...ctx, script: 'ppt_audit.py', args });
            return { text: composeOutput(r), isError: r.code >= 2 };
          });
        } catch (err) {
          return { text: `输入校验失败：${sanitizeText(err.message)}`, isError: true };
        }
      },
    },
    {
      name: 'pptx_titles',
      description: '列出每页当前标题、判定（结论句/标签）与正文摘要，用于标题改写工作表。',
      inputSchema: {
        type: 'object',
        properties: { ...FILE_INPUT_PROPERTIES },
      },
      async execute(input = {}) {
        try {
          return await withPptxInput(input, async ({ path }) => {
            const r = await runScript({ ...ctx, script: 'ppt_titles.py', args: [path] });
            return { text: composeOutput(r), isError: r.code >= 2 };
          });
        } catch (err) {
          return { text: `输入校验失败：${sanitizeText(err.message)}`, isError: true };
        }
      },
    },
    {
      name: 'pptx_variety',
      description: '检查 PPT 视觉节奏（背景版式重复、页面空洞）。',
      inputSchema: {
        type: 'object',
        properties: { ...FILE_INPUT_PROPERTIES },
      },
      async execute(input = {}) {
        try {
          return await withPptxInput(input, async ({ path }) => {
            const r = await runScript({ ...ctx, script: 'ppt_variety.py', args: [path] });
            return { text: composeOutput(r), isError: r.code >= 2 };
          });
        } catch (err) {
          return { text: `输入校验失败：${sanitizeText(err.message)}`, isError: true };
        }
      },
    },
    {
      name: 'pptx_doctor',
      description: '检查 PPT 质检运行环境是否就绪（不暴露本机路径）。',
      inputSchema: { type: 'object', properties: {} },
      async execute() {
        const env = checkEnvironment(ctx);
        const lines = [
          `运行状态: ${env.ok ? '就绪' : '缺少依赖'}`,
          `Python 版本: ${env.python_version || '未检测到'}`,
          `python-pptx: ${env.python_pptx || '未安装'}`,
          `Pillow: ${env.pillow || '未安装'}`,
          `工具脚本: ${env.tools_ready ? '完整' : '缺失'}`,
        ];
        return { text: lines.join('\n'), isError: !env.ok };
      },
    },
  ];
}

function tryParseJson(raw) {
  try {
    return sanitizeObject(JSON.parse(raw));
  } catch {
    return null;
  }
}
