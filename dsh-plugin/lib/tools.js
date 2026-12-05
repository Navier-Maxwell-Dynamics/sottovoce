/**
 * 工具定义：把 vendor 目录下的 Python 检查脚本包成 9 个 DSH 工具。
 *
 * 约定
 * - 每个工具只回答"哪一页、哪个位置、违反了哪条可测量的规则"，不评价审美。
 * - 只读工具绝不动源文件；写回工具一律另存为 `<原名>.fixed.pptx`，原文件保持只读。
 * - 返回给人看的一份报告，正文超出上限时明确截断并给出完整命令，便于复跑。
 */
import { existsSync, statSync } from 'node:fs'
import { basename, dirname, extname, join, resolve } from 'node:path'
import { runTool, resolveToolsDir } from './python.js'

const MAX_BODY = 6000

function clampBody(text) {
  const trimmed = text.trim()
  if (trimmed.length <= MAX_BODY) return trimmed
  return `${trimmed.slice(0, MAX_BODY)}\n…（已截断 ${trimmed.length - MAX_BODY} 字，可用下面的命令复跑完整输出）`
}

function requireFile(file) {
  if (typeof file !== 'string' || file.trim().length === 0) throw new Error('file 必填：传 .pptx 的绝对路径')
  const abs = resolve(file)
  if (!existsSync(abs)) throw new Error(`文件不存在：${abs}`)
  if (extname(abs).toLowerCase() !== '.pptx') throw new Error(`只接受 .pptx：${abs}`)
  const size = statSync(abs).size
  if (size === 0) throw new Error(`文件为空：${abs}`)
  return abs
}

function deriveOutput(file, suffix = '.fixed') {
  const dir = dirname(file)
  const stem = basename(file, extname(file))
  return join(dir, `${stem}${suffix}.pptx`)
}

function heading(title, meta) {
  const lines = [`## ${title}`]
  if (meta) lines.push(meta)
  return lines
}

async function callScript(script, args, config, signal) {
  const result = await runTool({ script, args, config, signal })
  if (!result.ok) {
    if (result.reason === 'no-python') {
      const tried = Array.isArray(result.tried) && result.tried.length > 0
        ? result.tried.map((t) => `- ${t.candidate}：${t.error.split('\n')[0]}`).join('\n')
        : '- （没有可用候选）'
      return [
        '## 无法运行：找不到带 python-pptx 的 Python',
        '',
        '已尝试：',
        tried,
        '',
        '处置：先调用 `pptx_doctor` 看诊断；装好依赖或把解释器路径写进插件 config 的 `pythonPath`，或在环境变量 `DSH_PPTX_PYTHON` 指定。',
      ].join('\n')
    }
    return `## 无法运行：${result.reason}`
  }
  return result
}

function compose({ title, argv, result, extra = [] }) {
  const lines = heading(title, `\`${result.command}\`　退出码 ${result.code}`)
  for (const line of extra) lines.push(line)
  const body = clampBody(result.stdout || result.stderr || '（无输出）')
  lines.push('', '```', body, '```')
  const stderr = (result.stderr || '').trim()
  if (stderr) {
    lines.push('', '### 诊断输出', '```', clampBody(stderr), '```')
  }
  return lines.join('\n')
}

const FILE_PARAM = {
  type: 'string',
  description: '要检查的 .pptx 绝对路径。',
  required: true,
}

/**
 * 创建工具定义。
 * @param {object} config 插件配置（cordis.patch.yml 里 config 段）。
 * @returns {Array<object>} 可直接交给 ctx.tools.register 的定义数组。
 */
export function createTools(config = {}) {
  const tools = []

  tools.push({
    name: 'pptx_doctor',
    description:
      '诊断 PPT 质检台自己的运行环境：找出带 python-pptx 与 Pillow 的 Python 解释器、确认 9 个脚本齐全、报告版本。任何 pptx_* 工具报"找不到 Python"时先跑它。不读也不改任何演示文稿。',
    parameters: { type: 'object', properties: {}, additionalProperties: false },
    output: { schema: { type: 'string' }, render: (_args, value) => [{ type: 'text', text: value }] },
    async execute(_args, exec) {
      // 直接问解释器要版本，不额外派生检查脚本进程。
      const { resolvePython } = await import('./python.js')
      const toolsDir = resolveToolsDir(config)
      const py = await resolvePython(config)
      const lines = ['## PPT 质检台 · 环境诊断', '']
      if (py.ok) {
        const i = py.interpreter
        lines.push('| 项 | 值 |', '|---|---|')
        lines.push(`| 解释器 | \`${i.exe}\` |`)
        lines.push(`| Python | ${i.python} |`)
        lines.push(`| python-pptx | ${i.pptx} |`)
        lines.push(`| Pillow | ${i.pillow} |`)
        lines.push(`| 脚本目录 | \`${toolsDir}\` |`)
      } else {
        lines.push('**结论：没有可用的 Python。**', '')
        lines.push('| 候选 | 失败原因 |', '|---|---|')
        for (const t of py.tried || []) lines.push(`| \`${t.candidate}\` | ${t.error.split('\n')[0].replace(/\|/g, '\\|')} |`)
        lines.push('', '修法：把带 python-pptx、Pillow 的解释器路径填进插件 config 的 `pythonPath`，或设 `DSH_PPTX_PYTHON`。')
      }

      const expected = [
        'ppt_audit.py', 'ppt_build.py', 'ppt_contrast.py', 'ppt_qc.py', 'ppt_retitle.py',
        'ppt_score.py', 'ppt_titles.py', 'ppt_variety.py', 'pptx_footer.py',
      ]
      const missing = toolsDir === null
        ? expected
        : expected.filter((f) => !existsSync(join(toolsDir, f)))
      if (toolsDir === null) {
        lines.push('', '**找不到脚本目录**：插件里既没有 vendor/tools，也没找到同仓库的 pptx_lint/tools。修法：在插件 config 里写 `toolsDir` 指向 `pptx_lint/tools`。')
      } else {
        lines.push('', missing.length === 0
          ? `脚本齐全：9/9（\`${toolsDir}\`）`
          : `**缺脚本 ${missing.length} 个**：${missing.join('、')}`)
      }
      return lines.join('\n')
    },
  })

  tools.push({
    name: 'pptx_audit',
    description:
      '审计 PPTX 的内容与素材：图片拉伸与分辨率、疑似纯色占位图、标题是否写成结论、单页字体种类、每页论点与结尾结构。返回逐页问题清单与检查项汇总，不改文件。',
    parameters: {
      type: 'object',
      properties: {
        file: FILE_PARAM,
        verbose: { type: 'boolean', description: '输出逐页明细，默认只给问题与汇总。' },
      },
      required: ['file'],
      additionalProperties: false,
    },
    output: { schema: { type: 'string' }, render: (_a, v) => [{ type: 'text', text: v }] },
    async execute(args, exec) {
      const file = requireFile(args.file)
      const argv = [file]
      if (args.verbose === true) argv.push('--verbose')
      const r = await callScript('ppt_audit.py', argv, config, exec.signal)
      if (typeof r === 'string') return r
      return compose({ title: 'PPTX 内容与素材审计', argv, result: r })
    },
  })

  tools.push({
    name: 'pptx_score',
    description:
      '给 PPTX 打 0–100 分，按 8 项可测量指标：字号级差、颜色数、单页字数、留白率、对比度、图文分布、对齐偏差、页脚层级。返回总分、每项实测值与判定，以及扣分原因。不改文件。',
    parameters: {
      type: 'object',
      properties: {
        file: FILE_PARAM,
        baseline: { type: 'string', description: '可选：基线 JSON 路径，用于和历史结果比较。' },
        verbose: { type: 'boolean', description: '输出逐页明细。' },
      },
      required: ['file'],
      additionalProperties: false,
    },
    output: { schema: { type: 'string' }, render: (_a, v) => [{ type: 'text', text: v }] },
    async execute(args, exec) {
      const file = requireFile(args.file)
      const argv = [file]
      if (typeof args.baseline === 'string' && args.baseline.trim()) argv.push('--json', resolve(args.baseline))
      if (args.verbose === true) argv.push('--verbose')
      const r = await callScript('ppt_score.py', argv, config, exec.signal)
      if (typeof r === 'string') return r
      return compose({ title: 'PPTX 版面评分', argv, result: r })
    },
  })

  tools.push({
    name: 'pptx_qc',
    description:
      '静态体检：文字是否溢出可用区域、图片是否被上层不透明形状遮挡、形状是否越出画布、是否残留模板占位文字。这是交付前的第一道闸，诊断项都带豁免规则以减少误报。不改文件。',
    parameters: {
      type: 'object',
      properties: { file: FILE_PARAM },
      required: ['file'],
      additionalProperties: false,
    },
    output: { schema: { type: 'string' }, render: (_a, v) => [{ type: 'text', text: v }] },
    async execute(args, exec) {
      const file = requireFile(args.file)
      const r = await callScript('ppt_qc.py', [file], config, exec.signal)
      if (typeof r === 'string') return r
      return compose({ title: 'PPTX 静态体检', argv: [file], result: r })
    },
  })

  tools.push({
    name: 'pptx_variety',
    description:
      '检查版面多样性：找出空洞页（内容稀薄却占一整页）、相邻两页结构雷同、章节页配图缺失。传 apply=true 时按建议重排并另存为 <原名>.fixed.pptx，原文件不动。',
    parameters: {
      type: 'object',
      properties: {
        file: FILE_PARAM,
        apply: { type: 'boolean', description: 'true 才真正重排并另存；默认只报告。' },
        keepSectionPhoto: { type: 'boolean', description: '重排时保留章节页原照片。' },
      },
      required: ['file'],
      additionalProperties: false,
    },
    output: { schema: { type: 'string' }, render: (_a, v) => [{ type: 'text', text: v }] },
    async execute(args, exec) {
      const file = requireFile(args.file)
      const out = deriveOutput(file, '.variety')
      const argv = [file]
      if (args.apply === true) argv.push('--apply', '-o', out)
      if (args.keepSectionPhoto === true) argv.push('--keep-section-photo')
      const r = await callScript('ppt_variety.py', argv, config, exec.signal)
      if (typeof r === 'string') return r
      const extra = args.apply === true ? [`已另存：\`${out}\`（原文件未改动）`] : ['本次为只读模式；要应用重排，传 `apply: true`。']
      return compose({ title: 'PPTX 版面多样性', argv, result: r, extra })
    },
  })

  tools.push({
    name: 'pptx_titles',
    description:
      '检查每页标题是否写成结论：把"研究背景""方案设计"这类栏目名挑出来，统计结论句占比，并给出改写建议。不改文件。',
    parameters: {
      type: 'object',
      properties: { file: FILE_PARAM },
      required: ['file'],
      additionalProperties: false,
    },
    output: { schema: { type: 'string' }, render: (_a, v) => [{ type: 'text', text: v }] },
    async execute(args, exec) {
      const file = requireFile(args.file)
      const r = await callScript('ppt_titles.py', [file], config, exec.signal)
      if (typeof r === 'string') return r
      return compose({ title: 'PPTX 标题结论性', argv: [file], result: r })
    },
  })

  tools.push({
    name: 'pptx_contrast',
    description:
      '计算文字与其正后方填充的 WCAG 对比度，找出低于阈值的页（默认 4.5:1）。背景是图片的页会标为"无法判定"，不算不合格。不改文件。',
    parameters: {
      type: 'object',
      properties: {
        file: FILE_PARAM,
        min: { type: 'number', description: '对比度下限，默认 4.5。' },
        pngDir: { type: 'string', description: '可选：已导出的逐页 PNG 目录，用于更精确的取色。' },
      },
      required: ['file'],
      additionalProperties: false,
    },
    output: { schema: { type: 'string' }, render: (_a, v) => [{ type: 'text', text: v }] },
    async execute(args, exec) {
      const file = requireFile(args.file)
      const argv = [file]
      if (Number.isFinite(args.min)) argv.push('--min', String(args.min))
      if (typeof args.pngDir === 'string' && args.pngDir.trim()) argv.push('--png-dir', resolve(args.pngDir))
      const r = await callScript('ppt_contrast.py', argv, config, exec.signal)
      if (typeof r === 'string') return r
      return compose({ title: 'PPTX 文字对比度', argv, result: r })
    },
  })

  tools.push({
    name: 'pptx_build',
    description:
      '按"电影感版式"规则生成可编辑 PPTX：一页一件事、全页 ≤60 字、最大字号 ≥36pt、图全出血、无卡片无投影、跨页同名对象可配平滑转场。传入 spec 文件路径或直接传 spec JSON；生成后自动跑一遍体检与评分并返回结论。不覆盖已存在的输出文件。',
    parameters: {
      type: 'object',
      properties: {
        spec: { type: 'string', description: 'spec JSON 文件路径（与 inline 二选一）。' },
        inline: { type: 'string', description: '直接给 spec 的 JSON 文本（与 spec 二选一）。' },
        out: { type: 'string', description: '可选：输出路径，默认与 spec 同名的 .pptx。' },
      },
      additionalProperties: false,
    },
    output: { schema: { type: 'string' }, render: (_a, v) => [{ type: 'text', text: v }] },
    async execute(args, exec) {
      const fs = await import('node:fs')
      let specPath = null
      let specText = null
      if (typeof args.spec === 'string' && args.spec.trim()) {
        specPath = resolve(args.spec)
        if (!existsSync(specPath)) throw new Error(`spec 不存在：${specPath}`)
        specText = fs.readFileSync(specPath, 'utf8')
      } else if (typeof args.inline === 'string' && args.inline.trim()) {
        specText = args.inline
      } else {
        throw new Error('spec 与 inline 必须给一个')
      }
      let parsed
      try {
        parsed = JSON.parse(specText)
      } catch (error) {
        throw new Error(`spec 不是合法 JSON：${error.message}`)
      }
      const pages = Array.isArray(parsed.pages) ? parsed.pages.length : 0
      if (pages === 0) throw new Error('spec.pages 为空')

      let tmpSpec = specPath
      if (specPath === null) {
        const dir = (config.workDir && String(config.workDir)) || process.env.TEMP || '.'
        tmpSpec = join(dir, `pptx-build-${Date.now()}.json`)
        fs.writeFileSync(tmpSpec, JSON.stringify(parsed, null, 2), 'utf8')
      }
      const out = typeof args.out === 'string' && args.out.trim()
        ? resolve(args.out)
        : tmpSpec.replace(/\.json$/i, '.pptx')
      if (existsSync(out)) throw new Error(`输出已存在，换一个 out：${out}`)

      const argv = [tmpSpec, '-o', out]
      const r = await callScript('ppt_build.py', argv, config, exec.signal)
      if (typeof r === 'string') return r

      const lines = [`## 已生成 ${out}`, `\`${r.command}\`　退出码 ${r.code}`, '']
      const body = clampBody(r.stdout || '')
      if (body) lines.push('```', body, '```', '')

      const qc = await runTool({ script: 'ppt_qc.py', args: [out], config, signal: exec.signal })
      const score = await runTool({ script: 'ppt_score.py', args: [out], config, signal: exec.signal })
      const qcOk = qc.ok && /未发现问题/.test(qc.stdout)
      const scoreValue = score.ok ? (score.stdout.match(/总分\s*([0-9.]+)/) || [])[1] : undefined
      lines.push('### 出厂自检', '')
      lines.push(`- 静态体检：${qc.ok ? (qcOk ? '通过' : '有问题，见下') : '未执行'}`)
      lines.push(`- 版面评分：${scoreValue ? `${scoreValue}/100` : '未执行'}`)
      if (qc.ok && !qcOk) {
        const findings = (qc.stdout.match(/^\s*[❌⚠].*$/gm) || []).slice(0, 8)
        if (findings.length) lines.push('', '```', findings.join('\n'), '```')
      }
      return lines.join('\n')
    },
  })

  tools.push({
    name: 'pptx_retitle',
    description:
      '按映射批量改写标题：给一份 JSON 或「原题→新题」的映射文件，把栏目式标题换成结论句，另存为 <原名>.retitled.pptx。默认不动原文件。',
    parameters: {
      type: 'object',
      properties: {
        file: FILE_PARAM,
        map: { type: 'string', description: '映射文件路径（JSON 或逐行「旧→新」）。', required: true },
        out: { type: 'string', description: '可选：输出路径，默认 <原名>.retitled.pptx。' },
      },
      required: ['file', 'map'],
      additionalProperties: false,
    },
    output: { schema: { type: 'string' }, render: (_a, v) => [{ type: 'text', text: v }] },
    async execute(args, exec) {
      const file = requireFile(args.file)
      const map = resolve(String(args.map))
      if (!existsSync(map)) throw new Error(`映射文件不存在：${map}`)
      const out = typeof args.out === 'string' && args.out.trim() ? resolve(args.out) : deriveOutput(file, '.retitled')
      const argv = [file, '--map', map, '-o', out]
      const r = await callScript('ppt_retitle.py', argv, config, exec.signal)
      if (typeof r === 'string') return r
      return compose({ title: 'PPTX 批量改标题', argv, result: r, extra: [`已另存：\`${out}\`（原文件未改动）`] })
    },
  })

  tools.push({
    name: 'pptx_footer',
    description:
      '补齐页脚：给缺页码或缺章节说明的页统一加上页脚层级，另存为 <原名>.footer.pptx。默认不动原文件。',
    parameters: {
      type: 'object',
      properties: {
        file: FILE_PARAM,
        out: { type: 'string', description: '可选：输出路径，默认 <原名>.footer.pptx。' },
      },
      required: ['file'],
      additionalProperties: false,
    },
    output: { schema: { type: 'string' }, render: (_a, v) => [{ type: 'text', text: v }] },
    async execute(args, exec) {
      const file = requireFile(args.file)
      const out = typeof args.out === 'string' && args.out.trim() ? resolve(args.out) : deriveOutput(file, '.footer')
      const argv = [file, '-o', out]
      const r = await callScript('pptx_footer.py', argv, config, exec.signal)
      if (typeof r === 'string') return r
      return compose({ title: 'PPTX 页脚补齐', argv, result: r, extra: [`已另存：\`${out}\`（原文件未改动）`] })
    },
  })

  return tools
}
