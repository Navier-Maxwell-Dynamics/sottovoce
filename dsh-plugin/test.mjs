/**
 * 本地冒烟测试：不经 DSH，直接跑每个工具的 execute，验证调用契约与输出。
 *
 * 用法：node test.mjs [deck.pptx]
 * 退出码：全部通过 0，否则 1。
 */
import { existsSync } from 'node:fs'
import { createTools } from './lib/tools.js'
import { collectAllProblems } from './lib/schema-check.js'

const tools = createTools({ timeoutMs: 180000 })
let failed = 0

// 先验 schema：参数定义会原样发给上游，非法关键字会让整轮请求被拒。
const schemaProblems = collectAllProblems(tools)
if (schemaProblems.length === 0) {
  console.log(`✓ 工具 schema 合法（${tools.length} 个）`)
} else {
  for (const problem of schemaProblems) console.log(`✗ schema ${problem}`)
  failed += schemaProblems.length
}

const deck = process.argv[2] || 'D:\\sea\\Documents\\deepseek\\作业\\临港次元港\\临港次元港_创业计划书_v4.pptx'
if (!existsSync(deck)) {
  console.error('找不到测试用 pptx：', deck)
  process.exit(failed > 0 ? 1 : 2)
}

const byName = new Map(tools.map((t) => [t.name, t]))

const cases = [
  ['pptx_doctor', {}],
  ['pptx_qc', { file: deck }],
  ['pptx_score', { file: deck }],
  ['pptx_audit', { file: deck }],
  ['pptx_titles', { file: deck }],
  ['pptx_contrast', { file: deck }],
  ['pptx_variety', { file: deck }],
]

for (const [name, args] of cases) {
  const tool = byName.get(name)
  if (!tool) {
    console.log(`✗ ${name} 未注册`)
    failed++
    continue
  }
  const exec = { signal: new AbortController().signal }
  try {
    const value = await tool.execute(args, exec)
    if (typeof value !== 'string' || value.trim().length === 0) {
      console.log(`✗ ${name} 返回空`)
      failed++
      continue
    }
    const first = value.split('\n').slice(0, 2).join(' / ')
    const bad = /无法运行|找不到 Python|spawn-failed|missing-script/.test(value)
    console.log(`${bad ? '✗' : '✓'} ${name}  ${value.length} 字  ${first}`)
    if (bad) failed++
  } catch (error) {
    console.log(`✗ ${name} 抛错：${error.message}`)
    failed++
  }
}

// 边界：不存在的文件必须报错而不是静默通过
try {
  await byName.get('pptx_qc').execute({ file: 'D:\\nope\\missing.pptx' }, { signal: new AbortController().signal })
  console.log('✗ 缺文件时应报错，实际通过')
  failed++
} catch {
  console.log('✓ 缺文件时报错')
}


// 生成器：用仓库自带示例 spec 造一份，再验证落盘、可体检、可评分
const specPath = 'D:\\sea\\Documents\\deepseek\\_repo\\pptx-lint\\examples\\dsh-build-demo.json'
const outPath = 'D:\\sea\\Documents\\deepseek\\_tmp\\pptxlint-build-test\\built.pptx'
try {
  const fs = await import('node:fs')
  fs.mkdirSync('D:\\sea\\Documents\\deepseek\\_tmp\\pptxlint-build-test', { recursive: true })
  if (fs.existsSync(outPath)) fs.rmSync(outPath)
  const value = await byName.get('pptx_build').execute({ spec: specPath, out: outPath }, { signal: new AbortController().signal })
  const okFile = fs.existsSync(outPath)
  const okCheck = /静态体检：通过/.test(value) && /版面评分：\d/.test(value)
  console.log(`${okFile && okCheck ? '✓' : '✗'} pptx_build  ${okFile ? fs.statSync(outPath).size + ' 字节' : '未落盘'}  ${value.split('\n')[0]}`)
  if (!(okFile && okCheck)) {
    failed++
    console.log(value.split('\n').slice(0, 12).join('\n'))
  }
} catch (error) {
  console.log(`✗ pptx_build 抛错：${error.message}`)
  failed++
}

console.log('---')
console.log(failed === 0 ? '全部通过' : `${failed} 项失败`)
process.exit(failed === 0 ? 0 : 1)
