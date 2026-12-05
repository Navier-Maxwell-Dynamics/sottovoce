/**
 * 写回类工具的冒烟测试：footer 与 retitle 各跑一次，产物落在临时目录，源文件必须保持不改。
 */
import { createHash } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { createTools } from './lib/tools.js'

const deck = process.argv[2] || 'D:\\sea\\Documents\\deepseek\\作业\\临港次元港\\临港次元港_创业计划书_v4.pptx'
const outDir = process.argv[3] || 'D:\\sea\\Documents\\deepseek\\_tmp\\pptxlint-write-test'

mkdirSync(outDir, { recursive: true })

const hash = (p) => createHash('sha256').update(readFileSync(p)).digest('hex').slice(0, 16)
const before = hash(deck)

const tools = createTools()
const get = (name) => tools.find((t) => t.name === name)
const exec = { signal: new AbortController().signal }

const mapPath = join(outDir, 'map.json')
writeFileSync(mapPath, JSON.stringify({ 机会与规模: '十万人身边，最近的一场在七十公里外' }), 'utf8')

let failed = 0

const footerOut = join(outDir, 'footer.pptx')
try {
  const v = await get('pptx_footer').execute({ file: deck, out: footerOut }, exec)
  const ok = existsSync(footerOut) && v.includes(footerOut)
  console.log(`${ok ? '✓' : '✗'} pptx_footer → ${footerOut}`)
  if (!ok) failed++
} catch (error) {
  console.log(`✗ pptx_footer 抛错：${error.message}`)
  failed++
}

const retitleOut = join(outDir, 'retitled.pptx')
try {
  const v = await get('pptx_retitle').execute({ file: deck, map: mapPath, out: retitleOut }, exec)
  const ok = existsSync(retitleOut)
  console.log(`${ok ? '✓' : '✗'} pptx_retitle → ${retitleOut}`)
  if (!ok) failed++
} catch (error) {
  console.log(`✗ pptx_retitle 抛错：${error.message}`)
  failed++
}

const after = hash(deck)
if (before === after) {
  console.log('✓ 源文件哈希未变')
} else {
  console.log(`✗ 源文件被改动：${before} → ${after}`)
  failed++
}

console.log(failed === 0 ? '写回测试全部通过' : `${failed} 项失败`)
process.exit(failed === 0 ? 0 : 1)
