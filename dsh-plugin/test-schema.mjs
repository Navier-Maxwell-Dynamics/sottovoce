/**
 * 工具 schema 契约测试：不依赖 Python、不需要 pptx 样本，改完 lib/tools.js 就能跑。
 *
 * 用法：node test-schema.mjs
 * 退出码：0 通过；1 有问题（会逐条列出 工具名/路径/原因）。
 */
import { createTools } from './lib/tools.js'
import { collectAllProblems } from './lib/schema-check.js'

const tools = createTools({ timeoutMs: 180000 })
const names = tools.map((tool) => tool.name).join(', ')
const problems = collectAllProblems(tools)

console.log(`检查 ${tools.length} 个工具的参数 schema：${names}`)

if (problems.length === 0) {
  console.log('✓ 全部合法')
  process.exit(0)
}

console.error(`✗ 发现 ${problems.length} 处问题：`)
for (const problem of problems) console.error(`  - ${problem}`)
console.error('')
console.error('修法：属性级不要写 required: true；必填只在对象层写 required: ["字段名"]。')
process.exit(1)
