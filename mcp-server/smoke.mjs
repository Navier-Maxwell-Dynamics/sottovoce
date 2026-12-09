// 冒烟测试：把三条请求喂给 MCP 服务器，检查返回结构。
import { spawn } from 'node:child_process'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const here = dirname(fileURLToPath(import.meta.url))
const server = resolve(here, 'server.mjs')
const demo = resolve(here, '..', 'examples', 'dsh-build-demo.json')

const requests = [
  { jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2024-11-05' } },
  { jsonrpc: '2.0', id: 2, method: 'tools/list' },
  { jsonrpc: '2.0', id: 3, method: 'tools/call', params: { name: 'pptx_doctor', arguments: {} } },
]

const child = spawn(process.execPath, [server], { stdio: ['pipe', 'pipe', 'inherit'] })
let buffer = ''
const seen = new Map()

child.stdout.on('data', (chunk) => {
  buffer += chunk.toString('utf8')
  let index
  while ((index = buffer.indexOf('\n')) >= 0) {
    const line = buffer.slice(0, index).trim()
    buffer = buffer.slice(index + 1)
    if (!line) continue
    const message = JSON.parse(line)
    seen.set(message.id, message)
    if (seen.size === requests.length) {
      const list = seen.get(2)
      const doctor = seen.get(3)
      console.log('initialize :', seen.get(1)?.result?.serverInfo?.name)
      console.log('tools/list :', list?.result?.tools?.length, '个工具')
      console.log('   ', list?.result?.tools?.map((t) => t.name).join(', '))
      console.log('doctor     :', (doctor?.result?.content?.[0]?.text ?? '').split('\n')[1] ?? doctor?.result)
      child.kill()
      process.exit(0)
    }
  }
})

child.stdin.write(requests.map((r) => JSON.stringify(r)).join('\n') + '\n')
setTimeout(() => {
  console.log('超时：收到', [...seen.keys()])
  child.kill()
  process.exit(1)
}, 60000)
