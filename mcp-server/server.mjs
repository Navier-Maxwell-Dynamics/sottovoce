#!/usr/bin/env node
/**
 * PPT 质检台 MCP 服务器（stdio + HTTP 两种传输）。
 *
 * stdio：node mcp-server/server.mjs        → Claude Desktop / Cursor / 任何 stdio MCP 客户端
 * HTTP ：node mcp-server/server.mjs --http → POST /mcp 收 JSON-RPC，供 ChatGPT 连接器 / 远程 MCP
 *
 * 环境变量：
 *   PPTX_PYTHON   Python 解释器（需装 python-pptx 与 Pillow）
 *   PPTX_TOOLS    脚本目录，默认仓库内 pptx_lint/tools
 *   PPTX_MCP_PORT HTTP 模式端口，默认 8790
 */
import { createInterface } from 'node:readline'
import { createServer } from 'node:http'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

import { createTools } from '../dsh-plugin/lib/tools.js'

const here = dirname(fileURLToPath(import.meta.url))
const repo = resolve(here, '..')

const config = {
  pythonPath: process.env.PPTX_PYTHON || undefined,
  toolsDir: process.env.PPTX_TOOLS || resolve(repo, 'pptx_lint', 'tools'),
}

const tools = createTools(config)
const byName = new Map(tools.map((tool) => [tool.name, tool]))

async function handle(message) {
  const { id, method, params } = message
  if (method === 'initialize') {
    return {
      protocolVersion: '2024-11-05',
      capabilities: { tools: { listChanged: false } },
      serverInfo: { name: 'pptx-lint', version: '0.1.0' },
    }
  }
  if (method === 'notifications/initialized' || method === 'initialized') return null
  if (method === 'ping') return {}
  if (method === 'tools/list') {
    return {
      tools: tools.map((tool) => ({
        name: tool.name,
        description: tool.description,
        inputSchema: tool.parameters ?? { type: 'object', properties: {} },
      })),
    }
  }
  if (method === 'tools/call') {
    const tool = byName.get(params?.name)
    if (!tool) throw new Error(`未知工具：${params?.name}`)
    const controller = new AbortController()
    const value = await tool.execute(params?.arguments ?? {}, { signal: controller.signal })
    const text = typeof value === 'string' ? value : JSON.stringify(value ?? '')
    return { content: [{ type: 'text', text }] }
  }
  const error = new Error(`不支持的方法：${method}`)
  error.code = -32601
  throw error
}

function startStdio() {
  const rl = createInterface({ input: process.stdin })
  rl.on('line', async (line) => {
    const text = line.trim()
    if (!text) return
    let message
    try {
      message = JSON.parse(text)
    } catch {
      process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: null, error: { code: -32700, message: '非法 JSON' } }) + '\n')
      return
    }
    try {
      const result = await handle(message)
      if (result === null) return
      process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: message.id, result }) + '\n')
    } catch (error) {
      const body = error?.code === -32601
        ? { jsonrpc: '2.0', id: message.id, error: { code: -32601, message: error.message } }
        : { jsonrpc: '2.0', id: message.id, result: { content: [{ type: 'text', text: `执行失败：${error?.message ?? error}` }], isError: true } }
      process.stdout.write(JSON.stringify(body) + '\n')
    }
  })
  process.stderr.write(`pptx-lint MCP（stdio）已启动，${tools.length} 个工具\n`)
}

function startHttp() {
  const port = Number(process.env.PPTX_MCP_PORT || 8790)
  const server = createServer(async (req, res) => {
    if (req.method === 'GET' && req.url === '/health') {
      res.writeHead(200, { 'content-type': 'application/json' })
      res.end(JSON.stringify({ ok: true, tools: tools.length }))
      return
    }
    if (req.method !== 'POST' || req.url !== '/mcp') {
      res.writeHead(404).end()
      return
    }
    let raw = ''
    for await (const chunk of req) raw += chunk
    let message
    try {
      message = JSON.parse(raw)
    } catch {
      res.writeHead(400, { 'content-type': 'application/json' })
      res.end(JSON.stringify({ jsonrpc: '2.0', id: null, error: { code: -32700, message: '非法 JSON' } }))
      return
    }
    const batch = Array.isArray(message) ? message : [message]
    const out = []
    for (const item of batch) {
      try {
        const result = await handle(item)
        if (result === null) continue
        out.push({ jsonrpc: '2.0', id: item.id, result })
      } catch (error) {
        out.push(error?.code === -32601
          ? { jsonrpc: '2.0', id: item.id, error: { code: -32601, message: error.message } }
          : { jsonrpc: '2.0', id: item.id, result: { content: [{ type: 'text', text: `执行失败：${error?.message ?? error}` }], isError: true } })
      }
    }
    res.writeHead(200, { 'content-type': 'application/json' })
    res.end(JSON.stringify(Array.isArray(message) ? out : out[0] ?? {}))
  })
  server.listen(port, () => {
    process.stderr.write(`pptx-lint MCP（HTTP）监听 http://127.0.0.1:${port}/mcp ，${tools.length} 个工具\n`)
  })
}

if (process.argv.includes('--http')) startHttp()
else startStdio()
