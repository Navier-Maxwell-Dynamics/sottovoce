/**
 * Python 环境解析与子进程执行。
 *
 * 脚本目录解析顺序（决定它既能在仓库里跑、也能在安装副本里跑）：
 *   1. 插件 config 的 `toolsDir`
 *   2. `<插件目录>/vendor/tools`（内置副本）
 *   3. `<插件目录>/../pptx_lint/tools`（仓库内直接引用，不复制脚本）
 *   4. `<插件目录>/../../pptx_lint/tools`
 *
 * 解释器解析顺序：config → 环境变量 → 已知的 ComfyUI 虚拟环境 → PATH。
 * 每个候选都要通过一次 `import sys, pptx, PIL` 冒烟检查才算可用。
 */
import { execFile } from 'node:child_process'
import { existsSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'

const run = promisify(execFile)

const here = dirname(fileURLToPath(import.meta.url))
const pluginDir = resolve(here, '..')

const KNOWN_PYTHONS = [
  'D:\\Comfy-Desktop\\ComfyUI-Installs\\ComfyUI\\ComfyUI\\.venv\\Scripts\\python.exe',
]

const CANDIDATES = ['python', 'python3', 'py']

let cachedPython = null
let cachedToolsDir = null

/** 定位脚本目录；找不到时返回 null，由调用方给出可执行的诊断。 */
export function resolveToolsDir(config = {}) {
  if (cachedToolsDir) return cachedToolsDir
  const candidates = [
    config.toolsDir,
    join(pluginDir, 'vendor', 'tools'),
    join(pluginDir, '..', 'pptx_lint', 'tools'),
    join(pluginDir, '..', '..', 'pptx_lint', 'tools'),
  ].filter((p) => typeof p === 'string' && p.trim().length > 0)
  for (const candidate of candidates) {
    const abs = resolve(candidate)
    if (existsSync(join(abs, 'ppt_qc.py'))) {
      cachedToolsDir = abs
      return abs
    }
  }
  return null
}

async function probe(exe, args = [], env = process.env, timeoutMs = 20000) {
  const { stdout } = await run(
    exe,
    [...args, '-c', 'import sys, pptx, PIL; print(sys.version.split()[0], pptx.__version__, PIL.__version__)'],
    { timeout: timeoutMs, env, windowsHide: true, maxBuffer: 1024 * 1024 },
  )
  const [python, pptx, pillow] = stdout.trim().split(/\s+/)
  return { exe, prefix: args, python, pptx, pillow }
}

/**
 * 解析可用的 Python 解释器。
 * @param {{pythonPath?: string}} config 插件配置。
 * @returns {Promise<{ok: true, interpreter: object} | {ok: false, tried: Array<{candidate: string, error: string}>}>}
 */
export async function resolvePython(config = {}) {
  if (cachedPython) return { ok: true, interpreter: cachedPython }

  const tried = []
  const preferred = [config.pythonPath, process.env.DSH_PPTX_PYTHON, ...KNOWN_PYTHONS]
    .filter((v) => typeof v === 'string' && v.trim().length > 0)

  for (const candidate of preferred) {
    if (!existsSync(candidate)) {
      tried.push({ candidate, error: '路径不存在' })
      continue
    }
    try {
      cachedPython = await probe(candidate)
      return { ok: true, interpreter: cachedPython }
    } catch (error) {
      tried.push({ candidate, error: String(error?.stderr || error?.message || error).slice(0, 400) })
    }
  }

  for (const candidate of CANDIDATES) {
    const args = candidate === 'py' ? ['-3'] : []
    const label = [candidate, ...args].join(' ')
    try {
      cachedPython = await probe(candidate, args)
      return { ok: true, interpreter: cachedPython }
    } catch (error) {
      tried.push({ candidate: label, error: String(error?.stderr || error?.message || error).slice(0, 400) })
    }
  }

  return { ok: false, tried }
}

/** 清空缓存，供配置变更后重试。 */
export function resetCache() {
  cachedPython = null
  cachedToolsDir = null
}

/**
 * 运行脚本目录下的一个检查脚本。
 * Python 检查脚本用非零退出码表达"发现问题"，所以有输出即视为执行成功。
 * @returns {Promise<{ok: true, code: number, stdout: string, stderr: string, command: string} | {ok: false, reason: string, tried?: unknown}>}
 */
export async function runTool({ script, args = [], config = {}, signal }) {
  const toolsDir = resolveToolsDir(config)
  if (toolsDir === null) {
    return { ok: false, reason: 'no-tools-dir' }
  }
  const scriptPath = join(toolsDir, script)
  if (!existsSync(scriptPath)) {
    return { ok: false, reason: `missing-script:${script}` }
  }

  const resolved = await resolvePython(config)
  if (!resolved.ok) {
    return { ok: false, reason: 'no-python', tried: resolved.tried }
  }
  const { interpreter } = resolved
  const argv = [...interpreter.prefix, '-X', 'utf8', scriptPath, ...args]
  const command = [interpreter.exe, ...argv].map((a) => (/\s/.test(a) ? `"${a}"` : a)).join(' ')
  const timeout = Number.isFinite(config.timeoutMs) ? config.timeoutMs : 120000

  try {
    const { stdout, stderr } = await run(interpreter.exe, argv, {
      timeout,
      signal,
      windowsHide: true,
      maxBuffer: 16 * 1024 * 1024,
      env: { ...process.env, PYTHONIOENCODING: 'utf-8', PYTHONUTF8: '1' },
    })
    return { ok: true, code: 0, stdout, stderr, command }
  } catch (error) {
    if (signal?.aborted) throw error
    const stdout = typeof error?.stdout === 'string' ? error.stdout : ''
    const stderr = typeof error?.stderr === 'string' ? error.stderr : ''
    if (stdout.trim().length > 0 || stderr.trim().length > 0) {
      const code = typeof error?.code === 'number' ? error.code : 1
      return { ok: true, code, stdout, stderr, command }
    }
    return { ok: false, reason: `spawn-failed:${String(error?.message || error).slice(0, 400)}` }
  }
}

export { pluginDir }
