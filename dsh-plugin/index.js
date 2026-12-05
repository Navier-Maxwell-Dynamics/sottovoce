/**
 * PPT 质检台（Host 半）：把 vendored 的 Python 检查脚本注册为 9 个 DSH 工具。
 *
 * 设计要点
 * - 只注册工具，不写 systemPrompt：工具按需调用，不占常驻上下文。
 * - 只读工具绝不动源文件；写回工具一律另存，原文件保持只读。
 * - 解释器探测失败时返回可执行的诊断，而不是抛栈。
 */
import { createTools } from './lib/tools.js'
import { resetCache } from './lib/python.js'

export const name = 'pptx-lint'
export const inject = ['tools']

/**
 * 注册全部工具。
 * @param {import('@deepseek-ai/cordis').Context} ctx 插件上下文。
 * @param {object} config 来自 cordis.patch.yml 的 config：pythonPath、timeoutMs。
 */
export function apply(ctx, config = {}) {
  resetCache()
  const settings = {
    pythonPath: typeof config?.pythonPath === 'string' ? config.pythonPath : undefined,
    timeoutMs: Number.isFinite(config?.timeoutMs) ? config.timeoutMs : undefined,
  }
  for (const definition of createTools(settings)) {
    ctx.effect(() => ctx.tools.register(definition))
  }
}
