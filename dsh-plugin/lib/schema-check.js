/**
 * 工具参数 schema 自检。
 *
 * 为什么需要：工具的 `parameters` 会原样发给模型上游，属于对外契约。
 * 属性里写 `required: true`（JSON Schema 里 required 只能出现在对象层，
 * 且必须是字符串数组）会让严格校验的上游把整轮请求判为非法：
 *   Invalid schema for function 'pptx_audit': at 'properties/file/required':
 *   true is not of type 'array'
 * 而宽容的网关不会报错，本地"能调用"就发现不了，所以必须机器校验。
 *
 * 只依赖标准库，不连网、不跑 Python，可以在 CI 里直接跑。
 */

/** draft-07 里允许出现在 schema 对象上的关键字（子集，够覆盖工具参数）。 */
const ALLOWED_KEYWORDS = new Set([
  '$ref', '$defs', 'definitions',
  'type', 'description', 'title', 'default', 'examples', 'deprecated',
  'properties', 'required', 'additionalProperties', 'propertyNames',
  'minProperties', 'maxProperties',
  'items', 'minItems', 'maxItems', 'uniqueItems', 'contains',
  'enum', 'const', 'oneOf', 'anyOf', 'allOf', 'not',
  'if', 'then', 'else',
  'format', 'pattern', 'minLength', 'maxLength',
  'minimum', 'maximum', 'exclusiveMinimum', 'exclusiveMaximum', 'multipleOf',
])

const TYPES = new Set(['object', 'array', 'string', 'number', 'integer', 'boolean', 'null'])

function isPlainObject(value) {
  return value !== null && typeof value === 'object' && !Array.isArray(value)
}

function preview(value) {
  const text = JSON.stringify(value)
  if (typeof text !== 'string') return String(value)
  return text.length > 80 ? `${text.slice(0, 80)}…` : text
}

function walk(node, path, problems) {
  if (!isPlainObject(node)) {
    problems.push(`${path}: 必须是对象，实际 ${preview(node)}`)
    return
  }

  for (const [key, value] of Object.entries(node)) {
    const here = `${path}/${key}`

    if (!ALLOWED_KEYWORDS.has(key)) {
      problems.push(`${here}: 不是合法的 schema 关键字（值 ${preview(value)}）`)
      continue
    }

    if (key === 'type' && !TYPES.has(value)) {
      problems.push(`${here}: 非法类型 ${preview(value)}`)
    }

    if (key === 'required') {
      if (!Array.isArray(value) || value.some((item) => typeof item !== 'string')) {
        problems.push(`${here}: 必须是字符串数组，实际 ${preview(value)}`)
        continue
      }
      if (isPlainObject(node.properties)) {
        for (const name of value) {
          if (!(name in node.properties)) problems.push(`${here}: 声明了 ${name}，但 properties 里没有这个属性`)
        }
      }
      continue
    }

    if (key === 'properties') {
      if (!isPlainObject(value)) {
        problems.push(`${here}: 必须是对象，实际 ${preview(value)}`)
        continue
      }
      for (const [name, sub] of Object.entries(value)) walk(sub, `${here}/${name}`, problems)
      continue
    }

    if (key === 'items' || key === 'contains' || key === 'not' || key === 'if' || key === 'then' || key === 'else') {
      if (Array.isArray(value)) value.forEach((sub, index) => walk(sub, `${here}/${index}`, problems))
      else walk(value, here, problems)
      continue
    }

    if (key === 'oneOf' || key === 'anyOf' || key === 'allOf') {
      if (!Array.isArray(value)) {
        problems.push(`${here}: 必须是数组，实际 ${preview(value)}`)
        continue
      }
      value.forEach((sub, index) => walk(sub, `${here}/${index}`, problems))
      continue
    }

    if (key === 'additionalProperties' || key === 'propertyNames') {
      if (key === 'additionalProperties' && typeof value === 'boolean') continue
      walk(value, here, problems)
      continue
    }

    if (key === '$defs' || key === 'definitions') {
      if (!isPlainObject(value)) {
        problems.push(`${here}: 必须是对象，实际 ${preview(value)}`)
        continue
      }
      for (const [name, sub] of Object.entries(value)) walk(sub, `${here}/${name}`, problems)
    }
  }
}

/**
 * 检查一个工具定义。
 * @param {object} tool createTools() 产出的工具定义。
 * @returns {string[]} 问题清单；空数组表示合法。
 */
export function collectToolProblems(tool) {
  const problems = []
  const name = typeof tool?.name === 'string' && tool.name ? tool.name : '(未命名工具)'

  if (typeof tool?.name !== 'string' || !tool.name) problems.push('工具缺少 name')
  if (typeof tool?.description !== 'string' || !tool.description.trim()) problems.push(`tool:${name}: 缺少 description`)

  const parameters = tool?.parameters
  if (!isPlainObject(parameters)) {
    problems.push(`tool:${name}: 缺少 parameters 对象`)
    return problems
  }
  if (parameters.type !== 'object') {
    problems.push(`tool:${name}: parameters.type 必须是 object，实际 ${preview(parameters.type)}`)
  }
  if (!isPlainObject(parameters.properties)) {
    problems.push(`tool:${name}: parameters.properties 必须是对象`)
  }

  walk(parameters, `tool:${name}`, problems)
  return problems
}

/**
 * 检查整组工具，返回展平的问题清单。
 * @param {Array<object>} tools
 * @returns {string[]}
 */
export function collectAllProblems(tools) {
  const problems = []
  const seen = new Set()
  for (const tool of tools) {
    if (tool?.name) {
      if (seen.has(tool.name)) problems.push(`工具名重复：${tool.name}`)
      seen.add(tool.name)
    }
    problems.push(...collectToolProblems(tool))
  }
  return problems
}
