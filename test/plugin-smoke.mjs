/**
 * Contract smoke test: apply() with a stub context.
 * Verifies the plugin registers exactly five tool definitions with valid
 * ToolSchema fields and one prompt section, without touching a live Host.
 */
import { apply, name, inject } from '../lib/index.js'

const registered = []
const sections = []
const effects = []
const ctx = {
  effect(fn, label) {
    const disposer = fn()
    effects.push({ label, disposer })
    return disposer
  },
  tools: {
    register(definition) {
      registered.push(definition)
      return () => {}
    },
  },
  systemPrompt: {
    section(section) {
      sections.push(section)
      return () => {}
    },
  },
}

apply(ctx)

console.log('name:', name)
console.log('inject:', inject)
console.log('effects:', effects.map((effect) => effect.label))
for (const tool of registered) {
  const problems = []
  if (typeof tool.name !== 'string' || !/^[a-z][a-z0-9_]*$/.test(tool.name)) problems.push('bad name')
  if (typeof tool.description !== 'string' || tool.description.length < 20) problems.push('bad description')
  if (!tool.parameters || tool.parameters.type !== 'object' || !tool.parameters.properties) problems.push('bad parameters')
  if (!tool.output || !tool.output.schema || typeof tool.output.render !== 'function') problems.push('bad output')
  if (typeof tool.execute !== 'function') problems.push('bad execute')
  console.log('tool', tool.name, problems.length ? 'PROBLEMS: ' + problems.join(', ') : 'ok',
    'required:', tool.parameters.required)
}
for (const section of sections) {
  console.log('section', section.name, 'order', section.order, 'chars', String(section.text).length)
  if (String(section.text).length < 200) console.log('  WARN: instruction text too short')
}
if (registered.length !== 5 || sections.length !== 1) {
  console.log('RESULT: FAIL')
  process.exit(1)
}
console.log('RESULT: OK')
