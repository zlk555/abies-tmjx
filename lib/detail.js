/**
 * Single-question deep dive.
 *
 * The booklet answers every question at booklet pace: one 【解析】 paragraph.
 * Sometimes one problem deserves a page of its own — the full reasoning, the
 * step-by-step solution, where students usually slip, and a variant to try.
 * This module lays those pieces out; the model supplies the content.
 */
import { optionLines, runsFromText, figureLines } from './analysis.js'

function linesOf(value) {
  return String(value || '')
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean)
}

function listOf(value) {
  if (Array.isArray(value)) return value.map((item) => String(item).trim()).filter(Boolean)
  return String(value || '')
    .split(/[；;\n]/)
    .map((item) => item.trim())
    .filter(Boolean)
}

function bulletsOrEmpty(blocks, items, emptyText, media) {
  if (items.length) {
    for (const item of items) {
      blocks.push({ kind: 'bullet', runs: [{ text: '· ' }, ...runsFromText(item, { media })] })
    }
  } else {
    blocks.push({ kind: 'para', text: emptyText })
  }
}

function paraRuns(text, media) {
  return { kind: 'para', runs: runsFromText(text, { media }) }
}

/**
 * @param {object} input
 * @param {number} input.no
 * @param {string} input.stem
 * @param {Array<{label:string, text:string}>} [input.options]
 * @param {string} [input.answer]
 * @param {string} [input.approach]   审题与思路（可多段，换行分隔）
 * @param {string} [input.solution]   详细解答（可分步，换行分隔）
 * @param {Array|string} [input.knowledge]
 * @param {Array|string} [input.mistakes]
 * @param {Array<{stem:string, options?:Array, answer?:string, analysis?:string}>} [input.variants]
 * @param {Array<{name:string, caption?:string}>} [input.figures]
 * @param {string} [input.summary]    方法小结
 * @param {string} [input.sourceName]
 * @param {string} [input.title]
 * @param {string[]} [input.warnings]
 * @param {Map} [input.media]
 */
export function buildDetailBlocks({
  no,
  stem,
  options = [],
  answer = '',
  approach = '',
  solution = '',
  knowledge = [],
  mistakes = [],
  variants = [],
  figures = [],
  summary = '',
  sourceName = '',
  title,
  warnings = [],
  media = new Map(),
}) {
  const heading = title || '第' + no + '题详解'
  const blocks = [
    { kind: 'title', text: heading },
    { kind: 'subtitle', text: sourceName ? '题目精讲 · 出自《' + sourceName + '》' : '题目精讲' },
    { kind: 'heading', text: '一、题目' },
    { kind: 'para', runs: [{ text: no + '．' }, ...runsFromText(stem, { media })] },
    ...optionLines(options, '', media),
    ...figureLines(figures),
  ]

  blocks.push({ kind: 'heading', text: '二、审题与思路' })
  const approachLines = linesOf(approach)
  if (approachLines.length) {
    for (const line of approachLines) blocks.push(paraRuns(line, media))
  } else {
    blocks.push({ kind: 'para', text: '（略）' })
  }

  blocks.push({ kind: 'heading', text: '三、详细解答' })
  const solutionLines = linesOf(solution)
  if (solutionLines.length) {
    for (const line of solutionLines) blocks.push(paraRuns(line, media))
  } else {
    blocks.push({ kind: 'para', text: '（略）' })
  }

  blocks.push({ kind: 'heading', text: '四、参考答案' })
  blocks.push({
    kind: 'para',
    runs: [{ text: '【答案】', bold: true }, ...runsFromText(answer || '（待补）', { media })],
  })

  blocks.push({ kind: 'heading', text: '五、知识点' })
  bulletsOrEmpty(blocks, listOf(knowledge), '（本题未单独标注知识点）', media)

  blocks.push({ kind: 'heading', text: '六、易错点' })
  bulletsOrEmpty(blocks, listOf(mistakes), '（本题无典型易错点）', media)

  const variantList = Array.isArray(variants) ? variants.filter((item) => item && String(item.stem || '').trim()) : []
  if (variantList.length) {
    blocks.push({ kind: 'heading', text: '七、变式训练' })
    variantList.forEach((variant, index) => {
      const variantOptions = Array.isArray(variant.options)
        ? variant.options
            .filter((option) => option && typeof option === 'object')
            .map((option) => ({ label: String(option.label || '').trim(), text: String(option.text || '').trim() }))
            .filter((option) => option.label)
        : []
      blocks.push({ kind: 'para', runs: [{ text: '变式' + (index + 1) + '．' }, ...runsFromText(String(variant.stem).trim(), { media })] })
      blocks.push(...optionLines(variantOptions, '', media))
      if (variant.answer) {
        blocks.push({ kind: 'para', runs: [{ text: '【答案】', bold: true }, ...runsFromText(String(variant.answer), { media })] })
      }
      if (variant.analysis) {
        blocks.push({ kind: 'para', runs: [{ text: '【解析】', bold: true }, ...runsFromText(String(variant.analysis), { media })] })
      }
    })
  }

  if (String(summary || '').trim()) {
    blocks.push({ kind: 'heading', text: variantList.length ? '八、方法小结' : '七、方法小结' })
    for (const line of linesOf(summary)) blocks.push(paraRuns(line, media))
  }

  if (warnings.length) {
    blocks.push({ kind: 'heading', text: '生成提示' })
    for (const warning of warnings) blocks.push({ kind: 'para', text: '· ' + warning })
  }

  return { title: heading, blocks, stats: { variants: variantList.length } }
}
