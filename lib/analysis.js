/**
 * Analysis booklet assembly.
 *
 * Merges the original questions (parsed from the source sheet) with the
 * analysis the model produced (answer, explanation, knowledge points, common
 * mistakes) into ordered layout blocks: answer table → per-question blocks →
 * knowledge summary → mistake summary.
 *
 * Scanned sheets have no parsed text, so an answer may carry its own `stem` and
 * `options`; those win over whatever the parser found, which also lets the agent
 * hand in a corrected transcription of a misread question.
 */

const LABEL = '【答案】'
const EXPLAIN_LABEL = '【解析】'
const KNOWLEDGE_LABEL = '【知识点】'
const MISTAKE_LABEL = '【易错点】'

import { splitMathText } from './omml-write.js'

function asText(value) {
  if (value === undefined || value === null) return ''
  if (Array.isArray(value)) return value.map((item) => String(item).trim()).filter(Boolean).join('；')
  return String(value).trim()
}

function asList(value) {
  if (value === undefined || value === null) return []
  if (Array.isArray(value)) return value.map((item) => String(item).trim()).filter(Boolean)
  return String(value)
    .split(/[；;\n]/)
    .map((item) => item.trim())
    .filter(Boolean)
}

function plainMath(expr) {
  let s = expr
  for (let i = 0; i < 4; i++) {
    s = s.replace(/\\frac\{([^{}]*)\}\{([^{}]*)\}/g, '($1)/($2)')
    s = s.replace(/\\sqrt\{([^{}]*)\}/g, '√($1)')
    s = s.replace(/\\operatorname\{([^{}]*)\}/g, '$1')
    s = s.replace(/\^\{([^{}]*)\}/g, '^($1)')
    s = s.replace(/_\{([^{}]*)\}/g, '_($1)')
  }
  s = s.replace(/\\left|\\right/g, '').replace(/\\middle\|/g, '|')
  s = s.replace(/\\sum/g, '∑').replace(/\\prod/g, '∏').replace(/\\int/g, '∫')
  s = s.replace(/\\[a-zA-Z]+/g, ' ')
  return s.replace(/\s+/g, ' ').trim()
}

/** Render `$...$` LaTeX as readable plain text for a Word paragraph. */
export function latexToPlain(text) {
  return String(text).replace(/\$([^$]+)\$/g, (_whole, expr) => plainMath(expr))
}

/**
 * Split text into Word runs: inline math (`$...$`) becomes a native equation,
 * `[图: name]` becomes an embedded picture when the media map carries it.
 */
export function runsFromText(text, { media, bold } = {}) {
  const runs = []
  const source = String(text ?? '')
  for (const segment of splitMathText(source)) {
    if (segment.math) {
      runs.push({ math: segment.math })
      continue
    }
    for (const piece of String(segment.text).split(/(\[图:\s*[^\]]+\])/)) {
      if (!piece) continue
      const marker = /^\[图:\s*([^\]]+)\]$/.exec(piece)
      if (marker && media && media.has(marker[1].trim())) {
        runs.push({ image: { name: marker[1].trim() } })
      } else {
        runs.push({ text: piece, ...(bold ? { bold: true } : {}) })
      }
    }
  }
  if (!runs.length) runs.push({ text: source, ...(bold ? { bold: true } : {}) })
  return runs
}

/** Image + caption blocks for one question's figures. */
export function figureLines(figures = []) {
  const lines = []
  for (const figure of Array.isArray(figures) ? figures : []) {
    if (!figure || !figure.name) continue
    lines.push({
      kind: 'image',
      name: figure.name,
      widthPx: figure.widthPx,
      heightPx: figure.heightPx,
      alt: figure.caption || '',
    })
    if (figure.caption) lines.push({ kind: 'caption', text: figure.caption })
  }
  return lines
}

function normalizeOptions(value, fallback = []) {
  if (!Array.isArray(value) || !value.length) return fallback
  return value
    .filter((item) => item && typeof item === 'object')
    .map((item) => ({ label: String(item.label || '').trim(), text: String(item.text || '').trim() }))
    .filter((item) => item.label)
}

/** Option paragraphs (two per line); `answerLabel` boldens the correct option. */
export function optionLines(options, answerLabel, media) {
  const lines = []
  for (let i = 0; i < options.length; i += 2) {
    const pair = options.slice(i, i + 2)
    const runs = []
    pair.forEach((option, index) => {
      if (index > 0) runs.push({ text: '\u3000\u3000' })
      const correct = option.label === answerLabel
      runs.push({ text: option.label + '．', ...(correct ? { bold: true } : {}) })
      runs.push(...runsFromText(option.text, { media, bold: correct }))
    })
    lines.push({ kind: 'para', runs })
  }
  return lines
}

function buildAnswerTable(questions) {
  const half = Math.ceil(questions.length / 2)
  const rows = [['题号', '答案', '题号', '答案'].map((text) => ({ text, bold: true }))]
  for (let i = 0; i < half; i++) {
    const left = questions[i]
    const right = questions[i + half]
    rows.push([
      { text: String(left ? left.no : '') },
      { text: left ? asText(left.answer) : '' },
      { text: right ? String(right.no) : '' },
      { text: right ? asText(right.answer) : '' },
    ])
  }
  return { kind: 'table', rows, columns: 4 }
}

function aggregate(questions, key) {
  const map = new Map()
  for (const question of questions) {
    for (const item of asList(question[key])) {
      if (!map.has(item)) map.set(item, [])
      map.get(item).push(question.no)
    }
  }
  return [...map.entries()]
    .sort((a, b) => a[1][0] - b[1][0] || a[0].localeCompare(b[0], 'zh-Hans-CN'))
    .map(([text, numbers]) => {
      const unique = [...new Set(numbers)].sort((a, b) => a - b)
      return { text: text + '（第' + unique.join('、') + '题）' }
    })
}

/**
 * @param {object} input
 * @param {string} input.title
 * @param {string} [input.subtitle]
 * @param {string} [input.sourceName]
 * @param {Array}  input.questions  [{ no, stem, options, answer, explanation, knowledge, mistakes, figures }]
 * @param {string[]} [input.warnings]
 * @param {Map} [input.media]  name → asset, for `[图: name]` markers and figures
 */
export function buildBlocks({ title, subtitle, sourceName, questions, warnings = [], media = new Map() }) {
  const count = questions.length
  const bookletTitle = title || '题目解析'
  const subtitleText = subtitle || '答案·解析·知识点·易错点'
  const intro =
    (sourceName ? '本册与《' + sourceName + '》配套使用，' : '本册') +
    '给出' + count + '道题的参考答案、逐题解析、知识点与易错点。建议先独立完成题目，再对照解析复盘。'

  const blocks = [
    { kind: 'title', text: bookletTitle },
    { kind: 'subtitle', text: subtitleText },
    { kind: 'para', text: intro },
    { kind: 'heading', text: '一、答案速查' },
    buildAnswerTable(questions),
    { kind: 'heading', text: '二、逐题解析与知识点' },
    { kind: 'para', text: '以下按题号给出题干、选项、参考答案、解析、知识点与易错点，答案以“【答案】”标注。' },
  ]

  for (const question of questions) {
    const answerLabel = asText(question.answer).replace(/[．.、\s]/g, '')
    blocks.push({ kind: 'para', keepNext: true, runs: [{ text: question.no + '．' }, ...runsFromText(question.stem, { media })] })
    blocks.push(...optionLines(question.options || [], answerLabel, media))
    blocks.push(...figureLines(question.figures))
    blocks.push({ kind: 'para', runs: [{ text: LABEL, bold: true }, { text: asText(question.answer) || '（待补）' }] })
    blocks.push({
      kind: 'para',
      runs: [{ text: EXPLAIN_LABEL, bold: true }, ...runsFromText(asText(question.explanation) || '（略）', { media })],
    })
    blocks.push({
      kind: 'para',
      runs: [{ text: KNOWLEDGE_LABEL, bold: true }, ...runsFromText(asText(question.knowledge) || '（待补充）', { media })],
    })
    blocks.push({
      kind: 'para',
      runs: [{ text: MISTAKE_LABEL, bold: true }, ...runsFromText(asText(question.mistakes) || '（本题无典型易错点）', { media })],
    })
  }

  const knowledge = aggregate(questions, 'knowledge')
  const mistakes = aggregate(questions, 'mistakes')

  blocks.push({ kind: 'heading', text: '三、知识点汇总' })
  if (knowledge.length) {
    for (const item of knowledge) blocks.push({ kind: 'bullet', text: item.text })
  } else {
    blocks.push({ kind: 'para', text: '（本题组未标注知识点）' })
  }

  blocks.push({ kind: 'heading', text: '四、易错点汇总' })
  if (mistakes.length) {
    for (const item of mistakes) blocks.push({ kind: 'bullet', text: item.text })
  } else {
    blocks.push({ kind: 'para', text: '（本题组未标注易错点）' })
  }

  if (warnings.length) {
    blocks.push({ kind: 'heading', text: '五、生成提示' })
    for (const warning of warnings) blocks.push({ kind: 'para', text: '· ' + warning })
  }

  return {
    title: bookletTitle,
    blocks,
    stats: { questions: count, knowledge: knowledge.length, mistakes: mistakes.length },
  }
}

/**
 * Merge model answers into parsed source questions.
 * @returns {{questions: Array, missing: number[], unknown: number[], warnings: string[]}}
 */
export function mergeAnalysis({ sourceQuestions, answers, allowIncomplete = false, isImageSource = false }) {
  const warnings = []
  const byNumber = new Map()
  for (const answer of answers || []) {
    const no = Number(answer && answer.no)
    if (!Number.isFinite(no)) {
      warnings.push('忽略了一条缺少题号的作答记录')
      continue
    }
    if (byNumber.has(no)) warnings.push('题号 ' + no + ' 的作答重复，已保留最后一条')
    byNumber.set(no, answer)
  }

  const applyAnswer = (source, answer) => ({
    no: source.no,
    stem: asText(answer.stem) || source.stem,
    options: normalizeOptions(answer.options, source.options || []),
    answer: asText(answer.answer),
    explanation: asText(answer.explanation),
    knowledge: asList(answer.knowledge),
    mistakes: asList(answer.mistakes),
    figures: Array.isArray(answer.figures) ? answer.figures : [],
  })

  const missing = []
  const merged = sourceQuestions.map((source) => {
    const answer = byNumber.get(source.no)
    if (!answer) {
      missing.push(source.no)
      return { ...source, answer: '', explanation: '', knowledge: [], mistakes: [], figures: [] }
    }
    byNumber.delete(source.no)
    return applyAnswer(source, answer)
  })

  // Answers with no matching parsed question: a scanned sheet has no parseable
  // questions at all, so the answer's own stem is the only way to render it.
  for (const [no, answer] of [...byNumber.entries()].sort((a, b) => a[0] - b[0])) {
    const stem = asText(answer.stem)
    if (stem) {
      merged.push({
        no,
        stem,
        options: normalizeOptions(answer.options, []),
        answer: asText(answer.answer),
        explanation: asText(answer.explanation),
        knowledge: asList(answer.knowledge),
        mistakes: asList(answer.mistakes),
        figures: Array.isArray(answer.figures) ? answer.figures : [],
      })
      byNumber.delete(no)
      warnings.push('第 ' + no + ' 题不在解析出的题目里，已按你提供的 stem 收录')
      continue
    }
    if (isImageSource) missing.push(no)
  }

  if (!merged.length) {
    throw new Error('没有可写入的题目：扫描件/图片题请为每道题补上 stem（题干文字），文字版请确认题干以「1．」开头。')
  }
  if (missing.length && !allowIncomplete) {
    throw new Error(
      '还有 ' + missing.length + ' 题没有给出答案（第 ' + missing.join('、') + ' 题）。补齐后重试，或传 allowIncomplete:true 先出缺省版。',
    )
  }
  if (missing.length && allowIncomplete) warnings.push('第 ' + missing.join('、') + ' 题缺少答案，已按“（待补）”写入')
  if (byNumber.size) warnings.push('有作答记录不属于原题目：' + [...byNumber.keys()].join('、'))

  merged.sort((a, b) => a.no - b.no)
  return { questions: merged, missing, unknown: [...byNumber.keys()], warnings }
}
