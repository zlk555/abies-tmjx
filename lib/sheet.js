/**
 * Clean question-sheet export.
 *
 * The practice flow needs the reverse of the analysis booklet: take a source
 * that may already carry answers (our own "<原名>解析.docx", a teacher's
 * "答案与解析" section, or a sheet with inline 【答案】 lines) and rebuild a
 * blank question sheet with the stems and options only.
 *
 * Two strip strategies are needed because the two layouts are different:
 *   - our booklet has a "二、逐题解析与知识点" section followed by
 *     "三、知识点汇总"; keep only the middle and drop 【答案】 lines;
 *   - a plain sheet may end with a "参考答案" heading and per-question answer
 *     lines; cut everything from that heading on.
 */
import { optionLines, runsFromText } from './analysis.js'

const ANSWER_MARKER = /^\s*【(答案|解析|知识点|易错点)】/
const ANSWER_SECTION = /^\s*(?:参考答案|答案与解析|答案及解析|答案解析|答案)\s*[：:]?\s*$/
const SOLUTION_HEADING = /^[二2]\s*[、.]/
const STOP_HEADING = /^[三四五3-5]\s*[、.]/

/**
 * Keep only the question part of a document.
 * @param {Array<{style?: string, text?: string}>} paragraphs
 * @returns {{paragraphs: Array, stripped: boolean, warnings: string[]}}
 */
export function stripAnswerParagraphs(paragraphs) {
  const warnings = []
  let list = Array.isArray(paragraphs) ? paragraphs.slice() : []
  let stripped = false

  const solutionIndex = list.findIndex(
    (paragraph) => SOLUTION_HEADING.test((paragraph.text || '').trim()) && /逐题解析/.test(paragraph.text || ''),
  )
  if (solutionIndex >= 0) {
    const stopIndex = list.findIndex(
      (paragraph, index) => index > solutionIndex && STOP_HEADING.test((paragraph.text || '').trim()),
    )
    list = stopIndex > solutionIndex ? list.slice(solutionIndex + 1, stopIndex) : list.slice(solutionIndex + 1)
    stripped = true
    warnings.push('检测到解析稿结构：只保留「逐题解析」中的原题，答案与解析已剥离')
  } else {
    const cutIndex = list.findIndex((paragraph) => ANSWER_SECTION.test((paragraph.text || '').trim()))
    if (cutIndex >= 0) {
      list = list.slice(0, cutIndex)
      stripped = true
      warnings.push('检测到「参考答案」区：该区及其后内容已剥离')
    }
  }

  const filtered = list.filter((paragraph) => !ANSWER_MARKER.test(paragraph.text || ''))
  if (!stripped && filtered.length !== list.length) {
    stripped = true
    warnings.push('已移除题目中夹带的【答案】/【解析】标注')
  }

  return { paragraphs: filtered, stripped, warnings }
}

/** Normalize one externally supplied question (scan transcription, override). */
export function normalizeQuestion(value) {
  if (!value || typeof value !== 'object') return null
  const no = Number(value.no)
  const stem = String(value.stem || '').trim()
  if (!Number.isFinite(no) || !stem) return null
  const options = Array.isArray(value.options)
    ? value.options
        .filter((option) => option && typeof option === 'object')
        .map((option) => ({ label: String(option.label || '').trim(), text: String(option.text || '').trim() }))
        .filter((option) => option.label)
    : []
  return { no, stem, options }
}

/** Replace picture markers that cannot be embedded with a readable placeholder. */
export function decoratePictureMarkers(questions, media = new Map()) {
  const warnings = []
  const decorated = questions.map((question) => {
    const stem = String(question.stem || '').replace(/\[图:\s*([^\]]+)\]/g, (whole, name) => {
      if (media.has(String(name).trim())) return whole
      warnings.push('原题含图片，已用「［图：文件名］」占位；图片未嵌入导出稿')
      return '［图：' + name + '］'
    })
    return { ...question, stem }
  })
  return { questions: decorated, warnings: [...new Set(warnings)] }
}

/**
 * @param {object} input
 * @param {string} [input.title]
 * @param {string} [input.subtitle]
 * @param {Array<{no:number, stem:string, options:Array}>} input.questions
 * @param {string[]} [input.warnings]
 * @param {boolean} [input.answerLines]
 * @param {string} [input.sourceName]
 */
export function buildQuestionSheetBlocks({
  title,
  subtitle,
  questions,
  warnings = [],
  answerLines = false,
  sourceName,
  media = new Map(),
}) {
  const sheetTitle = title || '原题练习'
  const count = questions.length
  const blocks = [
    { kind: 'title', text: sheetTitle },
    { kind: 'subtitle', text: subtitle || '原题 · 不含答案与解析' },
    {
      kind: 'para',
      text:
        (sourceName ? '本卷取自《' + sourceName + '》，' : '本卷') +
        '共 ' + count + ' 题，按原题顺序排列，不含参考答案与解析。建议独立完成后，再与解析稿逐题对照。',
    },
  ]

  for (const question of questions) {
    blocks.push({
      kind: 'para',
      runs: [{ text: question.no + '．' }, ...runsFromText(question.stem, { media })],
      keepNext: true,
    })
    blocks.push(...optionLines(question.options || [], '', media))
    if (answerLines) {
      blocks.push({ kind: 'para', text: '答：＿＿＿＿＿＿＿＿＿＿＿＿＿＿', indent: false })
    }
  }

  if (warnings.length) {
    blocks.push({ kind: 'heading', text: '生成提示' })
    for (const warning of warnings) blocks.push({ kind: 'para', text: '· ' + warning })
  }

  return { title: sheetTitle, blocks, stats: { questions: count } }
}
