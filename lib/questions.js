/**
 * Question-sheet parser.
 *
 * Turns the paragraphs read from a .docx (or a plain-text file) into
 * questions: number, stem, options, and — when the source already carries
 * them — 【答案】/【解析】/【知识点】/【易错点】 lines. The parser is
 * deliberately tolerant: numbered lines start a question, lettered lines add
 * options (one or two per line), and any other line continues whatever came
 * before it.
 */

const OPTION_LETTER = /^[A-HＡ-Ｈ]$/

const STEM = /^\s*(\d{1,3})\s*[．.、]\s*(.+)$/
const OPTION_START = /([A-HＡ-Ｈ])\s*[．.、)）]\s*/g
const SECTION_HEADING = /^\s*[一二三四五六七八九十]+\s*[、.]/
const META_LINE = /^\s*(答题说明|考试时间|姓名|班级|学号|满分|本大题|注意事项)[：:　\s]/

function normalizeLetter(letter) {
  const code = letter.charCodeAt(0)
  return code >= 0xff21 ? String.fromCharCode(code - 0xff21 + 65) : letter
}

/** Split "A．1　　B．3" into two option objects; null when the line is not an option line. */
export function splitOptionLine(line) {
  OPTION_START.lastIndex = 0
  const marks = []
  let match
  while ((match = OPTION_START.exec(line))) {
    marks.push({ label: normalizeLetter(match[1]), start: match.index, contentStart: OPTION_START.lastIndex })
    if (marks.length > 8) break
  }
  if (!marks.length) return null
  if (line.slice(0, marks[0].start).trim().length > 0) return null
  const options = marks.map((mark, index) => {
    const end = index + 1 < marks.length ? marks[index + 1].start : line.length
    return { label: mark.label, text: line.slice(mark.contentStart, end).replace(/[\s\u3000]+$/g, '').trim() }
  })
  return options
}

/** Index of the first option marker inside a stem line, or -1. */
function findInlineOptions(text) {
  const pattern = /(?=[A-HＡ-Ｈ]\s*[．.、)）]\s*\S)/g
  let found = pattern.exec(text)
  while (found) {
    if (found.index > 0) return found.index
    found = pattern.exec(text)
  }
  return -1
}

export function parseQuestions(paragraphs) {
  const questions = []
  const headings = []
  const warnings = []
  let title = ''
  let subtitle = ''
  let current = null

  const pushContinuation = (text) => {
    if (!current) return
    if (current.options.length) {
      const last = current.options[current.options.length - 1]
      last.text += text
    } else {
      current.stem += text
    }
  }

  for (const paragraph of paragraphs) {
    const raw = paragraph.text ?? ''
    const text = raw.trim()
    if (!text) continue

    if (!title && (paragraph.style === 'Title' || paragraph.style === 'title')) {
      title = text
      continue
    }
    if (!subtitle && /^(答案|解析|参考答案)/.test(text) && text.length <= 30) {
      subtitle = text
      continue
    }
    if (SECTION_HEADING.test(text)) {
      headings.push(text)
      current = null
      continue
    }
    // A styled heading (our generated booklets use Heading1) never belongs to
    // the previous question: stop continuation instead of gluing it onto a stem.
    if (/heading/i.test(paragraph.style || '')) {
      headings.push(text)
      current = null
      continue
    }
    if (META_LINE.test(text)) continue

    const answerMatch = /^【(答案|解析|知识点|易错点)】\s*([\s\S]*)$/.exec(text)
    if (answerMatch && current) {
      const kind = answerMatch[1]
      const value = answerMatch[2].trim()
      if (kind === '答案') current.answer = value
      else if (kind === '解析') current.explanation = value
      else if (kind === '知识点') current.knowledge.push(...splitList(value))
      else current.mistakes.push(...splitList(value))
      continue
    }

    const stemMatch = STEM.exec(text)
    if (stemMatch) {
      let stem = stemMatch[2].trim()
      let inlineOptions = []
      const cut = findInlineOptions(stem)
      if (cut > 0) {
        inlineOptions = splitOptionLine(stem.slice(cut)) || []
        if (inlineOptions.length) stem = stem.slice(0, cut).trim()
      }
      current = {
        no: Number(stemMatch[1]),
        stem,
        options: inlineOptions,
        answer: '',
        explanation: '',
        knowledge: [],
        mistakes: [],
      }
      questions.push(current)
      continue
    }

    const options = splitOptionLine(text)
    if (options && current) {
      current.options.push(...options)
      continue
    }

    // A short figure caption ("图 1 三角形", "图2：…") is not part of the option or stem.
    if (/^(图|表)\s*\d+\s*[：:.．]?\s*\S/.test(text) && text.length <= 40) {
      headings.push(text)
      continue
    }

    // A wrapped stem or a wrapped option keeps its question.
    if (current) pushContinuation(text)
  }

  // Fall back to the first non-empty line for an un-styled title.
  if (!title) {
    const first = paragraphs.find((p) => (p.text || '').trim())
    if (first) title = first.text.trim()
  }

  const seen = new Map()
  for (const question of questions) {
    if (seen.has(question.no)) warnings.push('题号 ' + question.no + ' 重复出现，已保留先出现的一题')
    seen.set(question.no, question)
  }
  if (!questions.length) warnings.push('没有识别到任何题目：确认题干以「1．」「2．」这类题号开头')

  return { title, subtitle, headings, questions, warnings }
}

export function splitList(text) {
  return String(text)
    .split(/[；;、\n]/)
    .map((item) => item.trim())
    .filter(Boolean)
}

/** Normalize for keyword matching: drop spaces, punctuation and full-width marks. */
export function normalizeForMatch(text) {
  return String(text || '')
    .toLowerCase()
    .replace(/[\s\u3000]+/g, '')
    .replace(/[，。？！、；：""''（）()\[\]【】《》〈〉.,?!;:'"「」『』\-—_]/g, '')
}

// Words a user wraps around the real subject: "甲烷那道题", "讲讲第三题".
const FILLER = /(请问|帮我|给我|麻烦|这道|那道|这个|那个|一道|一下|讲讲|说说|看看|做做|题目|问题|怎么|如何|为什么|请|我|你|他|她|它|这|那|个|道|题|的|呢|吧|啊|吗|嘛|下|一)/g

/**
 * Rank parsed questions against a natural-language keyword such as
 * "甲烷那道题" or "乙烯和水加成". Returns best matches first.
 * @returns {Array<{question: object, score: number}>}
 */
export function matchQuestions(questions, keyword) {
  const normalized = normalizeForMatch(keyword)
  if (!normalized) return []
  const variants = [normalized]
  const cleaned = normalized.replace(FILLER, '')
  if (cleaned && cleaned !== normalized) variants.push(cleaned)
  const scored = []
  for (const question of questions || []) {
    const hay = normalizeForMatch(
      String(question.stem || '') + ' ' + (question.options || []).map((option) => option.label + option.text).join(' '),
    )
    if (!hay) continue
    let score = 0
    for (const needle of variants) {
      if (!needle) continue
      let candidate = 0
      if (hay.includes(needle)) {
        candidate = 1
      } else if (needle.length >= 4) {
        let hits = 0
        let total = 0
        for (let i = 0; i + 2 <= needle.length; i += 2) {
          total++
          if (hay.includes(needle.slice(i, i + 2))) hits++
        }
        candidate = total ? hits / total : 0
      } else if (needle.length >= 2) {
        candidate = hay.includes(needle) ? 1 : 0
      }
      if (candidate > score) score = candidate
    }
    if (score > 0) scored.push({ question, score })
  }
  return scored.sort((a, b) => b.score - a.score || a.question.no - b.question.no)
}

/**
 * Accept the ways a user names question numbers: 3, [3, 5], "3,5",
 * "第3、5题", "3-5", "前三题" (via the model turning it into numbers).
 * @returns {number[]} ascending, de-duplicated
 */
export function parseNumberList(value) {
  if (value === undefined || value === null) return []
  const items = Array.isArray(value) ? value : [value]
  const out = new Set()
  for (const item of items) {
    if (typeof item === 'number' && Number.isFinite(item)) {
      out.add(item)
      continue
    }
    const text = String(item)
      .replace(/[第题]/g, '')
      .replace(/\s*([-–~至])\s*/g, '$1')
    for (const piece of text.split(/[，,、;；\s]+/)) {
      if (!piece) continue
      const range = /^(\d{1,3})[-–~至](\d{1,3})$/.exec(piece)
      if (range) {
        const from = Number(range[1])
        const to = Number(range[2])
        const low = Math.min(from, to)
        const high = Math.max(from, to)
        for (let number = low; number <= high && number - low < 200; number++) out.add(number)
        continue
      }
      const number = Number(piece)
      if (Number.isFinite(number) && number > 0) out.add(number)
    }
  }
  return [...out].sort((a, b) => a - b)
}
