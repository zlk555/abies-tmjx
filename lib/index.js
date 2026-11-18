/**
 * dsh-tmjx — 题目解析 mode.
 *
 * The mode composes two model tools and one prompt section:
 *   tmjx_read_questions   read a question sheet (.docx / .txt / .md / image),
 *                         returning stems, options, inline formulas (LaTeX) and
 *                         extracted pictures for a vision-capable model to read;
 *   tmjx_write_analysis   take the per-question answers and write
 *                         "<原题名>解析.docx" with an answer table, per-question
 *                         explanation/knowledge/mistake blocks and summaries.
 *
 * Scanned pages and formula pictures need no OCR service: Word pictures are
 * extracted to `<source>.media/`, and the agent opens them with the global
 * `read_image` tool. Word equations (OMML) are converted to LaTeX inline.
 */
import { mkdir, readFile, stat, writeFile } from 'node:fs/promises'
import { basename, dirname, extname, join, resolve } from 'node:path'

import { readDocxRich } from './docx-read.js'
import { extractMedia, isImagePath } from './media.js'
import { loadOcrConfig, ocrMedia } from './ocr.js'
import { parseQuestions } from './questions.js'
import { buildBlocks, mergeAnalysis } from './analysis.js'
import { buildDocxBuffer } from './docx-write.js'

export const name = 'dsh-tmjx'
export const inject = ['tools', 'systemPrompt']

const INSTRUCTIONS = `## 题目解析模式（dsh-tmjx）

你当前处于「题目解析」模式。用户会给出一份题目（Word 文件、文本文件、图片扫描件，或直接贴在对话里的题干）。你的任务是：逐题解出“原题目”，并把**答案、解析、知识点、易错点**整理成一份与原题目配套的 Word 文档——「<原题目名>解析.docx」。

固定流程：
1. 定位题目文件。用户给了文件路径就用它；只在对话里贴了题干，先用 write 工具把题干原样存成 .txt 文件，再继续。
2. 调用 tmjx_read_questions 读取题目。它返回：
   - questions：题号、题干、选项。Word 公式（OMML）会转成 $...$ 包裹的 LaTeX；正文里的图片位置标记为 [图: image1.png]。
   - media：从文档里抽取出来的图片（扫描页、公式截图等）的磁盘路径。
   - kind：docx / text / image。
3. 如果结果里有 media，或 kind=image：**必须逐张调用 read_image 打开这些图片**，把扫描件里的题干、选项、公式如实转写出来（公式写成 LaTeX，如 $\\\\ce{H2SO4}$ 风格或普通数学式）。不要凭空猜测图片里看不清的内容；看不清就在解析里写明。
   如果 media 项里带 ocr.text / ocr.latex，说明插件已用 OCR 兜底识别过，可直接参考；但仍以 read_image 复核为准，尤其是公式与上下标。
4. 逐题作答：
   - 选择题：给出唯一正确选项，说明该选项为什么对、其他选项为什么错。
   - 填空/判断/简答/计算/机理题：给出完整步骤与最终答案。
   - 答案必须经过推导或核验；不确定的题写明不确定点，不许编造。
5. 为每题整理：解析（关键思路与易错步骤）、知识点（可多条，具体概念）、易错点（“错误做法 → 正确认识”）。
6. 调用 tmjx_write_analysis 生成文档。传 sourcePath + questions（每题 no / answer / explanation / knowledge / mistakes）。
   - 若原题是扫描件或图片（没有可用文字），必须给每题补上 **stem**（题干文字）和可选的 **options**（[{label:"A", text:"..."}]），否则工具无法还原题干。
   - 工具会：从原文档重新提取题干（有 stem 时以 stem 为准）、正确选项加粗、生成答案速查表、逐题解析、知识点与易错点汇总；缺题会报错并列出题号。
7. 用 present 把生成的 docx 交给用户，并简述题量、最集中的易错点、以及最值得注意的 1~2 题。

硬性要求：
- 绝不修改原题目文件；输出默认放在原题目同目录，文件名在原名后加「解析」。
- 扫描件/公式图必须先看再写；没有 read_image 结果的题目，不要假装读到了内容。
- 知识点、易错点逐题给出；没有典型易错点就写“本题无典型易错点”。
- 中文输出；符号与题目保持一致（如 sp²、SN2、E2）。`

const TEXT_EXTENSIONS = new Set(['.txt', '.md', '.markdown', '.text'])

async function loadSource(filePath) {
  const absolute = resolve(String(filePath))
  let info
  try {
    info = await stat(absolute)
  } catch {
    throw new Error('找不到题目文件：' + absolute)
  }
  if (!info.isFile()) throw new Error('题目路径不是文件：' + absolute)

  if (isImagePath(absolute)) {
    return { absolute, kind: 'image', parsed: { title: '', questions: [], warnings: [] }, media: null }
  }

  const extension = extname(absolute).toLowerCase()
  if (extension === '.docx') {
    const rich = await readDocxRich(absolute)
    const parsed = parseQuestions(rich.paragraphs)
    return { absolute, kind: 'docx', parsed, media: rich.media }
  }
  if (TEXT_EXTENSIONS.has(extension)) {
    const text = await readFile(absolute, 'utf8')
    const paragraphs = text.split(/\r?\n/).map((line) => ({ style: '', text: line }))
    return { absolute, kind: 'text', parsed: parseQuestions(paragraphs), media: null }
  }
  throw new Error(
    '暂不支持 ' + (extension || '该') + ' 格式：请提供 .docx / .txt / .md，或直接把扫描页保存为 .png / .jpg 后传入',
  )
}

function describeQuestion(question) {
  const lines = [question.no + '．' + question.stem]
  const options = question.options || []
  for (let i = 0; i < options.length; i += 2) {
    lines.push(options.slice(i, i + 2).map((option) => option.label + '．' + option.text).join('\u3000\u3000'))
  }
  if (question.answer && question.answer.trim()) lines.push('【答案】' + question.answer.trim())
  return lines.join('\n')
}

export const readTool = {
  name: 'tmjx_read_questions',
  description:
    '读取一份题目（.docx / .txt / .md，或扫描件图片）。返回题号、题干、选项；Word 公式转成 $...$ LaTeX；' +
    '文档内图片（扫描页、公式截图）抽取到 <原文件名>.media/ 并在 media 里给出路径。' +
    '返回 media 或 kind=image 时，必须用 read_image 逐张查看后再作答。路径建议传绝对路径。',
  parameters: {
    type: 'object',
    additionalProperties: false,
    required: ['path'],
    properties: {
      path: { type: 'string', description: '题目文件的绝对路径（.docx/.txt/.md/.png/.jpg 等）' },
      extractMedia: {
        type: 'boolean',
        description: '是否把文档内图片抽取到磁盘（默认 true）；只想要文字时传 false',
      },
    },
  },
  output: {
    schema: {
      type: 'object',
      properties: {
        filePath: { type: 'string' },
        kind: { type: 'string' },
        title: { type: 'string' },
        count: { type: 'integer' },
        questions: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              no: { type: 'integer' },
              stem: { type: 'string' },
              options: {
                type: 'array',
                items: { type: 'object', properties: { label: { type: 'string' }, text: { type: 'string' } } },
              },
              answer: { type: 'string' },
            },
          },
        },
        media: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              name: { type: 'string' },
              path: { type: 'string' },
              type: { type: 'string' },
              ocr: {
                type: 'object',
                properties: { provider: { type: 'string' }, text: { type: 'string' }, latex: { type: 'string' } },
              },
            },
          },
        },
        hasFormulas: { type: 'boolean' },
        warnings: { type: 'array', items: { type: 'string' } },
      },
    },
    render(_args, value) {
      const payload = value || {}
      const parts = []
      parts.push('文件：' + payload.filePath + '（' + payload.kind + '）')
      if (payload.title) parts.push('标题：' + payload.title)
      parts.push('共 ' + (payload.count || 0) + ' 题')
      if (payload.hasFormulas) parts.push('检测到公式：已转为 $...$ LaTeX，抄写时保持原样')
      parts.push('')
      for (const question of payload.questions || []) parts.push(describeQuestion(question))
      const media = payload.media || []
      if (media.length) {
        parts.push('')
        parts.push('图片/扫描件（' + media.length + ' 张）—— 逐张用 read_image 打开：')
        for (const item of media) {
          parts.push('  · ' + item.name + ' → ' + item.path)
          if (item.ocr && (item.ocr.text || item.ocr.latex)) {
            const text = String(item.ocr.text || '').replace(/\s+/g, ' ').trim()
            const latex = String(item.ocr.latex || '').replace(/\s+/g, ' ').trim()
            if (text) parts.push('    OCR 文本：' + text.slice(0, 300))
            if (latex) parts.push('    OCR 公式：$' + latex.slice(0, 200) + '$')
          }
        }
      }
      if ((payload.warnings || []).length) parts.push('\n提示：' + payload.warnings.join('；'))
      return [{ type: 'text', text: parts.join('\n') }]
    },
  },
  async execute(args) {
    const path = String((args && args.path) || '').trim()
    if (!path) throw new Error('缺少参数 path：请给出题目文件路径')
    const wantMedia = args.extractMedia !== false
    const { absolute, kind, parsed, media } = await loadSource(path)
    const warnings = [...(parsed.warnings || [])]

    let extracted = []
    if (kind === 'image') {
      extracted = [{ name: basename(absolute), path: absolute, type: extname(absolute).slice(1), bytes: 0 }]
      warnings.push('这是扫描件/图片：请用 read_image 查看并逐题转写题干与公式')
    } else if (wantMedia && media && media.size) {
      const result = await extractMedia(absolute, media)
      extracted = result.images
      warnings.push(...result.skipped)
      if (!extracted.length) warnings.push('文档内的图片无法直接识别（可能需要先转成 PNG）')
    }

    if (extracted.length) {
      const ocrConfig = await loadOcrConfig()
      if (ocrConfig.provider !== 'none') {
        const ocr = await ocrMedia(extracted, ocrConfig)
        extracted = ocr.images
        warnings.push(...ocr.warnings)
        if (!ocr.warnings.length && extracted.some((item) => item.ocr)) {
          warnings.push('已用 ' + ocrConfig.provider + ' 做 OCR 兜底；仍建议用 read_image 复核关键公式')
        }
      }
    }

    const hasFormulas = (parsed.questions || []).some((question) => /\$[^$]+\$/.test(question.stem + (question.options || []).map((option) => option.text).join('')))

    return {
      filePath: absolute,
      kind,
      title: parsed.title || '',
      count: parsed.questions.length,
      questions: parsed.questions.map((question) => ({
        no: question.no,
        stem: question.stem,
        options: question.options.map((option) => ({ label: option.label, text: option.text })),
        answer: question.answer || '',
      })),
      media: extracted,
      hasFormulas,
      warnings,
    }
  },
}

export const writeTool = {
  name: 'tmjx_write_analysis',
  description:
    '把逐题作答整理成「<原题目名>解析.docx」：生成「答案速查」表格、逐题【答案】【解析】【知识点】【易错点】，' +
    '以及末尾的知识点/易错点汇总；正确选项加粗。扫描件题（sourcePath 是图片或文档无文字）必须给每题传 stem（和可选 options）。' +
    '在「题目解析」模式里，先用 tmjx_read_questions 读题（有图片就 read_image 看），再调用本工具。缺题会报错。',
  parameters: {
    type: 'object',
    additionalProperties: false,
    required: ['sourcePath', 'questions'],
    properties: {
      sourcePath: { type: 'string', description: '原题目路径（.docx / .txt / .md / 图片）' },
      outputPath: { type: 'string', description: '输出路径；缺省为原题目同目录的「<原名>解析.docx」' },
      title: { type: 'string', description: '文档标题；缺省沿用原题目标题' },
      subtitle: { type: 'string', description: '副标题；缺省「答案·解析·知识点·易错点」' },
      allowIncomplete: { type: 'boolean', description: '允许缺题也生成（缺答题号标记为“待补”），默认 false' },
      questions: {
        type: 'array',
        description: '逐题作答，必须覆盖原题目的每一题',
        items: {
          type: 'object',
          additionalProperties: false,
          required: ['no', 'answer'],
          properties: {
            no: { type: 'integer', description: '题号，与原题目一致' },
            answer: { type: 'string', description: '答案：选择题填选项字母（如 C）；其他题型填最终答案' },
            stem: { type: 'string', description: '题干文字：扫描件/图片题必填，用于还原原题；文字版可省略' },
            options: {
              type: 'array',
              description: '选择题选项：扫描件/图片题建议填，用于还原 A/B/C/D',
              items: {
                type: 'object',
                additionalProperties: false,
                properties: { label: { type: 'string' }, text: { type: 'string' } },
              },
            },
            explanation: { type: 'string', description: '解析：思路、依据、易错步骤' },
            knowledge: { type: 'array', items: { type: 'string' }, description: '本题知识点，可多条' },
            mistakes: { type: 'array', items: { type: 'string' }, description: '本题易错点，可多条' },
          },
        },
      },
    },
  },
  output: {
    schema: {
      type: 'object',
      properties: {
        outputPath: { type: 'string' },
        questions: { type: 'integer' },
        knowledgePoints: { type: 'integer' },
        mistakes: { type: 'integer' },
        bytes: { type: 'integer' },
        warnings: { type: 'array', items: { type: 'string' } },
      },
    },
    render(_args, value) {
      const payload = value || {}
      return [
        {
          type: 'text',
          text:
            '已生成：' + payload.outputPath + '\n' +
            '题量：' + payload.questions + ' 题；知识点汇总 ' + payload.knowledgePoints + ' 条；易错点汇总 ' + payload.mistakes + ' 条；文件 ' + payload.bytes + ' 字节' +
            ((payload.warnings || []).length ? '\n提示：' + payload.warnings.join('；') : ''),
        },
      ]
    },
  },
  async execute(args) {
    const input = args || {}
    const sourcePath = String(input.sourcePath || '').trim()
    if (!sourcePath) throw new Error('缺少参数 sourcePath：请给出原题目文件路径')
    if (!Array.isArray(input.questions) || !input.questions.length) {
      throw new Error('缺少参数 questions：请给出逐题作答（no / answer / explanation / knowledge / mistakes）')
    }

    const { absolute, kind, parsed } = await loadSource(sourcePath)
    const merged = mergeAnalysis({
      sourceQuestions: parsed.questions || [],
      answers: input.questions,
      allowIncomplete: input.allowIncomplete === true,
      isImageSource: kind === 'image',
    })

    const booklet = buildBlocks({
      title: input.title || parsed.title || '题目解析',
      subtitle: input.subtitle || parsed.subtitle || '答案·解析·知识点·易错点',
      sourceName: basename(absolute),
      questions: merged.questions,
      warnings: [...(parsed.warnings || []), ...merged.warnings],
    })

    const stem = basename(absolute, extname(absolute))
    const outputPath = input.outputPath
      ? resolve(String(input.outputPath))
      : join(dirname(absolute), stem + '解析.docx')

    const buffer = buildDocxBuffer(booklet.blocks, { title: booklet.title })
    await mkdir(dirname(outputPath), { recursive: true })
    await writeFile(outputPath, buffer)

    return {
      outputPath,
      questions: booklet.stats.questions,
      knowledgePoints: booklet.stats.knowledge,
      mistakes: booklet.stats.mistakes,
      bytes: buffer.length,
      warnings: merged.warnings,
    }
  },
}

export function apply(ctx) {
  ctx.effect(
    () => ctx.systemPrompt.section({ name: 'tmjx:workflow', order: 5200, text: INSTRUCTIONS }),
    'dsh-tmjx: 题目解析模式指令',
  )
  ctx.effect(() => ctx.tools.register(readTool), 'dsh-tmjx: tmjx_read_questions tool')
  ctx.effect(() => ctx.tools.register(writeTool), 'dsh-tmjx: tmjx_write_analysis tool')
}
