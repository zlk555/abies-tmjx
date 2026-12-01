/**
 * dsh-tmjx — 题目解析 mode.
 *
 * The mode composes four model tools and one prompt section:
 *   tmjx_read_questions    read a question sheet (.docx / .txt / .md / image),
 *                          returning stems, options, inline formulas (LaTeX) and
 *                          extracted pictures for a vision-capable model to read;
 *   tmjx_write_analysis    take the per-question answers and write
 *                          "<原题名>解析.docx" with an answer table, per-question
 *                          explanation/knowledge/mistake blocks and summaries;
 *   tmjx_export_questions  rebuild a blank "<原题名>原题.docx" from a sheet or
 *                          from our own analysis booklet, stripping answers,
 *                          explanations, knowledge and mistake sections;
 *   tmjx_explain_question  write "<原题名>第N题详解.docx" for one question:
 *                          approach, step-by-step solution, answer, knowledge,
 *                          mistakes, optional variants and method summary.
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
import { buildQuestionSheetBlocks, decoratePictureMarkers, normalizeQuestion, stripAnswerParagraphs } from './sheet.js'
import { buildDetailBlocks } from './detail.js'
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

附加能力（用户明确要时才做；默认只生成解析册）：

8. **导出不带答案的原题**——用户要“白卷”“打印练习”“二刷”“把解析稿拆回原题”时，调用 tmjx_export_questions：
   - 传 sourcePath（原题目或解析稿均可）。工具会自动识别解析稿的「逐题解析」区，剥离【答案】【解析】【知识点】【易错点】，也会截断文末「参考答案」区；
   - numbers 可只导出指定题号（如 [3, 5, 8]）；answerLines:true 会在每题后加答题横线；
   - 默认输出「<原文件名>原题.docx」，与原文件同目录；
   - 图片/扫描件没有文字可剥离，必须用 questions 传入转写好的 no / stem / options。

9. **单题详解**——用户要“把第 N 题讲透”“这题展开说”时，调用 tmjx_explain_question：
   - 传 sourcePath 与 no；题干和答案优先从原题（或解析稿里的【答案】）取，可用 stem / options / answer 覆盖；
   - approach 写审题与思路（已知条件、考点、突破口），solution 写分步详细解答（每步写依据与计算，可用换行分步）；knowledge / mistakes 给本题知识点与易错点；
   - 需要举一反三时加 variants（[{stem, options?, answer?, analysis?}]），需要收束时加 summary（方法小结）；
   - 详解的标准是「换个学生照着也能做出来」：点明条件、每步依据、易错分支和检验方法，不能只复述答案；
   - 默认输出「<原文件名>第N题详解.docx」。

两种附加输出同样用 present 交给用户，并说明题号范围或该题的讲解重点。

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
    return {
      absolute,
      kind: 'image',
      parsed: { title: '', questions: [], warnings: [] },
      media: null,
      paragraphs: [],
    }
  }

  const extension = extname(absolute).toLowerCase()
  if (extension === '.docx') {
    const rich = await readDocxRich(absolute)
    const parsed = parseQuestions(rich.paragraphs)
    return { absolute, kind: 'docx', parsed, media: rich.media, paragraphs: rich.paragraphs }
  }
  if (TEXT_EXTENSIONS.has(extension)) {
    const text = await readFile(absolute, 'utf8')
    const paragraphs = text.split(/\r?\n/).map((line) => ({ style: '', text: line }))
    return { absolute, kind: 'text', parsed: parseQuestions(paragraphs), media: null, paragraphs }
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

function toOptions(value, fallback = []) {
  if (!Array.isArray(value) || !value.length) return fallback
  return value
    .filter((option) => option && typeof option === 'object')
    .map((option) => ({ label: String(option.label || '').trim(), text: String(option.text || '').trim() }))
    .filter((option) => option.label)
}

export const exportTool = {
  name: 'tmjx_export_questions',
  description:
    '从题目或解析稿导出「纯原题」Word：只保留题干与选项，自动剥离【答案】【解析】【知识点】【易错点】，' +
    '并截断文末「参考答案」区；numbers 可只导出指定题号，answerLines:true 为每题加答题横线。' +
    '图片/扫描件没有文字可剥离，需用 questions 传入转写好的 no/stem/options。默认输出「<原文件名>原题.docx」。',
  parameters: {
    type: 'object',
    additionalProperties: false,
    required: ['sourcePath'],
    properties: {
      sourcePath: { type: 'string', description: '题目或解析稿的绝对路径（.docx/.txt/.md，或图片）' },
      outputPath: { type: 'string', description: '输出路径；缺省为原文件同目录的「<原名>原题.docx」' },
      title: { type: 'string', description: '文档标题；缺省沿用原稿标题或文件名' },
      subtitle: { type: 'string', description: '副标题；缺省「原题 · 不含答案与解析」' },
      numbers: { type: 'array', items: { type: 'integer' }, description: '只导出这些题号；缺省导出全部' },
      answerLines: { type: 'boolean', description: '每道题后加一行答题横线，便于直接作答，默认 false' },
      questions: {
        type: 'array',
        description: '扫描件/图片题的题干转写（no / stem / options）；文字版可用它覆盖个别题的题干或选项',
        items: {
          type: 'object',
          additionalProperties: false,
          required: ['no', 'stem'],
          properties: {
            no: { type: 'integer' },
            stem: { type: 'string' },
            options: {
              type: 'array',
              items: {
                type: 'object',
                additionalProperties: false,
                properties: { label: { type: 'string' }, text: { type: 'string' } },
              },
            },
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
        numbers: { type: 'array', items: { type: 'integer' } },
        stripped: { type: 'boolean' },
        bytes: { type: 'integer' },
        warnings: { type: 'array', items: { type: 'string' } },
      },
    },
    render(_args, value) {
      const payload = value || {}
      const numbers = payload.numbers || []
      return [
        {
          type: 'text',
          text:
            '已生成原题卷：' + payload.outputPath + '\n' +
            '题量：' + payload.questions + ' 题（第' + numbers.join('、') + '题）；' +
            (payload.stripped ? '已剥离答案与解析；' : '原稿未含答案区；') +
            '文件 ' + payload.bytes + ' 字节' +
            ((payload.warnings || []).length ? '\n提示：' + payload.warnings.join('；') : ''),
        },
      ]
    },
  },
  async execute(args) {
    const input = args || {}
    const sourcePath = String(input.sourcePath || '').trim()
    if (!sourcePath) throw new Error('缺少参数 sourcePath：请给出题目或解析稿的路径')

    const { absolute, kind, parsed, paragraphs } = await loadSource(sourcePath)
    const warnings = [...(parsed.warnings || [])]
    const overrides = (Array.isArray(input.questions) ? input.questions : []).map(normalizeQuestion).filter(Boolean)
    const fileStem = basename(absolute, extname(absolute))

    let questions = []
    let stripped = false

    if (kind === 'image') {
      if (!overrides.length) {
        throw new Error(
          '图片/扫描件没有文字可剥离：请先在对话里转写题干，再用 questions（no / stem / options）传入',
        )
      }
      questions = overrides
      warnings.push('图片来源：已按传入的题干导出，请核对转写与原图是否一致')
    } else {
      const clean = stripAnswerParagraphs(paragraphs)
      warnings.push(...clean.warnings)
      stripped = clean.stripped
      questions = parseQuestions(clean.paragraphs).questions
      if (!questions.length) {
        questions = (parsed.questions || []).map((question) => ({
          no: question.no,
          stem: question.stem,
          options: question.options,
        }))
        if (questions.length) warnings.push('没有识别出可独立剥离的答案区：已按全文导出，请检查输出是否夹带答案')
      }
      if (overrides.length) {
        const merged = new Map(questions.map((question) => [question.no, question]))
        for (const item of overrides) merged.set(item.no, item)
        questions = [...merged.values()].sort((a, b) => a.no - b.no)
        warnings.push('已用传入的 questions 覆盖同题号的题干/选项')
      }
    }

    if (Array.isArray(input.numbers) && input.numbers.length) {
      const wanted = [...new Set(input.numbers.map(Number).filter(Number.isFinite))]
      const available = new Set(questions.map((question) => question.no))
      const missing = wanted.filter((no) => !available.has(no))
      if (missing.length === wanted.length) {
        throw new Error('指定的题号都不在原题里：' + missing.join('、'))
      }
      if (missing.length) warnings.push('第 ' + missing.join('、') + ' 题不在原题里，已跳过')
      questions = questions.filter((question) => wanted.includes(question.no))
    }

    if (!questions.length) {
      throw new Error('没有识别到可导出的题目：确认题干以「1．」「2．」开头，或先用 tmjx_read_questions 读一遍')
    }

    const decorated = decoratePictureMarkers(questions)
    const selected = decorated.questions.map((question) => question.no)
    const numberTag = Array.isArray(input.numbers) && input.numbers.length ? '第' + selected.join('、') + '题' : ''
    const sheet = buildQuestionSheetBlocks({
      title: input.title || parsed.title || fileStem + ' 原题',
      subtitle: input.subtitle || '原题 · 不含答案与解析',
      sourceName: basename(absolute),
      questions: decorated.questions,
      warnings: [...warnings, ...decorated.warnings],
      answerLines: input.answerLines === true,
    })

    const outputPath = input.outputPath
      ? resolve(String(input.outputPath))
      : join(dirname(absolute), fileStem + numberTag + '原题.docx')

    const buffer = buildDocxBuffer(sheet.blocks, { title: sheet.title })
    await mkdir(dirname(outputPath), { recursive: true })
    await writeFile(outputPath, buffer)

    return {
      outputPath,
      questions: sheet.stats.questions,
      numbers: decorated.questions.map((question) => question.no),
      stripped,
      bytes: buffer.length,
      warnings: [...warnings, ...decorated.warnings],
    }
  },
}

export const explainTool = {
  name: 'tmjx_explain_question',
  description:
    '为某一道题生成「单题详解」Word：题目原件、审题与思路、分步详解、参考答案、知识点、易错点，可选变式训练与方法小结。' +
    '用 no 指定题号，题干与答案优先从原题（或解析稿）取，可用 stem/options/answer 覆盖；扫描件请传 stem。' +
    '详解要写到「换个学生照着也能做出来」：点明条件、每步依据、易错分支与检验方法。默认输出「<原文件名>第N题详解.docx」。',
  parameters: {
    type: 'object',
    additionalProperties: false,
    required: ['sourcePath', 'no'],
    properties: {
      sourcePath: { type: 'string', description: '原题目或解析稿的绝对路径（.docx/.txt/.md，或图片）' },
      no: { type: 'integer', description: '要详解的题号' },
      stem: { type: 'string', description: '题干文字；扫描件/图片必填，文字版可省略' },
      options: {
        type: 'array',
        description: '选择题选项；扫描件建议填，文字版可省略',
        items: {
          type: 'object',
          additionalProperties: false,
          properties: { label: { type: 'string' }, text: { type: 'string' } },
        },
      },
      answer: { type: 'string', description: '参考答案；缺省取原题/解析稿里的【答案】' },
      approach: { type: 'string', description: '审题与思路：已知条件、考点、突破口（可多段，换行分隔）' },
      solution: { type: 'string', description: '详细解答：分步推导、每步依据与计算（换行分步）' },
      knowledge: { type: 'array', items: { type: 'string' }, description: '本题知识点' },
      mistakes: { type: 'array', items: { type: 'string' }, description: '本题易错点（“错误做法 → 正确认识”）' },
      variants: {
        type: 'array',
        description: '变式训练（可选）',
        items: {
          type: 'object',
          additionalProperties: false,
          required: ['stem'],
          properties: {
            stem: { type: 'string' },
            options: {
              type: 'array',
              items: {
                type: 'object',
                additionalProperties: false,
                properties: { label: { type: 'string' }, text: { type: 'string' } },
              },
            },
            answer: { type: 'string' },
            analysis: { type: 'string' },
          },
        },
      },
      summary: { type: 'string', description: '方法小结（可选）：可迁移的通法、口诀或检验清单' },
      title: { type: 'string', description: '文档标题；缺省「第N题详解」' },
      outputPath: { type: 'string', description: '输出路径；缺省为原文件同目录的「<原名>第N题详解.docx」' },
    },
  },
  output: {
    schema: {
      type: 'object',
      properties: {
        outputPath: { type: 'string' },
        no: { type: 'integer' },
        title: { type: 'string' },
        variants: { type: 'integer' },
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
            '已生成单题详解：' + payload.outputPath + '\n' +
            '第' + payload.no + '题《' + payload.title + '》；变式 ' + payload.variants + ' 道；文件 ' + payload.bytes + ' 字节' +
            ((payload.warnings || []).length ? '\n提示：' + payload.warnings.join('；') : ''),
        },
      ]
    },
  },
  async execute(args) {
    const input = args || {}
    const sourcePath = String(input.sourcePath || '').trim()
    if (!sourcePath) throw new Error('缺少参数 sourcePath：请给出原题目或解析稿的路径')
    const no = Number(input.no)
    if (!Number.isFinite(no)) throw new Error('缺少参数 no：请给出要详解的题号')

    const { absolute, kind, parsed } = await loadSource(sourcePath)
    const warnings = [...(parsed.warnings || [])]
    const fileStem = basename(absolute, extname(absolute))
    const base = (parsed.questions || []).find((question) => question.no === no)
    const stem = String(input.stem || '').trim() || (base ? base.stem : '')
    if (!stem) {
      const numbers = (parsed.questions || []).map((question) => question.no)
      throw new Error(
        '第 ' + no + ' 题的题干未知' +
          (numbers.length ? '（原题可选题号：' + numbers.join('、') + '）' : '') +
          '：请用 stem 提供题干文字',
      )
    }

    const options = toOptions(input.options, base ? base.options || [] : [])
    const answer = String(input.answer || '').trim() || (base ? base.answer : '') || ''
    const approach = String(input.approach || '').trim() || (base ? base.explanation : '') || ''
    const solution = String(input.solution || '').trim()
    if (!approach && !solution) {
      throw new Error('单题详解不能只有答案：请至少给出 approach（审题与思路）或 solution（详细解答）')
    }
    if (kind === 'image' && !solution) warnings.push('图片来源：详解依据你转写的题干生成，请核对关键公式')

    const detail = buildDetailBlocks({
      no,
      stem,
      options,
      answer,
      approach,
      solution,
      knowledge: input.knowledge || (base ? base.knowledge : []) || [],
      mistakes: input.mistakes || (base ? base.mistakes : []) || [],
      variants: input.variants || [],
      summary: input.summary || '',
      sourceName: basename(absolute),
      title: input.title || '',
      warnings,
    })

    const outputPath = input.outputPath
      ? resolve(String(input.outputPath))
      : join(dirname(absolute), fileStem + '第' + no + '题详解.docx')

    const buffer = buildDocxBuffer(detail.blocks, { title: detail.title })
    await mkdir(dirname(outputPath), { recursive: true })
    await writeFile(outputPath, buffer)

    return {
      outputPath,
      no,
      title: detail.title,
      variants: detail.stats.variants,
      bytes: buffer.length,
      warnings,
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
  ctx.effect(() => ctx.tools.register(exportTool), 'dsh-tmjx: tmjx_export_questions tool')
  ctx.effect(() => ctx.tools.register(explainTool), 'dsh-tmjx: tmjx_explain_question tool')
}
