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
import { matchQuestions, parseNumberList, parseQuestions } from './questions.js'
import { buildBlocks, mergeAnalysis } from './analysis.js'
import { buildQuestionSheetBlocks, decoratePictureMarkers, normalizeQuestion, stripAnswerParagraphs } from './sheet.js'
import { buildDetailBlocks } from './detail.js'
import { renderFigure, imageSize } from './figure.js'
import { buildDocxBuffer } from './docx-write.js'

export const name = 'dsh-tmjx'
export const inject = ['tools', 'systemPrompt']

const INSTRUCTIONS = `## 题目解析模式（dsh-tmjx）

用户用日常说法提要求即可，不必说工具名，也不必按固定顺序——先判断他要哪几件事，然后直接做完，不要先反问“要不要生成文档”。

### 用户这么说 → 你就这么做

| 用户说法（各种口语都算） | 动作 |
| --- | --- |
| “看下这份题”“读一下卷子”“这题怎么做” | tmjx_read_questions 读题；有 media 或 kind=image 就逐张 read_image |
| “出解析”“做一遍”“生成答案”“整理成 Word”“按老样子来一份” | 逐题作答后 tmjx_write_analysis |
| “出白卷”“空白卷”“不带答案”“打印练习”“二刷”“把答案去掉”“拆回原题” | tmjx_export_questions |
| “第 3 题讲讲”“这题展开说”“详细点”“为什么选 C”“步骤再细些”“这题我不会” | tmjx_explain_question |
| “只要第 3、5 题”“前五题”“3 到 5 题”“再挑几题” | 导出/详解传 numbers；工具的 numbers 也接受“第3、5题”“3-5”这类写法 |
| “留答题横线”“空着让我写” | export + answerLines:true |
| “顺便来个变式”“举一反三”“有没有类似题” | 详解加 variants |
| “配个图”“画个示意图”“补个函数图象/几何图/流程图” | tmjx_make_figure 现画 PNG（可先给用户预览），再把路径放进 figures |
| “先出解析，再给我一份空白卷，第 3 题单独讲讲” | 按顺序做三件事，逐个 present |

同一句话里有多件事（尤其是“顺便”“再”“另外”）就全部做完，别只做第一件。

### 缺信息时怎么补（别硬编，也别空等）

- 没有题目文件：请他给路径，或把题干直接贴进对话；贴进来就先用 write 存成 .txt 再读。
- 只说“那道题/这个题”：对话里已有题干就直接拿去匹配；tmjx_explain_question 可以只传 question（如 question:“甲烷那道题”），工具按题干关键词找题；匹配到多题时，把「题号 + 题干摘要」列给他选，不猜。
- 只说“出个白卷”没给文件名：用本会话最近处理过的题目文件；没有就问他一句。
- 用户说“老样子/按上次格式”：沿用上次的输出目录与文档结构。

### 生成解析册的固定流程
1. 定位题目文件；贴进对话的题干先存成 .txt。
2. tmjx_read_questions 读题，返回 questions（题干、选项，公式为 $...$ LaTeX）、media（图片路径）、kind。
3. 有 media 或 kind=image：必须逐张 read_image 看，把题干/选项/公式如实转写；带 ocr.text/ocr.latex 可参考，但公式以 read_image 复核为准；看不清就写明。
4. 逐题作答：选择题给唯一正确项并说明其余项错因；其他题型给完整步骤与答案；不确定就写不确定点，不许编造。
5. 每题整理解析、知识点（具体概念）、易错点（“错误做法 → 正确认识”）。
6. tmjx_write_analysis：传 sourcePath + questions（no/answer/explanation/knowledge/mistakes）。扫描件/图片题每题必须带 stem（可选 options）；缺题会报错并列出题号。
7. present 生成结果，简述题量、最集中的易错点、最值得注意的 1~2 题。

### 两个附加产出
- **白卷**：tmjx_export_questions。传 sourcePath（原题或解析稿都行，解析稿会自动剥离答案区）；numbers 选题号，answerLines:true 加横线；默认「<原名>原题.docx」。
- **单题详解**：tmjx_explain_question。no 或 question 二选一；approach 写审题与思路，solution 写分步详解，knowledge/mistakes 照给；variants/summary 可选；默认「<原名>第N题详解.docx」。标准是“换个学生照着能做出来”。

### 公式与配图
- 读到的公式是 $...$ 包裹的 LaTeX：写回文档时原样保留，插件会排成 Word 原生公式（分数、根式、上下标、常见符号）。别在写文档前把公式改成纯文本。
- 原题里的图片已抽成 media；写解析册/原题卷时，题干或选项里的 [图: 文件名] 会自动替换成真实图片。扫描件题可用 figures[].image 引用磁盘上的图片。
- 需要给题目配示意图（几何图、函数曲线、流程图、柱状图）时：先调 tmjx_make_figure 画 PNG（可以先用 read_image 给用户看），确认后把路径放进 figures[].image；也可以直接用 figures[].draw 让写文档时现画。
- 图注写在 figures[].caption（居中放在图下）；中文说明不要指望画进图里，画布只支持 ASCII 标注。

### 硬性要求
- 绝不修改原题目文件。
- 扫描件/公式图必须先看再写；没看过的题不要假装读到内容。
- 知识点、易错点逐题给；没有典型易错点就写“本题无典型易错点”。
- 图片/扫描件导白卷没有文字可剥离，必须用 questions 传转写好的题干。
- 公式保留 $...$ 交给插件排版；图片必须真实嵌入或用 figures 生成，不许只写“（见图）”占位。
- 生成的文件都用 present 交给用户，并说清题号范围或讲解重点。
- 中文输出；符号与题目一致（如 sp²、SN2、E2）。`

const TEXT_EXTENSIONS = new Set(['.txt', '.md', '.markdown', '.text'])

const PRIMITIVE_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  required: ['type'],
  properties: {
    type: { type: 'string', enum: ['line', 'arrow', 'rect', 'circle', 'polygon', 'polyline', 'text'] },
    x1: { type: 'number' },
    y1: { type: 'number' },
    x2: { type: 'number' },
    y2: { type: 'number' },
    x: { type: 'number' },
    y: { type: 'number' },
    w: { type: 'number' },
    h: { type: 'number' },
    cx: { type: 'number' },
    cy: { type: 'number' },
    r: { type: 'number' },
    points: { type: 'array', items: { type: 'array', items: { type: 'number' } } },
    text: { type: 'string' },
    size: { type: 'number' },
    color: { type: 'string' },
    fill: { type: 'string' },
    stroke: { type: 'boolean' },
    width: { type: 'number' },
  },
}

const DRAW_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  properties: {
    width: { type: 'integer', description: '画布宽（像素，40~1600，默认 480）' },
    height: { type: 'integer', description: '画布高（像素，40~1600，默认 320）' },
    background: { type: 'string', description: '背景色，#rrggbb，默认白' },
    primitives: { type: 'array', description: '图元列表：line/arrow/rect/circle/polygon/polyline/text', items: PRIMITIVE_SCHEMA },
  },
  required: ['primitives'],
}

const FIGURES_SCHEMA = {
  type: 'array',
  description:
    '给这道题配的图（可选，可多张）。draw 用简单图元现画（几何图、函数曲线、流程图、柱状图等），' +
    'image 引用磁盘上已有图片；caption 是图注，会以居中文字放在图下。',
  items: {
    type: 'object',
    additionalProperties: false,
    properties: {
      caption: { type: 'string' },
      image: { type: 'string', description: '已有图片的绝对路径（png/jpg/gif/bmp）' },
      draw: DRAW_SCHEMA,
    },
  },
}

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
    '读取一份题目（.docx / .txt / .md，或扫描件图片）。用户说“看下这份题”“读一下卷子”“这题怎么做”时调用。' +
    '返回题号、题干、选项；Word 公式转成 $...$ LaTeX；' +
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
    '以及末尾的知识点/易错点汇总；正确选项加粗。题干、选项、解析里的 $...$ 公式会排成 Word 原生公式；' +
    '原题图片和本题的 figures（现画或引用图片）会嵌进文档。' +
    '用户说“出解析”“做一遍”“生成答案”“整理成 Word”时调用。' +
    '扫描件题（sourcePath 是图片或文档无文字）必须给每题传 stem（和可选 options）。' +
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
            figures: FIGURES_SCHEMA,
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

    const { absolute, kind, parsed, media } = await loadSource(sourcePath)
    const merged = mergeAnalysis({
      sourceQuestions: parsed.questions || [],
      answers: input.questions,
      allowIncomplete: input.allowIncomplete === true,
      isImageSource: kind === 'image',
    })

    const { assets } = await prepareMedia(media, [], '')
    for (const question of merged.questions) {
      const rawFigures = Array.isArray(question.figures) ? question.figures : []
      if (!rawFigures.length) {
        question.figures = []
        continue
      }
      const prepared = await prepareMedia(new Map(), rawFigures, String(question.no))
      for (const [name, asset] of prepared.assets) assets.set(name, asset)
      question.figures = prepared.figures
    }

    const booklet = buildBlocks({
      title: input.title || parsed.title || '题目解析',
      subtitle: input.subtitle || parsed.subtitle || '答案·解析·知识点·易错点',
      sourceName: basename(absolute),
      questions: merged.questions,
      warnings: [...(parsed.warnings || []), ...merged.warnings],
      media: assets,
    })

    const stem = basename(absolute, extname(absolute))
    const outputPath = input.outputPath
      ? resolve(String(input.outputPath))
      : join(dirname(absolute), stem + '解析.docx')

    const buffer = buildDocxBuffer(booklet.blocks, { title: booklet.title, media: assets })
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


/**
 * Collect source media and generated figures into one asset map plus the
 * figure descriptors the builders turn into image blocks.
 */
async function prepareMedia(media, figures, prefix) {
  const assets = new Map()
  if (media instanceof Map) {
    for (const [name, data] of media) {
      const size = imageSize(data, name)
      assets.set(name, { data, ext: String(name).split('.').pop().toLowerCase(), ...size })
    }
  }
  const resolved = []
  for (let index = 0; index < (Array.isArray(figures) ? figures.length : 0); index++) {
    const figure = figures[index] || {}
    if (figure.image) {
      const absolute = resolve(String(figure.image))
      const data = await readFile(absolute)
      const ext = (extname(absolute).slice(1).toLowerCase() || 'png')
      const name = 'fig_' + prefix + '_' + (index + 1) + '.' + ext
      const size = imageSize(data, absolute)
      assets.set(name, { data, ext, ...size })
      resolved.push({ name, widthPx: size.widthPx, heightPx: size.heightPx, caption: figure.caption || '' })
      continue
    }
    if (figure.draw) {
      const rendered = renderFigure(figure.draw)
      const name = 'fig_' + prefix + '_' + (index + 1) + '.png'
      assets.set(name, { data: rendered.data, ext: 'png', widthPx: rendered.widthPx, heightPx: rendered.heightPx })
      resolved.push({ name, widthPx: rendered.widthPx, heightPx: rendered.heightPx, caption: figure.caption || '' })
    }
  }
  return { assets, figures: resolved }
}

export const exportTool = {
  name: 'tmjx_export_questions',
  description:
    '从题目或解析稿导出「纯原题」Word：只保留题干与选项，自动剥离【答案】【解析】【知识点】【易错点】，' +
    '并截断文末「参考答案」区。用户说“出白卷”“空白卷”“不带答案”“打印练习”“二刷”“把答案去掉”“拆回原题”时调用。' +
    'numbers 可只导出指定题号（[3,5] 或“第3、5题”“3-5”都行），answerLines:true 为每题加答题横线。' +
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

    const { absolute, kind, parsed, paragraphs, media } = await loadSource(sourcePath)
    const warnings = [...(parsed.warnings || [])]
    const overrides = (Array.isArray(input.questions) ? input.questions : []).map(normalizeQuestion).filter(Boolean)
    const fileStem = basename(absolute, extname(absolute))
    const { assets } = await prepareMedia(media, [], '')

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

    if (Array.isArray(input.numbers) || typeof input.numbers === 'string') {
      const wanted = parseNumberList(input.numbers)
      if (wanted.length) {
        const available = new Set(questions.map((question) => question.no))
        const missing = wanted.filter((no) => !available.has(no))
        if (missing.length === wanted.length) {
          throw new Error('指定的题号都不在原题里：' + missing.join('、'))
        }
        if (missing.length) warnings.push('第 ' + missing.join('、') + ' 题不在原题里，已跳过')
        questions = questions.filter((question) => wanted.includes(question.no))
      }
    }

    if (!questions.length) {
      throw new Error('没有识别到可导出的题目：确认题干以「1．」「2．」开头，或先用 tmjx_read_questions 读一遍')
    }

    const decorated = decoratePictureMarkers(questions, assets)
    const selected = decorated.questions.map((question) => question.no)
    const numberTag = parseNumberList(input.numbers).length ? '第' + selected.join('、') + '题' : ''
    const sheet = buildQuestionSheetBlocks({
      title: input.title || parsed.title || fileStem + ' 原题',
      subtitle: input.subtitle || '原题 · 不含答案与解析',
      sourceName: basename(absolute),
      questions: decorated.questions,
      warnings: [...warnings, ...decorated.warnings],
      answerLines: input.answerLines === true,
      media: assets,
    })

    const outputPath = input.outputPath
      ? resolve(String(input.outputPath))
      : join(dirname(absolute), fileStem + numberTag + '原题.docx')

    const buffer = buildDocxBuffer(sheet.blocks, { title: sheet.title, media: assets })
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
    '题干/解析里的 $...$ 排成 Word 原生公式，figures 可现画示意图（也可引用图片）并嵌入。' +
    '用户说“讲讲第 N 题”“这题展开说”“详细点”“为什么选 C”“这题我不会”时调用；' +
    '有题号传 no，也可以只传 question（题干关键词，如“甲烷那道题”）让工具自动找题。' +
    '题干与答案优先从原题（或解析稿）取，可用 stem/options/answer 覆盖；扫描件请传 stem。' +
    '详解要写到「换个学生照着也能做出来」：点明条件、每步依据、易错分支与检验方法。默认输出「<原文件名>第N题详解.docx」。',
  parameters: {
    type: 'object',
    additionalProperties: false,
    required: ['sourcePath'],
    properties: {
      sourcePath: { type: 'string', description: '原题目或解析稿的绝对路径（.docx/.txt/.md，或图片）' },
      no: { type: 'integer', description: '要详解的题号；和 question 二选一即可' },
      question: { type: 'string', description: '题干关键词（不知道题号时用），如“甲烷那道题”“乙烯和水加成”；匹配到多题会列出候选题号' },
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
      figures: FIGURES_SCHEMA,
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
    const requestedNo = Number(input.no)
    const hasNo = input.no !== undefined && input.no !== null && input.no !== '' && Number.isFinite(requestedNo)
    const keyword = String(input.question || '').trim()
    const phraseNumbers = parseNumberList(keyword)
    const targetNo = hasNo ? requestedNo : phraseNumbers.length === 1 ? phraseNumbers[0] : NaN

    const { absolute, kind, parsed, media } = await loadSource(sourcePath)
    const warnings = [...(parsed.warnings || [])]
    const fileStem = basename(absolute, extname(absolute))
    const parsedQuestions = parsed.questions || []

    let base = Number.isFinite(targetNo) ? parsedQuestions.find((question) => question.no === targetNo) : undefined
    if (!base && keyword) {
      const matches = matchQuestions(parsedQuestions, keyword)
      const strong = matches.filter((item) => item.score >= 0.6)
      if (strong.length === 1) {
        base = strong[0].question
        warnings.push('按题干关键词「' + keyword + '」定位到第' + base.no + '题')
      } else if (strong.length > 1) {
        throw new Error(
          '「' + keyword + '」匹配到多道题：' +
            strong.slice(0, 6).map((item) => '第' + item.question.no + '题《' + item.question.stem.slice(0, 18) + '…》').join('；') +
            '。请用 no 指定题号。',
        )
      }
    }

    const no = base ? base.no : targetNo
    if (!Number.isFinite(no)) {
      throw new Error('请用 no 指定题号（也可以只用 question 按题干关键词找题）')
    }
    const stem = String(input.stem || '').trim() || (base ? base.stem : '')
    if (!stem) {
      const numbers = parsedQuestions.map((question) => question.no)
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

    const prepared = await prepareMedia(media, input.figures, 'detail' + no)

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
      figures: prepared.figures,
      summary: input.summary || '',
      sourceName: basename(absolute),
      title: input.title || '',
      warnings,
      media: prepared.assets,
    })

    const outputPath = input.outputPath
      ? resolve(String(input.outputPath))
      : join(dirname(absolute), fileStem + '第' + no + '题详解.docx')

    const buffer = buildDocxBuffer(detail.blocks, { title: detail.title, media: prepared.assets })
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

export const figureTool = {
  name: 'tmjx_make_figure',
  description:
    '用简单图元现画一张示意图并保存为 PNG：直线、箭头、矩形、圆、多边形、折线（函数曲线/折线图）和 ASCII 标注。' +
    '用户说“画个图”“给这题配个示意图”“补个函数图象/几何图/流程图”时调用；' +
    '画完可先用 read_image 给用户看，确认后再通过 tmjx_write_analysis / tmjx_explain_question 的 figures[].image 嵌入文档。' +
    '坐标是画布像素（默认 480×320），中文说明放 caption，别指望画在图上。',
  parameters: {
    type: 'object',
    additionalProperties: false,
    required: ['path', 'draw'],
    properties: {
      path: { type: 'string', description: '输出 PNG 的绝对路径' },
      draw: DRAW_SCHEMA,
    },
  },
  output: {
    schema: {
      type: 'object',
      properties: {
        path: { type: 'string' },
        width: { type: 'integer' },
        height: { type: 'integer' },
        bytes: { type: 'integer' },
      },
    },
    render(_args, value) {
      const payload = value || {}
      return [
        {
          type: 'text',
          text: '已生成图片：' + payload.path + '（' + payload.width + '×' + payload.height + '，' + payload.bytes + ' 字节）',
        },
      ]
    },
  },
  async execute(args) {
    const input = args || {}
    const path = resolve(String(input.path || '').trim())
    if (!input.path) throw new Error('缺少参数 path：请给出 PNG 输出路径')
    if (!input.draw || !Array.isArray(input.draw.primitives) || !input.draw.primitives.length) {
      throw new Error('缺少参数 draw.primitives：请给出要画的图元列表（line/arrow/rect/circle/polygon/polyline/text）')
    }
    const rendered = renderFigure(input.draw)
    await mkdir(dirname(path), { recursive: true })
    await writeFile(path, rendered.data)
    return { path, width: rendered.widthPx, height: rendered.heightPx, bytes: rendered.data.length }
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
  ctx.effect(() => ctx.tools.register(figureTool), 'dsh-tmjx: tmjx_make_figure tool')
}
