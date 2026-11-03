/**
 * dsh-tmjx — 题目解析 mode.
 *
 * The mode composes two model tools and one prompt section:
 *   tmjx_read_questions   read a question sheet (.docx / .txt / .md) and return
 *                         the numbered stems and options the model must solve;
 *   tmjx_write_analysis   take the per-question answers the model produced and
 *                         write "<原题名>解析.docx" with an answer table, the
 *                         per-question explanation/knowledge/mistake blocks and
 *                         a summary of knowledge points and common mistakes.
 *
 * The document layout follows the user's reference pair (题目.docx →
 * 题目及答案.docx): 黑体 title, 楷体 subtitle, 宋体 body, 黑体 headings.
 */
import { access, mkdir, readFile, stat, writeFile } from 'node:fs/promises'
import { basename, dirname, extname, join, resolve } from 'node:path'

import { readDocxParagraphs } from './docx-read.js'
import { parseQuestions } from './questions.js'
import { buildBlocks, mergeAnalysis } from './analysis.js'
import { buildDocxBuffer } from './docx-write.js'

export const name = 'dsh-tmjx'
export const inject = ['tools', 'systemPrompt']

const INSTRUCTIONS = `## 题目解析模式（dsh-tmjx）

你当前处于「题目解析」模式。用户会给出一份题目（Word 文件、文本文件，或直接贴在对话里的题干）。你的任务是：逐题解出“原题目”，并把**答案、解析、知识点、易错点**整理成一份与原题目配套的 Word 文档——「<原题目名>解析.docx」。

固定流程：
1. 定位题目文件。用户给了文件路径就用它；用户只在对话里贴了题干，先用 write 工具把题干原样存成一份 .txt（或 .md）文件，再继续。
2. 调用 \`tmjx_read_questions\` 读取题目，逐条核对题号、题干与选项是否完整。若题号缺失、选项丢失、含图片或公式导致文字不全，先说明情况，并在解析中尽量补全，不要假装读到了没有的内容。
3. 逐题作答。
   - 选择题：给出唯一正确选项，说明该选项为什么对、其他选项为什么错。
   - 填空/判断/简答/计算/机理题：给出完整解答步骤与最终答案；需要时给出关键中间式。
   - 答案必须经过推导或核验；不确定的题要在解析里写明不确定点与依据，不许编造。
4. 为每题整理三项内容：
   - 解析：关键思路、判断依据、易错步骤（2~5 句，讲清“为什么”）。
   - 知识点：可多条，写成可复习的概念名（如「休克尔规则 4n+2」「SN1 与碳正离子稳定性」），不要写成空话。
   - 易错点：可多条，写成“错误做法 / 错误结论 → 正确认识”，具体到能自查。
5. 调用 \`tmjx_write_analysis\` 生成文档。传 \`sourcePath\`（原题目路径）+ \`questions\`（每题 no / answer / explanation / knowledge / mistakes）。工具会：
   - 从原题目重新提取题干与选项，保证与原题一字不差，并把正确选项加粗；
   - 自动生成「一、答案速查」表格、「二、逐题解析与知识点」、「三、知识点汇总」「四、易错点汇总」；
   - 缺题会直接报错并列出题号——补齐后重试即可（确实要出缺省版再传 allowIncomplete:true）。
6. 用 present 把生成的 docx 交给用户，并简述：题量、最集中的易错点、以及解答中最值得注意的 1~2 题。

硬性要求：
- 绝不修改原题目文件；输出默认放在原题目同目录，文件名在原名后加「解析」。
- 答案速查表的题号顺序必须与原文一致。
- 知识点、易错点必须逐题给出；没有典型易错点的题写“本题无典型易错点”，不要留空。
- 中文输出；术语与符号保持与题目一致（如 sp²、SN2、E2）。`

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

  const extension = extname(absolute).toLowerCase()
  let paragraphs
  if (extension === '.docx') {
    paragraphs = await readDocxParagraphs(absolute)
  } else if (TEXT_EXTENSIONS.has(extension)) {
    const text = await readFile(absolute, 'utf8')
    paragraphs = text.split(/\r?\n/).map((line) => ({ style: '', text: line }))
  } else {
    throw new Error('暂不支持 ' + (extension || '该') + ' 格式，请提供 .docx / .txt / .md 文件')
  }
  const parsed = parseQuestions(paragraphs)
  return { absolute, extension, parsed }
}

function describeQuestion(question, index) {
  const lines = [question.no + '．' + question.stem]
  const options = question.options || []
  for (let i = 0; i < options.length; i += 2) {
    const pair = options.slice(i, i + 2).map((option) => option.label + '．' + option.text)
    lines.push(pair.join('\u3000\u3000'))
  }
  if (question.answer && question.answer.trim()) lines.push('【答案】' + question.answer.trim())
  return lines.join('\n')
}

export const readTool = {
  name: 'tmjx_read_questions',
  description:
    '读取一份题目文件（.docx / .txt / .md），返回标题、题量与逐题的题干、选项（若原文件已带【答案】也会一并返回）。' +
    '用于「题目解析」模式的第一步：先看清原题目，再逐题作答。路径建议传绝对路径。',
  parameters: {
    type: 'object',
    additionalProperties: false,
    required: ['path'],
    properties: {
      path: {
        type: 'string',
        description: '题目文件的绝对路径（Windows 例：D:\\试卷\\题目.docx）',
      },
    },
  },
  output: {
    schema: {
      type: 'object',
      properties: {
        filePath: { type: 'string' },
        title: { type: 'string' },
        count: { type: 'integer' },
        headings: { type: 'array', items: { type: 'string' } },
        questions: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              no: { type: 'integer' },
              stem: { type: 'string' },
              options: {
                type: 'array',
                items: {
                  type: 'object',
                  properties: { label: { type: 'string' }, text: { type: 'string' } },
                },
              },
              answer: { type: 'string' },
            },
          },
        },
        warnings: { type: 'array', items: { type: 'string' } },
      },
    },
    render(_args, value) {
      const payload = value || {}
      const parts = []
      parts.push('文件：' + payload.filePath)
      if (payload.title) parts.push('标题：' + payload.title)
      parts.push('共 ' + (payload.count || 0) + ' 题')
      if ((payload.headings || []).length) parts.push('章节：' + payload.headings.join(' / '))
      parts.push('')
      for (const question of payload.questions || []) parts.push(describeQuestion(question))
      if ((payload.warnings || []).length) parts.push('\n提示：' + payload.warnings.join('；'))
      return [{ type: 'text', text: parts.join('\n') }]
    },
  },
  async execute(args) {
    const path = String((args && args.path) || '').trim()
    if (!path) throw new Error('缺少参数 path：请给出题目文件路径')
    const { absolute, parsed } = await loadSource(path)
    return {
      filePath: absolute,
      title: parsed.title || '',
      count: parsed.questions.length,
      headings: parsed.headings,
      questions: parsed.questions.map((question) => ({
        no: question.no,
        stem: question.stem,
        options: question.options.map((option) => ({ label: option.label, text: option.text })),
        answer: question.answer || '',
      })),
      warnings: parsed.warnings,
    }
  },
}

export const writeTool = {
  name: 'tmjx_write_analysis',
  description:
    '把逐题作答整理成「<原题目名>解析.docx」：从原题目重新提取题干与选项（正确项加粗），生成「答案速查」表格、' +
    '逐题【答案】【解析】【知识点】【易错点】，以及末尾的知识点/易错点汇总。' +
    '在「题目解析」模式里，先用 tmjx_read_questions 读题、逐题求解，再调用本工具。缺题会报错。',
  parameters: {
    type: 'object',
    additionalProperties: false,
    required: ['sourcePath', 'questions'],
    properties: {
      sourcePath: {
        type: 'string',
        description: '原题目文件路径（.docx / .txt / .md）；题干与选项将从它重新提取',
      },
      outputPath: {
        type: 'string',
        description: '输出路径；缺省为原题目同目录的「<原名>解析.docx」',
      },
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
            explanation: { type: 'string', description: '解析：思路、依据、易错步骤' },
            knowledge: { type: 'array', items: { type: 'string' }, description: '本题涉及的知识点，可多条' },
            mistakes: { type: 'array', items: { type: 'string' }, description: '本题典型易错点，可多条' },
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

    const { absolute, parsed } = await loadSource(sourcePath)
    if (!parsed.questions.length) {
      throw new Error('未能从「' + absolute + '」识别出题目：请确认题干以「1．」「2．」这类题号开头')
    }

    const merged = mergeAnalysis({
      sourceQuestions: parsed.questions,
      answers: input.questions,
      allowIncomplete: input.allowIncomplete === true,
    })

    const starterIndex = parsed.questions.findIndex((question) => question.no === 1)
    const sourceQuestions = merged.questions
    if (starterIndex > 0) {
      // Keep the source order; mergeAnalysis preserves it already.
      sourceQuestions.sort((a, b) => a.no - b.no)
    }

    const booklet = buildBlocks({
      title: input.title || parsed.title,
      subtitle: input.subtitle || parsed.subtitle || '答案·解析·知识点·易错点',
      sourceName: basename(absolute),
      questions: sourceQuestions,
      warnings: [...parsed.warnings, ...merged.warnings],
    })

    const extension = extname(absolute)
    const stem = basename(absolute, extension)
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
      warnings: booklet.stats.questions === merged.questions.length ? merged.warnings : merged.warnings,
    }
  },
}

export function apply(ctx) {
  ctx.effect(
    () =>
      ctx.systemPrompt.section({
        name: 'tmjx:workflow',
        order: 5200,
        text: INSTRUCTIONS,
      }),
    'dsh-tmjx: 题目解析模式指令',
  )
  ctx.effect(() => ctx.tools.register(readTool), 'dsh-tmjx: tmjx_read_questions tool')
  ctx.effect(() => ctx.tools.register(writeTool), 'dsh-tmjx: tmjx_write_analysis tool')
}
