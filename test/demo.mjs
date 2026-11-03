/**
 * Local end-to-end check for dsh-tmjx (run with the bundled Node).
 *
 * Reads the reference question sheet, takes the reference answers as fixtures,
 * exercises the two real tool bodies, and writes the generated booklet to
 * test/out/ so the layout can be inspected with python-docx and an Office app.
 */
import { readDocxParagraphs } from '../lib/docx-read.js'
import { parseQuestions } from '../lib/questions.js'
import { readTool, writeTool } from '../lib/index.js'

const SRC = 'D:/ai/有机化学/题目.docx'
const ANS = 'D:/ai/有机化学/题目及答案.docx'
const OUT = 'D:/ai/fairy/dsh-tmjx/test/out/题目解析.demo.docx'

const read = await readTool.execute({ path: SRC })
console.log('[read]', JSON.stringify({ count: read.count, title: read.title, warnings: read.warnings, first: read.questions[0] }, null, 2))

const answerSheet = parseQuestions(await readDocxParagraphs(ANS))
console.log('[answers]', answerSheet.questions.length, 'answered:', answerSheet.questions.filter((q) => q.answer).length)

const answers = answerSheet.questions
  .filter((q) => q.answer)
  .map((q) => ({
    no: q.no,
    answer: q.answer,
    explanation: q.explanation || '（略）',
    knowledge: q.knowledge,
    mistakes: q.no <= 3 ? ['把“几个 π 键”当成“几个 sp² 碳” → 按每个碳的成键类型逐个判断'] : [],
  }))

const result = await writeTool.execute({ sourcePath: SRC, outputPath: OUT, questions: answers })
console.log('[write]', JSON.stringify(result, null, 2))

// A deliberate miss must fail loudly (and name the missing numbers).
try {
  await writeTool.execute({ sourcePath: SRC, outputPath: OUT + '.missing.docx', questions: answers.slice(0, 3) })
  console.log('[missing-check] ERROR: expected a throw')
} catch (error) {
  console.log('[missing-check] ok:', error.message.slice(0, 120))
}
