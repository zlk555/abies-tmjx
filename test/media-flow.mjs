/**
 * End-to-end checks for the media / formula path:
 *  1. read a docx with an image and OMML equations;
 *  2. read image-only input (a scan) and write the booklet from supplied stems;
 *  3. write from the docx source and confirm plain-text formulas in the output.
 */
import { readTool, writeTool } from '../lib/index.js'
import { readDocxParagraphs } from '../lib/docx-read.js'
import { parseQuestions } from '../lib/questions.js'

const FIXTURE = 'D:/ai/fairy/dsh-tmjx/test/out/扫描题.docx'
const SCAN = 'D:/ai/fairy/test-vision.png'

console.log('=== 1) read docx with image + formulas ===')
const read = await readTool.execute({ path: FIXTURE })
console.log(JSON.stringify({ kind: read.kind, count: read.count, hasFormulas: read.hasFormulas, media: read.media, warnings: read.warnings }, null, 1))

console.log('=== 2) read a scan image ===')
const scanRead = await readTool.execute({ path: SCAN })
console.log(JSON.stringify({ kind: scanRead.kind, count: scanRead.count, media: scanRead.media, warnings: scanRead.warnings }, null, 1))

console.log('=== 3) write from docx source ===')
const docxWrite = await writeTool.execute({
  sourcePath: FIXTURE,
  outputPath: 'D:/ai/fairy/dsh-tmjx/test/out/扫描题解析.docx',
  questions: [
    { no: 1, answer: 'A', explanation: '由 $x^{2}$ 与 $\\frac{a}{b}$ 的关系可得。', knowledge: ['速率方程'], mistakes: ['漏掉平方项'] },
    { no: 2, answer: 'B', explanation: '图片显示的是六元环。', knowledge: ['环烷烃'], mistakes: [] },
  ],
})
console.log(docxWrite)
const out = parseQuestions(await readDocxParagraphs(docxWrite.outputPath))
console.log('output stems:', out.questions.map((q) => q.stem))

console.log('=== 4) write from a scan (image source) ===')
const scanWrite = await writeTool.execute({
  sourcePath: SCAN,
  outputPath: 'D:/ai/fairy/dsh-tmjx/test/out/扫描件解析.docx',
  title: '扫描件测试',
  questions: [
    {
      no: 1,
      stem: '图中方框内的文字是什么？',
      options: [{ label: 'A', text: 'HELLO 123' }, { label: 'B', text: 'HELLO 456' }],
      answer: 'A',
      explanation: 'read_image 显示文字为 HELLO 123 Vision Test。',
      knowledge: ['图像识别'],
      mistakes: ['把 123 看成 456'],
    },
  ],
})
console.log(scanWrite)
