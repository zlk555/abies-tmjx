/**
 * End-to-end checks for the 0.4.0 iteration:
 *   1. solve a text question sheet into an analysis booklet;
 *   2. export a blank sheet back out of that analysis booklet (answers stripped);
 *   3. export a subset of questions with answer lines;
 *   4. write a single-question deep dive with variants.
 * All files land in test/out/iter/ so the layout can be inspected in Word.
 */
import { mkdir, readFile, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { readDocxParagraphs } from '../lib/docx-read.js'
import { parseQuestions } from '../lib/questions.js'
import { readTool, writeTool, exportTool, explainTool } from '../lib/index.js'
import { renderFigure, imageSize } from '../lib/figure.js'
import { latexToOmml } from '../lib/omml-write.js'
import { readZip } from '../lib/zip.js'

const OUT = join(process.cwd(), 'test', 'out', 'iter')

const SOURCE = `有机化学小测

1．下列物质中，属于烃的是（　　）
A．乙醇　　B．乙烯
C．乙酸　　D．葡萄糖

2．甲烷与氯气在光照条件下反应，生成的一氯代物有（　　）
A．1 种　　B．2 种
C．3 种　　D．4 种

3．写出乙烯与水加成生成乙醇的化学方程式：＿＿＿＿＿＿。
`

function assert(condition, message) {
  if (!condition) throw new Error('断言失败：' + message)
}

await rm(OUT, { recursive: true, force: true })
await mkdir(OUT, { recursive: true })
const sourcePath = join(OUT, '有机化学小测.txt')
await writeFile(sourcePath, SOURCE, 'utf8')

console.log('=== 1) read ===')
const read = await readTool.execute({ path: sourcePath })
console.log({ count: read.count, numbers: read.questions.map((q) => q.no) })
assert(read.count === 3, '应读出 3 题')

console.log('=== 2) write analysis booklet ===')
const analysis = await writeTool.execute({
  sourcePath,
  questions: [
    {
      no: 1,
      answer: 'B',
      explanation: '烃只含 C、H 两种元素；乙醇、乙酸含氧，葡萄糖是多羟基醛，均不是烃。',
      knowledge: ['烃的定义', '有机物分类'],
      mistakes: ['把含氧衍生物当烃 → 先看组成元素，再看官能团'],
    },
    {
      no: 2,
      answer: 'A',
      explanation: '甲烷四个氢等价，取代一个氢只得到一氯甲烷这一种产物。',
      knowledge: ['甲烷的取代反应', '等效氢'],
      mistakes: ['把“四个氢”当成四种产物 → 等价氢只算一种'],
    },
    {
      no: 3,
      answer: 'CH2=CH2 + H2O →(催化剂、加热) CH3CH2OH',
      explanation: '乙烯与水发生加成，双键打开，H 与 OH 分别加到两个碳上。',
      knowledge: ['烯烃的加成反应'],
      mistakes: ['漏写反应条件 → 加成需要催化剂并加热'],
    },
  ],
})
console.log(analysis)

console.log('=== 3) export blank sheet from the booklet ===')
const blank = await exportTool.execute({ sourcePath: analysis.outputPath })
console.log(blank)
assert(blank.stripped, '应识别为解析稿并剥离答案')
assert(blank.questions === 3, '应导出 3 题')
assert(blank.numbers.join(',') === '1,2,3', '题号应完整')
const blankParagraphs = await readDocxParagraphs(blank.outputPath)
const blankText = blankParagraphs.map((p) => p.text).join('\n')
assert(!blankText.includes('【答案】') && !blankText.includes('【解析】'), '导出稿不应含答案/解析')
const blankParsed = parseQuestions(blankParagraphs)
assert(blankParsed.questions.length === 3, '导出稿应能重新解析出 3 题')
assert(blankParsed.questions.every((q) => !q.answer), '导出稿每题都不应带答案')
console.log('空白卷题干：', blankParsed.questions.map((q) => q.stem))

console.log('=== 3b) export straight from the plain text source ===')
const fromText = await exportTool.execute({ sourcePath })
console.log(fromText)
assert(fromText.questions === 3 && fromText.stripped === false, '文字原题应原样导出 3 题')

console.log('=== 3c) export from a sheet with a trailing 参考答案 section ===')
const mixedPath = join(OUT, '含答案混排.txt')
await writeFile(
  mixedPath,
  '练习\n\n1．乙烯的官能团是（　　）\nA．碳碳双键　　B．羟基\n\n参考答案\n1．A\n',
  'utf8',
)
const mixed = await exportTool.execute({ sourcePath: mixedPath })
console.log(mixed)
const mixedText = (await readDocxParagraphs(mixed.outputPath)).map((p) => p.text).join('\n')
assert(mixed.stripped && mixed.questions === 1, '参考答案区应被剥离，只留 1 题')
assert(!mixedText.split('\n').includes('参考答案') && !mixedText.includes('1．A'), '导出稿不应含参考答案区')

console.log('=== 3d) export from a sheet with inline 【答案】 markers ===')
const inlinePath = join(OUT, '夹带答案.txt')
await writeFile(inlinePath, '小测\n\n1．水的化学式是（　　）\nA．H2O　　B．CO2\n【答案】A\n', 'utf8')
const inline = await exportTool.execute({ sourcePath: inlinePath })
console.log(inline)
const inlineText = (await readDocxParagraphs(inline.outputPath)).map((p) => p.text).join('\n')
assert(inline.stripped && inline.questions === 1, '夹带答案应被剥离，只留 1 题')
assert(
  !inlineText.split('\n').some((line) => line.trim() === '【答案】A' || line.trim().startsWith('【答案】')),
  '导出稿不应含【答案】标注',
)

console.log('=== 4) subset export with answer lines ===')
const subset = await exportTool.execute({
  sourcePath: analysis.outputPath,
  numbers: [2, 3],
  answerLines: true,
})
console.log(subset)
assert(subset.questions === 2 && subset.numbers.join(',') === '2,3', '题号筛选应生效')
const subsetText = (await readDocxParagraphs(subset.outputPath)).map((p) => p.text).join('\n')
assert(subsetText.includes('答：'), '应包含答题横线')

console.log('=== 5) single-question deep dive ===')
const detail = await explainTool.execute({
  sourcePath: analysis.outputPath,
  no: 2,
  approach: '先判断甲烷分子中有几种等效氢：四个氢处于正四面体的四个顶点，完全等价；再判断一氯代物的种类。',
  solution: '第一步：写出甲烷的结构式 CH4，四个 C—H 键完全等价。\n第二步：用一个 Cl 取代任意一个 H，得到的都是 CH3Cl。\n第三步：不存在第二种一氯代物，因此只有 1 种。',
  knowledge: ['等效氢的判断', '烷烃取代反应'],
  mistakes: ['把“4 个 H”当成“4 种产物” → 等效氢只算一种'],
  variants: [
    {
      stem: '乙烷的一氯代物有几种？（　　）',
      options: [
        { label: 'A', text: '1 种' },
        { label: 'B', text: '2 种' },
        { label: 'C', text: '3 种' },
        { label: 'D', text: '4 种' },
      ],
      answer: 'A',
      analysis: '乙烷两个甲基上的氢全部等价，取代任意一个氢只得到一种产物。',
    },
  ],
  summary: '判断一氯代物种类 = 数等效氢的种数：先看对称性，再看同一碳上的氢是否等价。',
})
console.log(detail)
assert(detail.variants === 1, '应写入 1 道变式')
const detailText = (await readDocxParagraphs(detail.outputPath)).map((p) => p.text).join('\n')
for (const expected of ['第2题详解', '二、审题与思路', '三、详细解答', '四、参考答案', '五、知识点', '六、易错点', '七、变式训练', '八、方法小结', '变式1．']) {
  assert(detailText.includes(expected), '详解稿应包含：' + expected)
}
assert(!detailText.includes('【答案】（待补）'), '应从解析稿继承答案')

console.log('=== 6) 自然语言入口：关键词找题 + 口语题号 ===')
const byKeyword = await explainTool.execute({
  sourcePath: analysis.outputPath,
  question: '甲烷那道题',
  approach: '先看甲烷有几种等效氢，再数一氯代物。',
  solution: '四个氢等价，取代任意一个都得 CH3Cl，故只有 1 种。',
})
console.log(byKeyword)
assert(byKeyword.no === 2, '关键词“甲烷那道题”应定位到第 2 题')

const byRange = await exportTool.execute({ sourcePath: analysis.outputPath, numbers: '第2-3题' })
console.log(byRange)
assert(byRange.questions === 2 && byRange.numbers.join(',') === '2,3', '“第2-3题”应解析为 2、3')

const byComma = await exportTool.execute({ sourcePath: analysis.outputPath, numbers: '1,3' })
assert(byComma.questions === 2 && byComma.numbers.join(',') === '1,3', '“1,3”应解析为两题')

console.log('=== 7) 公式与配图 ===')
assert(latexToOmml('x^{2}')?.includes('<m:sSup>'), 'x^2 应转成上标')
assert(latexToOmml('\\frac{a}{b}')?.includes('<m:f>'), 'frac 应转成分数')
assert(latexToOmml('\\sqrt{x}')?.includes('<m:rad>'), 'sqrt 应转成根式')
assert(latexToOmml('\\unknowncmd{x}') === null, '未知命令应回退为纯文本')

const png = renderFigure({
  width: 160,
  height: 120,
  primitives: [
    { type: 'polygon', points: [[20, 100], [80, 20], [140, 100]], fill: '#eeeeff' },
    { type: 'text', x: 30, y: 104, text: 'ABC', size: 3 },
  ],
})
assert(png.data[0] === 0x89 && png.data[1] === 0x50, '应生成 PNG')
const pngSize = imageSize(png.data, 'fig.png')
assert(pngSize.widthPx === 160 && pngSize.heightPx === 120, 'PNG 尺寸应正确')
const figurePath = join(OUT, 'triangle.png')
await writeFile(figurePath, png.data)

const mathPath = join(OUT, '数学小测.txt')
await writeFile(
  mathPath,
  '数学小测\n\n1．已知 $x^{2}+\\frac{a}{b}=1$，求 $x$ 的值（　　）\nA．1　　B．2\n\n2．如图，三角形面积是多少？（　　）\nA．3　　B．6\n',
  'utf8',
)

const mathAnalysis = await writeTool.execute({
  sourcePath: mathPath,
  questions: [
    { no: 1, answer: 'A', explanation: '移项得 $x^{2}=1-\\frac{a}{b}$，再开方。', knowledge: ['二次方程'], mistakes: [] },
    {
      no: 2,
      answer: 'B',
      explanation: '底乘高除以 2。',
      knowledge: ['三角形面积'],
      mistakes: [],
      figures: [{ caption: '图 1 三角形示意图', image: figurePath }],
    },
  ],
})
const zip = readZip(await readFile(mathAnalysis.outputPath))
const docXml = zip.get('word/document.xml').toString('utf8')
assert(docXml.includes('<m:oMath'), '解析册应包含 Word 原生公式')
assert(docXml.includes('<w:drawing>'), '解析册应嵌入图片')
assert([...zip.keys()].some((name) => name.startsWith('word/media/')), 'docx 应包含媒体部件')

const exportedMath = await exportTool.execute({ sourcePath: mathAnalysis.outputPath })
const zip2 = readZip(await readFile(exportedMath.outputPath))
const doc2 = zip2.get('word/document.xml').toString('utf8')
assert(doc2.includes('<m:oMath') && doc2.includes('<w:drawing>'), '原题卷应保留公式与图片')

const detailFigure = await explainTool.execute({
  sourcePath: mathAnalysis.outputPath,
  no: 2,
  approach: '先看底和高。',
  solution: '面积 $S=\\frac{1}{2}\\times 3\\times 4=6$。',
  figures: [
    {
      draw: { width: 200, height: 120, primitives: [{ type: 'line', x1: 20, y1: 100, x2: 180, y2: 100 }] },
      caption: '图 2 底边',
    },
  ],
})
const zip3 = readZip(await readFile(detailFigure.outputPath))
assert(zip3.get('word/document.xml').toString('utf8').includes('<w:drawing>'), '详解应嵌入现画的示意图')

console.log('\nRESULT: OK')
