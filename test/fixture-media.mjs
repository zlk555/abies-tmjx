/**
 * Build a small .docx fixture containing a scanned-page image and Word
 * equations, then verify the reader sees both.
 */
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { writeZip } from '../lib/zip.js'
import { readDocxRich } from '../lib/docx-read.js'
import { parseQuestions } from '../lib/questions.js'

const OUT = 'D:/ai/fairy/dsh-tmjx/test/out'
await mkdir(OUT, { recursive: true })
const png = await readFile('D:/ai/fairy/test-vision.png')

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const run = (t) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const sup = (base, exp) => `<m:oMath><m:sSup><m:e>${run(base)}</m:e><m:sup>${run(exp)}</m:sup></m:sSup></m:oMath>`
const frac = (a, b) => `<m:oMath><m:f><m:num>${run(a)}</m:num><m:den>${run(b)}</m:den></m:f></m:oMath>`
const imageP = `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1000000" cy="400000"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rId5"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`

const document = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W}" xmlns:m="${M}" xmlns:r="${R}"><w:body>
<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr>${run('有机化学小测（扫描版）')}</w:p>
<w:p>${run('1．已知 ')}${sup('x', '2')}${run(' 与 ') }${frac('a', 'b')}${run('，求反应速率常数的关系式（　　）')}</w:p>
<w:p>${run('A．k = x^2　　B．k = a/b')}</w:p>
<w:p>${run('2．如图所示结构是（　　）')}</w:p>
${imageP}
<w:p>${run('A．苯　　B．环己烷')}</w:p>
</w:body></w:document>`

const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const packageRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>`

const path = join(OUT, '扫描题.docx')
await writeFile(
  path,
  writeZip([
    ['[Content_Types].xml', contentTypes],
    ['_rels/.rels', packageRels],
    ['word/document.xml', document],
    ['word/_rels/document.xml.rels', docRels],
    ['word/media/image1.png', png],
  ]),
)
console.log('fixture:', path)

const rich = await readDocxRich(path)
console.log('media parts:', [...rich.media.keys()])
const parsed = parseQuestions(rich.paragraphs)
for (const paragraph of rich.paragraphs) console.log('P:', JSON.stringify(paragraph.text))
for (const question of parsed.questions) console.log('Q', question.no, JSON.stringify(question.stem), question.options)
