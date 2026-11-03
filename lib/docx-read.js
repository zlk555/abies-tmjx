/**
 * Word (.docx) paragraph reader.
 *
 * Only `word/document.xml` matters here: the plugin reads a question sheet and
 * does not need images, headers or fields. Paragraph text is recovered by
 * concatenating every <w:t> run (a phrase may be split across runs), and the
 * paragraph style id is kept so the caller can recognise Title/Heading 1 lines.
 */
import { readFile } from 'node:fs/promises'
import { readZip } from './zip.js'

const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }

export function xmlDecode(text) {
  return text.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (whole, g) => {
    if (g[0] === '#') {
      const cp = g[1] === 'x' || g[1] === 'X' ? parseInt(g.slice(2), 16) : parseInt(g.slice(1), 10)
      return Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : whole
    }
    return ENTITIES[g] ?? whole
  })
}

export function xmlEscape(text) {
  return String(text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
}

/** Read a .docx file and return [{ style, text }] in document order. */
export async function readDocxParagraphs(filePath) {
  const archive = await readFile(filePath)
  let files
  try {
    files = readZip(archive)
  } catch (error) {
    throw new Error('无法读取 Word 文件（' + filePath + '）：' + error.message)
  }
  const document = files.get('word/document.xml')
  if (!document) {
    throw new Error('这不是 Word 文档（缺少 word/document.xml）：' + filePath)
  }

  const xml = document.toString('utf8')
  const paragraphs = []
  const paragraphPattern = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g
  let match
  while ((match = paragraphPattern.exec(xml))) {
    const inner = match[1]
    const styleMatch = /<w:pStyle\s+w:val="([^"]+)"/.exec(inner)
    const pieces = []
    const tokenPattern = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\s*\/>|<w:br\s*\/>/g
    let token
    while ((token = tokenPattern.exec(inner))) {
      if (token[0].startsWith('<w:tab')) pieces.push('\t')
      else if (token[0].startsWith('<w:br')) pieces.push('\n')
      else pieces.push(xmlDecode(token[1]))
    }
    paragraphs.push({
      style: styleMatch ? styleMatch[1] : '',
      text: pieces.join('').replace(/[ \t]+$/g, ''),
    })
  }
  return paragraphs
}
