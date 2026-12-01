/**
 * Word (.docx) reader with formulas and pictures.
 *
 * Text-only extraction loses two things that matter for question sheets:
 * equations (stored as OMML, not text) and scanned content or formula images
 * (stored as media parts). This reader keeps both:
 *
 *   - paragraphs in document order, with inline formulas rendered as `$...$`
 *     LaTeX and pictures marked as `[图: image1.png]`;
 *   - the `word/media/*` parts, so the caller can extract images to disk and
 *     let a vision-capable model read them.
 */
import { readFile } from 'node:fs/promises'
import { readZip } from './zip.js'
import { parseXml, findAll, localName } from './xml.js'
import { oMathToLatex } from './omml.js'

export { decodeEntities as xmlDecode } from './xml.js'

export function xmlEscape(text) {
  return String(text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
}

function loadRels(files) {
  const relsXml = files.get('word/_rels/document.xml.rels')?.toString('utf8')
  const map = new Map()
  if (!relsXml) return map
  const tree = parseXml(relsXml)
  for (const rel of findAll(tree, 'Relationship')) {
    const id = rel.attrs.Id || rel.attrs.id
    const target = rel.attrs.Target || rel.attrs.target
    if (id && target) map.set(id, target)
  }
  return map
}

function findEmbed(node) {
  // Collect attributes breadth-first-ish, then prefer the relationship ids.
  // A drawing also carries wp:docPr id="1"; treating a bare `id` as the image
  // reference used to bind the picture to a non-existent relationship.
  const attrs = []
  const walk = (current) => {
    for (const item of current.children) {
      attrs.push(item.attrs || {})
      walk(item)
    }
  }
  walk(node)
  for (const item of attrs) if (item['r:embed']) return item['r:embed']
  for (const item of attrs) if (item['r:id']) return item['r:id']
  for (const item of attrs) if (item.embed) return item.embed
  for (const item of attrs) if (item.id) return item.id
  return undefined
}

/** Collect text, formulas and picture markers below one node, in order. */
function inlineText(node, rels, out) {
  for (const item of node.children) {
    const name = localName(item.tag)
    if (name === 'oMath') {
      const latex = oMathToLatex(item)
      if (latex) out.push('$' + latex + '$')
      continue
    }
    if (name === 'drawing' || name === 'pict') {
      const ref = findEmbed(item)
      const target = ref ? rels.get(ref) : undefined
      const file = target ? target.split('/').pop() : ''
      out.push(file ? '[图: ' + file + ']' : '[图]')
      continue
    }
    if (name === 't' || name === 'delText') {
      if (item.text) out.push(item.text)
      continue
    }
    if (name === 'tab') { out.push('\t'); continue }
    if (name === 'br' || name === 'cr') { out.push('\n'); continue }
    if (name === 'instrText') continue
    inlineText(item, rels, out)
  }
  return out
}

/** Read a .docx and return paragraphs plus its media parts. */
export async function readDocxRich(filePath) {
  const archive = await readFile(filePath)
  let files
  try {
    files = readZip(archive)
  } catch (error) {
    throw new Error('无法读取 Word 文件（' + filePath + '）：' + error.message)
  }
  const document = files.get('word/document.xml')
  if (!document) throw new Error('这不是 Word 文档（缺少 word/document.xml）：' + filePath)

  const rels = loadRels(files)
  const tree = parseXml(document.toString('utf8'))
  const paragraphs = []
  for (const node of findAll(tree, 'p')) {
    const styleNode = findAll(node, 'pStyle')[0]
    paragraphs.push({
      style: styleNode ? styleNode.attrs['w:val'] || styleNode.attrs.val || '' : '',
      text: inlineText(node, rels, []).join('').replace(/[ \t]+$/g, ''),
    })
  }

  const media = new Map()
  for (const [name, data] of files) {
    if (name.startsWith('word/media/')) media.set(name.split('/').pop(), data)
  }
  return { paragraphs, media }
}

/** Backwards-compatible paragraph-only reader. */
export async function readDocxParagraphs(filePath) {
  const { paragraphs } = await readDocxRich(filePath)
  return paragraphs
}
