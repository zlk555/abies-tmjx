/**
 * Minimal XML parser for WordprocessingML.
 *
 * Word's document.xml is machine-generated XML: no DTD, no CDATA, no entities
 * beyond the five predefined ones and numeric references. A tiny recursive
 * descent over a token stream is enough, keeps the plugin dependency-free, and
 * preserves child order (which the OMML converter needs).
 */

const TOKEN = /<!--[\s\S]*?-->|<\/([A-Za-z_][\w.:-]*)\s*>|<([A-Za-z_][\w.:-]*)((?:\s+[A-Za-z_][\w.:-]*\s*=\s*"[^"]*")*)\s*(\/?)>|([^<]+)/g
const ATTR = /([A-Za-z_][\w.:-]*)\s*=\s*"([^"]*)"/g

const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }

export function decodeEntities(text) {
  return text.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (whole, g) => {
    if (g[0] === '#') {
      const cp = g[1] === 'x' || g[1] === 'X' ? parseInt(g.slice(2), 16) : parseInt(g.slice(1), 10)
      return Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : whole
    }
    return ENTITIES[g] ?? whole
  })
}

export function localName(tag) {
  const colon = tag.indexOf(':')
  return colon === -1 ? tag : tag.slice(colon + 1)
}

function parseAttrs(source) {
  const attrs = {}
  let match
  ATTR.lastIndex = 0
  while ((match = ATTR.exec(source))) attrs[match[1]] = decodeEntities(match[2])
  return attrs
}

/** Parse XML text into a node tree: { tag, attrs, children, text }. */
export function parseXml(xml) {
  const root = { tag: '#root', attrs: {}, children: [], text: '' }
  const stack = [root]
  let match
  TOKEN.lastIndex = 0
  while ((match = TOKEN.exec(xml))) {
    const [whole, closeTag, openTag, attrSource, selfClose, text] = match
    if (whole.startsWith('<!--')) continue
    if (closeTag) {
      if (stack.length > 1) stack.pop()
      continue
    }
    if (openTag) {
      const node = { tag: openTag, attrs: parseAttrs(attrSource || ''), children: [], text: '' }
      stack[stack.length - 1].children.push(node)
      if (!selfClose) stack.push(node)
      continue
    }
    if (text !== undefined && text !== null) {
      stack[stack.length - 1].text += decodeEntities(text)
    }
  }
  return root
}

export function child(node, name) {
  if (!node) return undefined
  return node.children.find((item) => localName(item.tag) === name)
}

export function childrenNamed(node, name) {
  if (!node) return []
  return node.children.filter((item) => localName(item.tag) === name)
}

export function findFirst(node, name) {
  if (!node) return undefined
  if (localName(node.tag) === name) return node
  for (const item of node.children) {
    const found = findFirst(item, name)
    if (found) return found
  }
  return undefined
}

export function findAll(node, name, out = []) {
  if (!node) return out
  if (localName(node.tag) === name) out.push(node)
  for (const item of node.children) findAll(item, name, out)
  return out
}

/** Concatenate all m:t / w:t text below a node (used as a flattened fallback). */
export function textOf(node) {
  if (!node) return ''
  const name = localName(node.tag)
  if ((name === 't' || name === 'delText') && node.text) return node.text
  let out = ''
  for (const item of node.children) out += textOf(item)
  return out
}
