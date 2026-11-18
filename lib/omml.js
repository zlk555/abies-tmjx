/**
 * OMML (Word equation) to LaTeX converter.
 *
 * Word stores equations as `m:oMath` trees inside document.xml, not as an
 * image and not as plain text, so a text-only reader silently loses them.
 * This module converts the common constructs into inline LaTeX that the model
 * can read and the writer can render as plain readable text:
 *
 *   fraction  -> \frac{a}{b}          superscript -> x^{2}
 *   radical   -> \sqrt{x}             subscript   -> x_{i}
 *   delimiter -> \left( ... \right)   n-ary       -> \sum_{i}^{n} ...
 *   matrix    -> \begin{matrix}...    accents     -> \hat{x}, \bar{x}
 *
 * Unknown constructs degrade to their concatenated text, never to an error.
 */
import { child, childrenNamed, localName, textOf } from './xml.js'

const NARY_SYMBOL = { '∑': '\\sum', '∏': '\\prod', '∫': '\\int', '∬': '\\iint', '∭': '\\iiint', '∮': '\\oint', '⋃': '\\bigcup', '⋂': '\\bigcap' }
const ACCENT = { '̂': '\\hat', '̇': '\\dot', '̈': '\\ddot', '̄': '\\bar', '⃗': '\\vec', '̃': '\\tilde', '̌': '\\check', '̆': '\\breve' }

function escapeLatex(text) {
  return text
    .replace(/\\/g, '\\textbackslash{}')
    .replace(/([{}])/g, '\\$1')
    .replace(/([_^%&#$])/g, '\\$1')
}

function wrap(content) {
  const trimmed = (content || '').trim()
  if (!trimmed) return ''
  return /^[A-Za-z0-9\\{}^_().,+\-*/=<>|]+$/.test(trimmed) && !/[\\{}^_]/.test(trimmed) ? trimmed : '{' + trimmed + '}'
}

function convertNode(node) {
  if (!node) return ''
  const name = localName(node.tag)
  switch (name) {
    case 'oMath':
    case 'oMathPara':
    case 'e':
    case 'box':
    case 'borderBox':
    case 'groupChr':
    case 'phant':
      return convertChildren(node)
    case 'r': {
      const text = textOf(node)
      return text ? escapeLatex(text) : ''
    }
    case 'f': {
      const num = convertChildren(child(node, 'num'))
      const den = convertChildren(child(node, 'den'))
      return '\\frac{' + num + '}{' + den + '}'
    }
    case 'sSup': {
      const base = convertChildren(child(node, 'e'))
      const sup = convertChildren(child(node, 'sup'))
      return wrap(base) + '^{' + sup + '}'
    }
    case 'sSub': {
      const base = convertChildren(child(node, 'e'))
      const sub = convertChildren(child(node, 'sub'))
      return wrap(base) + '_{' + sub + '}'
    }
    case 'sSubSup': {
      const base = convertChildren(child(node, 'e'))
      const sub = convertChildren(child(node, 'sub'))
      const sup = convertChildren(child(node, 'sup'))
      return wrap(base) + '_{' + sub + '}^{' + sup + '}'
    }
    case 'sPre': {
      const base = convertChildren(child(node, 'e'))
      const sub = convertChildren(child(node, 'sub'))
      const sup = convertChildren(child(node, 'sup'))
      return '{}_{' + sub + '}^{' + sup + '}' + wrap(base)
    }
    case 'rad': {
      const body = convertChildren(child(node, 'e'))
      const degree = convertChildren(child(node, 'deg'))
      return degree ? '\\sqrt[' + degree + ']{' + body + '}' : '\\sqrt{' + body + '}'
    }
    case 'd': {
      const beg = child(node, 'dPr')?.attrs?.['m:begChr'] ?? child(node, 'dPr')?.attrs?.begChr ?? '('
      const end = child(node, 'dPr')?.attrs?.['m:endChr'] ?? child(node, 'dPr')?.attrs?.endChr ?? ')'
      const parts = childrenNamed(node, 'e').map((item) => convertChildren(item))
      return '\\left' + (beg || '.') + parts.join(' \\middle| ') + '\\right' + (end || '.')
    }
    case 'nary': {
      const pr = child(node, 'naryPr')
      const chr = (pr && (pr.attrs?.['m:chr'] ?? pr.attrs?.chr)) || '∑'
      const op = NARY_SYMBOL[chr] || '\\sum'
      const sub = convertChildren(child(node, 'sub'))
      const sup = convertChildren(child(node, 'sup'))
      const body = convertChildren(child(node, 'e'))
      return op + (sub ? '_{' + sub + '}' : '') + (sup ? '^{' + sup + '}' : '') + ' ' + body
    }
    case 'func': {
      const fname = convertChildren(child(node, 'fName'))
      const arg = convertChildren(child(node, 'e'))
      return (fname ? '\\operatorname{' + fname + '}' : '') + '{' + arg + '}'
    }
    case 'limLow': {
      const base = convertChildren(child(node, 'e'))
      const lim = convertChildren(child(node, 'lim'))
      return '\\underset{' + lim + '}{' + base + '}'
    }
    case 'limUpp': {
      const base = convertChildren(child(node, 'e'))
      const lim = convertChildren(child(node, 'lim'))
      return '\\overset{' + lim + '}{' + base + '}'
    }
    case 'acc': {
      const pr = child(node, 'accPr')
      const chr = (pr && (pr.attrs?.['m:chr'] ?? pr.attrs?.chr)) || '̂'
      const cmd = ACCENT[chr] || '\\hat'
      return cmd + '{' + convertChildren(child(node, 'e')) + '}'
    }
    case 'bar':
      return '\\overline{' + convertChildren(child(node, 'e')) + '}'
    case 'm': {
      const rows = childrenNamed(node, 'mr').map((row) =>
        childrenNamed(row, 'e').map((cell) => convertChildren(cell)).join(' & '),
      )
      return '\\begin{matrix}' + rows.join(' \\\\ ') + '\\end{matrix}'
    }
    case 'eqArr': {
      const rows = childrenNamed(node, 'e').map((row) => convertChildren(row))
      return '\\begin{aligned}' + rows.join(' \\\\ ') + '\\end{aligned}'
    }
    default:
      return convertChildren(node)
  }
}

function convertChildren(node) {
  if (!node) return ''
  let out = ''
  for (const item of node.children) out += convertNode(item)
  return out
}

/** Convert one m:oMath node to LaTeX source (without $ delimiters). */
export function oMathToLatex(node) {
  const latex = convertChildren(node).replace(/\s+/g, ' ').trim()
  if (!latex) {
    const fallback = textOf(node).replace(/\s+/g, ' ').trim()
    return fallback
  }
  return latex
}
