/**
 * LaTeX → OMML (Word native equations).
 *
 * The booking workflow writes formulas back into Word: a stem like
 * `$x^{2}+\\frac{a}{b}$` becomes a real equation object, not the plain-text
 * approximation used in earlier versions. Only a deliberate subset is
 * supported — fractions, roots, super/subscripts, common symbols and text
 * runs — because the alternative is a full LaTeX engine. Anything outside the
 * subset returns null and the caller falls back to `latexToPlain`, so a
 * document always renders.
 */
import { xmlEscape } from './docx-read.js'

const SYMBOLS = {
  alpha: 'α', beta: 'β', gamma: 'γ', delta: 'δ', Delta: 'Δ', epsilon: 'ε', varepsilon: 'ε',
  zeta: 'ζ', eta: 'η', theta: 'θ', vartheta: 'ϑ', iota: 'ι', kappa: 'κ', lambda: 'λ',
  mu: 'μ', nu: 'ν', xi: 'ξ', pi: 'π', rho: 'ρ', sigma: 'σ', Sigma: 'Σ', tau: 'τ',
  upsilon: 'υ', phi: 'φ', varphi: 'φ', chi: 'χ', psi: 'ψ', omega: 'ω', Omega: 'Ω',
  Gamma: 'Γ', Theta: 'Θ', Lambda: 'Λ', Xi: 'Ξ', Pi: 'Π', Phi: 'Φ', Psi: 'Ψ',
  times: '×', cdot: '·', div: '÷', pm: '±', mp: '∓', le: '≤', leq: '≤', ge: '≥', geq: '≥',
  neq: '≠', ne: '≠', approx: '≈', equiv: '≡', sim: '∼', propto: '∝', infty: '∞',
  to: '→', rightarrow: '→', leftarrow: '←', leftrightarrow: '↔', Rightarrow: '⇒',
  rightleftharpoons: '⇌', degree: '°', circ: '°', angle: '∠', triangle: '△',
  parallel: '∥', perp: '⊥', prime: '′', therefore: '∴', because: '∵', in: '∈',
  notin: '∉', subset: '⊂', cup: '∪', cap: '∩', sum: '∑', prod: '∏', int: '∫',
  oint: '∮', partial: '∂', nabla: '∇', cdots: '⋯', ldots: '…', dots: '…', pm: '±',
  colon: ':', cdot: '·', ast: '∗', star: '⋆', bullet: '•', checkmark: '✓',
}

const TEXT_COMMANDS = new Set(['text', 'textrm', 'mathrm', 'textbf', 'mathbf', 'mathit', 'ce', 'operatorname', 'mbox'])

class Unsupported extends Error {}

class Parser {
  constructor(source) {
    this.source = String(source)
    this.index = 0
  }

  eof() {
    return this.index >= this.source.length
  }

  peek() {
    return this.source[this.index]
  }

  skipSpaces() {
    while (!this.eof() && /\s/.test(this.peek())) this.index++
  }

  run(text) {
    if (!text) return ''
    return '<m:r><m:t xml:space="preserve">' + xmlEscape(text) + '</m:t></m:r>'
  }

  /** Read the raw text inside {...} for \text-like commands. */
  rawGroup() {
    this.skipSpaces()
    if (this.peek() !== '{') throw new Unsupported('expected group')
    let depth = 0
    let start = -1
    for (; this.index < this.source.length; this.index++) {
      const ch = this.source[this.index]
      if (ch === '\\') {
        this.index++
        continue
      }
      if (ch === '{') {
        depth++
        if (depth === 1) start = this.index + 1
      } else if (ch === '}') {
        depth--
        if (depth === 0) {
          const text = this.source.slice(start, this.index)
          this.index++
          return text.replace(/\\ /g, ' ').replace(/\\%/g, '%')
        }
      }
    }
    throw new Unsupported('unbalanced text group')
  }

  parseGroupBody() {
    this.skipSpaces()
    if (this.peek() === '{') {
      this.index++
      const body = this.parseExpr(true)
      this.skipSpaces()
      if (this.peek() !== '}') throw new Unsupported('missing }')
      this.index++
      return body
    }
    return this.parseAtom()
  }

  parseAtom() {
    this.skipSpaces()
    if (this.eof()) throw new Unsupported('unexpected end')
    const ch = this.peek()

    if (ch === '{') {
      this.index++
      const body = this.parseExpr(true)
      this.skipSpaces()
      if (this.peek() !== '}') throw new Unsupported('missing }')
      this.index++
      return body
    }

    if (ch === '\\') {
      this.index++
      if (this.eof()) throw new Unsupported('dangling backslash')
      if (!/[a-zA-Z]/.test(this.peek())) {
        const symbol = this.peek()
        this.index++
        if (symbol === '(' || symbol === ')' || symbol === '[' || symbol === ']' || symbol === '|') return this.run(symbol)
        if (symbol === '{' || symbol === '}') return this.run(symbol)
        if (symbol === ' ') return this.run('\u00a0')
        return this.run(symbol)
      }
      let name = ''
      while (!this.eof() && /[a-zA-Z]/.test(this.peek())) {
        name += this.peek()
        this.index++
      }
      if (name === 'frac') {
        const numerator = this.parseGroupBody()
        const denominator = this.parseGroupBody()
        return '<m:f><m:num>' + numerator + '</m:num><m:den>' + denominator + '</m:den></m:f>'
      }
      if (name === 'sqrt') {
        this.skipSpaces()
        let degree = ''
        if (this.peek() === '[') {
          this.index++
          const start = this.index
          while (!this.eof() && this.peek() !== ']') this.index++
          degree = this.source.slice(start, this.index)
          this.index++
        }
        const body = this.parseGroupBody()
        const degreeXml = degree ? '<m:deg>' + new Parser(degree).parseAll() + '</m:deg>' : '<m:deg/>'
        const hide = degree ? '' : '<m:degHide m:val="1"/>'
        return '<m:rad><m:radPr>' + hide + '</m:radPr>' + degreeXml + '<m:e>' + body + '</m:e></m:rad>'
      }
      if (TEXT_COMMANDS.has(name)) {
        const text = this.rawGroup()
        return this.run(text)
      }
      if (name === 'left' || name === 'right') {
        this.skipSpaces()
        const delimiter = this.peek()
        this.index++
        return this.run(delimiter === '.' ? '' : delimiter)
      }
      if (name === 'quad' || name === 'qquad' || name === 'space') return this.run('\u00a0')
      if (name === 'overline' || name === 'bar') {
        const body = this.parseGroupBody()
        return '<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>' + body + '</m:e></m:bar>'
      }
      if (name === 'vec') {
        const body = this.parseGroupBody()
        return '<m:acc><m:accPr><m:chr m:val="⃗"/></m:accPr><m:e>' + body + '</m:e></m:acc>'
      }
      if (name === 'mathrm' || name === 'mathbf') {
        const text = this.rawGroup()
        return this.run(text)
      }
      const symbol = SYMBOLS[name]
      if (symbol) return this.run(symbol)
      throw new Unsupported('unknown command \\' + name)
    }

    if (ch === '^' || ch === '_') return '' // handled by parseWithScripts
    if (ch === '~') {
      this.index++
      return this.run('\u00a0')
    }
    if (ch === '&') throw new Unsupported('alignment')
    this.index++
    return this.run(ch)
  }

  parseWithScripts() {
    const base = this.parseAtom()
    let sub = ''
    let sup = ''
    for (;;) {
      this.skipSpaces()
      const ch = this.peek()
      if (ch === '^' && !sup) {
        this.index++
        sup = this.parseGroupBody()
      } else if (ch === '_' && !sub) {
        this.index++
        sub = this.parseGroupBody()
      } else {
        break
      }
    }
    if (sup && sub) return '<m:sSubSup><m:e>' + base + '</m:e><m:sub>' + sub + '</m:sub><m:sup>' + sup + '</m:sup></m:sSubSup>'
    if (sup) return '<m:sSup><m:e>' + base + '</m:e><m:sup>' + sup + '</m:sup></m:sSup>'
    if (sub) return '<m:sSub><m:e>' + base + '</m:e><m:sub>' + sub + '</m:sub></m:sSub>'
    return base
  }

  parseExpr(stopAtBrace = false) {
    let out = ''
    for (;;) {
      this.skipSpaces()
      if (this.eof()) break
      if (stopAtBrace && this.peek() === '}') break
      if (this.peek() === '^' || this.peek() === '_') {
        // a script with no visible base: attach to an empty run
        const base = '<m:r><m:t xml:space="preserve"></m:t></m:r>'
        let sub = ''
        let sup = ''
        while (this.peek() === '^' || this.peek() === '_') {
          if (this.peek() === '^') {
            this.index++
            sup = this.parseGroupBody()
          } else {
            this.index++
            sub = this.parseGroupBody()
          }
          this.skipSpaces()
        }
        out += this.wrapScripts(base, sub, sup)
        continue
      }
      out += this.parseWithScripts()
    }
    return out
  }

  wrapScripts(base, sub, sup) {
    if (sup && sub) return '<m:sSubSup><m:e>' + base + '</m:e><m:sub>' + sub + '</m:sub><m:sup>' + sup + '</m:sup></m:sSubSup>'
    if (sup) return '<m:sSup><m:e>' + base + '</m:e><m:sup>' + sup + '</m:sup></m:sSup>'
    if (sub) return '<m:sSub><m:e>' + base + '</m:e><m:sub>' + sub + '</m:sub></m:sSub>'
    return base
  }

  parseAll() {
    const body = this.parseExpr(false)
    this.skipSpaces()
    if (!this.eof()) throw new Unsupported('trailing input')
    return body
  }
}

/** Convert one LaTeX expression (without the `$` delimiters) to an OMML string, or null. */
export function latexToOmml(source) {
  const text = String(source || '').trim()
  if (!text) return null
  try {
    const body = new Parser(text).parseAll()
    if (!body) return null
    return '<m:oMath>' + body + '</m:oMath>'
  } catch {
    return null
  }
}

/** Split a string containing `$...$` into plain-text and math segments. */
export function splitMathText(value) {
  const text = String(value || '')
  const segments = []
  const pattern = /\$([^$]+)\$/g
  let last = 0
  let match
  while ((match = pattern.exec(text))) {
    if (match.index > last) segments.push({ text: text.slice(last, match.index) })
    segments.push({ math: match[1] })
    last = pattern.lastIndex
  }
  if (last < text.length) segments.push({ text: text.slice(last) })
  return segments
}
