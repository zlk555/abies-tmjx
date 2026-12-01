/**
 * Tiny raster figure engine — no dependencies.
 *
 * Question sheets often need a "simple picture": a geometry sketch, a function
 * curve, a bar chart, a flow diagram. Instead of calling an image service we
 * draw structured primitives into a pixel buffer and encode a real PNG. The
 * same spec is what the model fills in (`tmjx_make_figure` and the `figures`
 * option of the write tools), so a diagram can be previewed, corrected, and
 * then embedded into Word.
 *
 * Coordinates are in the spec's own pixel space (default 480×320); rendering
 * happens at 2× and is box-filtered down, which gives cheap anti-aliasing.
 * Labels use a built-in 3×5 bitmap font (ASCII only) — Chinese captions belong
 * in the document's caption line, not inside the picture.
 */
import { deflateSync } from 'node:zlib'

const SCALE = 2

const FONT = {
  '0': ['111', '101', '101', '101', '111'], '1': ['010', '110', '010', '010', '111'],
  '2': ['111', '001', '111', '100', '111'], '3': ['111', '001', '111', '001', '111'],
  '4': ['101', '101', '111', '001', '001'], '5': ['111', '100', '111', '001', '111'],
  '6': ['111', '100', '111', '101', '111'], '7': ['111', '001', '001', '001', '001'],
  '8': ['111', '101', '111', '101', '111'], '9': ['111', '101', '111', '001', '111'],
  A: ['111', '101', '111', '101', '101'], B: ['110', '101', '110', '101', '110'],
  C: ['111', '100', '100', '100', '111'], D: ['110', '101', '101', '101', '110'],
  E: ['111', '100', '110', '100', '111'], F: ['111', '100', '110', '100', '100'],
  G: ['111', '100', '101', '101', '111'], H: ['101', '101', '111', '101', '101'],
  I: ['111', '010', '010', '010', '111'], J: ['001', '001', '001', '101', '111'],
  K: ['101', '101', '110', '101', '101'], L: ['100', '100', '100', '100', '111'],
  M: ['101', '111', '111', '101', '101'], N: ['101', '111', '111', '111', '101'],
  O: ['111', '101', '101', '101', '111'], P: ['111', '101', '111', '100', '100'],
  Q: ['111', '101', '101', '111', '001'], R: ['111', '101', '110', '101', '101'],
  S: ['111', '100', '111', '001', '111'], T: ['111', '010', '010', '010', '010'],
  U: ['101', '101', '101', '101', '111'], V: ['101', '101', '101', '101', '010'],
  W: ['101', '101', '111', '111', '101'], X: ['101', '101', '010', '101', '101'],
  Y: ['101', '101', '010', '010', '010'], Z: ['111', '001', '010', '100', '111'],
  '+': ['000', '010', '111', '010', '000'], '-': ['000', '000', '111', '000', '000'],
  '=': ['000', '111', '000', '111', '000'], '/': ['001', '001', '010', '100', '100'],
  '.': ['000', '000', '000', '000', '010'], ',': ['000', '000', '000', '010', '100'],
  ':': ['000', '010', '000', '010', '000'], '(': ['010', '100', '100', '100', '010'],
  ')': ['010', '001', '001', '001', '010'], '<': ['001', '010', '100', '010', '001'],
  '>': ['100', '010', '001', '010', '100'], '°': ['111', '101', '111', '000', '000'],
  '×': ['000', '101', '010', '101', '000'], '·': ['000', '000', '010', '000', '000'],
  '△': ['000', '010', '101', '111', '000'], '%': ['101', '001', '010', '100', '101'],
  ' ': ['000', '000', '000', '000', '000'],
}

const NAMED_COLORS = {
  black: [0, 0, 0], white: [255, 255, 255], red: [204, 34, 34], blue: [24, 90, 189],
  green: [26, 128, 74], gray: [128, 128, 128], grey: [128, 128, 128], orange: [230, 126, 34],
}

function parseColor(value, fallback = [0, 0, 0]) {
  if (Array.isArray(value) && value.length === 3) return value.map((n) => clamp(n, 0, 255))
  const text = String(value || '').trim().toLowerCase()
  if (NAMED_COLORS[text]) return NAMED_COLORS[text]
  const match = /^#?([0-9a-f]{6})$/.exec(text)
  if (match) {
    const n = parseInt(match[1], 16)
    return [(n >> 16) & 255, (n >> 8) & 255, n & 255]
  }
  return fallback
}

function clamp(value, min, max) {
  const n = Number(value)
  if (!Number.isFinite(n)) return min
  return Math.max(min, Math.min(max, n))
}

function put(px, width, height, x, y, color) {
  if (x < 0 || y < 0 || x >= width || y >= height) return
  const at = (y * width + x) * 3
  px[at] = color[0]
  px[at + 1] = color[1]
  px[at + 2] = color[2]
}

function fillRect(px, width, height, x, y, w, h, color) {
  const x0 = Math.round(x)
  const y0 = Math.round(y)
  const x1 = Math.round(x + w)
  const y1 = Math.round(y + h)
  for (let yy = y0; yy < y1; yy++) {
    for (let xx = x0; xx < x1; xx++) put(px, width, height, xx, yy, color)
  }
}

function drawLine(px, width, height, x1, y1, x2, y2, color, thickness) {
  const half = Math.max(0, Math.floor((thickness - 1) / 2))
  const steps = Math.max(Math.abs(x2 - x1), Math.abs(y2 - y1), 1)
  for (let i = 0; i <= steps; i++) {
    const t = i / steps
    const x = Math.round(x1 + (x2 - x1) * t)
    const y = Math.round(y1 + (y2 - y1) * t)
    fillRect(px, width, height, x - half, y - half, thickness, thickness, color)
  }
}

function fillCircle(px, width, height, cx, cy, r, color) {
  const rr = Math.max(0, r)
  for (let y = -rr; y <= rr; y++) {
    for (let x = -rr; x <= rr; x++) {
      if (x * x + y * y <= rr * rr) put(px, width, height, Math.round(cx + x), Math.round(cy + y), color)
    }
  }
}

function strokeCircle(px, width, height, cx, cy, r, color, thickness) {
  const steps = Math.max(24, Math.round(r * 6))
  let prev = null
  for (let i = 0; i <= steps; i++) {
    const angle = (i / steps) * Math.PI * 2
    const point = [cx + Math.cos(angle) * r, cy + Math.sin(angle) * r]
    if (prev) drawLine(px, width, height, prev[0], prev[1], point[0], point[1], color, thickness)
    prev = point
  }
}

function fillPolygon(px, width, height, points, color) {
  if (!Array.isArray(points) || points.length < 3) return
  const ys = points.map((point) => point[1])
  const minY = Math.max(0, Math.floor(Math.min(...ys)))
  const maxY = Math.min(height - 1, Math.ceil(Math.max(...ys)))
  for (let y = minY; y <= maxY; y++) {
    const crossings = []
    for (let i = 0; i < points.length; i++) {
      const [x1, y1] = points[i]
      const [x2, y2] = points[(i + 1) % points.length]
      if ((y1 <= y && y2 > y) || (y2 <= y && y1 > y)) {
        crossings.push(x1 + ((y - y1) * (x2 - x1)) / (y2 - y1))
      }
    }
    crossings.sort((a, b) => a - b)
    for (let i = 0; i + 1 < crossings.length; i += 2) {
      fillRect(px, width, height, Math.ceil(crossings[i]), y, Math.max(1, Math.floor(crossings[i + 1] - crossings[i])), 1, color)
    }
  }
}

function drawText(px, width, height, x, y, text, color, size) {
  const cell = Math.max(1, Math.round(size))
  const advance = 4 * cell
  let cursor = x
  for (const raw of String(text)) {
    const glyph = FONT[raw.toUpperCase()] || FONT[raw] || FONT[' ']
    for (let row = 0; row < glyph.length; row++) {
      for (let col = 0; col < glyph[row].length; col++) {
        if (glyph[row][col] === '1') fillRect(px, width, height, cursor + col * cell, y + row * cell, cell, cell, color)
      }
    }
    cursor += advance
  }
}

function drawPrimitive(px, width, height, primitive, scale) {
  const prim = primitive || {}
  const color = parseColor(prim.color, [0, 0, 0])
  const thickness = Math.max(1, Math.round((prim.width || 2) * scale))
  const S = (value) => Number(value || 0) * scale
  switch (prim.type) {
    case 'line':
      drawLine(px, width, height, S(prim.x1), S(prim.y1), S(prim.x2), S(prim.y2), color, thickness)
      break
    case 'arrow': {
      const x1 = S(prim.x1), y1 = S(prim.y1), x2 = S(prim.x2), y2 = S(prim.y2)
      drawLine(px, width, height, x1, y1, x2, y2, color, thickness)
      const angle = Math.atan2(y2 - y1, x2 - x1)
      const size = Math.max(6, thickness * 4)
      const left = [x2 - Math.cos(angle - 0.45) * size, y2 - Math.sin(angle - 0.45) * size]
      const right = [x2 - Math.cos(angle + 0.45) * size, y2 - Math.sin(angle + 0.45) * size]
      fillPolygon(px, width, height, [[x2, y2], left, right], color)
      break
    }
    case 'rect':
      if (prim.fill) fillRect(px, width, height, S(prim.x), S(prim.y), S(prim.w), S(prim.h), parseColor(prim.fill))
      if (prim.stroke !== false) {
        const x = S(prim.x), y = S(prim.y), w = S(prim.w), h = S(prim.h)
        drawLine(px, width, height, x, y, x + w, y, color, thickness)
        drawLine(px, width, height, x + w, y, x + w, y + h, color, thickness)
        drawLine(px, width, height, x + w, y + h, x, y + h, color, thickness)
        drawLine(px, width, height, x, y + h, x, y, color, thickness)
      }
      break
    case 'circle':
      if (prim.fill) fillCircle(px, width, height, S(prim.cx), S(prim.cy), S(prim.r), parseColor(prim.fill))
      strokeCircle(px, width, height, S(prim.cx), S(prim.cy), S(prim.r), color, thickness)
      break
    case 'polygon': {
      const points = (prim.points || []).map((point) => [S(point[0]), S(point[1])])
      if (prim.fill) fillPolygon(px, width, height, points, parseColor(prim.fill))
      for (let i = 0; i < points.length; i++) {
        const next = points[(i + 1) % points.length]
        drawLine(px, width, height, points[i][0], points[i][1], next[0], next[1], color, thickness)
      }
      break
    }
    case 'polyline': {
      const points = (prim.points || []).map((point) => [S(point[0]), S(point[1])])
      for (let i = 0; i + 1 < points.length; i++) {
        drawLine(px, width, height, points[i][0], points[i][1], points[i + 1][0], points[i + 1][1], color, thickness)
      }
      break
    }
    case 'text':
      drawText(px, width, height, S(prim.x), S(prim.y), prim.text, color, prim.size || 2)
      break
    default:
      break
  }
}

function downscale(px, width, height, outWidth, outHeight, scale) {
  const out = new Uint8Array(outWidth * outHeight * 3)
  const area = scale * scale
  for (let y = 0; y < outHeight; y++) {
    for (let x = 0; x < outWidth; x++) {
      let r = 0, g = 0, b = 0
      for (let dy = 0; dy < scale; dy++) {
        for (let dx = 0; dx < scale; dx++) {
          const at = ((y * scale + dy) * width + (x * scale + dx)) * 3
          r += px[at]
          g += px[at + 1]
          b += px[at + 2]
        }
      }
      const at = (y * outWidth + x) * 3
      out[at] = Math.round(r / area)
      out[at + 1] = Math.round(g / area)
      out[at + 2] = Math.round(b / area)
    }
  }
  return out
}

function crcTable() {
  const table = new Uint32Array(256)
  for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    table[n] = c >>> 0
  }
  return table
}
const CRC_TABLE = crcTable()

function crc32(buffer) {
  let c = 0xffffffff
  for (let i = 0; i < buffer.length; i++) c = CRC_TABLE[(c ^ buffer[i]) & 0xff] ^ (c >>> 8)
  return (c ^ 0xffffffff) >>> 0
}

function pngChunk(type, data) {
  const length = Buffer.alloc(4)
  length.writeUInt32BE(data.length)
  const body = Buffer.concat([Buffer.from(type, 'ascii'), data])
  const crc = Buffer.alloc(4)
  crc.writeUInt32BE(crc32(body))
  return Buffer.concat([length, body, crc])
}

function encodePng(width, height, rgb) {
  const signature = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
  const ihdr = Buffer.alloc(13)
  ihdr.writeUInt32BE(width, 0)
  ihdr.writeUInt32BE(height, 4)
  ihdr[8] = 8
  ihdr[9] = 2
  const stride = width * 3
  const raw = Buffer.alloc((stride + 1) * height)
  for (let y = 0; y < height; y++) {
    raw[y * (stride + 1)] = 0
    Buffer.from(rgb.buffer, rgb.byteOffset + y * stride, stride).copy(raw, y * (stride + 1) + 1)
  }
  return Buffer.concat([
    signature,
    pngChunk('IHDR', ihdr),
    pngChunk('IDAT', deflateSync(raw)),
    pngChunk('IEND', Buffer.alloc(0)),
  ])
}

/**
 * Render a figure spec to a PNG.
 * @returns {{data: Buffer, ext: 'png', widthPx: number, heightPx: number}}
 */
export function renderFigure(spec = {}) {
  const width = clamp(spec.width || 480, 40, 1600)
  const height = clamp(spec.height || 320, 40, 1600)
  const W = width * SCALE
  const H = height * SCALE
  const background = parseColor(spec.background || '#ffffff', [255, 255, 255])
  const px = new Uint8Array(W * H * 3)
  for (let i = 0; i < W * H; i++) {
    px[i * 3] = background[0]
    px[i * 3 + 1] = background[1]
    px[i * 3 + 2] = background[2]
  }
  for (const primitive of spec.primitives || []) drawPrimitive(px, W, H, primitive, SCALE)
  const rgb = downscale(px, W, H, width, height, SCALE)
  return { data: encodePng(width, height, rgb), ext: 'png', widthPx: width, heightPx: height }
}

/** Natural pixel size of a PNG / JPEG / GIF buffer (fallback 400×300). */
export function imageSize(buffer, name = '') {
  const ext = String(name).toLowerCase().split('.').pop()
  try {
    if (buffer.length > 24 && buffer.readUInt32BE(0) === 0x89504e47) {
      return { widthPx: buffer.readUInt32BE(16), heightPx: buffer.readUInt32BE(20) }
    }
    if (buffer.length > 10 && buffer.toString('ascii', 0, 3) === 'GIF') {
      return { widthPx: buffer.readUInt16LE(6), heightPx: buffer.readUInt16LE(8) }
    }
    if (buffer.length > 4 && buffer[0] === 0xff && buffer[1] === 0xd8) {
      let offset = 2
      while (offset + 9 < buffer.length) {
        if (buffer[offset] !== 0xff) {
          offset++
          continue
        }
        const marker = buffer[offset + 1]
        const length = buffer.readUInt16BE(offset + 2)
        if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
          return { widthPx: buffer.readUInt16BE(offset + 7), heightPx: buffer.readUInt16BE(offset + 5) }
        }
        offset += 2 + length
      }
    }
  } catch {
    // fall through to the default
  }
  const lower = String(name).toLowerCase()
  if (lower.endsWith('.emf') || lower.endsWith('.wmf')) return { widthPx: 480, heightPx: 360 }
  return { widthPx: 400, heightPx: 300 }
}
