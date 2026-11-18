/**
 * Optional OCR fallback for pictures the model cannot read reliably.
 *
 * The plugin's primary path is vision: extract the picture, let the agent open
 * it with `read_image`. OCR is a fallback for low-resolution scans, formula
 * screenshots, or a text-only model. It is disabled until configured, and every
 * failure degrades to a warning — OCR never blocks reading a question sheet.
 *
 * Configuration is read on every call from (first wins per field):
 *   $DSH_HOME/tmjx-ocr.json   { "provider": "mathpix", "apiKey": "...", ... }
 *   TMJX_OCR_PROVIDER / TMJX_OCR_KEY / TMJX_OCR_APP_ID / TMJX_OCR_ENDPOINT
 *
 * Providers:
 *   mathpix  – POST https://api.mathpix.com/v3/text (app_id + app_key headers)
 *   simpletex – POST https://server.simpletex.cn/api/latex_ocr (token header, multipart)
 *   custom   – POST <endpoint> JSON {filename, mime, imageBase64}; expects {text|latex}
 */
import { readFile } from 'node:fs/promises'
import { homedir } from 'node:os'
import { join } from 'node:path'

const CONFIG_FILE = join(process.env.DSH_HOME || join(homedir(), '.dsh'), 'tmjx-ocr.json')
const DEFAULT_TIMEOUT_MS = 45000

export async function loadOcrConfig() {
  let file = {}
  try {
    file = JSON.parse(await readFile(CONFIG_FILE, 'utf8'))
  } catch {
    file = {}
  }
  const config = {
    provider: String(file.provider || process.env.TMJX_OCR_PROVIDER || 'none').toLowerCase(),
    apiKey: file.apiKey || process.env.TMJX_OCR_KEY || '',
    appId: file.appId || process.env.TMJX_OCR_APP_ID || '',
    endpoint: file.endpoint || process.env.TMJX_OCR_ENDPOINT || '',
    timeoutMs: Number(file.timeoutMs) > 0 ? Number(file.timeoutMs) : DEFAULT_TIMEOUT_MS,
  }
  return config
}

export function ocrEnabled(config) {
  return config && config.provider && config.provider !== 'none' && Boolean(config.apiKey)
}

function bufferOf(input) {
  return Buffer.isBuffer(input) ? input : Buffer.from(input)
}

function dataUri(buffer, mime) {
  return 'data:' + mime + ';base64,' + bufferOf(buffer).toString('base64')
}

async function postJson(url, headers, body, timeoutMs) {
  const response = await fetch(url, {
    method: 'POST',
    headers: { 'content-type': 'application/json', ...headers },
    body: JSON.stringify(body),
    signal: AbortSignal.timeout(timeoutMs),
  })
  const text = await response.text()
  if (!response.ok) throw new Error('OCR HTTP ' + response.status + '：' + text.slice(0, 200))
  try {
    return JSON.parse(text)
  } catch {
    throw new Error('OCR 返回的不是 JSON：' + text.slice(0, 200))
  }
}

async function postMultipart(url, headers, filePart, timeoutMs) {
  const boundary = '----tmjx' + Math.random().toString(16).slice(2)
  const head = Buffer.from(
    '--' + boundary + '\r\n' +
      'Content-Disposition: form-data; name="file"; filename="' + (filePart.filename || 'image.png') + '"\r\n' +
      'Content-Type: ' + filePart.mime + '\r\n\r\n',
  )
  const tail = Buffer.from('\r\n--' + boundary + '--\r\n')
  const response = await fetch(url, {
    method: 'POST',
    headers: { 'content-type': 'multipart/form-data; boundary=' + boundary, ...headers },
    body: Buffer.concat([head, bufferOf(filePart.data), tail]),
    signal: AbortSignal.timeout(timeoutMs),
  })
  const text = await response.text()
  if (!response.ok) throw new Error('OCR HTTP ' + response.status + '：' + text.slice(0, 200))
  try {
    return JSON.parse(text)
  } catch {
    throw new Error('OCR 返回的不是 JSON：' + text.slice(0, 200))
  }
}

async function viaMathpix(buffer, mime, config) {
  const body = {
    src: dataUri(buffer, mime),
    formats: ['text', 'latex_styled', 'mathml'],
    data_options: { include_latex: true, include_mathml: true },
  }
  const json = await postJson(
    'https://api.mathpix.com/v3/text',
    { app_id: config.appId, app_key: config.apiKey },
    body,
    config.timeoutMs,
  )
  return { text: json.text || '', latex: json.latex_styled || json.latex || '' }
}

async function viaSimpletex(buffer, mime, config) {
  const json = await postMultipart(
    'https://server.simpletex.cn/api/latex_ocr',
    { token: config.apiKey },
    { data: buffer, mime, filename: 'image.' + (mime.split('/')[1] || 'png') },
    config.timeoutMs,
  )
  const res = json.res || json.result || json
  return { text: res.text || '', latex: res.latex || res.latex_code || '' }
}

async function viaCustom(buffer, mime, config) {
  if (!config.endpoint) throw new Error('custom OCR 需要 endpoint（配置 endpoint 或 TMJX_OCR_ENDPOINT）')
  const json = await postJson(
    config.endpoint,
    { authorization: 'Bearer ' + config.apiKey },
    { filename: 'image', mime, imageBase64: bufferOf(buffer).toString('base64') },
    config.timeoutMs,
  )
  return { text: json.text || json.result || '', latex: json.latex || json.formula || '' }
}

/**
 * Run OCR on one image.
 * @returns {Promise<{provider: string, text: string, latex: string}>}
 */
export async function ocrImage(buffer, mime, config) {
  if (!ocrEnabled(config)) throw new Error('OCR 未配置')
  const provider = config.provider
  if (provider === 'mathpix') return { provider, ...(await viaMathpix(buffer, mime, config)) }
  if (provider === 'simpletex') return { provider, ...(await viaSimpletex(buffer, mime, config)) }
  if (provider === 'custom') return { provider, ...(await viaCustom(buffer, mime, config)) }
  throw new Error('未知的 OCR provider：' + provider)
}

/** OCR every extracted image; failures become warnings, never exceptions. */
export async function ocrMedia(images, config, limit = 12) {
  if (!ocrEnabled(config) || !images.length) return { images, warnings: [] }
  const warnings = []
  const out = []
  for (const [index, image] of images.entries()) {
    if (index >= limit) {
      warnings.push('图片超过 ' + limit + ' 张，其余未做 OCR：' + image.name)
      out.push(image)
      continue
    }
    try {
      const data = await readFile(image.path)
      const mime = 'image/' + (image.type === 'jpg' ? 'jpeg' : image.type)
      const result = await ocrImage(data, mime, config)
      out.push({ ...image, ocr: result })
    } catch (error) {
      warnings.push('OCR 失败（' + image.name + '）：' + String(error && error.message ? error.message : error))
      out.push(image)
    }
  }
  return { images: out, warnings }
}
