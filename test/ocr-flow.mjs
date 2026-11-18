/**
 * OCR fallback checks:
 *  1. a local custom endpoint returns text/latex → attached to media[].ocr;
 *  2. a dead endpoint only adds a warning, media is still returned;
 *  3. OCR disabled (default) leaves media untouched.
 */
import http from 'node:http'
import { readTool } from '../lib/index.js'

const FIXTURE = 'D:/ai/fairy/dsh-tmjx/test/out/扫描题.docx'

const server = http.createServer((req, res) => {
  let body = ''
  req.on('data', (chunk) => { body += chunk })
  req.on('end', () => {
    const parsed = JSON.parse(body || '{}')
    console.log('[ocr server] bytes:', (parsed.imageBase64 || '').length, 'mime:', parsed.mime)
    res.setHeader('content-type', 'application/json')
    res.end(JSON.stringify({ text: 'HELLO 123 Vision Test', latex: 'x^{2}+\\frac{a}{b}' }))
  })
})
await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve))
const port = server.address().port

delete process.env.TMJX_OCR_PROVIDER
const off = await readTool.execute({ path: FIXTURE })
console.log('disabled: ocr present =', Boolean(off.media[0] && off.media[0].ocr), '| warnings:', off.warnings.length)

process.env.TMJX_OCR_PROVIDER = 'custom'
process.env.TMJX_OCR_KEY = 'test-key'
process.env.TMJX_OCR_ENDPOINT = 'http://127.0.0.1:' + port + '/ocr'
const on = await readTool.execute({ path: FIXTURE })
console.log('enabled: ocr =', JSON.stringify(on.media[0].ocr), '| warnings:', on.warnings)

process.env.TMJX_OCR_ENDPOINT = 'http://127.0.0.1:1/ocr'
const dead = await readTool.execute({ path: FIXTURE })
console.log('dead endpoint: ocr =', Boolean(dead.media[0].ocr), '| warnings:', dead.warnings.filter((w) => w.includes('OCR')))

server.close()
