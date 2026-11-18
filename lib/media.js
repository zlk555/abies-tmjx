/**
 * Media extraction for scanned documents and formula pictures.
 *
 * Word stores every picture (including a whole scanned page) under
 * `word/media/`. The plugin writes those parts next to the source document so
 * the agent can open them with the global `read_image` tool; a vision-capable
 * model then reads the scan or the formula directly, with no OCR service and no
 * extra dependency.
 */
import { mkdir, writeFile } from 'node:fs/promises'
import { basename, dirname, extname, join } from 'node:path'

const RASTER = new Set(['.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp', '.tif', '.tiff'])
const VECTOR = new Set(['.emf', '.wmf', '.svg'])

/**
 * Write the document's media parts under `<source>.media/`.
 * @returns {Promise<{dir: string, images: Array<{name,path,bytes,type}>, skipped: string[]}>}
 */
export async function extractMedia(filePath, media) {
  const extension = extname(filePath)
  const stem = basename(filePath, extension)
  const dir = join(dirname(filePath), stem + '.media')
  const images = []
  const skipped = []
  if (!media || media.size === 0) return { dir, images, skipped }

  await mkdir(dir, { recursive: true })
  for (const [name, data] of media) {
    const ext = extname(name).toLowerCase()
    if (VECTOR.has(ext)) { skipped.push(name + '（矢量图，需转成 PNG 才能识别）'); continue }
    if (!RASTER.has(ext)) { skipped.push(name + '（不是图片）'); continue }
    const out = join(dir, name.replace(/[\\/:*?"<>|]/g, '_'))
    await writeFile(out, data)
    images.push({ name, path: out, bytes: data.length, type: ext.slice(1) })
  }
  return { dir, images, skipped }
}

/** Accept a standalone image file as the question sheet. */
export function isImagePath(filePath) {
  return RASTER.has(extname(filePath).toLowerCase())
}
