/**
 * Word (.docx) writer.
 *
 * Builds the analysis booklet in the same visual language as the user's
 * reference pair (题目.docx → 题目及答案.docx): a 黑体 centred title, a 楷体
 * subtitle, 宋体 body text at 1.35 line spacing with a two-character first-line
 * indent, 黑体 section headings, a bordered answer table and one question block
 * per problem. Only the parts a plain document needs are emitted, and every
 * XML string is escaped, so the result opens in Word and WPS without repair.
 *
 * Since 0.6.0 the writer also carries two richer things:
 *   - inline math: a run with `math` (the LaTeX between `$...$`) becomes a real
 *     Word equation (`m:oMath`); unsupported LaTeX falls back to plain text;
 *   - images: `media` is a Map of name → { data, ext, widthPx, heightPx }; runs
 *     reference an image by name and the writer adds the media parts and rels.
 */
import { writeZip } from './zip.js'
import { xmlEscape } from './docx-read.js'
import { latexToOmml } from './omml-write.js'
import { latexToPlain } from './analysis.js'

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'

const EMU_PER_PX = 9525
const MAX_IMAGE_WIDTH_EMU = 5000000
const MAX_IMAGE_HEIGHT_EMU = 4200000
const CONTENT_TYPE_BY_EXT = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
}

function runProps(run) {
  const props = []
  if (run.bold) props.push('<w:b/><w:bCs/>')
  if (run.italic) props.push('<w:i/><w:iCs/>')
  if (run.size) props.push('<w:sz w:val="' + Math.round(run.size) + '"/><w:szCs w:val="' + Math.round(run.size) + '"/>')
  return props.length ? '<w:rPr>' + props.join('') + '</w:rPr>' : ''
}

function textRunXml(text, propsXml) {
  const parts = String(text).split('\n')
  return parts
    .map((piece, index) => {
      const lead = index === 0 ? '' : '<w:br/>'
      return '<w:r>' + propsXml + lead + '<w:t xml:space="preserve">' + xmlEscape(piece) + '</w:t></w:r>'
    })
    .join('')
}

function imageRunXml(image, ctx) {
  const name = image && image.name
  const id = name && ctx ? ctx.refs.get(name) : null
  const asset = name && ctx ? ctx.media.get(name) : null
  if (!id || !asset) {
    return textRunXml('［图：' + (name || '未命名') + '］', '')
  }
  const naturalWidth = image.widthPx || asset.widthPx || 400
  const naturalHeight = image.heightPx || asset.heightPx || 300
  let cx = Math.round(naturalWidth * EMU_PER_PX)
  let cy = Math.round(naturalHeight * EMU_PER_PX)
  const scale = Math.min(1, MAX_IMAGE_WIDTH_EMU / cx, MAX_IMAGE_HEIGHT_EMU / cy)
  cx = Math.round(cx * scale)
  cy = Math.round(cy * scale)
  const docPrId = ctx.nextDocPr++
  const descr = xmlEscape(image.alt || '')
  return (
    '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
    '<wp:extent cx="' + cx + '" cy="' + cy + '"/>' +
    '<wp:effectExtent l="0" t="0" r="0" b="0"/>' +
    '<wp:docPr id="' + docPrId + '" name="Picture ' + docPrId + '" descr="' + descr + '"/>' +
    '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic><pic:nvPicPr><pic:cNvPr id="' + docPrId + '" name="' + xmlEscape(name) + '"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="' + id + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
  )
}

function runXml(run, ctx) {
  const item = typeof run === 'string' ? { text: run } : run || {}
  if (item.image) return imageRunXml(item.image, ctx)
  if (item.math) {
    const omml = latexToOmml(item.math)
    if (omml) return omml
    return textRunXml(latexToPlain('$' + item.math + '$'), runProps({ bold: item.bold }))
  }
  return textRunXml(item.text || '', runProps(item))
}

function paragraphXml(block, ctx) {
  const style = block.style || 'Normal'
  const props = ['<w:pStyle w:val="' + style + '"/>']
  if (block.align) props.push('<w:jc w:val="' + block.align + '"/>')
  if (block.indent === false) props.push('<w:ind w:firstLineChars="0" w:firstLine="0"/>')
  else if (block.leftChars) props.push('<w:ind w:leftChars="' + block.leftChars + '" w:firstLineChars="0" w:firstLine="0"/>')
  if (block.keepNext) props.push('<w:keepNext/>')
  if (block.spacingBefore) props.push('<w:spacing w:before="' + block.spacingBefore + '" w:after="' + (block.spacingAfter || 0) + '"/>')
  const runs = (block.runs && block.runs.length ? block.runs : [{ text: block.text || '' }])
    .map((run) => runXml(run, ctx))
    .join('')
  return '<w:p><w:pPr>' + props.join('') + '</w:pPr>' + runs + '</w:p>'
}

function tableXml(block, ctx) {
  const columns = block.columns || (block.rows[0] ? block.rows[0].length : 1)
  const totalPct = 5000
  const cellPct = Math.floor(totalPct / columns)
  const borders =
    '<w:tblBorders>' +
    ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
      .map((side) => '<w:' + side + ' w:val="single" w:sz="4" w:space="0" w:color="000000"/>')
      .join('') +
    '</w:tblBorders>'
  const grid = '<w:tblGrid>' + new Array(columns).fill('<w:gridCol w:w="' + Math.floor(8306 / columns) + '"/>').join('') + '</w:tblGrid>'

  const rows = block.rows
    .map((row) => {
      const cells = row
        .map((cell) => {
          const text = typeof cell === 'string' ? cell : cell.text || ''
          const bold = typeof cell === 'object' && cell.bold
          const align = (typeof cell === 'object' && cell.align) || 'center'
          return (
            '<w:tc><w:tcPr><w:tcW w:w="' + cellPct + '" w:type="pct"/><w:vAlign w:val="center"/></w:tcPr>' +
            '<w:p><w:pPr><w:jc w:val="' + align + '"/><w:ind w:firstLineChars="0" w:firstLine="0"/></w:pPr>' +
            textRunXml(text, bold ? '<w:rPr><w:b/><w:bCs/></w:rPr>' : '') +
            '</w:p></w:tc>'
          )
        })
        .join('')
      return '<w:tr>' + cells + '</w:tr>'
    })
    .join('')

  return (
    '<w:tbl><w:tblPr><w:tblW w:w="' + totalPct + '" w:type="pct"/><w:jc w:val="center"/>' +
    borders +
    '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>' +
    '</w:tblPr>' + grid + rows + '</w:tbl>'
  )
}

function blockXml(block, ctx) {
  if (block.kind === 'table') return tableXml(block, ctx)
  if (block.kind === 'title') return paragraphXml({ style: 'Title', text: block.text }, ctx)
  if (block.kind === 'subtitle') return paragraphXml({ style: 'Subtitle', text: block.text }, ctx)
  if (block.kind === 'heading') return paragraphXml({ style: 'Heading1', text: block.text }, ctx)
  if (block.kind === 'image') {
    return paragraphXml(
      {
        style: 'Normal',
        align: 'center',
        indent: false,
        keepNext: true,
        runs: [{ image: { name: block.name, widthPx: block.widthPx, heightPx: block.heightPx, alt: block.alt } }],
      },
      ctx,
    )
  }
  if (block.kind === 'caption') {
    return paragraphXml(
      { style: 'Normal', align: 'center', indent: false, runs: [{ text: block.text, size: 20 }] },
      ctx,
    )
  }
  if (block.kind === 'bullet') {
    return paragraphXml(
      { style: 'Normal', leftChars: 200, runs: block.runs && block.runs.length ? block.runs : [{ text: '· ' + block.text }] },
      ctx,
    )
  }
  return paragraphXml(
    {
      style: 'Normal',
      text: block.text,
      runs: block.runs,
      indent: block.indent,
      keepNext: block.keepNext,
      align: block.align,
    },
    ctx,
  )
}

function stylesXml() {
  return (
    XML_DECL +
    '<w:styles xmlns:w="' + W_NS + '">' +
    '<w:docDefaults><w:rPrDefault><w:rPr>' +
    '<w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>' +
    '<w:sz w:val="24"/><w:szCs w:val="24"/>' +
    '<w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/>' +
    '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:jc w:val="both"/><w:spacing w:line="324" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/>' +
    '<w:pPr><w:jc w:val="both"/><w:spacing w:line="324" w:lineRule="auto"/><w:ind w:firstLineChars="200"/></w:pPr>' +
    '<w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>' +
    '<w:pPr><w:jc w:val="center"/><w:spacing w:before="120" w:after="120" w:line="360" w:lineRule="auto"/><w:ind w:firstLineChars="0" w:firstLine="0"/></w:pPr>' +
    '<w:rPr><w:rFonts w:ascii="黑体" w:eastAsia="黑体" w:hAnsi="黑体"/><w:b/><w:bCs/><w:sz w:val="44"/><w:szCs w:val="44"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>' +
    '<w:pPr><w:jc w:val="center"/><w:spacing w:after="200"/><w:ind w:firstLineChars="0" w:firstLine="0"/></w:pPr>' +
    '<w:rPr><w:rFonts w:ascii="楷体" w:eastAsia="楷体" w:hAnsi="楷体"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>' +
    '<w:pPr><w:keepNext/><w:spacing w:before="280" w:after="140" w:line="360" w:lineRule="auto"/><w:ind w:firstLineChars="0" w:firstLine="0"/><w:outlineLvl w:val="0"/></w:pPr>' +
    '<w:rPr><w:rFonts w:ascii="黑体" w:eastAsia="黑体" w:hAnsi="黑体"/><w:b/><w:bCs/><w:sz w:val="28"/><w:szCs w:val="28"/><w:color w:val="000000"/></w:rPr></w:style>' +
    '</w:styles>'
  )
}

function documentXml(blocks, media) {
  const refs = new Map()
  const used = []
  let nextRelId = 3
  const ctx = {
    refs,
    media,
    nextDocPr: 1,
    useImage(name) {
      if (refs.has(name)) return refs.get(name)
      if (!media || !media.has(name)) return null
      const id = 'rId' + nextRelId++
      refs.set(name, id)
      used.push({ name, id, asset: media.get(name) })
      return id
    },
  }

  for (const block of blocks) {
    if (block.kind === 'image' && block.name) ctx.useImage(block.name)
    for (const run of block.runs || []) {
      if (run && run.image && run.image.name) ctx.useImage(run.image.name)
    }
  }

  const footer = '<w:footerReference w:type="default" r:id="rId2"/>'
  const sectPr =
    '<w:sectPr>' + footer +
    '<w:pgSz w:w="11906" w:h="16838"/>' +
    '<w:pgMar w:top="1418" w:right="1701" w:bottom="1418" w:left="1701" w:header="851" w:footer="992" w:gutter="0"/>' +
    '<w:docGrid w:linePitch="312"/>' +
    '</w:sectPr>'
  const xml =
    XML_DECL +
    '<w:document xmlns:w="' + W_NS + '" xmlns:r="' + R_NS + '" xmlns:wp="' + WP_NS + '" xmlns:a="' + A_NS + '" xmlns:pic="' + PIC_NS + '" xmlns:m="' + M_NS + '"><w:body>' +
    blocks.map((block) => blockXml(block, ctx)).join('') +
    sectPr +
    '</w:body></w:document>'
  return { xml, used }
}

function footerXml() {
  return (
    XML_DECL +
    '<w:ftr xmlns:w="' + W_NS + '"><w:p><w:pPr><w:jc w:val="center"/><w:ind w:firstLineChars="0" w:firstLine="0"/></w:pPr>' +
    '<w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>' +
    '<w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
    '<w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>' +
    '<w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t>1</w:t></w:r>' +
    '<w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>' +
    '</w:p></w:ftr>'
  )
}

function contentTypesXml(used) {
  const extensions = new Set()
  for (const { name } of used) {
    const ext = String(name).toLowerCase().split('.').pop()
    if (CONTENT_TYPE_BY_EXT[ext]) extensions.add(ext)
  }
  const defaults = [...extensions]
    .map((ext) => '<Default Extension="' + ext + '" ContentType="' + CONTENT_TYPE_BY_EXT[ext] + '"/>')
    .join('')
  return (
    XML_DECL +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    defaults +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '</Types>'
  )
}

function packageRelsXml() {
  return (
    XML_DECL +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    '</Relationships>'
  )
}

function documentRelsXml(used) {
  const images = used
    .map(
      ({ id, name }) =>
        '<Relationship Id="' + id + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/' + xmlEscape(name) + '"/>',
    )
    .join('')
  return (
    XML_DECL +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>' +
    images +
    '</Relationships>'
  )
}

function coreXml(title) {
  const stamp = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z')
  return (
    XML_DECL +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    '<dc:title>' + xmlEscape(title || '题目解析') + '</dc:title>' +
    '<dc:creator>dsh-tmjx</dc:creator>' +
    '<cp:lastModifiedBy>dsh-tmjx</cp:lastModifiedBy>' +
    '<dcterms:created xsi:type="dcterms:W3CDTF">' + stamp + '</dcterms:created>' +
    '<dcterms:modified xsi:type="dcterms:W3CDTF">' + stamp + '</dcterms:modified>' +
    '</cp:coreProperties>'
  )
}

/**
 * Build the .docx bytes for a list of layout blocks.
 * @param {Array} blocks
 * @param {{title?: string, media?: Map<string, {data: Buffer, ext: string, widthPx: number, heightPx: number}>}} options
 */
export function buildDocxBuffer(blocks, { title, media } = {}) {
  const assets = media instanceof Map ? media : new Map()
  const { xml, used } = documentXml(blocks, assets)
  const entries = [
    ['[Content_Types].xml', contentTypesXml(used)],
    ['_rels/.rels', packageRelsXml()],
    ['docProps/core.xml', coreXml(title)],
    ['word/document.xml', xml],
    ['word/_rels/document.xml.rels', documentRelsXml(used)],
    ['word/styles.xml', stylesXml()],
    ['word/footer1.xml', footerXml()],
  ]
  for (const { name, asset } of used) {
    entries.push(['word/media/' + name, asset.data])
  }
  return writeZip(entries)
}
