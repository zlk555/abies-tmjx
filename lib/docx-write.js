/**
 * Word (.docx) writer.
 *
 * Builds the analysis booklet in the same visual language as the user's
 * reference pair (题目.docx → 题目及答案.docx): a 黑体 centred title, a 楷体
 * subtitle, 宋体 body text at 1.35 line spacing with a two-character first-line
 * indent, 黑体 section headings, a bordered answer table and one question block
 * per problem. Only the parts a plain document needs are emitted, and every
 * XML string is escaped, so the result opens in Word and WPS without repair.
 */
import { writeZip } from './zip.js'
import { xmlEscape } from './docx-read.js'

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

function runXml(text, { bold = false, italic = false } = {}) {
  const props = []
  if (bold) props.push('<w:b/><w:bCs/>')
  if (italic) props.push('<w:i/><w:iCs/>')
  const rPr = props.length ? '<w:rPr>' + props.join('') + '</w:rPr>' : ''
  const parts = String(text).split('\n')
  return parts
    .map((piece, index) => {
      const lead = index === 0 ? '' : '<w:br/>'
      return '<w:r>' + rPr + lead + '<w:t xml:space="preserve">' + xmlEscape(piece) + '</w:t></w:r>'
    })
    .join('')
}

function paragraphXml(block) {
  const style = block.style || 'Normal'
  const props = ['<w:pStyle w:val="' + style + '"/>']
  if (block.align) props.push('<w:jc w:val="' + block.align + '"/>')
  if (block.indent === false) props.push('<w:ind w:firstLineChars="0" w:firstLine="0"/>')
  else if (block.leftChars) props.push('<w:ind w:leftChars="' + block.leftChars + '" w:firstLineChars="0" w:firstLine="0"/>')
  if (block.keepNext) props.push('<w:keepNext/>')
  if (block.spacingBefore) props.push('<w:spacing w:before="' + block.spacingBefore + '" w:after="' + (block.spacingAfter || 0) + '"/>')
  const runs = (block.runs && block.runs.length ? block.runs : [{ text: block.text || '' }])
    .map((run) => runXml(run.text, run))
    .join('')
  return '<w:p><w:pPr>' + props.join('') + '</w:pPr>' + runs + '</w:p>'
}

function tableXml(block) {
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
            runXml(text, { bold }) +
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

function blockXml(block) {
  if (block.kind === 'table') return tableXml(block)
  if (block.kind === 'title') return paragraphXml({ style: 'Title', text: block.text })
  if (block.kind === 'subtitle') return paragraphXml({ style: 'Subtitle', text: block.text })
  if (block.kind === 'heading') return paragraphXml({ style: 'Heading1', text: block.text })
  if (block.kind === 'bullet') {
    return paragraphXml({ style: 'Normal', leftChars: 200, runs: [{ text: '· ' + block.text }] })
  }
  return paragraphXml({
    style: 'Normal',
    text: block.text,
    runs: block.runs,
    indent: block.indent,
    keepNext: block.keepNext,
    align: block.align,
  })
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

function documentXml(blocks) {
  const footer = '<w:footerReference w:type="default" r:id="rId2"/>'
  const sectPr =
    '<w:sectPr>' + footer +
    '<w:pgSz w:w="11906" w:h="16838"/>' +
    '<w:pgMar w:top="1418" w:right="1701" w:bottom="1418" w:left="1701" w:header="851" w:footer="992" w:gutter="0"/>' +
    '<w:docGrid w:linePitch="312"/>' +
    '</w:sectPr>'
  return (
    XML_DECL +
    '<w:document xmlns:w="' + W_NS + '" xmlns:r="' + R_NS + '"><w:body>' +
    blocks.map(blockXml).join('') +
    sectPr +
    '</w:body></w:document>'
  )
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

function contentTypesXml() {
  return (
    XML_DECL +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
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

function documentRelsXml() {
  return (
    XML_DECL +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>' +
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

/** Build the .docx bytes for a list of layout blocks. */
export function buildDocxBuffer(blocks, { title } = {}) {
  const entries = [
    ['[Content_Types].xml', contentTypesXml()],
    ['_rels/.rels', packageRelsXml()],
    ['docProps/core.xml', coreXml(title)],
    ['word/document.xml', documentXml(blocks)],
    ['word/_rels/document.xml.rels', documentRelsXml()],
    ['word/styles.xml', stylesXml()],
    ['word/footer1.xml', footerXml()],
  ]
  return writeZip(entries)
}
