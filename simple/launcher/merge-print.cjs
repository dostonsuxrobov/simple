'use strict'

// PDF pages from a merged Word document: Combine's own layout (combine-native.cjs) with what
// letters need besides: the header and footer on every page, and pictures in their Word size.
// Runs in the merge worker; the main process prints the page.

const { docxPrintJobs } = require('./combine-native.cjs')
const { attribute, parseXml, readPart } = require('./merge-docx.cjs')
const { openPackage } = require('./merge-zip.cjs')

const EMU_PER_INCH = 914400
/** Private characters that stand for the page number and the number of pages until the HTML is made. */
const PAGE = '\u{e010}'
const PAGES = '\u{e011}'
const NO_LINKS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'

const all = (node, found = []) => { for (const child of node.children) { found.push(child); if (child.name !== 'mc:Choice') all(child, found) } return found }

/** Gives the pictures of a converted part the size they have in Word. */
function sizePictures(html, xml) {
  const sizes = []
  for (const node of all(parseXml(xml))) {
    if (!/:(?:inline|anchor)$/.test(node.name)) continue
    const inside = all(node)
    if (!inside.some((child) => child.name === 'a:blip')) continue
    const extent = inside.find((child) => child.name.endsWith(':extent'))
    const tag = extent ? xml.slice(extent.start, extent.open) : ''
    sizes.push([attribute(tag, 'cx'), attribute(tag, 'cy')].map((value) => Number(value) / EMU_PER_INCH))
  }
  if ((html.match(/<img\b/g) || []).length !== sizes.length) return { html, sizes: [] }
  let index = 0
  return {
    sizes,
    html: html.replace(/<img\b/g, (tag) => {
      const [width, height] = sizes[index]
      index += 1
      return width > 0 && height > 0 ? `${tag} style="width:${width.toFixed(3)}in;height:${height.toFixed(3)}in"` : tag
    }),
  }
}

const ALIGN = { center: 'center', right: 'right', end: 'right', both: 'justify', distribute: 'justify' }
const ALIGNED = '\u{e012}'

/** Marks the paragraphs that are not aligned to the left, which Combine's layout leaves out; see alignParagraphs. */
function markAlignment(xml) {
  const inserts = []
  for (const node of all(parseXml(xml))) {
    const settings = node.word === 'p' && node.children.find((child) => child.word === 'pPr')
    const own = settings && settings.children.find((child) => child.word === 'jc')
    const align = own && ALIGN[attribute(xml.slice(own.start, own.open), 'val')]
    if (align) inserts.push([settings.end, `<${node.prefix}r><${node.prefix}t>${ALIGNED}${align[0]}</${node.prefix}t></${node.prefix}r>`])
  }
  let result = ''
  let at = 0
  for (const [place, mark] of inserts.sort((a, b) => a[0] - b[0])) { result += xml.slice(at, place) + mark; at = place }
  return result + xml.slice(at)
}

const alignParagraphs = (html) => html
  .replace(/<(p|h[1-6]|li)((?: [^>]*)?)>((?:<[^>]+>)*)\u{e012}([crj])/gu, (_match, tag, attributes, inside, letter) => `<${tag}${attributes} style="text-align:${{ c: 'center', r: 'right', j: 'justify' }[letter]}">${inside}`)
  .replace(/\u{e012}[crj]/gu, '')

const bodyOf = (html) => /<body>([^]*)<\/body>/.exec(html)?.[1] || ''

/** The header or footer of the document's last section as HTML, or null. */
async function pageEdge(parts, section, xml, links, kind) {
  const references = section.children.filter((child) => child.word === `${kind}Reference`).map((child) => xml.slice(child.start, child.open))
  const firstPage = section.children.some((child) => child.word === 'titlePg' && !/["'](?:0|false|off)["']/.test(xml.slice(child.start, child.open)))
  // One header is printed on every page: the usual one, or the first page's when only that has something in it.
  const wanted = ['default', ...(firstPage ? ['first'] : [])]
  for (const type of wanted) {
    const reference = references.find((tag) => (attribute(tag, 'type') || 'default') === type)
    const target = reference && links.get(attribute(reference, 'id'))
    const name = target && (target.startsWith('/') ? target.slice(1) : `word/${target}`)
    const part = name && parts.text(name)
    if (!part) continue
    const program = readPart(part, { fields: new Map(), notes: new Set() }, ([code]) => {
      const keyword = /^\s*(PAGE|NUMPAGES|SECTIONPAGES)\b/i.exec(typeof code === 'string' ? code : '')?.[1].toUpperCase()
      return keyword ? { type: 'number', page: keyword === 'PAGE' } : null
    })
    const text = program ? program.map((item) => (typeof item === 'string' ? item : item.value.page === undefined ? '' : `<${item.prefix}t>${item.value.page ? PAGE : PAGES}</${item.prefix}t>`)).join('') : part
    const root = parseXml(text).children.at(-1)
    if (!root || root.open === root.end) continue
    const colon = root.name.indexOf(':')
    const prefix = colon < 0 ? '' : root.name.slice(0, colon + 1)
    const wrapped = `<${prefix}document${text.slice(root.start + 1 + root.name.length, root.open)}<${prefix}body>${text.slice(root.open, root.close)}</${prefix}body></${prefix}document>`
    const folder = name.lastIndexOf('/') + 1
    const document = parts.with(new Map([
      ['word/document.xml', markAlignment(wrapped)],
      ['word/_rels/document.xml.rels', parts.text(`${name.slice(0, folder)}_rels/${name.slice(folder)}.rels`) || NO_LINKS],
    ]))
    const { jobs } = await docxPrintJobs(document, { name: kind })
    const { html, sizes } = sizePictures(alignParagraphs(bodyOf(jobs[0].html)), wrapped)
    if (!/<img\b/.test(html) && !html.replace(/<[^>]*>|&nbsp;|\s/g, '')) continue
    const lines = (html.match(/<\/(?:p|h[1-6]|tr)>|<br\b/g) || []).length
    return {
      html: html.replaceAll(PAGE, '<span class="pageNumber"></span>').replaceAll(PAGES, '<span class="totalPages"></span>'),
      height: lines * 0.21 + sizes.reduce((sum, [, height]) => sum + (height > 0 ? height : 0), 0),
    }
  }
  return null
}

/**
 * @param {Buffer} bytes a merged .docx
 * @param {string} name for the PDF's title
 * @returns {Promise<{html: string, options: object}>} one print job
 */
async function documentPrintJob(bytes, name) {
  const parts = openPackage(bytes)
  const xml = parts.text('word/document.xml')
  const tree = parseXml(xml)
  const [job] = (await docxPrintJobs(parts.with(new Map([['word/document.xml', markAlignment(xml)]])), { name })).jobs
  let { html } = sizePictures(alignParagraphs(job.html), xml)
  const options = { ...job.options }
  const section = all(tree).findLast((node) => node.word === 'sectPr')
  const page = /@page \{ size: \S+in (\S+)in; margin: (\S+)in (\S+)in (\S+)in (\S+)in; \}/.exec(html)
  if (section && page) {
    const links = new Map()
    const text = parts.text('word/_rels/document.xml.rels') || NO_LINKS
    for (const node of all(parseXml(text))) {
      const tag = text.slice(node.start, node.open)
      if (attribute(tag, 'Id') && !/external/i.test(attribute(tag, 'TargetMode') || '')) links.set(attribute(tag, 'Id'), attribute(tag, 'Target') || '')
    }
    const margins = section.children.find((child) => child.word === 'pgMar')
    const [paper, top, right, bottom, left] = page.slice(1).map(Number)
    const size = /font-size: ([\d.]+)pt/.exec(html)?.[1] || 11
    const font = (/body \{ margin: 0; font-family: ([^;]+);/.exec(html)?.[1] || 'Arial, sans-serif').replaceAll('"', "'")
    const edges = { header: top, footer: bottom }
    for (const kind of ['header', 'footer']) {
      const edge = await pageEdge(parts, section, xml, links, kind)
      if (!edge) continue
      const distance = Math.min(Math.max(Number(margins && attribute(xml.slice(margins.start, margins.open), kind)) / 1440 || 0.5, 0), paper / 4)
      // As in Word, a tall header moves the text down.
      edges[kind] = Math.min(Math.max(edges[kind], distance + edge.height + 0.1), paper / 3)
      options[`${kind}Template`] = `<style>#${kind}{padding:0!important}.${kind}-text{box-sizing:border-box;width:100%;padding:${kind === 'header' ? `${distance}in` : '0'} ${right}in ${kind === 'footer' ? `${distance}in` : '0'} ${left}in;font-family:${font};font-size:${size}pt;line-height:1.2;color:#000}.${kind}-text p{margin:0}.${kind}-text p:empty::before{content:"\\00a0"}.${kind}-text table{width:100%;border-collapse:collapse}.${kind}-text td{padding:0 5pt;vertical-align:top}.${kind}-text img{max-width:100%}.${kind}-text a{color:inherit}</style><div class="${kind}-text">${edge.html}</div>`
    }
    html = html.replace(page[0], page[0].replace(/margin: .*?;/, `margin: ${edges.header.toFixed(3)}in ${right}in ${edges.footer.toFixed(3)}in ${left}in;`))
  }
  return { html, options }
}

module.exports = { documentPrintJob }
