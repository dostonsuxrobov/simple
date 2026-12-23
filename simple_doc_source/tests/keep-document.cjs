'use strict'
// Opens, edits and saves a document the way the app does (src/main.ts), without a window.
const assert = require('node:assert/strict')
const JSZip = require('jszip')

async function open(bytes, { keep: keeps = true } = {}) {
  const { prepareDocxForEditor } = await import('../src/docx-package.ts')
  const { ReviewReader, adoptReview } = await import('../src/docx-review.ts')
  const { DocxKeep } = await import('../src/docx-keep.ts')
  const { runImport } = await import('@forevka/wordcanvas/import')
  const reader = new ReviewReader()
  const keep = keeps ? new DocxKeep(bytes) : undefined
  const { doc, media } = runImport(await prepareDocxForEditor(bytes, reader, keep), undefined, { collectMediaBytes: true })
  keep?.adopt(doc)
  const review = adoptReview(doc, reader, '')
  const frozen = structuredClone(doc)
  keep?.start(frozen, structuredClone(review))
  return { doc, media, review, keep, bytes }
}

async function save({ doc, media, review, keep }, pictures = {}) {
  const { runExport } = await import('@forevka/wordcanvas/export')
  const { installMeasureHost } = await import('@forevka/wordcanvas/export/measure')
  await installMeasureHost()
  const images = { ...Object.fromEntries(media.map(({ src, bytes }) => [src, bytes])), ...pictures }
  const result = await keep.write(doc, review, {
    exportDocx: async (document) => new Uint8Array((await runExport(document, 'docx', images)).bytes),
    pictureBytes: async (source) => images[source],
  })
  await checkPackage(result.bytes)
  return result
}

// (The properties of a run may stand in any order.)
const ORDERED = ['w:pPr', 'w:tblPr', 'w:tcPr', 'w:sectPr', 'w:settings', 'w:lvl', 'w:style']

/** What Word checks before it opens a file. */
async function checkPackage(bytes) {
  const { parseXmlTree, writeXmlTree, collect, elements, attribute, resolveTarget, child } = await import('../src/docx-package.ts')
  const { sortChildren, clone } = await import('../src/docx-merge.ts')
  const zip = await JSZip.loadAsync(bytes)
  const types = await zip.file('[Content_Types].xml').async('string')
  const overrides = [...types.matchAll(/<Override\b[^>]*PartName="\/([^"]*)"/g)].map((match) => match[1])
  assert.equal(new Set(overrides).size, overrides.length, 'a part has one content type')
  for (const name of overrides) assert.ok(zip.file(name), name + ' has a content type and exists')
  const defaults = [...types.matchAll(/<Default\b[^>]*Extension="([^"]*)"/g)].map((match) => match[1].toLowerCase())
  assert.equal(new Set(defaults).size, defaults.length)
  const unique = { change: [], drawing: [], paragraph: [], control: [], bookmark: [], bookmarkName: [] }
  for (const name of Object.keys(zip.files)) {
    if (zip.files[name].dir || name === '[Content_Types].xml') continue
    assert.ok(overrides.includes(name) || defaults.includes(name.slice(name.lastIndexOf('.') + 1).toLowerCase()), name + ' has a content type')
    if (!/\.(?:xml|rels)$/.test(name)) continue
    const xml = await zip.file(name).async('string')
    const tree = parseXmlTree(xml)
    assert.doesNotMatch(xml, /simple-(?:block|control|keep|link|picture):/, name)
    if (name.endsWith('.rels')) {
      const source = name.replace('_rels/', '').replace(/\.rels$/, '')
      if (source) assert.ok(zip.file(source), source + ' exists for its relationships')
      const ids = collect(tree, 'Relationship').map((item) => attribute(item, 'Id'))
      assert.equal(new Set(ids).size, ids.length, 'relationship ids are unique in ' + name)
      for (const item of collect(tree, 'Relationship')) if (attribute(item, 'TargetMode') !== 'External') assert.ok(zip.file(resolveTarget(source, attribute(item, 'Target'))), attribute(item, 'Target') + ' exists (' + name + ')')
      continue
    }
    if (!/^word\/[^/]+\.xml$/.test(name)) continue
    const root = elements(tree)[0]
    for (const match of xml.matchAll(/<\/?([\w]+):|\s([\w]+):[\w]+=/g)) {
      const prefix = match[1] ?? match[2]
      if (!['xmlns', 'xml'].includes(prefix) && !new RegExp('xmlns:' + prefix + '=').test(xml)) assert.fail(prefix + ' is declared in ' + name)
    }
    for (const prefix of (attribute(root, 'mc:Ignorable') ?? '').split(/\s+/).filter(Boolean)) assert.match(root.attrs, new RegExp('xmlns:' + prefix + '='), 'an ignorable prefix is declared')
    const links = await zip.file(name.replace(/([^/]*)$/, '_rels/$1.rels'))?.async('string') ?? ''
    for (const [, id] of xml.matchAll(/\sr:(?:id|embed|link|pict|dm|lo|qs|cs)="([^"]*)"/g)) assert.ok(links.includes('Id="' + id + '"'), id + ' is a relationship of ' + name)
    const walk = (node, fallback) => {
      for (const kid of elements(node)) {
        if (ORDERED.includes(kid.name)) assert.equal(writeXmlTree(sortChildren(clone(kid))), writeXmlTree({ ...kid, kids: elements(kid) }), 'children of ' + kid.name + ' are in the order of the schema')
        if (kid.name === 'w:tc') assert.match(elements(kid).at(-1)?.name ?? '', /^w:(?:p|sdt)$/, 'a cell ends with a paragraph')
        if (kid.name === 'w:tr') assert.ok(collect(kid, 'w:tc').length, 'a row has cells')
        if (/^w:(?:p|tbl)$/.test(kid.name)) assert.match(node.name, /^(?:w:(?:body|tc|hdr|ftr|footnote|endnote|comment|sdtContent|txbxContent|customXml|docPartBody))$/, kid.name + ' in ' + node.name)
        if (kid.name === 'w:r') assert.notEqual(node.name, 'w:r')
        if (kid.name === 'w:hyperlink') assert.equal(collect({ ...kid, kids: kid.kids }, 'w:hyperlink').filter((other) => other !== kid).length, 0, 'a link is not in a link ' + writeXmlTree(node).slice(0, 1500))
        if (!fallback) {
          if (/^w:(?:ins|del|moveFrom|moveTo|\w+Change)$/.test(kid.name)) unique.change.push(attribute(kid, 'w:id'))
          if (kid.name === 'wp:docPr') unique.drawing.push(attribute(kid, 'id'))
          if (kid.name === 'w:p' && attribute(kid, 'w14:paraId') && name !== 'word/comments.xml') unique.paragraph.push(attribute(kid, 'w14:paraId'))
          if (kid.name === 'w:sdtPr' && child(kid, 'w:id')) unique.control.push(attribute(child(kid, 'w:id'), 'w:val'))
          if (kid.name === 'w:bookmarkStart') { unique.bookmark.push(attribute(kid, 'w:id')); unique.bookmarkName.push(attribute(kid, 'w:name')) }
        }
        walk(kid, fallback || kid.name === 'mc:Fallback')
      }
    }
    walk(tree, false)
    assert.deepEqual(collect(tree, 'w:bookmarkStart').map((mark) => attribute(mark, 'w:id')).sort(), collect(tree, 'w:bookmarkEnd').map((mark) => attribute(mark, 'w:id')).sort(), 'bookmarks have two ends in ' + name)
    for (const node of collect(tree, 'w:del')) assert.equal(collect(node, 'w:t').length + collect(node, 'w:instrText').length, 0, 'deleted text is w:delText')
    let depth = 0
    for (const node of collect(tree, 'w:fldChar')) {
      const type = attribute(node, 'w:fldCharType')
      depth += type === 'begin' ? 1 : type === 'end' ? -1 : 0
      assert.ok(depth >= 0, 'a field begins before it ends in ' + name)
    }
    assert.equal(depth, 0, 'every field ends in ' + name)
  }
  for (const [kind, ids] of Object.entries(unique)) assert.equal(new Set(ids).size, ids.length, kind + ' ids are unique: ' + ids)
}

const part = async (bytes, name) => await (await JSZip.loadAsync(bytes)).file(name)?.async('string')

/** Every paragraph of a document of the editor, also in tables, text boxes, headers and notes. */
function paragraphs(doc) {
  const out = []
  const walk = (blocks) => { for (const block of blocks ?? []) { if (block.kind === 'paragraph') out.push(block); if (block.kind === 'table') for (const row of block.rows) for (const cell of row.cells) walk(cell.blocks); if (block.text) walk(block.text.blocks) } }
  walk(doc.blocks)
  for (const band of Object.values(doc.section)) if (Array.isArray(band)) walk(band)
  for (const notes of [doc.footnotes, doc.endnotes]) for (const blocks of Object.values(notes ?? {})) walk(blocks)
  return out
}
const textOf = (block) => (block.runs ?? []).map((run) => run.text).join('')
const find = (doc, text) => { const found = paragraphs(doc).find((block) => textOf(block).includes(text)); assert.ok(found, 'a paragraph with ' + text); return found }

/** Puts text into a paragraph where the words before it end. */
function type(doc, after, text) {
  const block = find(doc, after)
  let at = textOf(block).indexOf(after) + after.length
  for (const run of block.runs) {
    if (at <= run.text.length) { run.text = run.text.slice(0, at) + text + run.text.slice(at); return block }
    at -= run.text.length
  }
  throw new Error('no place')
}
/** Takes text out of a paragraph. */
function erase(doc, text) {
  const block = find(doc, text)
  const from = textOf(block).indexOf(text)
  let at = 0
  for (const run of block.runs) {
    const [start, end] = [Math.max(0, from - at), Math.min(run.text.length, from + text.length - at)]
    at += run.text.length
    if (end > start) run.text = run.text.slice(0, start) + run.text.slice(end)
  }
  block.runs = block.runs.filter((run, index) => run.text || (index === 0 && block.runs.every((other) => !other.text)))
  return block
}

module.exports = { checkPackage, erase, find, open, paragraphs, part, save, textOf, type }
