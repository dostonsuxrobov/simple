const test = require('node:test')
const assert = require('node:assert/strict')
const JSZip = require('jszip')
const { repairDocxPackage } = require('../electron/docx-repair.cjs')

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const MS = 'http://schemas.microsoft.com/office'
const W14 = MS + '/word/2010/wordml'
const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="' + REL + '" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="' + W14 + '" mc:Ignorable="w14"'
const DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const PAGE = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64')
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'

const t = (text) => '<w:t xml:space="preserve">' + text + '</w:t>'
const run = (text, properties = '') => '<w:r>' + (properties ? '<w:rPr>' + properties + '</w:rPr>' : '') + t(text) + '</w:r>'
const paragraph = (inner, properties = '') => '<w:p>' + (properties ? '<w:pPr>' + properties + '</w:pPr>' : '') + inner + '</w:p>'
const who = (id, author = 'Anna Berg', date = '2024-03-01T10:20:30Z') => 'w:id="' + id + '" w:author="' + author + '" w:date="' + date + '"'
const ins = (id, inner, author, date) => '<w:ins ' + who(id, author, date) + '>' + inner + '</w:ins>'
const del = (id, text, author, date) => '<w:del ' + who(id, author, date) + '><w:r><w:delText xml:space="preserve">' + text + '</w:delText></w:r></w:del>'
const markIns = (id, author) => '<w:rPr><w:ins ' + who(id, author) + '/></w:rPr>'
const markDel = (id, author) => '<w:rPr><w:del ' + who(id, author) + '/></w:rPr>'
const from = (id) => '<w:commentRangeStart w:id="' + id + '"/>'
const to = (id) => '<w:commentRangeEnd w:id="' + id + '"/><w:r><w:commentReference w:id="' + id + '"/></w:r>'
const image = '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="952500" cy="952500"/><wp:docPr id="7" name="picture"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="7" name="picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
const cell = (inner) => '<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' + inner + '</w:tc>'
const row = (cells, properties = '') => '<w:tr>' + (properties ? '<w:trPr>' + properties + '</w:trPr>' : '') + cells.join('') + '</w:tr>'
const table = (rows) => '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' + rows.join('') + '</w:tbl>'

/** A comment as Word writes it. */
const comment = (id, text, { author = 'Anna Berg', initials = 'AB', date = '2024-03-01T10:20:30Z', paraId = (0x10000000 + id).toString(16).toUpperCase() } = {}) =>
  '<w:comment ' + who(id, author, date) + ' w:initials="' + initials + '"><w:p w14:paraId="' + paraId + '"><w:pPr><w:pStyle w:val="CommentText"/></w:pPr><w:r><w:annotationRef/></w:r>' + run(text) + '</w:p></w:comment>'
const paraId = (id) => (0x10000000 + id).toString(16).toUpperCase()

async function docx({ body, comments = [], extended = '', parts = {}, rels = [], types = '', section = PAGE }) {
  const zip = new JSZip()
  const relationships = [...rels]
  let overrides = types
  const add = (name, type, xml) => {
    zip.file('word/' + name + '.xml', DECLARATION + xml)
    relationships.push([type, name + '.xml'])
    overrides += '<Override PartName="/word/' + name + '.xml" ContentType="' + TYPE + name + '+xml"/>'
  }
  if (comments.length) add('comments', REL + '/comments', '<w:comments ' + NS + '>' + comments.join('') + '</w:comments>')
  if (extended) add('commentsExtended', MS + '/2011/relationships/commentsExtended', '<w15:commentsEx xmlns:w15="' + MS + '/word/2012/wordml">' + extended + '</w15:commentsEx>')
  if (body.includes('rIdImage')) { zip.file('word/media/image1.png', PNG); relationships.push([REL + '/image', 'media/image1.png', 'rIdImage']) }
  zip.file('[Content_Types].xml', DECLARATION + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="' + TYPE + 'document.main+xml"/>' + overrides + '</Types>')
  zip.file('_rels/.rels', DECLARATION + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + REL + '/officeDocument" Target="word/document.xml"/></Relationships>')
  zip.file('word/document.xml', DECLARATION + '<w:document ' + NS + '><w:body>' + body + '<w:sectPr>' + section + '</w:sectPr></w:body></w:document>')
  zip.file('word/_rels/document.xml.rels', DECLARATION + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + relationships.map(([type, target, id], index) => '<Relationship Id="' + (id ?? 'rId' + (index + 10)) + '" Type="' + (type.includes(':') ? type : REL + '/' + type) + '" Target="' + target + '"/>').join('') + '</Relationships>')
  for (const [name, content] of Object.entries(parts)) zip.file(name, content)
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

/** Opens a file the way the app does: the document, its review items and what was not kept. */
async function open(bytes, localAuthor = '') {
  const { prepareDocxForEditor } = await import('../src/docx-package.ts')
  const { ReviewReader, adoptReview } = await import('../src/docx-review.ts')
  const { runImport } = await import('@forevka/wordcanvas/import')
  const reader = new ReviewReader()
  const { doc, media } = runImport(await prepareDocxForEditor(bytes, reader), undefined, { collectMediaBytes: true })
  const review = adoptReview(doc, reader, localAuthor)
  assert.doesNotMatch(JSON.stringify(doc), new RegExp(reader.pair[0]), 'no token stays in the document')
  return { doc, media, review, unkept: reader.unkept }
}

/** Saves the way the app does, and checks that the package is sound. */
async function save({ doc, media, review }, original) {
  const { carryPackageParts } = await import('../src/docx-package.ts')
  const { markForExport, writeReview } = await import('../src/docx-review.ts')
  const { runExport } = await import('@forevka/wordcanvas/export')
  const { installMeasureHost } = await import('@forevka/wordcanvas/export/measure')
  await installMeasureHost()
  const before = JSON.stringify(doc)
  const marked = markForExport(doc, review)
  assert.equal(JSON.stringify(doc), before, 'the open document is not changed by a save')
  let { bytes: written } = await runExport(marked?.document ?? doc, 'docx', Object.fromEntries((media ?? []).map(({ src, bytes }) => [src, bytes])))
  written = new Uint8Array(written)
  if (marked) written = await writeReview(written, marked.plan, original)
  const bytes = new Uint8Array((await repairDocxPackage(Buffer.from(await carryPackageParts(written, original)))).bytes)
  await checkPackage(bytes, marked?.plan.pair[0])
  return { bytes, unsaved: marked?.plan.unsaved ?? 0 }
}

const part = async (bytes, name) => (await JSZip.loadAsync(bytes)).file(name)?.async('string')
const documentXml = (bytes) => part(bytes, 'word/document.xml')

async function checkPackage(bytes, token) {
  const { parseXmlTree, collect } = await import('../src/docx-package.ts')
  const zip = await JSZip.loadAsync(bytes)
  const types = await zip.file('[Content_Types].xml').async('string')
  const changeIds = []
  for (const name of Object.keys(zip.files)) {
    if (!/\.(?:xml|rels)$/.test(name)) continue
    const xml = await zip.file(name).async('string')
    const tree = parseXmlTree(xml)
    if (token) assert.ok(!xml.includes(token), 'no token stays in ' + name)
    if (!name.endsWith('.rels')) assert.match(types, new RegExp('PartName="/' + name.replace(/[.[\]]/g, '\\$&') + '"|Extension="xml"'), name + ' has a content type')
    if (name.endsWith('.rels')) {
      const ids = [...xml.matchAll(/<Relationship\b[^>]*\bId="([^"]*)"/g)].map((match) => match[1])
      assert.equal(new Set(ids).size, ids.length, 'relationship ids are unique in ' + name)
      const folder = name.replace(/_rels\/[^/]*$/, '')
      for (const [, tag] of xml.matchAll(/(<Relationship\b[^>]*>)/g)) {
        if (/TargetMode="External"/.test(tag)) continue
        const target = /\bTarget="([^"]*)"/.exec(tag)[1]
        const path = target.startsWith('/') ? target.slice(1) : (folder + target).replace(/[^/]+\/\.\.\//g, '')
        assert.ok(zip.file(path), path + ' exists (' + name + ')')
      }
    }
    for (const tag of ['w:ins', 'w:del', 'w:rPrChange']) for (const node of collect(tree, tag)) changeIds.push(/w:id="(\d+)"/.exec(node.attrs)[1])
    // What may not lie inside what.
    for (const node of collect(tree, 'w:del')) assert.equal(collect(node, 'w:t').length + collect(node, 'w:instrText').length + collect(node, 'w:del').length, 0, 'deleted text is w:delText')
    for (const name of ['w:ins', 'w:del']) for (const node of collect(tree, name)) for (const inner of node.kids) if (typeof inner !== 'string') assert.match(inner.name, /^(?:w:(?:r|del)|m:oMath|m:oMathPara)$/)
  }
  assert.equal(new Set(changeIds).size, changeIds.length, 'ids of changes are unique')
  for (const name of ['comments', 'commentsExtended', 'commentsIds', 'commentsExtensible', 'people']) {
    const count = types.split('PartName="/word/' + name + '.xml"').length - 1
    assert.equal(count, zip.file('word/' + name + '.xml') ? 1 : 0, name + ' is declared once')
  }
  const xml = await zip.file('word/document.xml').async('string') + (await zip.file('word/footnotes.xml')?.async('string') ?? '')
  const known = [...(await zip.file('word/comments.xml')?.async('string') ?? '').matchAll(/<w:comment\b[^>]*\sw:id="(\d+)"/g)].map((match) => match[1])
  for (const tag of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) {
    assert.deepEqual([...xml.matchAll(new RegExp('<w:' + tag + ' w:id="(\\d+)"/>', 'g'))].map((match) => match[1]).sort(), [...known].sort(), 'every comment has one ' + tag)
  }
}

const words = (doc, blockId) => {
  let found
  const walk = (blocks) => { for (const block of blocks ?? []) { if (block.id === blockId) found = block; if (block.kind === 'table') for (const entry of block.rows) for (const inner of entry.cells) walk(inner.blocks); if (block.text) walk(block.text.blocks) } }
  walk(doc.blocks); for (const band of Object.values(doc.section)) if (Array.isArray(band)) walk(band)
  for (const notes of [doc.footnotes, doc.endnotes]) for (const blocks of Object.values(notes ?? {})) walk(blocks)
  return found
}
const text = (block) => (block?.runs ? block.runs.map((item) => item.text).join('') : '[' + block?.kind + ']')
/** "insert:new" for a suggestion, with the text it covers. */
const describe = (doc, item) => item.kind === 'structural'
  ? item.structural.op.type + ':' + text(words(doc, item.structural.blockId))
  : item.kind + ':' + text(words(doc, item.anchor.start.blockId)).slice(item.anchor.start.offset, item.anchor.end.offset)
const suggestions = ({ doc, review }) => review.suggestions.map((item) => describe(doc, item))
/** The text of a comment and the words it is about ("a…b" over several paragraphs). */
const threads = ({ doc, review }) => review.threads.map(({ anchor: { start, end }, status, comments }) => {
  const [first, last] = [words(doc, start.blockId), words(doc, end.blockId)]
  const about = first === last && first.runs ? text(first).slice(start.offset, end.offset) : (first.runs ? text(first).slice(start.offset) : text(first) + start.offset) + '…' + (last.runs ? text(last).slice(0, end.offset) : text(last) + end.offset)
  return { about, status, comments: comments.map((item) => item.body.map((part) => part.text).join('')) }
})
const allText = (doc) => { const out = []; const walk = (blocks) => { for (const block of blocks) { if (block.runs) out.push(text(block)); else if (block.kind === 'table') for (const entry of block.rows) for (const inner of entry.cells) walk(inner.blocks); else out.push('[' + block.kind + ']') } }; walk(doc.blocks); return out }

/** Opens, edits another paragraph, saves and opens again: the review items stay the same. */
async function roundTrip(bytes) {
  const first = await open(bytes)
  const other = first.doc.blocks.at(-1)
  assert.equal(text(other), 'elsewhere', 'the last paragraph is for the edit')
  other.runs = [{ ...other.runs[0], text: 'elsewhere edited' }]
  const { bytes: saved, unsaved } = await save(first, bytes)
  assert.equal(unsaved, 0)
  const second = await open(saved)
  assert.deepEqual(allText(second.doc), allText(first.doc), 'no text is lost or doubled')
  assert.deepEqual(suggestions(second), suggestions(first))
  assert.deepEqual(threads(second), threads(first))
  assert.deepEqual(second.review.suggestions.map((item) => [item.author, item.createdAt]), first.review.suggestions.map((item) => [item.author, item.createdAt]))
  assert.deepEqual(second.review.threads.flatMap((item) => item.comments.map(({ author, createdAt, docx: { paraId, initials, date } }) => [author, createdAt, paraId, initials, date])), first.review.threads.flatMap((item) => item.comments.map(({ author, createdAt, docx: { paraId, initials, date } }) => [author, createdAt, paraId, initials, date])))
  return { first, saved, second, xml: await documentXml(saved) }
}
const ELSEWHERE = paragraph(run('elsewhere'))

module.exports = { docx, open, save, roundTrip, suggestions, threads, allText, text, words, describe, part, documentXml, checkPackage, run, paragraph, ins, del, markIns, markDel, from, to, image, cell, row, table, comment, paraId, who, ELSEWHERE, t, NS, REL, MS, DECLARATION, TYPE }

test('a comment over part of a run comes back on the same words', async () => {
  const { first, xml } = await roundTrip(await docx({ body: paragraph(run('one ') + from(0) + run('two') + to(0) + run(' three')) + ELSEWHERE, comments: [comment(0, 'Why two?')] }))
  assert.deepEqual(threads(first), [{ about: 'two', status: 'open', comments: ['Why two?'] }])
  assert.match(xml, /one <\/w:t><\/w:r><w:commentRangeStart w:id="0"\/><w:r>.*?two<\/w:t><\/w:r><w:commentRangeEnd w:id="0"\/><w:r><w:commentReference w:id="0"\/><\/w:r>/)
})

test('comments over several paragraphs, in a table cell, overlapping, and in other scripts', async () => {
  const { first } = await roundTrip(await docx({
    body: paragraph(run('first ') + from(0) + run('paragraph')) + paragraph(run('middle')) + paragraph(run('third') + to(0) + run(' rest'))
      + table([row([cell(paragraph(from(1) + run('in a cell') + to(1))), cell(paragraph(run('b')))])])
      + paragraph(run('a') + from(2) + run('b') + from(3) + run('c') + to(2) + run('d') + to(3) + run('e'))
      + paragraph(run('Привет ') + from(4) + run('мир 世界 שלום 👩‍👩‍👧') + to(4) + run('!')) + ELSEWHERE,
    comments: [comment(0, 'long'), comment(1, 'cell'), comment(2, 'bc'), comment(3, 'cd'), comment(4, 'Проверьте «это» &amp; то &lt;b&gt;', { author: 'Иван Петров', initials: 'ИП' })],
  }))
  assert.deepEqual(threads(first), [
    { about: 'paragraph…third', status: 'open', comments: ['long'] },
    { about: 'in a cell', status: 'open', comments: ['cell'] },
    { about: 'bc', status: 'open', comments: ['bc'] },
    { about: 'cd', status: 'open', comments: ['cd'] },
    { about: 'мир 世界 שלום 👩‍👩‍👧', status: 'open', comments: ['Проверьте «это» & то <b>'] },
  ])
  assert.equal(first.review.threads[4].comments[0].author.firstName, 'Иван')
})

test('answers and the resolved state are kept', async () => {
  const { first, saved } = await roundTrip(await docx({
    body: paragraph(from(0) + from(1) + from(2) + run('discussed') + to(0) + to(1) + to(2)) + paragraph(from(3) + run('settled') + to(3)) + ELSEWHERE,
    comments: [comment(0, 'Question'), comment(1, 'Answer', { author: 'Ben Low', initials: 'BL', date: '2024-03-02T08:00:00Z' }), comment(2, 'Thanks'), comment(3, 'Done')],
    extended: '<w15:commentEx w15:paraId="' + paraId(0) + '" w15:done="0"/><w15:commentEx w15:paraId="' + paraId(1) + '" w15:paraIdParent="' + paraId(0) + '" w15:done="0"/><w15:commentEx w15:paraId="' + paraId(2) + '" w15:paraIdParent="' + paraId(0) + '" w15:done="0"/><w15:commentEx w15:paraId="' + paraId(3) + '" w15:done="1"/>',
  }))
  assert.deepEqual(threads(first), [{ about: 'discussed', status: 'open', comments: ['Question', 'Answer', 'Thanks'] }, { about: 'settled', status: 'resolved', comments: ['Done'] }])
  const extended = await part(saved, 'word/commentsExtended.xml')
  assert.match(extended, new RegExp('w15:paraId="' + paraId(1) + '" w15:paraIdParent="' + paraId(0) + '" w15:done="0"'))
  assert.match(extended, new RegExp('w15:paraId="' + paraId(3) + '" w15:done="1"'))
  assert.match(await part(saved, 'word/comments.xml'), /w:pStyle w:val="CommentText"/, 'the comment itself is kept as it was')
})

test('a comment beside footnotes, headers, links, fields and bookmarks', async () => {
  const note = (id, inner) => '<w:footnote w:id="' + id + '"><w:p><w:r><w:footnoteRef/></w:r>' + inner + '</w:p></w:footnote>'
  const field = (code, result) => '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ' + code + ' </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + run(result) + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
  const { first, xml, saved } = await roundTrip(await docx({
    body: paragraph(run('before ') + from(0) + run('noted') + '<w:r><w:footnoteReference w:id="2"/></w:r>' + to(0) + run(' after'))
      + paragraph(run('see ') + '<w:hyperlink w:anchor="mark">' + from(1) + run('the link') + '</w:hyperlink>' + to(1) + '<w:bookmarkStart w:id="0" w:name="mark"/>' + run('here') + '<w:bookmarkEnd w:id="0"/>')
      + paragraph(from(2) + run('Page ') + field('PAGE', '3') + run(' of the text') + to(2)) + ELSEWHERE,
    comments: [comment(0, 'note'), comment(1, 'link'), comment(2, 'field'), comment(3, 'in the note')],
    section: '<w:headerReference w:type="default" r:id="rIdHeader"/>' + PAGE,
    rels: [['footnotes', 'footnotes.xml'], ['header', 'header1.xml', 'rIdHeader']],
    types: '<Override PartName="/word/footnotes.xml" ContentType="' + TYPE + 'footnotes+xml"/><Override PartName="/word/header1.xml" ContentType="' + TYPE + 'header+xml"/>',
    parts: {
      'word/footnotes.xml': DECLARATION + '<w:footnotes ' + NS + '>' + note(2, from(3) + run('note text') + to(3) + ins(50, run(' new'))) + '</w:footnotes>',
      'word/header1.xml': DECLARATION + '<w:hdr ' + NS + '>' + paragraph(run('Head ') + ins(51, run('added')) + del(52, 'gone')) + '</w:hdr>',
    },
  }))
  assert.deepEqual(threads(first).map((item) => item.about), ['noted1', 'the link', 'Page {page} of the text', 'note text'])
  assert.deepEqual(suggestions(first).sort(), ['delete:gone', 'insert: new', 'insert:added'])
  assert.match(xml, /<w:footnoteReference w:id="2"\/>/)
  assert.match(xml, /<w:instrText[^>]*> PAGE <\/w:instrText>/)
  assert.match(xml, /<w:hyperlink w:anchor="mark">/)
  assert.match(await part(saved, 'word/footnotes.xml'), /<w:ins [^>]*w:author="Anna Berg"[^>]*>/)
})

test('insertions and deletions inside a run, next to each other, by two authors', async () => {
  const { first, xml } = await roundTrip(await docx({
    body: paragraph(run('Keep ') + del(1, 'old') + ins(2, run('new')) + run(' and ') + ins(3, run('more'), 'Ben Low', '2024-05-06T07:08:09Z') + ins(4, run(' words'), 'Ben Low', '2024-05-06T07:08:09Z') + del(5, ' лишнее', 'Ben Low') + run('.')) + ELSEWHERE,
  }))
  assert.deepEqual(suggestions(first), ['delete:old', 'insert:new', 'insert:more words', 'delete: лишнее'])
  assert.deepEqual(allText(first.doc)[0], 'Keep oldnew and more words лишнее.')
  assert.equal(first.review.suggestions[2].createdAt, new Date(2024, 4, 6, 7, 8, 9).getTime(), 'Word writes local time')
  assert.match(xml, /<w:del w:id="\d+" w:author="Anna Berg" w:date="2024-03-01T10:20:30Z"><w:r>.*?<w:delText xml:space="preserve">old<\/w:delText><\/w:r><\/w:del><w:ins w:id="\d+" w:author="Anna Berg" w:date="2024-03-01T10:20:30Z">/)
  assert.match(xml, /w:author="Ben Low" w:date="2024-05-06T07:08:09Z"/)
})

test('an insertion that somebody else deleted, moved text and changed formatting', async () => {
  const { first, xml } = await roundTrip(await docx({
    body: paragraph('<w:moveFrom ' + who(1) + '>' + run('moved') + '</w:moveFrom>' + run('stays ') + '<w:moveTo ' + who(2) + '>' + run('moved') + '</w:moveTo>')
      + paragraph(run('x') + '<w:ins ' + who(3) + '>' + run('kept ') + del(4, 'both', 'Ben Low') + '</w:ins>')
      + paragraph(run('plain ') + '<w:r><w:rPr><w:b/><w:color w:val="FF0000"/><w:rPrChange ' + who(5) + '><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr>' + t('restyled') + '</w:r>') + ELSEWHERE,
  }))
  assert.deepEqual(suggestions(first).sort(), ['delete:both', 'delete:moved', 'format:restyled', 'insert:kept both', 'insert:moved'])
  const format = first.review.suggestions.find((item) => item.kind === 'format')
  assert.deepEqual([format.patch.bold, format.patch.italic, format.inverse.bold, format.inverse.italic, format.inverse.color], [true, false, false, true, '#000000'])
  assert.match(xml, /<w:ins [^>]*w:author="Anna Berg"[^>]*><w:r>(?:(?!<\/w:ins>).)*kept (?:(?!<\/w:ins>).)*<\/w:r><\/w:ins><w:ins [^>]*><w:del [^>]*w:author="Ben Low"/)
  assert.match(xml, /<w:rPrChange [^>]*w:author="Anna Berg"[^>]*><w:rPr>/)
  assert.equal(first.doc.blocks.length, 4, 'the paragraphs that show the old formatting are gone')
})

test('inserted and deleted paragraph marks', async () => {
  const { first, xml } = await roundTrip(await docx({
    body: paragraph(ins(1, run('New paragraph')), markIns(2)) + paragraph(run('One') + del(3, ' end'), markDel(4)) + paragraph(run('two')) + paragraph('', markIns(5)) + paragraph(run('last')) + ELSEWHERE,
  }))
  assert.deepEqual(suggestions(first), ['insert:New paragraph', 'splitParagraph:One end', 'delete: end', 'mergeParagraphs:One end', 'splitParagraph:last'])
  assert.deepEqual(allText(first.doc), ['New paragraph', 'One end', 'two', '', 'last', 'elsewhere edited'])
  assert.match(xml, /<w:pPr>(?:(?!<\/w:pPr>).)*<w:rPr><w:ins w:id="\d+" w:author="Anna Berg" w:date="2024-03-01T10:20:30Z"\/>/)
  assert.match(xml, /<w:rPr><w:del w:id="\d+" w:author="Anna Berg"/)
})

test('changes and comments beside pictures, page breaks and equations add no paragraphs', async () => {
  const equation = '<m:oMathPara><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>'
  const plain = [
    paragraph(run('left ') + image + run(' right')), paragraph(image, '<w:jc w:val="center"/>'), paragraph(image + image), paragraph(equation),
    paragraph('<w:r><w:br w:type="page"/></w:r>' + run('next page')), paragraph(image + run('caption'), '<w:spacing w:before="240"/>'),
  ].join('') + ELSEWHERE
  const reviewed = [
    paragraph(run('left ') + del(1, 'cut') + ins(2, image) + from(0) + run(' right') + to(0)),
    paragraph(from(1) + image + to(1), '<w:jc w:val="center"/>'),
    paragraph(image + '<w:del ' + who(3) + '>' + image + '</w:del>'),
    paragraph('<w:ins ' + who(4) + '>' + equation + '</w:ins>'),
    paragraph(from(2) + '<w:r><w:br w:type="page"/></w:r>' + run('next page') + to(2)),
    paragraph(from(3) + image + to(3) + run('caption'), '<w:spacing w:before="240"/>'),
  ].join('') + ELSEWHERE
  const shape = ({ doc }) => doc.blocks.map((block) => [block.kind, block.style?.spaceBeforePx, block.style?.pageBreakBefore, block.align])
  const { first, second, xml } = await roundTrip(await docx({ body: reviewed, comments: [0, 1, 2, 3].map((id) => comment(id, 'c' + id)) }))
  assert.deepEqual(shape(first), shape(await open(await docx({ body: plain }))))
  assert.deepEqual(shape(second), shape(first))
  assert.deepEqual(suggestions(first), ['delete:cut', 'insertBlock:[image]', 'removeBlock:[image]', 'insertBlock:[equation]'])
  assert.deepEqual(threads(first).map((item) => item.about), [' right', '[image]0…[image]1', 'next page', '[image]0…'], 'the last one ends where the caption begins')
  assert.match(xml, /<w:del [^>]*><w:r><w:drawing>/)
})

test('inserted and deleted table rows and tables', async () => {
  const cells = (name, wrap = (inner) => inner) => [cell(paragraph(wrap(run(name + '1')))), cell(paragraph(wrap(run(name + '2'))))]
  const deleted = (name) => [cell(paragraph(del(20, name + '1'), markDel(22))), cell(paragraph(del(21, name + '2')))]
  const { first, xml } = await roundTrip(await docx({
    body: table([row(cells('a')), row(cells('b', (inner) => ins(9, inner)), '<w:cantSplit/><w:ins ' + who(1) + '/>'), row(deleted('c'), '<w:del ' + who(2, 'Ben Low') + '/>'), row(deleted('d'), '<w:del ' + who(3) + '/>')])
      + paragraph(run('between')) + table([row(cells('e'), '<w:ins ' + who(4) + '/>'), row(cells('f'), '<w:ins ' + who(5) + '/>')]) + ELSEWHERE,
  }))
  assert.deepEqual(suggestions(first), ['insertTableRow:[table]', 'removeTableRow:[table]', 'delete:c1', 'delete:c2', 'removeTableRow:[table]', 'insertBlock:[table]'])
  assert.match(xml, /<w:trPr><w:cantSplit\/><w:ins [^>]*\/><\/w:trPr>/)
})

test('changes of table formatting are named, not kept', async () => {
  const { unkept, review } = await open(await docx({ body: paragraph(run('a'), '<w:jc w:val="center"/><w:pPrChange ' + who(1) + '><w:pPr/></w:pPrChange>') + table([row([cell(paragraph(run('x')))])]).replace('<w:tcW w:w="4000" w:type="dxa"/>', '<w:tcW w:w="4000" w:type="dxa"/><w:tcPrChange ' + who(2) + '><w:tcPr/></w:tcPrChange>') }))
  assert.deepEqual([unkept, review.suggestions.length], [{ formatting: 2, other: 0 }, 0])
})

test('places a file can get wrong: comments between paragraphs, without a range, without an end, unknown ones', async () => {
  const bytes = await docx({
    body: from(0) + paragraph(run('one')) + paragraph(run('two')) + '<w:commentRangeEnd w:id="0"/>' + paragraph('<w:r><w:commentReference w:id="0"/></w:r>' + run('point') + '<w:r><w:commentReference w:id="1"/></w:r>')
      + paragraph(from(2) + run('open end') + '<w:r><w:commentReference w:id="2"/></w:r>') + paragraph(from(9) + run('nobody') + to(9)) + from(3) + table([row([cell(paragraph(run('cell')))])]) + '<w:commentRangeEnd w:id="3"/>' + paragraph('<w:r><w:commentReference w:id="3"/></w:r>') + ELSEWHERE,
    comments: [comment(0, 'both'), comment(1, 'point'), comment(2, 'open'), comment(3, 'table'), comment(4, 'nowhere')],
  })
  const { first } = await roundTrip(bytes)
  assert.deepEqual(threads(first).map(({ about, comments }) => [about, ...comments]), [['one…two', 'both'], ['', 'point'], ['', 'open'], ['cell', 'table']])
})

test('changes the editor cannot place are shown as accepted and counted', async () => {
  const field = (kind, inner) => '<w:' + kind + ' ' + who(1) + '>' + inner + '</w:' + kind + '>'
  const { doc, review, unkept } = await open(await docx({
    // Only the first half of a field is deleted; a table lies inside a table.
    body: paragraph(run('a ') + field('del', '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:delInstrText> AUTHOR </w:delInstrText></w:r>') + '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + run('name') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>')
      + table([row([cell(table([row([cell(paragraph(run('inner ') + ins(3, run('new')) + del(4, 'old')))])]) + paragraph(''))])]) + ELSEWHERE,
  }))
  assert.equal(review.suggestions.length, 0)
  assert.equal(unkept.other, 3)
  assert.deepEqual(allText(doc), ['a name', 'inner new', '', 'elsewhere'])
})

test('a text box, a content control and a table of contents', async () => {
  const box = (inner) => '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1905000" cy="952500"/><wp:docPr id="3" name="box"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>' + inner + '</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent>' + inner + '</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>'
  const { first, xml } = await roundTrip(await docx({
    body: paragraph(run('beside ') + box(paragraph(run('in the box ') + ins(1, run('added')))))
      + paragraph(run('field: ') + '<w:sdt><w:sdtPr><w:alias w:val="Name"/><w:text/></w:sdtPr><w:sdtContent>' + run('con') + from(0) + run('trol') + to(0) + ins(2, run('!')) + '</w:sdtContent></w:sdt>')
      + paragraph('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:hyperlink w:anchor="_Toc1">' + from(1) + run('Chapter') + '<w:r><w:tab/></w:r>' + run('1') + to(1) + '</w:hyperlink><w:r><w:fldChar w:fldCharType="end"/></w:r>')
      + paragraph('<w:bookmarkStart w:id="0" w:name="_Toc1"/>' + from(2) + run('Chapter') + to(2) + '<w:bookmarkEnd w:id="0"/>') + ELSEWHERE,
    comments: [comment(0, 'control'), comment(1, 'contents'), comment(2, 'chapter')],
  }))
  assert.deepEqual(suggestions(first), ['insert:added', 'insert:!'])
  assert.deepEqual(threads(first).map((item) => item.about), ['trol', '', 'Chapter'])
  assert.equal(first.doc.blocks.filter((block) => block.style?.tocEntry).length, 1, 'the table of contents stays one')
  assert.equal(xml.split('<w:sdt>').length, 2, 'the control stays one')
  assert.match(xml, /<w:instrText[^>]*> TOC /)
})

test('comments and changes made in Simple are written the way Word writes them', async () => {
  const { bytes } = { bytes: await docx({ body: paragraph(run('Hello world')) + paragraph(run('Second')) + ELSEWHERE }) }
  const opened = await open(bytes)
  const [first, second] = opened.doc.blocks
  const author = { id: 'local-user', firstName: 'Zoë', lastName: 'Ågren & Søn' }
  const createdAt = new Date(2025, 0, 2, 3, 4, 5).getTime()
  const at = (block, start, end) => ({ start: { blockId: block.id, offset: start }, end: { blockId: block.id, offset: end } })
  opened.review = {
    docId: 'local', baseVersion: 0,
    suggestions: [
      { id: 's1', kind: 'delete', anchor: at(first, 0, 5), author, createdAt }, { id: 's2', kind: 'insert', anchor: at(first, 5, 6), author, createdAt },
      { id: 's3', kind: 'structural', anchor: at(second, 0, 0), author, createdAt, structural: { op: { type: 'splitParagraph' }, inverse: { type: 'mergeParagraphs' }, blockId: second.id } },
    ],
    threads: [{ id: 't1', anchor: at(first, 6, 11), status: 'resolved', comments: [{ id: 'c1', author, body: [{ text: 'Line one\nline <two>\x01', style: {} }], createdAt }, { id: 'c2', author, body: [{ text: 'Reply', style: {} }], createdAt }] }],
  }
  const { bytes: saved } = await save(opened, bytes)
  const comments = await part(saved, 'word/comments.xml')
  assert.match(comments, /<w:comment w:id="0" w:author="Zoë Ågren &amp; Søn" w:date="2025-01-02T03:04:05Z" w:initials="ZÅ&amp;S">/)
  assert.match(await part(saved, 'word/people.xml'), /w15:author="Zoë Ågren &amp; Søn"/)
  assert.match(await part(saved, 'word/commentsExtensible.xml'), new RegExp('w16cex:dateUtc="' + new Date(createdAt).toISOString().slice(0, 19) + 'Z"'))
  const again = await open(saved, 'Zoë Ågren & Søn')
  assert.deepEqual(threads(again), [{ about: 'world', status: 'resolved', comments: ['Line one\nline <two>', 'Reply'] }])
  assert.deepEqual(suggestions(again), ['delete:Hello', 'insert: ', 'splitParagraph:Second'])
  assert.deepEqual(again.review.suggestions[0].author, author, 'the name of this user is this user again')
  assert.equal(again.review.threads[0].comments[0].createdAt, createdAt)
  // Resolved and removed items leave nothing behind.
  again.review = { ...again.review, suggestions: [], threads: [] }
  const { bytes: clean } = await save(again, saved)
  const zip = await JSZip.loadAsync(clean)
  assert.equal(Object.keys(zip.files).filter((name) => /comments/.test(name)).length, 0)
  assert.doesNotMatch(await documentXml(clean), /w:ins|w:del|comment/)
})

test('a comment in a header goes to the start of the text, one on removed text stays', async () => {
  const bytes = await docx({ body: paragraph(run('Body')) + ELSEWHERE, section: '<w:headerReference w:type="default" r:id="rIdHeader"/>' + PAGE, rels: [['header', 'header1.xml', 'rIdHeader']], types: '<Override PartName="/word/header1.xml" ContentType="' + TYPE + 'header+xml"/>', parts: { 'word/header1.xml': DECLARATION + '<w:hdr ' + NS + '>' + paragraph(run('Head')) + '</w:hdr>' } })
  const opened = await open(bytes)
  const author = { id: 'local-user', firstName: 'A', lastName: '' }
  const thread = (id, blockId, start, end) => ({ id, anchor: { start: { blockId, offset: start }, end: { blockId, offset: end } }, status: 'open', comments: [{ id: id + 'c', author, body: [{ text: id, style: {} }], createdAt: 0 }] })
  opened.review.threads = [thread('head', opened.doc.section.header[0].id, 0, 4), thread('gone', 'no-such-block', 0, 3), thread('backwards', opened.doc.blocks[0].id, 4, 1)]
  const again = await open((await save(opened, bytes)).bytes)
  assert.deepEqual(threads(again).map(({ about, comments }) => [about, ...comments]).sort(), [['', 'gone'], ['', 'head'], ['ody', 'backwards']])
})

test('a comment with a picture and a link keeps both', async () => {
  const bytes = await docx({
    body: paragraph(from(0) + run('text') + to(0) + image) + ELSEWHERE,
    comments: [comment(0, 'see ').replace('</w:p>', '<w:hyperlink r:id="rId1">' + run('site') + '</w:hyperlink>' + image.replace('rIdImage', 'rId2') + '</w:p>')],
    parts: {
      'word/_rels/comments.xml.rels': DECLARATION + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + REL + '/hyperlink" Target="https://example.test/" TargetMode="External"/><Relationship Id="rId2" Type="' + REL + '/image" Target="media/image9.png"/></Relationships>',
      'word/media/image9.png': Buffer.concat([PNG, Buffer.from('comment')]),
    },
  })
  const { saved } = await roundTrip(bytes)
  const links = await part(saved, 'word/_rels/comments.xml.rels')
  const target = /Target="(media\/[^"]*)"/.exec(links)[1]
  assert.match(await part(saved, 'word/' + target), /comment$/)
  assert.match(links, /https:\/\/example\.test\//)
})

test('random suggestions survive a save: accepting and rejecting give the same text before and after', async () => {
  const { j: apply } = await import('../node_modules/@forevka/wordcanvas/dist-lib/paintStyle-DWikWrWv.js')
  const rules = await import('../src/review-rules.ts')
  const reduce = (review, { type, s, id }) => ({ ...review, suggestions: [...review.suggestions.filter((item) => item.id !== (s?.id ?? id)), ...(type === 'addSuggestion' ? [s] : [])] })
  const play = (state, ops, reviewOps) => {
    for (const op of ops) {
      const before = state.doc
      const result = apply(state.doc, op)
      state.doc = result.doc
      state.review = rules.prune(rules.follow(state.review, result.mapPosition, op, before), state.doc)
    }
    for (const op of reviewOps) state.review = reduce(state.review, op)
  }
  const settled = ({ doc, review }, accept) => {
    const state = { doc, review }
    for (const id of rules.resolveOrder(doc, review)) { const result = rules.resolve(state.doc, state.review, id, accept); if (result) play(state, result.ops, result.reviewOps) }
    return allText(state.doc)
  }
  let seed = 11
  const random = (limit) => { seed = (seed * 1103515245 + 12345) % 2147483648; return Math.floor(seed / 65536) % limit }
  const plain = (text) => ({ kind: 'paragraph', id: 'n' + random(1e9), revision: 0, runs: [{ text, style: { fontFamily: 'Arial', fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: '#000000' } }], style: { align: 'left', lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } })
  const grid = table([row([cell(paragraph(run('a'))), cell(paragraph(run('b')))]), row([cell(paragraph(run('c'))), cell(paragraph(run('d')))]), row([cell(paragraph(run('e'))), cell(paragraph(run('f')))])])
  const bytes = await docx({ body: paragraph(run('alpha ') + run('beta', '<w:b/>')) + paragraph(image) + paragraph(run('gamma')) + paragraph('') + paragraph(run('delta')) + grid + paragraph(run('omega')) })
  for (let round = 0; round < 150; round += 1) {
    const state = await open(bytes)
    const authors = ['Ann', 'Ben'].map((name) => ({ id: 'docx:' + name, firstName: name, lastName: '' }))
    for (let step = 0; step < 6; step += 1) {
      const { blocks } = state.doc
      const list = blocks.filter((block) => block.kind === 'paragraph')
      const block = list[random(list.length)]
      const [size, index] = [text(block).length, blocks.indexOf(block)]
      const at = random(size + 1)
      const tableBlock = blocks.find((item) => item.kind === 'table')
      const op = [
        () => ({ type: 'insertText', at: { blockId: block.id, offset: at }, text: 'X' + step }),
        () => ({ type: 'deleteRange', blockId: block.id, start: at, end: at + random(size - at + 1) }),
        () => ({ type: 'splitParagraph', at: { blockId: block.id, offset: at }, newBlockId: 's' + random(1e9) }),
        () => blocks[index + 1]?.kind === 'paragraph' && { type: 'mergeParagraphs', firstBlockId: block.id },
        () => ({ type: 'insertBlock', index: random(blocks.length), block: random(3) ? plain('new') : { ...blocks.find((item) => item.kind === 'image'), id: 'i' + random(1e9) } }),
        () => ({ type: 'removeBlock', blockId: blocks[random(blocks.length)].id }),
        () => tableBlock && { type: 'removeTableRow', tableId: tableBlock.id, rowIndex: random(tableBlock.rows.length) },
        () => tableBlock && { type: 'insertTableRow', tableId: tableBlock.id, rowIndex: random(tableBlock.rows.length + 1), row: { cells: ['x', 'y'].map((name) => ({ id: 'c' + random(1e9), blocks: [plain(name)] })) } },
        () => size && { type: 'setRuns', blockId: block.id, runs: block.runs.map((item) => ({ ...item, style: { ...item.style, italic: !item.style.italic } })) },
      ][random(9)]()
      if (!op) continue
      const result = rules.suggest({ ops: [op], selectionAfter: null, origin: 'command' }, state.review, state.doc, authors[random(2)], 1700000000000 + step * 60000, { apply, reduce })
      play(state, result.core.ops, result.reviewOps)
    }
    const { bytes: saved, unsaved } = await save(state, bytes)
    const again = await open(saved)
    const note = 'round ' + round + ' ' + JSON.stringify(suggestions(state))
    assert.equal(unsaved, 0, note)
    assert.deepEqual(again.unkept, { formatting: 0, other: 0 }, note)
    assert.deepEqual(allText(again.doc), allText(state.doc), note)
    assert.deepEqual(settled(again, false), settled(state, false), note + ' rejected')
    assert.deepEqual(settled(again, true), settled(state, true), note + ' accepted')
  }
})
