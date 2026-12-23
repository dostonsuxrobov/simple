const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs/promises')
const os = require('node:os')
const path = require('node:path')
const JSZip = require('jszip')
const { keepOriginal } = require('../electron/sibling-save.cjs')
const { repairDocxPackage } = require('../electron/docx-repair.cjs')

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${REL}" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"`
const DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const PAGE = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64')
const run = (text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const paragraph = (inner) => `<w:p>${inner}</w:p>`

async function docx({ body, section = PAGE, rels = [], parts = {}, types = '' }) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `${DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${types}</Types>`)
  zip.file('_rels/.rels', `${DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/document.xml', `${DECLARATION}<w:document ${NS}><w:body>${body}<w:sectPr>${section}</w:sectPr></w:body></w:document>`)
  zip.file('word/_rels/document.xml.rels', `${DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.map(([id, type, target, external]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`)
  for (const [name, content] of Object.entries(parts)) zip.file(name, content)
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

const modules = () => import('../src/docx-package.ts')
const part = async (bytes, name) => (await JSZip.loadAsync(bytes)).file(name)?.async('string')

async function throughEngine(bytes) {
  const { prepareDocxForEditor, carryPackageParts } = await modules()
  const { runImport } = await import('@forevka/wordcanvas/import')
  const { runExport } = await import('@forevka/wordcanvas/export')
  const { installMeasureHost } = await import('@forevka/wordcanvas/export/measure')
  await installMeasureHost()
  const { doc, media } = runImport(await prepareDocxForEditor(bytes), undefined, { collectMediaBytes: true })
  const { bytes: written } = await runExport(doc, 'docx', media)
  return Buffer.from((await repairDocxPackage(Buffer.from(await carryPackageParts(new Uint8Array(written), bytes)))).bytes)
}

test('the XML tree writes back exactly what it read', async () => {
  const { parseXmlTree, writeXmlTree } = await modules()
  const xml = `${DECLARATION}\n<!-- a > b --><w:p ${NS}><w:r w:x='1 > 0'><w:t xml:space="preserve"> a &amp; b </w:t><w:t></w:t><w:br/></w:r><![CDATA[<x>]]></w:p>`
  assert.equal(writeXmlTree(parseXmlTree(xml)), xml)
  assert.throws(() => parseXmlTree('<a><b></a>'))
})

test('text the engine skips reaches the editor and the saved file', async () => {
  const cell = (text) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paragraph(run(text))}</w:tc>`
  const control = (inner) => `<w:sdt><w:sdtPr/><w:sdtContent>${inner}</w:sdtContent></w:sdt>`
  const table = (rows) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows}</w:tbl>`
  const bytes = await docx({
    body: [
      paragraph(`<w:moveFrom w:id="1" w:author="A">${run('MOVED')}</w:moveFrom>${run('stays')}`),
      paragraph(`<w:moveTo w:id="2" w:author="A">${run('MOVED')}</w:moveTo>`),
      paragraph(`<w:bdo w:val="rtl">${run('OVERRIDE')}</w:bdo><w:customXml w:element="x">${run('CUSTOM')}</w:customXml>`),
      paragraph('<w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>GUIDE</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>BASE</w:t></w:r></w:rubyBase></w:ruby></w:r>'),
      paragraph(`${run('BEFORE')}<m:oMathPara><m:oMath><m:r><m:t>EQ</m:t></m:r></m:oMath></m:oMathPara>${run('AFTER')}`),
      `<mc:AlternateContent><mc:Choice Requires="w14">${paragraph(run('CHOICE'))}</mc:Choice></mc:AlternateContent>`,
      table(`${control(`<w:tr>${cell('ROWCONTROL')}${cell('x')}</w:tr>`)}<w:tr>${control(cell('CELLCONTROL'))}${cell('y')}</w:tr>`),
      paragraph(''),
    ].join(''),
  })
  const xml = await part(await throughEngine(bytes), 'word/document.xml')
  const text = xml.replace(/<[^>]*>/g, ' ')
  for (const word of ['stays', 'OVERRIDE', 'CUSTOM', 'BASE', 'GUIDE', 'BEFORE', 'EQ', 'AFTER', 'CHOICE', 'ROWCONTROL', 'CELLCONTROL']) assert.match(text, new RegExp(word), word)
  assert.equal(text.split('MOVED').length, 2, 'moved text once, at its new place')
})

test('properties, custom XML and protection are carried into the saved file', async () => {
  const bytes = await docx({
    body: paragraph(run('text')),
    rels: [['rId7', 'settings', 'settings.xml'], ['rId8', 'customXml', '../customXml/item1.xml']],
    types: '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>',
    parts: {
      'word/settings.xml': `${DECLARATION}<w:settings ${NS}><w:trackRevisions/><w:documentProtection w:edit="readOnly" w:enforcement="1"/></w:settings>`,
      'customXml/item1.xml': '<data>CARRIED</data>',
    },
  })
  const saved = await throughEngine(bytes)
  assert.match(await part(saved, 'word/settings.xml'), /<w:trackRevisions\/><w:documentProtection w:edit="readOnly" w:enforcement="1"\/>/)
  assert.equal(await part(saved, 'customXml/item1.xml'), '<data>CARRIED</data>')
  assert.match(await part(saved, 'word/_rels/document.xml.rels'), /customXml\/item1\.xml/)
})

test('a document that asks others not to change it says so, keeps that after a save, and can drop it', async () => {
  const { withoutEditingRestriction } = await modules()
  const { scanDocxFidelity, editingRestriction } = await import('../src/ui-guards.js')
  const make = (inner) => docx({
    body: paragraph(run('text')),
    rels: [['rId7', 'settings', 'settings.xml']],
    types: '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>',
    parts: { 'word/settings.xml': `${DECLARATION}<w:settings ${NS}>${inner}</w:settings>`, 'docProps/app.xml': '<Properties><DocSecurity>4</DocSecurity></Properties>' },
  })
  const cases = [
    ['<w:documentProtection w:edit="readOnly" w:enforcement="1"/>', /not to change it$/, false],
    ['<w:documentProtection w:edit="comments" w:enforcement="true"/>', /only add comments/, false],
    ['<w:documentProtection w:edit="forms" w:enforcement="1" w:cryptSpinCount="100000" w:hash="AAAA" w:salt="AAAA"/>', /form fields/, true],
    ['<w:writeProtection w:recommended="1"/>', /reading only/, false],
    ['<w:writeProtection w:hashValue="AAAA" w:saltValue="AAAA" w:spinCount="100000"/>', /without a password/, true],
  ]
  for (const [inner, asks, password] of cases) {
    const bytes = await make(inner)
    for (const version of [bytes, new Uint8Array(await throughEngine(bytes))]) {
      const { restriction, items } = await scanDocxFidelity(version)
      assert.match(restriction?.asks ?? '', asks, inner)
      assert.equal(restriction.password, password)
      assert.deepEqual(items, [])
    }
    const freed = await withoutEditingRestriction(bytes)
    assert.equal((await scanDocxFidelity(freed)).restriction, null)
    assert.doesNotMatch(await part(freed, 'word/settings.xml'), /Protection/)
    assert.match(await part(freed, 'docProps/app.xml'), /<DocSecurity>0</)
    assert.equal(await part(freed, 'word/document.xml'), await part(bytes, 'word/document.xml'))
  }
  // Prepared but not switched on, or absent: nothing is asked.
  for (const settings of ['<w:settings><w:documentProtection w:edit="readOnly" w:enforcement="0"/></w:settings>', '<w:settings><w:writeProtection w:recommended="0"/></w:settings>', '<w:settings/>', null]) assert.equal(editingRestriction(settings), null)
})

test('a section without headers of its own keeps the ones it inherits', async () => {
  const bytes = await docx({
    body: `<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId80"/><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr></w:pPr>${run('one')}</w:p>${paragraph(run('two'))}`,
    rels: [['rId80', 'header', 'header1.xml']],
    types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
    parts: { 'word/header1.xml': `${DECLARATION}<w:hdr ${NS}>${paragraph(run('INHERITED'))}</w:hdr>` },
  })
  const saved = await throughEngine(bytes)
  const xml = await part(saved, 'word/document.xml')
  const sections = xml.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)
  assert.equal(sections.length, 2)
  for (const section of sections) assert.match(section, /<w:headerReference w:type="default" r:id="[^"]+"\/>/)
  const parts = await JSZip.loadAsync(saved)
  const headers = await Promise.all(Object.keys(parts.files).filter((name) => /^word\/header\d+\.xml$/.test(name)).map((name) => parts.file(name).async('string')))
  assert.ok(headers.some((header) => header.includes('INHERITED')))
})

test('pictures of the body, the header and the footer stay three pictures', async () => {
  const { runExport } = await import('@forevka/wordcanvas/export')
  const { installMeasureHost } = await import('@forevka/wordcanvas/export/measure')
  await installMeasureHost()
  const picture = (id, src) => ({ kind: 'image', id, revision: 0, src, widthPx: 20, heightPx: 20, align: 'left' })
  const image = (mark) => Buffer.concat([PNG, Buffer.from(mark)])
  const margins = { top: 96, right: 96, bottom: 96, left: 96 }
  const document = { section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: margins, header: [picture('h', 'header')], footer: [picture('f', 'footer')] }, blocks: [picture('b', 'body')] }
  const { bytes } = await runExport(document, 'docx', { body: image('body'), header: image('header'), footer: image('footer') })
  const zip = await JSZip.loadAsync(bytes)
  const media = await Promise.all(Object.keys(zip.files).filter((name) => /^word\/media\/./.test(name)).map((name) => zip.file(name).async('nodebuffer')))
  assert.deepEqual(media.map((data) => data.subarray(PNG.length).toString()).sort(), ['body', 'footer', 'header'])
})

test('the original is kept under a free name and an older backup is never taken for it', async (t) => {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), 'simple-docs-backup-'))
  t.after(() => fs.rm(root, { recursive: true, force: true }))
  const target = path.join(root, 'Letter.docx')
  await fs.writeFile(target, 'first')
  assert.equal(path.basename(await keepOriginal(target)), 'Letter.before-simple-edit.docx')
  assert.equal(path.basename(await keepOriginal(target)), 'Letter.before-simple-edit.docx')
  await fs.writeFile(target, 'second')
  assert.equal(path.basename(await keepOriginal(target)), 'Letter.before-simple-edit-2.docx')
  assert.equal(await fs.readFile(path.join(root, 'Letter.before-simple-edit.docx'), 'utf8'), 'first')
  assert.equal(await fs.readFile(path.join(root, 'Letter.before-simple-edit-2.docx'), 'utf8'), 'second')
})
