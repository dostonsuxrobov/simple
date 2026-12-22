'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const test = require('node:test')
const { PDFDocument, PDFName, PDFString } = require('pdf-lib')
const { loadMain } = require('./helpers/electron-harness.cjs')
const { pageObjectCount } = require('./helpers/pdf-test-utils.cjs')
const { describeDocument, richDocument } = require('./helpers/rich-document.cjs')
const { compress, protect } = require('../electron/document-tools.cjs')

const PAGES = [
  'PAGE1 first comment first reply<first comment >4 >https://example.com/a',
  'PAGE2 >4 person.name=Kim agree=Yes',
  'PAGE3 turned 90',
  'PAGE4 second comment Completed<second comment person.name=Kim',
  'PAGE5 country=US',
]
const BOOKMARKS = ['Start>1', 'Middle>3', '-Inner>4', 'End>5']
const FIELDS = ['agree@2', 'country@5', 'person.name@2,4']

const mutate = async (operation, source) => describeDocument(await loadMain().invoke('pdf:mutate', source || await richDocument(), operation))

test('cropping, protecting and compressing keep comments, links, fields, bookmarks and turned pages', async () => {
  const source = await richDocument()
  const whole = { pages: PAGES, bookmarks: BOOKMARKS, fields: FIELDS }
  assert.deepEqual(await describeDocument(source), whole)
  assert.deepEqual(await mutate({ type: 'crop-pages', margins: { top: 20, left: 30 } }, source), whole)
  assert.deepEqual(await describeDocument(await protect(source, { openPassword: 'x' }), 'x'), whole)
  assert.deepEqual(await describeDocument((await compress(source)).data), whole)
})

test('reordered pages keep everything, and links, bookmarks and fields follow them', async () => {
  const result = await mutate({ type: 'reorder', order: [4, 3, 2, 1, 0] })
  assert.deepEqual(result.pages, [PAGES[4], PAGES[3], PAGES[2], PAGES[1].replace('>4', '>2'), PAGES[0].replace('>4', '>2')])
  assert.deepEqual(result.bookmarks, ['Start>5', 'Middle>3', '-Inner>2', 'End>1'])
  assert.deepEqual(result.fields, ['agree@4', 'country@1', 'person.name@4,2'])
})

test('deleting a page takes only what belongs to it, also links that name a place on it', async () => {
  const result = await mutate({ type: 'delete', indices: [3] })
  assert.deepEqual(result.pages, [PAGES[0].replace(' >4', ''), PAGES[1].replace(' >4', ''), PAGES[2], PAGES[4]])
  assert.deepEqual(result.bookmarks, ['Start>1', 'Middle>3', 'End>4'])
  assert.deepEqual(result.fields, ['agree@2', 'country@4', 'person.name@2'])
})

test('a duplicated page is complete: its links work and its fields are independent', async () => {
  const { invoke } = loadMain()
  const source = await richDocument()
  const output = await invoke('pdf:mutate', source, { type: 'duplicate', indices: [0, 1] })
  const result = await describeDocument(output)
  const [first, second] = [PAGES[0].replace('>4', '>6'), PAGES[1].replace('>4', '>6')]
  assert.deepEqual(result.pages, [first, first, second, second.replace('person.name', 'person_2.name').replace('agree', 'agree_2'), PAGES[2], PAGES[3], PAGES[4]])
  assert.deepEqual(result.fields, ['agree@3', 'agree_2@4', 'country@7', 'person.name@3,6', 'person_2.name@4'])
  assert.equal(await pageObjectCount(output), 7, 'no hidden copies of the pages it links to')
  // A value typed on the copy stays off the original.
  const filled = await describeDocument(await invoke('pdf:flatten-overlays', output, [], { 'person_2.name': 'Lee' }))
  assert.match(filled.pages[2], /person\.name=Kim/)
  assert.match(filled.pages[3], /person_2\.name=Lee/)
})

test('a duplicated page shares fonts and pictures instead of storing them twice', async () => {
  const doc = await PDFDocument.create()
  const page = doc.addPage([200, 200])
  const bytes = Buffer.from(Array.from({ length: 90000 }, (_, index) => (index * 7919) >>> 3 & 255))
  const picture = doc.context.register(doc.context.stream(bytes, { Type: 'XObject', Subtype: 'Image', Width: 300, Height: 100, ColorSpace: 'DeviceRGB', BitsPerComponent: 8 }))
  page.node.setXObject(PDFName.of('I'), picture)
  const source = await doc.save()
  const output = await loadMain().invoke('pdf:mutate', source, { type: 'duplicate', indices: [0] })
  assert.ok(output.byteLength < source.byteLength + 5000, `${source.byteLength} -> ${output.byteLength}`)
})

test('split files keep their part of the form, the comments and the bookmarks', async () => {
  const harness = loadMain()
  const electron = require('electron')
  const folder = path.join(harness.temp, 'survival')
  fs.mkdirSync(folder)
  const original = electron.dialog.showOpenDialog
  electron.dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [folder] })
  try {
    const { path: target } = await harness.invoke('pdf:split', await richDocument(), [{ name: 'A', indices: [0, 1, 2] }, { name: 'B', indices: [3, 4] }], 'Rich')
    const parts = await Promise.all(fs.readdirSync(target).sort().map((file) => describeDocument(fs.readFileSync(path.join(target, file)))))
    assert.deepEqual(parts, [
      { pages: [PAGES[0].replace(' >4', ''), PAGES[1].replace(' >4', ''), PAGES[2]], bookmarks: ['Start>1', 'Middle>3'], fields: ['agree@2', 'person.name@2'] },
      { pages: [PAGES[3], PAGES[4]], bookmarks: ['Middle', '-Inner>1', 'End>2'], fields: ['country@2', 'person.name@1'] },
    ])
  } finally {
    electron.dialog.showOpenDialog = original
  }
})

test('added files bring their fields and bookmarks, and never mix values or named places with the open one', async () => {
  const source = await richDocument()
  const result = await loadMain().invoke('pdf:insert-dropped-files', source, 1, [{ name: 'Other.pdf', data: await richDocument() }])
  const { pages, fields } = await describeDocument(result.data)
  const moved = (line, by) => line.replace(/>(\d)/, (_match, page) => `>${Number(page) + by}`)
  const renamed = (line) => line.replace('person.', 'person_2.').replace('agree=', 'agree_2=').replace('country=', 'country_2=')
  assert.deepEqual(pages, [moved(PAGES[0], 5), ...PAGES.map((line) => moved(renamed(line), 1)), ...PAGES.slice(1).map((line) => moved(line, 5))])
  assert.deepEqual(fields, ['agree@7', 'agree_2@3', 'country@10', 'country_2@6', 'person.name@7,9', 'person_2.name@3,5'])
  assert.deepEqual(result.bookmarks.map((item) => [item.depth, item.title, item.pageIndex]), [[0, 'Other', 1], [1, 'Start', 1], [1, 'Middle', 3], [2, 'Inner', 4], [1, 'End', 5]])
  assert.deepEqual(result.bookmarks[1].view, ['XYZ', 10, 300, null])
  assert.match(result.warnings.join(), /form fields were renamed/)
})

test('hidden layers stay hidden in pages taken out of a file', async () => {
  const doc = await PDFDocument.create()
  const page = doc.addPage([200, 200])
  doc.addPage([200, 200])
  const layer = doc.context.register(doc.context.obj({ Type: 'OCG', Name: PDFString.of('Draft') }))
  page.node.set(PDFName.of('Resources'), doc.context.obj({ Properties: { L: layer } }))
  page.node.set(PDFName.of('Contents'), doc.context.register(doc.context.stream('/OC /L BDC 0 0 200 200 re f EMC')))
  doc.catalog.set(PDFName.of('OCProperties'), doc.context.obj({ OCGs: [layer], D: { OFF: [layer], Order: [layer] } }))
  const { invoke, saveAnswers, tempFile } = loadMain()
  const target = tempFile('layers.pdf')
  saveAnswers.push(target)
  await invoke('pdf:export-pages', await doc.save(), [0], 'layers.pdf')
  const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const pdf = await getDocument({ data: new Uint8Array(fs.readFileSync(target)), verbosity: 0 }).promise
  const config = await pdf.getOptionalContentConfig()
  const groups = Object.entries(config.getGroups() || {})
  assert.deepEqual(groups.map(([id, group]) => [group.name, config.isVisible({ type: 'OCG', id })]), [['Draft', false]])
  await pdf.destroy()
})
