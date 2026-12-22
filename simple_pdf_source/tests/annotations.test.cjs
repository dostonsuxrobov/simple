'use strict'

const assert = require('node:assert/strict')
const test = require('node:test')
const { PDFDocument, StandardFonts } = require('pdf-lib')
const { loadMain } = require('./helpers/electron-harness.cjs')
const { pdfjs } = require('./helpers/pdf-test-utils.cjs')
const { loadMupdf } = require('../electron/mupdf-loader.cjs')

async function samplePdf() {
  const doc = await PDFDocument.create()
  const page = doc.addPage([400, 500])
  page.drawText('The quick brown fox', { x: 50, y: 400, size: 20, font: await doc.embedFont(StandardFonts.Helvetica) })
  doc.addPage([400, 500])
  return doc.save()
}

async function annotationsOf(bytes, pageNumber = 1) {
  const { getDocument } = await pdfjs()
  const pdf = await getDocument({ data: new Uint8Array(bytes), isEvalSupported: false }).promise
  try {
    return await (await pdf.getPage(pageNumber)).getAnnotations({ intent: 'any' })
  } finally {
    await pdf.destroy()
  }
}

const base = { pageIndex: 0, author: 'Reviewer', created: Date.UTC(2026, 0, 2, 3, 4, 5) }
const overlays = [
  { ...base, id: 'h1', type: 'highlight', rect: { x: 50, y: 395, width: 180, height: 44 }, quads: [{ x: 50, y: 395, width: 180, height: 20 }, { x: 50, y: 419, width: 90, height: 20 }], color: [1, 0.86, 0.16], opacity: 0.34, comment: 'Check this — ✓', status: 'Accepted', replies: [{ id: 'r1', author: 'Second', text: 'Agreed', created: base.created }] },
  { ...base, id: 'u1', type: 'markup', style: 'underline', rect: { x: 50, y: 395, width: 100, height: 20 }, color: [0.8, 0.1, 0.1], opacity: 0.95, thickness: 1.35 },
  { ...base, id: 's1', type: 'markup', style: 'strikeout', rect: { x: 50, y: 395, width: 100, height: 20 }, color: [0.8, 0.1, 0.1], opacity: 0.95, thickness: 1.35 },
  { ...base, id: 'b1', type: 'markup', style: 'rectangle', rect: { x: 200, y: 200, width: 80, height: 40 }, color: [0.8, 0.1, 0.1], opacity: 0.95, thickness: 1.5 },
  { ...base, id: 'i1', type: 'ink', points: Array.from({ length: 200 }, (_, index) => ({ x: 60 + index, y: 300 + Math.sin(index / 9) * 20 })), color: [0.1, 0.2, 0.9], opacity: 0.6, thickness: 2 },
  { ...base, id: 'n1', type: 'note', rect: { x: 300, y: 440, width: 20, height: 20 }, color: [1, 0.86, 0.16], comment: 'A sticky note' },
  { ...base, id: 't1', type: 'stamp', rect: { x: 220, y: 60, width: 140, height: 44 }, label: 'APPROVED', color: [0.1, 0.5, 0.2] },
  { ...base, id: 'm1', type: 'measure', mode: 'distance', points: [{ x: 60, y: 150 }, { x: 204, y: 150 }], label: '2.00 in' },
  { ...base, id: 'm2', type: 'measure', mode: 'area', points: [{ x: 60, y: 40 }, { x: 132, y: 40 }, { x: 132, y: 112 }, { x: 60, y: 112 }], label: '1.00 sq in' },
]

test('markup is saved as annotations that readers list, with author, comment, reply and status', async () => {
  const { invoke } = loadMain()
  const saved = await invoke('pdf:flatten-overlays', await samplePdf(), overlays, {}, {})
  const items = await annotationsOf(saved)
  const byName = (subtype) => items.filter((item) => item.subtype === subtype)
  assert.equal(byName('Highlight').length, 1)
  assert.equal(byName('Highlight')[0].contentsObj.str, 'Check this — ✓')
  assert.equal(byName('Highlight')[0].titleObj.str, 'Reviewer')
  assert.equal(byName('Highlight')[0].quadPoints.length, 16, 'both marked lines')
  for (const subtype of ['Underline', 'StrikeOut', 'Square', 'Ink', 'Stamp', 'Line', 'Polygon']) assert.equal(byName(subtype).length, 1, subtype)
  assert.equal(byName('Line')[0].contentsObj.str, '2.00 in')
  const texts = byName('Text')
  assert.equal(texts.find((item) => !item.inReplyTo).contentsObj.str, 'A sticky note')
  const replies = texts.filter((item) => item.inReplyTo === byName('Highlight')[0].id)
  assert.deepEqual(replies.map((item) => item.state || item.contentsObj.str).sort(), ['Accepted', 'Agreed'])

  // A second, unrelated reader sees and draws them.
  const mupdf = await loadMupdf()
  const document = mupdf.Document.openDocument(saved, 'application/pdf')
  const page = document.loadPage(0)
  const types = page.getAnnotations().map((annotation) => annotation.getType())
  for (const type of ['Highlight', 'Underline', 'StrikeOut', 'Square', 'Ink', 'Text', 'Stamp', 'Line', 'Polygon']) assert.ok(types.includes(type), type)
  const pixmap = page.toPixmap(mupdf.Matrix.identity, mupdf.ColorSpace.DeviceRGB, false, true)
  const pixels = pixmap.getPixels()
  const at = (x, y) => [...pixels.slice((Math.round(500 - y) * pixmap.getWidth() + x) * 3, (Math.round(500 - y) * pixmap.getWidth() + x) * 3 + 3)]
  const [r, g, b] = at(120, 432)
  assert.ok(r > 240 && g > 220 && b < 210, `highlight colour ${[r, g, b]}`)
  assert.ok(at(200, 201)[1] < 120, 'rectangle edge')
  document.destroy()
})

test('a drawing is one path with one transparency state, whatever its length', async () => {
  const { invoke } = loadMain()
  const long = { ...overlays[4], points: Array.from({ length: 3000 }, (_, index) => ({ x: 60 + (index % 300), y: 200 + index / 20 })) }
  const saved = await invoke('pdf:flatten-overlays', await samplePdf(), [long], {}, {})
  const doc = await PDFDocument.load(saved)
  const states = doc.context.enumerateIndirectObjects().filter(([, object]) => /ExtGState/.test(String(object)) && !object.contents)
  assert.ok(states.length <= 1, `${states.length} transparency objects`)
  assert.equal((await annotationsOf(saved)).filter((item) => item.subtype === 'Ink').length, 1)
})

test('comments already in a file can be changed, answered, recoloured and deleted', async () => {
  const { invoke } = loadMain()
  let bytes = await invoke('pdf:flatten-overlays', await samplePdf(), overlays, {}, {})
  const find = async (subtype) => (await annotationsOf(bytes)).find((item) => item.subtype === subtype && !item.inReplyTo)
  const change = async (subtype, operation) => { bytes = await invoke('pdf:mutate', bytes, { type: 'comment', pageIndex: 0, ref: (await find(subtype)).id, ...operation }) }

  await change('Square', { action: 'edit', text: 'New text (with brackets)' })
  assert.equal((await find('Square')).contentsObj.str, 'New text (with brackets)')
  await change('Square', { action: 'reply', author: 'Me', text: 'A later reply' })
  await change('Square', { action: 'status', author: 'Me', status: 'Rejected' })
  const square = await find('Square')
  const answers = (await annotationsOf(bytes)).filter((item) => item.inReplyTo === square.id)
  assert.deepEqual(answers.map((item) => item.state || item.contentsObj.str), ['A later reply', 'Rejected'])

  await change('Highlight', { action: 'color', color: [0.4, 0.9, 0.4] })
  assert.deepEqual([...(await find('Highlight')).color].map((value) => Math.round(value / 25.5)), [4, 9, 4])
  assert.equal((await find('Highlight')).quadPoints.length, 16)
  await change('Ink', { action: 'color', color: [0, 0, 0] })
  assert.ok(await find('Ink'))

  await change('Square', { action: 'delete' })
  const left = await annotationsOf(bytes)
  assert.equal(left.some((item) => item.subtype === 'Square' || item.inReplyTo === square.id), false, 'its replies go with it')
  await assert.rejects(invoke('pdf:mutate', bytes, { type: 'comment', pageIndex: 0, ref: square.id, action: 'delete' }), /no longer/)
})
