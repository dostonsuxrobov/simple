'use strict'

// Files dropped into a document, files combined on the home screen, and pages dragged out.
const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const test = require('node:test')
const { PDFDocument } = require('pdf-lib')
const { loadMain } = require('./helpers/electron-harness.cjs')
const { pageTexts } = require('./helpers/pdf-test-utils.cjs')

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')

async function numbered(pages, label) {
  const pdf = await PDFDocument.create()
  for (let index = 1; index <= pages; index += 1) pdf.addPage([300, 300]).drawText(`${label} ${index}`, { x: 30, y: 200, size: 18 })
  return new Uint8Array(await pdf.save())
}

function temporary(t) {
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-drop-'))
  t.after(() => fs.rmSync(directory, { recursive: true, force: true }))
  return directory
}

test('files on disk, files as bytes and folders are added together, each named', async (t) => {
  const directory = temporary(t)
  const other = path.join(directory, 'Other.pdf')
  fs.writeFileSync(other, await numbered(2, 'Other'))
  const folder = path.join(directory, 'Pictures')
  fs.mkdirSync(path.join(folder, 'more'), { recursive: true })
  for (const name of ['scan 10.png', 'scan 9.png', '.hidden.png']) fs.writeFileSync(path.join(folder, name), PNG)
  fs.writeFileSync(path.join(folder, 'more', 'last.png'), PNG)
  fs.mkdirSync(path.join(directory, 'Nothing'))

  const result = await loadMain().invoke('pdf:insert-dropped-files', await numbered(2, 'Base'), 1, [
    { name: 'Other.pdf', path: other },
    { name: 'Pictures', path: folder },
    { name: 'inline.png', data: PNG },
    { name: 'Nothing', path: path.join(directory, 'Nothing') },
    { name: 'gone.pdf', path: path.join(directory, 'gone.pdf') },
  ])
  assert.deepEqual(result.files.map((file) => [file.name, file.pages, file.converted]), [
    ['Other.pdf', 2, false], ['last.png', 1, true], ['scan 9.png', 1, true], ['scan 10.png', 1, true], ['inline.png', 1, true],
  ])
  assert.equal(result.added, 6)
  assert.deepEqual(result.skipped.map((file) => file.name), ['Nothing', 'gone.pdf'])
  const texts = await pageTexts(result.data)
  assert.equal(texts.length, 8)
  assert.match(texts[1], /Other 1/)
  assert.match(texts[7], /Base 2/)
})

test('files dropped together on the home screen become one new document', async (t) => {
  const directory = temporary(t)
  const first = path.join(directory, 'First.pdf')
  fs.writeFileSync(first, await numbered(2, 'First'))
  const main = loadMain()
  const result = await main.invoke('file:combine-dropped', [{ name: 'First.pdf', path: first }, { name: 'photo.png', data: PNG }, { name: 'odd.bin', data: Buffer.from([0, 1, 0, 2, 255, 0]) }])
  assert.equal(result.path, null)
  assert.equal(result.converted, true)
  assert.equal((await PDFDocument.load(result.data)).getPageCount(), 3)
  assert.deepEqual(result.files.map((file) => file.name), ['First.pdf', 'photo.png'])
  assert.deepEqual(result.skipped.map((file) => file.name), ['odd.bin'])
  await assert.rejects(main.invoke('file:combine-dropped', [{ name: 'odd.bin', data: Buffer.from([0, 1, 0, 2, 255, 0]) }]))
})

test('pages are made into a file first; only such a file can be dragged out', async () => {
  const main = loadMain()
  const source = await numbered(3, 'Page')
  const pages = await main.invoke('pdf:prepare-page-drag', source, [2, 0], 'Report - 2 pages.pdf')
  assert.equal(path.basename(pages), 'Report - 2 pages.pdf')
  assert.equal((await PDFDocument.load(fs.readFileSync(pages))).getPageCount(), 2)
  const whole = await main.invoke('pdf:prepare-page-drag', source, null, 'Report.pdf')
  assert.deepEqual(new Uint8Array(fs.readFileSync(whole)), source)
  await assert.rejects(main.invoke('pdf:start-page-drag', '/etc/hostname'), /not ready/)
  await assert.rejects(main.invoke('pdf:start-page-drag', path.join(path.dirname(whole), '..', '..', 'x.pdf')), /not ready/)
})
