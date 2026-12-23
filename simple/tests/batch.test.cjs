'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const { PDFDocument, StandardFonts } = require('../../simple_pdf_source/node_modules/pdf-lib')
const JSZip = require('../../simple_pdf_source/node_modules/jszip')
const { protect } = require('../../simple_pdf_source/electron/document-tools.cjs')
const { hasEncryptionDictionary, unlockPdf } = require('../../simple_pdf_source/electron/pdf-unlock.cjs')
const { officeOpener } = require('../../simple_pdf_source/electron/office-unlock.cjs')
const { encodePng } = require('../../simple_pdf_source/electron/image-to-pdf.cjs')
const { actionsFor } = require('../launcher/batch-policy.cjs')
const { newNames, renameAll } = require('../launcher/batch-rename.cjs')
const { runBatch, writeNew } = require('../launcher/batch-service.cjs')

function place(t) {
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-batch-'))
  t.after(() => fs.rmSync(directory, { recursive: true, force: true }))
  return (name, content) => { const file = path.join(directory, name); if (content !== undefined) fs.writeFileSync(file, content); return file }
}

async function pdf(text = 'Hello batch', picture = false) {
  const document = await PDFDocument.create()
  const page = document.addPage([300, 200])
  if (text) page.drawText(text, { x: 20, y: 150, size: 14, font: await document.embedFont(StandardFonts.Helvetica) })
  if (picture) {
    const pixels = Buffer.alloc(1200 * 800 * 3)
    for (let index = 0; index < pixels.length; index += 1) pixels[index] = (index * 7919 + (index >> 9)) & 255
    page.drawImage(await document.embedPng(encodePng(1200, 800, 3, pixels)), { x: 20, y: 20, width: 100, height: 66 })
  }
  return Buffer.from(await document.save())
}

async function batch(action, paths, options = {}, answers = [], folder = null) {
  const done = []
  const asked = []
  const totals = await runBatch({ action, paths, folder, options, part: '.simple-test.part' }, {
    progress: (progress) => { if (progress.done) done.push(progress.done) },
    call: async (name, file, wrong) => { if (name !== 'askPassword') throw new Error(`no ${name} here`); asked.push([file, wrong]); return answers.length ? answers.shift() : null },
  })
  return { totals, done, asked }
}

test('every file can be renamed, and only fitting files take part in the rest', () => {
  assert.deepEqual(actionsFor('photo.HEIC'), ['pdf', 'pictures', 'rename'])
  assert.deepEqual(actionsFor('x.pdf'), ['pictures', 'smaller', 'text', 'protect', 'unprotect', 'rename'])
  assert.deepEqual(actionsFor('archive.zip'), ['rename'])
})

test('names follow the pattern, and names that cannot be used are said before anything happens', () => {
  const files = ['/a/IMG 1.jpg', '/a/IMG 2.jpg'].map((file) => ({ path: file, mtimeMs: new Date(2026, 11, 3, 12).getTime() }))
  assert.deepEqual(newNames(files, { pattern: '{date} trip {nnn}', start: 9 }).map((item) => item.next), ['2026-12-03 trip 009.jpg', '2026-12-03 trip 010.jpg'])
  assert.deepEqual(newNames(files, { find: 'IMG', replace: 'Photo' }).map((item) => item.next), ['Photo 1.jpg', 'Photo 2.jpg'])
  assert.match(newNames(files, { pattern: 'same' })[1].problem, /would get this name too/)
  assert.equal(newNames(files, { pattern: 'same' })[0].problem, null)
  assert.match(newNames(files, { pattern: 'a/b' })[0].problem, /cannot have/)
  assert.match(newNames(files, { pattern: 'con' })[0].problem, /Windows/)
  assert.equal(newNames(files, { pattern: '$& {name}' })[0].next, '$& IMG 1.jpg')
})

test('renaming can swap names, never replaces a file, and is taken back when it fails', async (t) => {
  const file = place(t)
  const [a, b, c] = [file('a.txt', 'A'), file('b.txt', 'B'), file('c.txt', 'C')]
  assert.equal(await renameAll([{ from: a, to: b }, { from: b, to: a }, { from: c, to: c }]), 2)
  assert.deepEqual([a, b, c].map((name) => fs.readFileSync(name, 'utf8')), ['B', 'A', 'C'])
  await assert.rejects(renameAll([{ from: a, to: file('new.txt') }, { from: b, to: c }]), /"c.txt" exists already\. Every file has its old name/)
  assert.deepEqual(fs.readdirSync(path.dirname(a)).sort(), ['a.txt', 'b.txt', 'c.txt'])
  assert.deepEqual([a, b, c].map((name) => fs.readFileSync(name, 'utf8')), ['B', 'A', 'C'])
})

test('a new file never replaces one', async (t) => {
  const file = place(t)
  const folder = path.dirname(file('x'))
  file('note.txt', 'mine')
  assert.equal(path.basename(await writeNew(folder, 'note.txt', Buffer.from('new'), '.part')), 'note (2).txt')
  assert.equal(path.basename(await writeNew(folder, 'note.txt', Buffer.from('newer'), '.part')), 'note (3).txt')
  assert.equal(fs.readFileSync(path.join(folder, 'note.txt'), 'utf8'), 'mine')
  assert.ok(!fs.readdirSync(folder).includes('.part'))
})

test('text and pictures come out of PDFs; a scan, a damaged file and an empty one are named and the rest go on', async (t) => {
  const file = place(t)
  const paths = [file('good.pdf', await pdf('Invoice 77')), file('scan.pdf', await pdf('')), file('broken.pdf', 'no pdf'), file('empty.pdf', ''), file('gone.pdf')]
  const { totals, done } = await batch('text', paths)
  assert.deepEqual([totals.made, totals.skipped, totals.failed], [1, 1, 3])
  assert.match(fs.readFileSync(file('good.txt'), 'utf8'), /Invoice 77/)
  assert.match(done[1].message, /probably a scan/)
  assert.match(done[4].message, /moved, renamed or deleted/)
  const pictures = await batch('pictures', [paths[0]], { format: 'jpeg', quality: 80, dpi: 144 })
  assert.equal(path.basename(pictures.done[0].outputs[0]), 'good - page 001.jpg')
  assert.equal(fs.readFileSync(pictures.done[0].outputs[0]).subarray(0, 3).toString('hex'), 'ffd8ff')
  const limited = await batch('pictures', [paths[0]], { format: 'png', maxSide: 150, dpi: 300 })
  assert.equal(fs.readFileSync(limited.done[0].outputs[0]).readUInt32BE(16), 150)
})

test('PDFs get smaller, keep their password, and small ones are left alone', async (t) => {
  const file = place(t)
  const large = await pdf('Pictures', true)
  const paths = [file('large.pdf', large), file('small.pdf', await pdf()), file('locked.pdf', await protect(large, { openPassword: 'open' })), file('locked2.pdf', await protect(large, { openPassword: 'open' }))]
  const { totals, done, asked } = await batch('smaller', paths, { dpi: 96, quality: 55 }, ['nope', 'open'])
  assert.deepEqual([totals.made, totals.skipped, totals.failed], [3, 1, 0], JSON.stringify(done))
  assert.deepEqual(asked, [['locked.pdf', false], ['locked.pdf', true]], 'the second file opens with the password typed for the first')
  assert.ok(totals.after < totals.before / 2)
  const locked = fs.readFileSync(file('locked (smaller).pdf'))
  assert.equal((await unlockPdf(locked, '')).status, 'needs-password')
  assert.equal((await unlockPdf(locked, 'open')).status, 'unlocked')
  assert.deepEqual(fs.readFileSync(paths[0]), large)
})

test('passwords are added and removed; restrictions go only with the password that set them', async (t) => {
  const file = place(t)
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<Types/>')
  zip.file('word/document.xml', '<w/>')
  const word = await zip.generateAsync({ type: 'nodebuffer' })
  const paths = [file('a.pdf', await pdf()), file('b.docx', word)]
  const added = await batch('protect', paths, { password: 'p,"1' })
  assert.deepEqual([added.totals.made, added.totals.failed], [2, 0], JSON.stringify(added.done))
  const [lockedPdf, lockedWord] = [file('a (protected).pdf'), file('b (protected).docx')]
  assert.ok(hasEncryptionDictionary(fs.readFileSync(lockedPdf)))
  assert.ok(await (await officeOpener(fs.readFileSync(lockedWord)))('p,"1'))
  assert.equal((await batch('protect', [lockedPdf, lockedWord], { password: 'x' })).totals.skipped, 2)
  const removed = await batch('unprotect', [lockedPdf, lockedWord, paths[0]], {}, ['p,"1'])
  assert.deepEqual([removed.totals.made, removed.totals.skipped, removed.asked.length], [2, 1, 1], JSON.stringify(removed.done))
  assert.deepEqual(fs.readFileSync(file('b (protected) (no password).docx')), word)
  assert.ok(!hasEncryptionDictionary(fs.readFileSync(file('a (protected) (no password).pdf'))))

  const restricted = file('restricted.pdf', await protect(await pdf(), { ownerPassword: 'owner', allow: { copy: false } }))
  const refused = await batch('unprotect', [restricted], {}, ['guess', null])
  assert.equal(refused.totals.failed, 1)
  assert.match(refused.done[0].message, /restrictions were kept/)
  assert.equal((await batch('unprotect', [restricted], {}, ['owner'])).totals.made, 1)
})
