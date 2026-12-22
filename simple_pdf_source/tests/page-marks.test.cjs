'use strict'

const assert = require('node:assert/strict')
const test = require('node:test')
const { PDFDocument, StandardFonts, degrees } = require('pdf-lib')
const { loadMain } = require('./helpers/electron-harness.cjs')
const { pageTexts, pdfjs, textItems } = require('./helpers/pdf-test-utils.cjs')

async function samplePdf(rotations = [0, 0, 0]) {
  const doc = await PDFDocument.create()
  const font = await doc.embedFont(StandardFonts.Helvetica)
  for (const [index, rotation] of rotations.entries()) {
    const page = doc.addPage([400, 600])
    page.drawText(`Body ${index + 1}`, { x: 100, y: 300, size: 14, font })
    if (rotation) page.setRotation(degrees(rotation))
  }
  return doc.save()
}

/** Where each piece of text starts on the page as it is shown. */
async function shownText(bytes, pageNumber) {
  const { getDocument, Util } = await pdfjs()
  const pdf = await getDocument({ data: new Uint8Array(bytes), isEvalSupported: false }).promise
  try {
    const page = await pdf.getPage(pageNumber)
    const viewport = page.getViewport({ scale: 1 })
    return (await page.getTextContent()).items.filter((item) => item.str?.trim()).map((item) => {
      const matrix = Util.transform(viewport.transform, item.transform)
      return { text: item.str, x: matrix[4], y: matrix[5], angle: Math.round(Math.atan2(matrix[1], matrix[0]) * 180 / Math.PI), width: viewport.width, height: viewport.height }
    })
  } finally {
    await pdf.destroy()
  }
}

test('page and Bates numbers are written in sequence and can be replaced and removed', async () => {
  const { invoke } = loadMain()
  const source = await samplePdf()
  const numbered = await invoke('pdf:mutate', source, { type: 'header-footer', footerCenter: 'Page {page} of {pages}', headerRight: '{bates}', headerLeft: 'Отчёт', bates: { prefix: 'ABC', digits: 5, start: 98 } })
  const texts = await pageTexts(numbered)
  assert.ok(texts[0].includes('Page 1 of 3') && texts[0].includes('ABC00098') && texts[0].includes('Отчёт'), texts[0])
  assert.ok(texts[2].includes('Page 3 of 3') && texts[2].includes('ABC00100'), texts[2])
  const again = await invoke('pdf:mutate', numbered, { type: 'header-footer', footerCenter: '{page}', pages: [1, 2], startNumber: 5 })
  assert.deepEqual((await pageTexts(again)).map((text) => text.trim()), ['Body 1', 'Body 25', 'Body 36'])
  const removed = await invoke('pdf:mutate', again, { type: 'remove-marks', kind: 'headerFooter' })
  assert.deepEqual((await pageTexts(removed)).map((text) => text.trim()), ['Body 1', 'Body 2', 'Body 3'])
  await assert.rejects(invoke('pdf:mutate', removed, { type: 'remove-marks', kind: 'headerFooter' }), /no header or footer/)
})

test('on turned pages the footer is at the bottom of the page as shown, reading upright', async () => {
  const { invoke } = loadMain()
  const bytes = await invoke('pdf:mutate', await samplePdf([0, 90, 180, 270]), { type: 'header-footer', footerCenter: 'Footer', headerLeft: 'Header' })
  for (let number = 1; number <= 4; number += 1) {
    const items = await shownText(bytes, number)
    const footer = items.find((item) => item.text === 'Footer')
    const header = items.find((item) => item.text === 'Header')
    assert.equal(footer.angle, 0, `page ${number}`)
    assert.ok(footer.y > footer.height - 40 && Math.abs(footer.x - footer.width / 2) < 30, `page ${number}: ${JSON.stringify(footer)}`)
    assert.ok(header.y < 45 && header.x < 40, `page ${number}: ${JSON.stringify(header)}`)
  }
})

test('a watermark crosses the middle of the page, over or behind it, and can be removed', async () => {
  const { invoke } = loadMain()
  const source = await samplePdf([0, 90])
  for (const behind of [false, true]) {
    const marked = await invoke('pdf:mutate', source, { type: 'watermark', text: 'DRAFT', behind, angle: 45, opacity: 0.2 })
    for (const number of [1, 2]) {
      const items = await shownText(marked, number)
      const mark = items.find((item) => item.text === 'DRAFT')
      assert.equal(mark.angle, -45)
      assert.ok(mark.x > 0 && mark.x < mark.width / 2 && mark.y > mark.height / 2 && mark.y < mark.height)
    }
    const order = (await textItems(marked))[0].map((item) => item.str).filter((text) => text.trim())
    assert.deepEqual(order, behind ? ['DRAFT', 'Body 1'] : ['Body 1', 'DRAFT'])
    const removed = await invoke('pdf:mutate', marked, { type: 'remove-marks', kind: 'watermark' })
    assert.deepEqual((await pageTexts(removed)).map((text) => text.trim()), ['Body 1', 'Body 2'])
  }
})

test('margins crop the page as it is shown, and the full page can be brought back', async () => {
  const { invoke } = loadMain()
  const cropped = await invoke('pdf:mutate', await samplePdf([0, 90]), { type: 'crop-pages', margins: { top: 10, right: 20, bottom: 30, left: 40 } })
  const doc = await PDFDocument.load(cropped)
  assert.deepEqual(doc.getPage(0).getCropBox(), { x: 40, y: 30, width: 340, height: 560 })
  assert.deepEqual(doc.getPage(1).getCropBox(), { x: 10, y: 40, width: 360, height: 540 })
  const restored = await PDFDocument.load(await invoke('pdf:mutate', cropped, { type: 'crop-pages', reset: true }))
  assert.deepEqual(restored.getPage(1).getCropBox(), { x: 0, y: 0, width: 400, height: 600 })
  await assert.rejects(invoke('pdf:mutate', cropped, { type: 'crop-pages', margins: { left: 300, right: 300 } }), /leave nothing/)
})

test('links can be added, changed and removed; only web and mail addresses are allowed', async () => {
  const { invoke } = loadMain()
  const links = async (bytes) => {
    const { getDocument } = await pdfjs()
    const pdf = await getDocument({ data: new Uint8Array(bytes), isEvalSupported: false }).promise
    const items = (await (await pdf.getPage(1)).getAnnotations()).filter((item) => item.subtype === 'Link')
    await pdf.destroy()
    return items
  }
  const rect = { x: 50, y: 50, width: 100, height: 20 }
  let bytes = await invoke('pdf:mutate', await samplePdf(), { type: 'link', action: 'add', pageIndex: 0, rect, url: 'example.com/a' })
  assert.equal((await links(bytes))[0].url, 'https://example.com/a')
  bytes = await invoke('pdf:mutate', bytes, { type: 'link', action: 'edit', pageIndex: 0, ref: (await links(bytes))[0].id, targetPage: 2 })
  assert.equal((await links(bytes))[0].url, undefined)
  assert.ok(Array.isArray((await links(bytes))[0].dest))
  bytes = await invoke('pdf:mutate', bytes, { type: 'link', action: 'delete', pageIndex: 0, ref: (await links(bytes))[0].id })
  assert.equal((await links(bytes)).length, 0)
  await assert.rejects(invoke('pdf:mutate', bytes, { type: 'link', action: 'add', pageIndex: 0, rect, url: 'javascript:alert(1)' }), /web pages and e-mail/)
})
