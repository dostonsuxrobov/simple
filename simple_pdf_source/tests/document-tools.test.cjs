'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const test = require('node:test')
const { createCanvas } = require('@napi-rs/canvas')
const { PDFDocument, PDFName, PDFString, StandardFonts, degrees } = require('pdf-lib')
const { loadMain } = require('./helpers/electron-harness.cjs')
const { documentContainsText, pageTexts, pdfjs } = require('./helpers/pdf-test-utils.cjs')
const { compress, protect, redact } = require('../electron/document-tools.cjs')

async function rendered(bytes, pageNumber = 1, scale = 1) {
  const { getDocument } = await pdfjs()
  const pdf = await getDocument({ data: new Uint8Array(bytes), isEvalSupported: false }).promise
  try {
    const page = await pdf.getPage(pageNumber)
    const viewport = page.getViewport({ scale })
    const canvas = createCanvas(viewport.width, viewport.height)
    const context = canvas.getContext('2d')
    await page.render({ canvasContext: context, viewport }).promise
    return { canvas, context, at: (x, y) => [...context.getImageData(Math.round(x), Math.round(y), 1, 1).data].slice(0, 3), annotations: await page.getAnnotations({ intent: 'any' }) }
  } finally {
    await pdf.destroy()
  }
}

test('redaction removes the text, picture pixels, form values and comments under the area from the file', async () => {
  const { invoke } = loadMain()
  const doc = await PDFDocument.create()
  const font = await doc.embedFont(StandardFonts.Helvetica)
  const page = doc.addPage([400, 400])
  page.drawText('Name: SECRETNAME stays public', { x: 40, y: 340, size: 14, font })
  const canvas = createCanvas(200, 100)
  const context = canvas.getContext('2d')
  context.fillStyle = '#ff0000'
  context.fillRect(0, 0, 100, 100)
  context.fillStyle = '#00ff00'
  context.fillRect(100, 0, 100, 100)
  page.drawImage(await doc.embedPng(canvas.toBuffer('image/png')), { x: 40, y: 200, width: 200, height: 100 })
  const field = doc.getForm().createTextField('salary')
  field.setText('SECRETSALARY')
  field.addToPage(page, { x: 40, y: 120, width: 200, height: 24 })
  const kept = doc.getForm().createTextField('city')
  kept.setText('Springfield')
  kept.addToPage(page, { x: 40, y: 60, width: 200, height: 24 })
  const element = doc.context.register(doc.context.obj({ Type: 'StructElem', S: 'P', K: 0, Pg: page.ref, ActualText: PDFString.of('Name: SECRETNAME stays public') }))
  doc.catalog.set(PDFName.of('StructTreeRoot'), doc.context.obj({ Type: 'StructTreeRoot', K: [element] }))
  const source = await invoke('pdf:flatten-overlays', await doc.save(), [
    { id: 'n', type: 'note', pageIndex: 0, rect: { x: 100, y: 345, width: 20, height: 20 }, comment: 'SECRETCOMMENT', author: 'Me' },
  ], {}, {})
  for (const secret of ['SECRETNAME', 'SECRETSALARY', 'SECRETCOMMENT']) assert.equal(await documentContainsText(source, secret), true, secret)

  const nameStart = 40 + font.widthOfTextAtSize('Name: ', 14)
  const nameWidth = font.widthOfTextAtSize('SECRETNAME', 14)
  const redacted = await invoke('pdf:mutate', source, { type: 'redact', areas: [
    { pageIndex: 0, rect: { x: nameStart, y: 336, width: nameWidth, height: 16 } },
    { pageIndex: 0, rect: { x: 40, y: 200, width: 100, height: 100 } },
    { pageIndex: 0, rect: { x: 60, y: 125, width: 50, height: 10 } },
  ] })
  for (const secret of ['SECRETNAME', 'SECRETSALARY', 'SECRETCOMMENT']) assert.equal(await documentContainsText(redacted, secret), false, secret)
  const text = (await pageTexts(redacted))[0]
  assert.ok(/Name:/.test(text) && /stays public/.test(text), text)
  const image = await rendered(redacted)
  assert.deepEqual(image.at(nameStart + nameWidth / 2, 400 - 344), [0, 0, 0])
  assert.deepEqual(image.at(90, 150), [0, 0, 0], 'redacted half of the picture')
  assert.ok(image.at(190, 150)[1] > 200 && image.at(190, 150)[0] < 60, 'the other half stays')
  const saved = await PDFDocument.load(redacted)
  assert.deepEqual(saved.getForm().getFields().map((item) => item.getName()), ['city'])
  // The picture's own pixels are gone too, not only covered.
  const { loadMupdf } = require('../electron/mupdf-loader.cjs')
  const mupdf = await loadMupdf()
  const file = mupdf.Document.openDocument(redacted, 'application/pdf')
  for (let number = 1; number < file.countObjects(); number += 1) {
    const object = file.newIndirect(number)
    if (!object.isStream() || object.get('Subtype').isNull() || object.get('Subtype').asName() !== 'Image') continue
    const pixmap = file.loadImage(object).toPixmap()
    const pixels = pixmap.getPixels()
    const offset = (50 * pixmap.getWidth() + 50) * pixmap.getNumberOfComponents()
    assert.notDeepEqual([...pixels.slice(offset, offset + 3)], [255, 0, 0])
  }
  file.destroy()
})

test('redaction leaves no copy in replies, pop-ups, thumbnails, private data, replacement text or covered lines', async () => {
  const doc = await PDFDocument.create()
  const { context } = doc
  const font = await doc.embedFont(StandardFonts.Helvetica)
  const page = doc.addPage([400, 400])
  page.node.set(PDFName.of('Resources'), context.obj({ Font: { F1: font.ref }, Properties: { P1: { ActualText: PDFString.of('LEAKNAMED') } } }))
  const form = context.register(context.stream('/Span <</ActualText (LEAKFORM)>> BDC BT /F1 14 Tf 100 300 Td (x) Tj ET EMC', { Type: 'XObject', Subtype: 'Form', BBox: [0, 0, 400, 400], Resources: { Font: { F1: font.ref } } }))
  page.node.setXObject(PDFName.of('Fx'), form)
  page.node.addContentStream(context.register(context.stream([
    '/Span <</Lang (en) /ActualText (LEAK\\) (nested) CONTENT)>> BDC BT /F1 14 Tf 100 300 Td (LEAKSHOWN) Tj ET EMC',
    '/Span /P1 BDC EMC /Fx Do 0 0 1 RG 3 w 120 302 m 130 310 l S',
    'BT /F1 14 Tf 100 100 Td (PUBLIC /ActualText (kept) text) Tj ET',
  ].join('\n'))))
  page.node.set(PDFName.of('Thumb'), context.register(context.stream('LEAKTHUMB', { Width: 3, Height: 1, ColorSpace: 'DeviceRGB', BitsPerComponent: 8 })))
  page.node.set(PDFName.of('PieceInfo'), context.obj({ App: { Private: PDFString.of('LEAKPRIVATE') } }))
  const comment = context.register(context.obj({ Type: 'Annot', Subtype: 'Highlight', Rect: [98, 295, 200, 313], Contents: PDFString.of('LEAKNOTE') }))
  const reply = context.register(context.obj({ Type: 'Annot', Subtype: 'Text', Rect: [0, 0, 0, 0], IRT: comment, Contents: PDFString.of('LEAKREPLY') }))
  const second = context.register(context.obj({ Type: 'Annot', Subtype: 'Text', Rect: [0, 0, 0, 0], IRT: reply, Contents: PDFString.of('LEAKSECOND') }))
  const popup = context.register(context.obj({ Type: 'Annot', Subtype: 'Popup', Rect: [300, 10, 380, 50], Parent: comment, Contents: PDFString.of('LEAKPOPUP') }))
  const other = context.register(context.obj({ Type: 'Annot', Subtype: 'Text', Rect: [10, 10, 30, 30], Contents: PDFString.of('OTHERNOTE') }))
  page.node.set(PDFName.of('Annots'), context.obj([second, comment, reply, popup, other]))

  const output = await redact(await doc.save(), [{ pageIndex: 0, rect: { x: 98, y: 295, width: 140, height: 18 } }])
  const { loadMupdf } = require('../electron/mupdf-loader.cjs')
  const mupdf = await loadMupdf()
  const file = mupdf.Document.openDocument(output, 'application/pdf')
  let everything = ''
  for (let number = 1; number < file.countObjects(); number += 1) {
    const object = file.newIndirect(number)
    everything += `${object.resolve()}\n`
    if (object.isStream()) everything += `${Buffer.from(object.readStream().asUint8Array()).toString('latin1')}\n`
  }
  file.destroy()
  assert.deepEqual([...new Set(everything.match(/LEAK\w*/g))], [])
  assert.doesNotMatch(everything, /nested/)
  assert.doesNotMatch(everything, /130 310/, 'the line under the mark is gone')
  assert.match(everything, /OTHERNOTE/)
  assert.ok((await pageTexts(output))[0].includes('PUBLIC /ActualText (kept) text'))
})

test('redaction finds its place on turned and cropped pages', async () => {
  const { invoke } = loadMain()
  for (const rotation of [0, 90, 180, 270]) {
    const doc = await PDFDocument.create()
    const page = doc.addPage([400, 300])
    page.drawText('KEEPME', { x: 60, y: 200, size: 12 })
    page.drawText('HIDEME', { x: 60, y: 100, size: 12 })
    page.setCropBox(20, 30, 350, 250)
    page.setRotation(degrees(rotation))
    const output = await invoke('pdf:mutate', await doc.save(), { type: 'redact', areas: [{ pageIndex: 0, rect: { x: 55, y: 96, width: 70, height: 16 } }] })
    assert.equal(await documentContainsText(output, 'HIDEME'), false, `rotation ${rotation}`)
    assert.ok((await pageTexts(output))[0].includes('KEEPME'))
  }
})

test('hidden information is removed: properties, attachments and scripts', async () => {
  const { invoke } = loadMain()
  const doc = await PDFDocument.create()
  doc.addPage([200, 200]).drawText('Visible')
  doc.setAuthor('HIDDENAUTHOR')
  await doc.attach(Buffer.from('HIDDENATTACHMENT'), 'note.txt', { mimeType: 'text/plain' })
  doc.addJavaScript('main', 'app.alert("HIDDENSCRIPT")')
  const source = await doc.save()
  const output = await invoke('pdf:mutate', source, { type: 'remove-hidden' })
  for (const text of ['HIDDENAUTHOR', 'HIDDENATTACHMENT', 'HIDDENSCRIPT']) {
    assert.equal(await documentContainsText(source, text), true, text)
    assert.equal(await documentContainsText(output, text), false, text)
  }
  assert.ok((await pageTexts(output))[0].includes('Visible'))
})

test('a protected copy opens only with its password and carries the restrictions', async () => {
  const doc = await PDFDocument.create()
  doc.addPage([200, 200]).drawText('Private')
  const output = await protect(await doc.save(), { openPassword: 'open me', ownerPassword: 'change me', allow: { print: false, copy: false } })
  const { getDocument, PermissionFlag } = await pdfjs()
  const open = (password) => getDocument({ data: new Uint8Array(output), password, isEvalSupported: false }).promise
  await assert.rejects(open(undefined), /password/i)
  await assert.rejects(open('wrong'), /password/i)
  const pdf = await open('open me')
  const permissions = await pdf.getPermissions()
  assert.equal(permissions.includes(PermissionFlag.PRINT), false)
  assert.equal(permissions.includes(PermissionFlag.COPY), false)
  assert.equal(permissions.includes(PermissionFlag.MODIFY_ANNOTATIONS), true)
  await pdf.destroy()
  const { unlockPdf } = require('../electron/pdf-unlock.cjs')
  const unlocked = await unlockPdf(output, 'open me')
  assert.equal(unlocked.status, 'unlocked')
  assert.ok((await pageTexts(unlocked.data))[0].includes('Private'))
  for (const password of ['a,b', '"q",', 'пароль', 'a\\b=c']) assert.equal((await unlockPdf(await protect(await doc.save(), { openPassword: password }), password)).status, 'unlocked', password)
  await assert.rejects(protect(await doc.save(), { openPassword: 'a', allow: { print: false } }), /permissions password/)
  // With only an open password, an empty owner password must not open the file.
  const simple = await protect(await doc.save(), { openPassword: 'only' })
  assert.notEqual((await unlockPdf(simple, '')).status, 'unlocked')
})

test('a smaller copy resamples large pictures and looks the same', async () => {
  const doc = await PDFDocument.create()
  const canvas = createCanvas(1600, 1200)
  const context = canvas.getContext('2d')
  for (let y = 0; y < 1200; y += 8) for (let x = 0; x < 1600; x += 8) {
    context.fillStyle = `rgb(${x * 255 / 1600 | 0}, ${y * 255 / 1200 | 0}, ${(x * 7 + y * 13) % 60 + 90})`
    context.fillRect(x, y, 8, 8)
  }
  const page = doc.addPage([400, 400])
  page.drawImage(await doc.embedPng(canvas.toBuffer('image/png')), { x: 50, y: 100, width: 300, height: 225 })
  page.drawText('Caption', { x: 50, y: 60, size: 12 })
  const source = await doc.save()
  const { data, report } = await compress(source, { dpi: 150, quality: 70 })
  assert.equal(report.images, 1)
  assert.ok(data.byteLength < source.byteLength / 2, `${source.byteLength} -> ${data.byteLength}`)
  const [before, after] = [await rendered(source), await rendered(data)]
  for (const [x, y] of [[80, 100], [200, 200], [320, 280]]) {
    before.at(x, y).forEach((value, index) => assert.ok(Math.abs(value - after.at(x, y)[index]) < 24, `${before.at(x, y)} / ${after.at(x, y)}`))
  }
  assert.ok((await pageTexts(data))[0].includes('Caption'))
  const again = await compress(data, { dpi: 150, quality: 70 })
  assert.ok(again.report.after <= data.byteLength)
})

test('a smaller copy keeps every picture and its colours: transparency, CMYK, palettes, spot colours', async () => {
  const [width, height] = [600, 400]
  const samples = (components, at) => {
    const bytes = Buffer.alloc(width * height * components)
    for (let y = 0; y < height; y += 1) for (let x = 0; x < width; x += 1) bytes.set(at(x, y), (y * width + x) * components)
    return bytes
  }
  const grain = (x, y) => ((x * 73856093 ^ y * 19349663) >>> 5) % 17
  const photo = (x, y) => [x * 220 / width + grain(x, y), y * 220 / height + grain(y, x), 130 + grain(x + 7, y)]
  const disc = (x, y) => [Math.max(0, Math.min(255, (180 - Math.hypot(x - 300, y - 200)) * 6))]
  const spot = () => ['Separation', 'Spot', 'DeviceCMYK', { FunctionType: 2, Domain: [0, 1], C0: [0, 0, 0, 0], C1: [0, 1, 1, 0], N: 1 }]
  const palette = (doc) => ['Indexed', 'DeviceRGB', 3, doc.context.register(doc.context.stream(Buffer.from([255, 255, 255, 200, 0, 0, 0, 90, 200, 0, 0, 0])))]
  const kinds = {
    transparent: (picture) => picture({ ColorSpace: 'DeviceRGB', SMask: picture({ ColorSpace: 'DeviceGray' }, samples(1, disc)) }, samples(3, photo)),
    matte: (picture) => picture({ ColorSpace: 'DeviceRGB', SMask: picture({ ColorSpace: 'DeviceGray', Matte: [0, 0, 0] }, samples(1, disc)) }, samples(3, (x, y) => photo(x, y).map((value) => value * disc(x, y)[0] / 255))),
    cmyk: (picture) => picture({ ColorSpace: 'DeviceCMYK' }, samples(4, (x, y) => [x * 250 / width, y * 200 / height, 250 - x * 250 / width, grain(x, y)])),
    palette: (picture, doc) => picture({ ColorSpace: palette(doc) }, samples(1, (x, y) => [(Math.floor(x / 60) + Math.floor(y / 50)) % 4])),
    spot: (picture) => picture({ ColorSpace: spot() }, samples(1, (x) => [x * 250 / width])),
  }
  const doc = await PDFDocument.create()
  const picture = (entries, bytes) => doc.context.register(doc.context.flateStream(bytes, { Type: 'XObject', Subtype: 'Image', Width: width, Height: height, BitsPerComponent: 8, ...entries }))
  for (const make of Object.values(kinds)) {
    const page = doc.addPage([200, 160])
    page.node.set(PDFName.of('Resources'), doc.context.obj({ XObject: { I: make(picture, doc) } }))
    page.node.set(PDFName.of('Contents'), doc.context.register(doc.context.stream('0.8 0.9 1 rg 0 0 200 160 re f q 150 0 0 100 25 30 cm /I Do Q')))
  }
  const source = await doc.save()
  const { data, report } = await compress(source, { dpi: 150, quality: 70 })
  assert.ok(report.images >= 2)
  assert.ok(data.byteLength < source.byteLength)
  for (const [index, kind] of Object.keys(kinds).entries()) {
    const [before, after] = [await rendered(source, index + 1, 2), await rendered(data, index + 1, 2)]
    // The middles of the palette's squares, away from their edges.
    for (const [x, y] of [[65, 85], [95, 110], [200, 160], [215, 135], [245, 185], [335, 235]]) {
      before.at(x, y).forEach((value, channel) => assert.ok(Math.abs(value - after.at(x, y)[channel]) < 22, `${kind} at ${x},${y}: ${before.at(x, y)} / ${after.at(x, y)}`))
    }
  }
})

test('splitting writes each part as its own PDF', async () => {
  const harness = loadMain()
  const electron = require('electron')
  const doc = await PDFDocument.create()
  for (let index = 1; index <= 5; index += 1) doc.addPage([200, 200]).drawText(`Page ${index}`)
  const folder = path.join(harness.temp, 'split')
  fs.mkdirSync(folder)
  const original = electron.dialog.showOpenDialog
  electron.dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [folder] })
  try {
    const result = await harness.invoke('pdf:split', await doc.save(), [{ name: 'Pages 1-2', indices: [0, 1] }, { name: 'Pages 3-4', indices: [2, 3] }, { name: 'Page 5', indices: [4] }], 'Report.pdf')
    assert.equal(result.count, 3)
    const files = fs.readdirSync(result.path).sort()
    assert.deepEqual(files, ['1 Pages 1-2.pdf', '2 Pages 3-4.pdf', '3 Page 5.pdf'])
    assert.deepEqual((await pageTexts(fs.readFileSync(path.join(result.path, files[1])))).map((text) => text.trim()), ['Page 3', 'Page 4'])
  } finally {
    electron.dialog.showOpenDialog = original
  }
})
