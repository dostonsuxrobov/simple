'use strict'

// "Change many files" in the real launcher window: every kind of input to PDF, pictures,
// passwords, a stopped run, renaming and undo.
//   xvfb-run -a <electron> --no-sandbox --ozone-platform=x11 scripts/batch-smoke.cjs
//   (after scripts/sync-build.cjs; QA_SHOTS=folder keeps pictures)
const { app, BrowserWindow, dialog, nativeImage } = require('electron')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const { PDFDocument, StandardFonts } = require('../../simple_pdf_source/node_modules/pdf-lib')
const JSZip = require('../../simple_pdf_source/node_modules/jszip')
const XLSX = require('../../simple_pdf_source/node_modules/xlsx')
const { protect } = require('../../simple_pdf_source/electron/document-tools.cjs')
const { loadMupdf } = require('../../simple_pdf_source/electron/mupdf-loader.cjs')

const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-batch-smoke-'))
process.env.SIMPLE_IO_JOURNAL_DIR = path.join(directory, 'journal')
process.env.SIMPLE_USER_DATA_DIR = path.join(directory, 'profile')
app.setPath('userData', path.join(directory, 'profile', 'launcher'))
const input = path.join(directory, 'in')
const output = path.join(directory, 'out')
for (const folder of [input, output]) fs.mkdirSync(folder)
const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms))
const put = (name, bytes) => { fs.writeFileSync(path.join(input, name), bytes); return path.join(input, name) }

async function docx(text) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  zip.file('_rels/.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
  zip.file('word/document.xml', `<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`)
  return zip.generateAsync({ type: 'nodebuffer' })
}
async function pdf(text, pages = 1) {
  const document = await PDFDocument.create()
  const font = await document.embedFont(StandardFonts.Helvetica)
  for (let page = 1; page <= pages; page += 1) document.addPage([400, 300]).drawText(`${text} ${page}`, { x: 30, y: 200, size: 18, font })
  return Buffer.from(await document.save())
}
async function textOf(file) {
  const mupdf = await loadMupdf()
  const document = mupdf.Document.openDocument(fs.readFileSync(file), 'application/pdf')
  return Array.from({ length: document.countPages() }, (_, index) => document.loadPage(index).toStructuredText().asText()).join('\n')
}

app.whenReady().then(async () => {
  let exitCode = 1
  try {
    const picture = nativeImage.createFromBitmap(Buffer.alloc(640 * 480 * 4, 120), { width: 640, height: 480 })
    const book = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['Load', 'Amount'], ['L-778', 1250]]), 'Loads')
    put('letter.docx', await docx('Dear dispatcher'))
    put('loads.xlsx', XLSX.write(book, { type: 'buffer', bookType: 'xlsx' }))
    put('loads.ods', XLSX.write(book, { type: 'buffer', bookType: 'ods' }))
    put('rates.csv', 'City,Rate\nOmaha,3.10\n')
    put('rates.tsv', 'City\tRate\nTulsa\t2.90\n')
    put('notes.txt', 'Plain notes here\n')
    put('readme.md', '# Heading one\n\nSome **bold** words\n')
    put('memo.rtf', '{\\rtf1\\ansi Rich memo text\\par}')
    put('photo.jpg', picture.toJPEG(80))
    put('shape.svg', '<svg xmlns="http://www.w3.org/2000/svg" width="300" height="200"><rect width="300" height="200" fill="#444"/></svg>')
    put('report.pdf', await pdf('Report page', 3))
    put('broken.docx', 'nothing')
    fs.writeFileSync(path.join(directory, 'locked.pdf'), await protect(await pdf('Locked page', 2), { openPassword: 'open' }))
    const { buildHeic, picture: heicPicture } = require('../../simple_image_source/tests/heic-fixtures.cjs')
    const { buildTiff, pageTags, quarters } = require('../../simple_image_source/tests/tiff-fixtures.cjs')
    const scan = { tags: pageTags(200, 120), pieces: [quarters(200, 120)] }
    fs.writeFileSync(path.join(directory, 'camera.heic'), buildHeic({ items: [heicPicture(1, 'quad')] }))
    fs.writeFileSync(path.join(directory, 'fax.tif'), buildTiff([scan, scan]))
    fs.writeFileSync(path.join(directory, 'long.pdf'), await pdf('Long page', 400))

    let picked = [input]
    dialog.showOpenDialog = async (_owner, options) => ({ canceled: false, filePaths: options.properties.includes('createDirectory') ? [output] : picked })
    require('../launcher/main.cjs')
    let window
    while (!(window = BrowserWindow.getAllWindows()[0])) await pause(20)
    const js = (code) => window.webContents.executeJavaScript(code)
    const until = async (code, label, ms = 60_000) => {
      const deadline = Date.now() + ms
      while (!(await js(`Boolean(${code})`))) { if (Date.now() > deadline) throw new Error(`${label}: ${await js("document.querySelector('#batch-message')?.textContent")}`); await pause(50) }
    }
    const shot = async (name) => { if (process.env.QA_SHOTS) { await pause(200); fs.writeFileSync(path.join(process.env.QA_SHOTS, `${name}.png`), (await window.webContents.capturePage()).toPNG()) } }
    const choose = (id, value) => js(`{ const field = document.querySelector('#batch-${id}'); field.value = ${JSON.stringify(value)}; field.dispatchEvent(new Event(field.tagName === 'SELECT' ? 'change' : 'input')) }`)
    const click = (id) => js(`document.querySelector('#batch-${id}').click()`)
    const message = () => js("document.querySelector('#batch-message').textContent")
    const finished = () => until("document.querySelector('#batch-run').textContent !== 'Stop' && document.querySelector('#batch-message').textContent && document.querySelector('#batch-progress').hidden", 'finish', 120_000)
    const clear = () => js("while (document.querySelector('#batch-list button')) document.querySelector('#batch-list button').click()")
    await until("document.querySelector('#batch') && !document.querySelector('#batch').hidden", 'menu')
    await js("document.querySelector('#more').click()")
    await shot('batch-menu')
    await js("document.querySelector('#batch').click()")
    await shot('batch-empty')

    // Everything that can become a PDF.
    await click('add-folder')
    await until("document.querySelectorAll('#batch-list li').length === 12", 'twelve files')
    await click('folder')
    await until(`document.querySelector('#batch-path').textContent === ${JSON.stringify(output)}`, 'folder')
    await shot('batch-ready')
    await click('run')
    await finished()
    await shot('batch-done')
    console.log(await message())
    assert.match(await message(), /^Made 10 new files\..*1 file failed/)
    for (const [name, words] of Object.entries({ letter: /Dear dispatcher/, loads: /L-778/, 'loads (2)': /L-778/, rates: /Omaha|Tulsa/, notes: /Plain notes/, readme: /Heading one/, memo: /Rich memo/, photo: /^\s*$/, shape: /^\s*$/ })) assert.match(await textOf(path.join(output, `${name}.pdf`)), words, name)
    assert.deepEqual(fs.readdirSync(output).filter((name) => !name.endsWith('.pdf')), [])

    // Pictures: a photo to WebP and the pages of PDFs, one of them with a password.
    await clear()
    picked = [path.join(input, 'photo.jpg'), path.join(input, 'report.pdf'), path.join(directory, 'locked.pdf')]
    await choose('action', 'pictures')
    await choose('format', 'webp')
    await choose('side', '600')
    await click('add')
    await until("document.querySelectorAll('#batch-list li').length === 3", 'three files')
    await click('run')
    await until("document.querySelector('#password-dialog').open", 'password question')
    await shot('batch-password')
    await js("document.querySelector('#password-input').value = 'open'; document.querySelector('#password-dialog .primary').click()")
    await finished()
    await shot('batch-pictures')
    assert.match(await message(), /^Made 6 new files/)
    const webp = fs.readFileSync(path.join(output, 'photo.webp'))
    assert.equal(webp.subarray(8, 12).toString(), 'WEBP')

    // Pictures of cameras and scanners: HEIC, and a TIFF of two pages, also as PDF.
    await clear()
    picked = [path.join(directory, 'camera.heic'), path.join(directory, 'fax.tif')]
    await choose('format', 'jpeg')
    await click('add')
    await until("document.querySelectorAll('#batch-list li').length === 2", 'two pictures')
    await click('run')
    await finished()
    assert.match(await message(), /^Made 3 new files\.$/, await js("document.querySelector('#batch-list').textContent"))
    assert.equal(nativeImage.createFromPath(path.join(output, 'camera.jpg')).getSize().width, 96)
    assert.ok(fs.existsSync(path.join(output, 'fax - page 002.jpg')))
    await choose('action', 'pdf')
    await click('run')
    await until("/^Made 2 new files/.test(document.querySelector('#batch-message').textContent)", 'two PDFs')
    assert.equal((await PDFDocument.load(fs.readFileSync(path.join(output, 'fax.pdf')))).getPageCount(), 2)
    await choose('action', 'pictures')

    // Stop half way: what is finished stays, and no unfinished file is left.
    await clear()
    picked = [path.join(directory, 'long.pdf')]
    await choose('format', 'png')
    await choose('side', '0')
    await click('add')
    await until("document.querySelectorAll('#batch-list li').length === 1", 'one file')
    await click('run')
    await until("/page [1-9]\\d* of 400/.test(document.querySelector('#batch-message').textContent)", 'pages')
    await click('run')
    await finished()
    console.log(await message())
    assert.match(await message(), /^Stopped\. \d+ new files? (?:was|were) finished/)
    const pages = fs.readdirSync(output).filter((name) => name.startsWith('long'))
    assert.ok(pages.length > 0 && pages.length < 400)
    assert.equal(Number(/\d+/.exec(await message())[0]), pages.length)
    assert.ok(!fs.readdirSync(output).some((name) => name.startsWith('.')))

    // Rename and undo.
    await clear()
    picked = [input]
    await choose('action', 'rename')
    await click('add-folder')
    await until("document.querySelectorAll('#batch-list li').length === 12", 'twelve again')
    await choose('pattern', 'Load 42 - {nn} {name}')
    await until("document.querySelector('#batch-list small').textContent.startsWith('→ Load 42 - 01')", 'new names')
    await shot('batch-rename')
    const before = fs.readdirSync(input).sort()
    await click('run')
    await until("/^Renamed 12/.test(document.querySelector('#batch-message').textContent)", 'renamed')
    assert.ok(fs.readdirSync(input).every((name) => name.startsWith('Load 42 - ')))
    await click('extra')
    await until("/old names are back/.test(document.querySelector('#batch-message').textContent)", 'undone')
    assert.deepEqual(fs.readdirSync(input).sort(), before)

    window.setSize(520, 420)
    await choose('action', 'pdf')
    await shot('batch-small')
    assert.equal(BrowserWindow.getAllWindows().length, 1, 'the hidden picture window is closed')
    console.log('batch smoke: ok')
    exitCode = 0
  } catch (error) { console.error(error) } finally {
    fs.rmSync(directory, { recursive: true, force: true })
    app.exit(exitCode)
  }
})
