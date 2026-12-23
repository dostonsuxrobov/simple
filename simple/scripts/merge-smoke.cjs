'use strict'

// Mail merge in the real launcher window: a Word letter and a PDF form, to Word files, PDFs and one PDF.
//   xvfb-run -a <electron> --no-sandbox --ozone-platform=x11 scripts/merge-smoke.cjs
//   (after scripts/sync-build.cjs --workers-only; QA_SHOTS=folder keeps pictures, QA_KEEP=folder the merged files)
const { app, BrowserWindow, dialog, shell } = require('electron')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const { pathToFileURL } = require('node:url')
const JSZip = require('../../simple_pdf_source/node_modules/jszip')
const { PDFDocument } = require('../../simple_pdf_source/node_modules/pdf-lib')
const { DOMParser } = require('../../simple_pdf_source/node_modules/@xmldom/xmldom')
const XLSX = require('../../simple_calc_source/node_modules/xlsx')
const { encryptOffice } = (() => { try { return { encryptOffice: require('../../simple_pdf_source/node_modules/officecrypto-tool').encrypt } } catch { return {} } })()

const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-merge-smoke-'))
process.env.SIMPLE_IO_JOURNAL_DIR = path.join(directory, 'journal')
process.env.SIMPLE_USER_DATA_DIR = path.join(directory, 'profile')
app.setPath('userData', path.join(directory, 'profile', 'launcher'))
const at = (name) => path.join(directory, name)
let picked = []
let saveAs = null
dialog.showOpenDialog = async () => ({ canceled: !picked.length, filePaths: picked })
dialog.showSaveDialog = async () => ({ canceled: !saveAs, filePath: saveAs })
const launched = []
require('../electron/launch.cjs').launchDetached = async (list) => { launched.push(...list.filter((item) => !item.startsWith('--'))) }
shell.showItemInFolder = (target) => { launched.push(target) }
const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms))

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const NAMES = `xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"`
const run = (text, format = '') => `<w:r>${format && `<w:rPr>${format}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (content, format = '') => `<w:p>${format && `<w:pPr>${format}</w:pPr>`}${content}</w:p>`
const field = (instruction, format = '', shown = '«shown»') => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(shown, format)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`

function logo() {
  const { nativeImage } = require('electron')
  const pixels = Buffer.alloc(240 * 60 * 4, 0xff)
  for (let index = 0; index < 240 * 60; index += 1) if (index % 240 < 60) pixels.fill(0x20, index * 4, index * 4 + 3)
  return nativeImage.createFromBitmap(pixels, { width: 240, height: 60 }).toPNG()
}

/** A letter with its fields in the text, a table, a text box, the header and the footer. */
async function letter() {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>`)
  zip.file('_rels/.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/header" Target="header1.xml"/><Relationship Id="rId2" Type="${R}/footer" Target="footer1.xml"/><Relationship Id="rId3" Type="${R}/settings" Target="settings.xml"/></Relationships>`)
  zip.file('word/_rels/header1.xml.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/image" Target="media/image1.png"/></Relationships>`)
  zip.file('word/media/image1.png', logo())
  zip.file('word/settings.xml', `${HEAD}<w:settings ${NAMES}><w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:connectString w:val="Data Source=old.xlsx"/></w:mailMerge></w:settings>`)
  const picture = '<w:r><w:drawing><wp:inline><wp:extent cx="1463040" cy="365760"/><wp:docPr id="1" name="Logo"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Logo"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1463040" cy="365760"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
  zip.file('word/header1.xml', `${HEAD}<w:hdr ${NAMES}>${p(picture)}${p(run('Customer {{Customer') + run(' no}}'))}</w:hdr>`)
  zip.file('word/footer1.xml', `${HEAD}<w:ftr ${NAMES}>${p(run('Letter to «Name», page ') + field('PAGE', '', '1') + run(' of ') + field('NUMPAGES', '', '1'))}</w:ftr>`)
  const box = `<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="1828800" cy="457200"/><wp:docPr id="2" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${p(run('Box: {{City}}'))}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape style="width:144pt;height:36pt"><v:textbox><w:txbxContent>${p(run('Box: {{City}}'))}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`
  const border = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join('')
  const cell = (content) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${p(content)}</w:tc>`
  zip.file('word/document.xml', `${HEAD}<w:document ${NAMES}><w:body>${[
    p(field('MERGEFIELD Date \\@ "d MMMM yyyy"'), '<w:jc w:val="right"/>'),
    p(run('Dear ') + run('{{', '<w:b/>') + run('Na', '<w:b/>') + run('me}}', '<w:b/>') + run(',')),
    p(run('your order for ') + field('MERGEFIELD Total \\# "$#,##0.00"', '<w:b/><w:color w:val="C00000"/>') + run(' ships to:')),
    p(run('{{Address}}')),
    `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders>${border}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(run('Discount'))}${cell(run('{{Discount}}'))}</w:tr><w:tr>${cell(run('City'))}${cell(field('MERGEFIELD City \\* Upper'))}</w:tr></w:tbl>`,
    p(box),
    p(run('{{Sales person}}')),
  ].join('')}<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`)
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

function customers() {
  const rows = [['Name', 'Customer No', 'City', 'Address', 'Total', 'Discount', 'Date', 'Member']]
  rows.push(['Ann <b>Berg</b> & "Co"', '00017', 'Köln', 'Hauptstraße 1\n50667 Köln', 1234.5, 0.05, 45356, 'yes'])
  rows.push(['Bo Li 😀', '00018', 'Oslo', 'Karl Johans gate 2', 80, 0, 45357, 'perhaps'])
  rows.push([])
  rows.push(['Cy / Dee', '00019', 'Paris', '3 rue X', 7, 0.125, 45358, ''])
  rows.push(['Bo Li 😀', '00020', 'Rome', 'Via Y', 9, 0.1, 45359, 'x'])
  const sheet = XLSX.utils.aoa_to_sheet(rows)
  for (const cell of Object.keys(sheet)) {
    if (/^F\d/.test(cell) && sheet[cell].t === 'n') sheet[cell].z = '0.0%'
    if (/^G\d/.test(cell) && sheet[cell].t === 'n') sheet[cell].z = 'dd.mm.yyyy'
  }
  const book = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(book, sheet, 'Customers')
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['Name', 'City'], ['Only one', 'Rome']]), 'Short list')
  return XLSX.write(book, { type: 'buffer', bookType: 'xlsx' })
}

async function form() {
  const pdf = await PDFDocument.create()
  const page = pdf.addPage([400, 300])
  page.drawText('Membership', { x: 20, y: 260, size: 18 })
  const fields = pdf.getForm()
  fields.createTextField('Name').addToPage(page, { x: 20, y: 210, width: 220, height: 22 })
  fields.createTextField('Address').addToPage(page, { x: 20, y: 150, width: 220, height: 50 })
  fields.getTextField('Address').enableMultiline()
  for (const name of ['Name', 'Address']) fields.getTextField(name).setFontSize(11)
  fields.createCheckBox('Member').addToPage(page, { x: 20, y: 120, width: 16, height: 16 })
  const city = fields.createDropdown('City')
  city.setOptions(['Köln', 'Oslo', 'Paris'])
  city.addToPage(page, { x: 20, y: 80, width: 120, height: 20 })
  return pdf.save()
}

async function wordText(file) {
  const zip = await JSZip.loadAsync(fs.readFileSync(file), { checkCRC32: true })
  const parts = {}
  for (const name of Object.keys(zip.files).filter((item) => /\.(xml|rels)$/.test(item))) {
    const xml = await zip.file(name).async('string')
    const problems = []
    const note = (_level, message) => problems.push(message)
    new DOMParser({ onError: note, errorHandler: note }).parseFromString(xml, 'text/xml')
    assert.deepEqual(problems, [], `${file} ${name}`)
    parts[name] = xml
  }
  return parts
}

app.whenReady().then(async () => {
  let exitCode = 1
  let window
  try {
    for (const name of ['word', 'pdf', 'forms']) fs.mkdirSync(at(name))
    fs.writeFileSync(at('Letter.docx'), await letter())
    fs.writeFileSync(at('customers.xlsx'), customers())
    fs.writeFileSync(at('Form.pdf'), await form())
    const mupdf = await import(pathToFileURL(require('../launcher/combine-host.cjs').mupdfPath()).href)
    fs.writeFileSync(at('Locked form.pdf'), mupdf.Document.openDocument(fs.readFileSync(at('Form.pdf')), 'application/pdf').saveToBuffer('encrypt=aes-256,user-password=open,owner-password=own').asUint8Array())
    fs.writeFileSync(at('Locked.xlsx'), encryptOffice(customers(), { password: 'open' }))
    fs.writeFileSync(at('Locked letter.docx'), encryptOffice(await letter(), { password: 'open' }))
    const pageTexts = (file) => {
      const document = mupdf.Document.openDocument(fs.readFileSync(file), 'application/pdf')
      return Array.from({ length: document.countPages() }, (_, index) => document.loadPage(index).toStructuredText().asText())
    }

    require('../launcher/main.cjs')
    while (!(window = BrowserWindow.getAllWindows()[0])) await pause(20)
    const js = (code) => window.webContents.executeJavaScript(code)
    const until = async (code, label, wait = 30_000) => {
      const deadline = Date.now() + wait
      while (!(await js(code))) {
        if (Date.now() > deadline) throw new Error(`Timed out: ${label}; ${await js("document.querySelector('#merge-message')?.textContent")}`)
        await pause(30)
      }
    }
    while (window.webContents.isLoading()) await pause(20)
    window.webContents.on('console-message', (event) => console.log('window:', event.message))
    window.webContents.debugger.attach()
    const shot = async (name) => { if (process.env.QA_SHOTS) { await pause(200); fs.writeFileSync(path.join(process.env.QA_SHOTS, `merge-${name}.png`), (await window.webContents.capturePage()).toPNG()) } }
    const key = async (name, code = name, text) => { for (const type of ['keyDown', 'keyUp']) await window.webContents.debugger.sendCommand('Input.dispatchKeyEvent', { type, key: name, code, windowsVirtualKeyCode: { Tab: 9, Enter: 13, Escape: 27 }[name], ...(type === 'keyDown' && text && { text }) }) }
    const click = (id) => js(`document.querySelector('#${id}').click()`)
    const set = (id, value, type = 'input') => js(`{ const e = document.querySelector('#${id}'); e.value = ${JSON.stringify(value)}; e.dispatchEvent(new Event('${type}', { bubbles: true })) }`)
    const message = () => js("document.querySelector('#merge-message').textContent")
    const choose = async (id, file, label) => { picked = [at(file)]; await click(id); await until(`document.querySelector('#${id}-name').textContent === ${JSON.stringify(file)} && !document.querySelector('#${id}').disabled`, label) }
    const values = () => js("Object.fromEntries(Array.from(document.querySelectorAll('#merge-fields li'), (row) => [row.querySelector('strong').textContent, row.querySelector('.merge-value').textContent]))")
    const merge = async (label) => { await click('merge-run'); await until("document.querySelector('#merge-stop').hidden && document.querySelector('#merge-message').textContent", label, 90_000) }

    // The button is there, the dialog opens and can be used from the keyboard.
    assert.equal(await js("document.querySelector('#merge').hidden"), false)
    await click('more')
    await click('merge')
    assert.equal(await js("document.querySelector('#merge-dialog').open && document.activeElement.id"), 'merge-template')
    await shot('1-empty')
    await key('Tab')
    assert.equal(await js('document.activeElement.id'), 'merge-data')

    // Word: fields found, matched and shown.
    await choose('merge-template', 'Letter.docx', 'the letter')
    await shot('2-template')
    await choose('merge-data', 'customers.xlsx', 'the customers')
    await until("document.querySelector('#merge-of').textContent === 'of 4'", 'the first record')
    const first = await values()
    assert.deepEqual(first, { Date: '5 March 2024', Name: 'Ann <b>Berg</b> & "Co"', Total: '$1,234.50', Address: 'Hauptstraße 1\n50667 Köln', Discount: '5.0%', City: 'KÖLN', 'Sales person': '', 'Customer no': '00017' })
    assert.match(await js("document.querySelector('#merge-missing').textContent"), /^1 field has no column/)
    assert.match(await js("document.querySelector('#merge-hint').textContent"), /This record: Ann b Berg b & Co Letter\.docx/)
    await shot('3-fields')
    await click('merge-next')
    await until("document.querySelector('#merge-record').value === '2'", 'the second record')
    assert.equal((await values()).Name, 'Bo Li 😀')

    // One record, looked at in Simple.
    await click('merge-preview')
    await until("/Opened in Simple/.test(document.querySelector('#merge-message').textContent)", 'the preview')
    const preview = launched.pop()
    assert.equal(path.basename(preview), 'Preview of record 2.docx')
    assert.equal(fs.statSync(path.dirname(preview)).mode & 0o77, 0, 'the preview is private')
    assert.match((await wordText(preview))['word/document.xml'], /Bo Li 😀/)

    // A Word file for each record, next to a file that has the first name.
    fs.writeFileSync(path.join(at('word'), 'Bo Li 😀 Letter.docx'), 'mine')
    picked = [at('word')]
    await merge('Word files')
    assert.equal(await message(), 'Made 4 files in “word”.')
    await shot('4-word-done')
    assert.deepEqual(fs.readdirSync(at('word')).sort(), ['Ann b Berg b & Co Letter.docx', 'Bo Li 😀 Letter (2).docx', 'Bo Li 😀 Letter (3).docx', 'Bo Li 😀 Letter.docx', 'Cy Dee Letter.docx'].sort())
    assert.equal(fs.readFileSync(path.join(at('word'), 'Bo Li 😀 Letter.docx'), 'utf8'), 'mine')
    const ann = await wordText(path.join(at('word'), 'Ann b Berg b & Co Letter.docx'))
    assert.match(ann['word/document.xml'], /Ann &lt;b&gt;Berg&lt;\/b&gt; &amp; "Co"/)
    assert.match(ann['word/document.xml'], /<w:color w:val="C00000"\/><\/w:rPr><w:t xml:space="preserve">\$1,234\.50/)
    assert.match(ann['word/document.xml'], /Hauptstraße 1<\/w:t><w:br\/><w:t xml:space="preserve">50667 Köln/)
    assert.match(ann['word/header1.xml'], />00017</)
    assert.match(ann['word/footer1.xml'], / PAGE /)
    assert.doesNotMatch(Object.values(ann).join(''), /mailMerge|MERGEFIELD|\{\{|«Name|old\.xlsx/)
    await click('merge-open')
    for (let tries = 0; tries < 100 && !launched.length; tries += 1) await pause(20)
    assert.equal(launched.pop(), path.join(at('word'), 'Bo Li 😀 Letter (3).docx'))

    // A PDF for each of some records, and one PDF with all.
    await set('merge-output', 'pdf', 'change')
    await set('merge-records', '9')
    await merge('a wrong range')
    assert.equal(await message(), 'Choose records between 1 and 4.')
    await set('merge-records', '1, 3-4')
    picked = [at('pdf')]
    await merge('PDF files')
    assert.equal(await message(), 'Made 3 files in “pdf”.')
    const [letterText] = pageTexts(path.join(at('pdf'), 'Ann b Berg b & Co Letter.pdf'))
    for (const expected of ['Ann <b>Berg</b> & "Co"', '5 March 2024', '$1,234.50', 'KÖLN', 'Customer 00017', 'page 1 of 1']) assert.ok(letterText.includes(expected), `${expected} in ${letterText}`)
    await set('merge-output', 'one', 'change')
    await set('merge-records', '')
    saveAs = at('All letters.pdf')
    await merge('one PDF')
    assert.equal(await message(), 'Saved “All letters.pdf” with 4 records on 4 pages.')
    await shot('5-one-done')
    await click('merge-open')
    for (let tries = 0; tries < 100 && !launched.length; tries += 1) await pause(20)
    assert.equal(launched.pop(), saveAs)
    const letters = pageTexts(saveAs)
    assert.deepEqual(letters.map((text) => /Customer (\d+)/.exec(text)?.[1]), ['00017', '00018', '00019', '00020'])

    // Another sheet, then a protected workbook and a protected form.
    await set('merge-sheet', '1', 'change')
    await until("document.querySelector('#merge-of').textContent === 'of 1' && !document.querySelector('#merge-run').disabled", 'the other sheet')
    picked = [at('Locked.xlsx')]
    await click('merge-data')
    const asking = (wrong) => until(`document.querySelector('#password-dialog').open && document.querySelector('#password-wrong').hidden === ${!wrong} && document.activeElement.id === 'password-input'`, 'the password question')
    const type = async (text) => { await window.webContents.debugger.sendCommand('Input.insertText', { text }); await key('Enter', 'Enter', '\r') }
    await asking(false)
    await type('wrong')
    await asking(true)
    await shot('6-password')
    await type('open')
    await until("document.querySelector('#merge-data-name').textContent === 'Locked.xlsx' && !document.querySelector('#merge-data').disabled", 'the protected workbook')
    picked = [at('Locked form.pdf')]
    await click('merge-template')
    await asking(false)
    await type('open')
    await until("document.querySelector('#merge-template-name').textContent === 'Locked form.pdf' && !document.querySelector('#merge-template').disabled && document.querySelector('#merge-of').textContent === 'of 4'", 'the protected form')
    assert.deepEqual(await values(), { Name: 'Ann <b>Berg</b> & "Co"', Address: 'Hauptstraße 1\n50667 Köln', Member: 'yes', City: 'Köln' })
    await click('merge-next')
    await until("document.querySelector('.merge-misfit')", 'the value that is not a choice')
    await shot('7-form')
    await set('merge-output', 'pdf', 'change')
    await set('merge-pattern', '{n} {Customer No}')
    picked = [at('forms')]
    await merge('forms')
    assert.match(await message(), /^Made 4 files in “forms”\. 2 records need a look:/)
    await shot('8-form-done')
    assert.deepEqual(fs.readdirSync(at('forms')).sort(), ['1 00017.pdf', '2 00018.pdf', '3 00019.pdf', '4 00020.pdf'])
    const filled = (await PDFDocument.load(fs.readFileSync(path.join(at('forms'), '1 00017.pdf')))).getForm()
    assert.equal(filled.getTextField('Name').getText(), 'Ann <b>Berg</b> & "Co"')
    assert.equal(filled.getCheckBox('Member').isChecked(), true)
    assert.deepEqual(filled.getDropdown('City').getSelected(), ['Köln'])
    await set('merge-output', 'one', 'change')
    saveAs = at('All forms.pdf')
    await merge('all forms')
    const forms = pageTexts(saveAs)
    assert.equal(forms.length, 4)
    assert.ok(forms[0].includes('Hauptstraße 1') && forms[1].includes('Bo Li') && forms[2].includes('Paris'), forms.join('|'))
    assert.equal((await PDFDocument.load(fs.readFileSync(saveAs))).getForm().getFields().length, 0)

    // The smallest window.
    window.setSize(520, 420)
    await pause(300)
    await shot('9-small')
    assert.ok(await js("{ const run = document.querySelector('#merge-run').getBoundingClientRect(); const box = document.querySelector('#merge-dialog').getBoundingClientRect(); run.bottom < box.bottom && run.right < box.right }"), 'the button is in sight')
    assert.ok(await js("{ const d = document.querySelector('.merge-body'); d.scrollWidth <= d.clientWidth }"), 'nothing is wider than the dialog')
    await js("document.querySelector('#merge-hint').scrollIntoView()")
    await shot('9-small-end')
    window.setSize(720, 620)

    // Many records: progress, Stop, and what is finished stays.
    fs.writeFileSync(at('many.csv'), `Name,City,Address\n${Array.from({ length: 300 }, (_, index) => `Person ${index + 1},Oslo,Street ${index}`).join('\n')}\n`)
    await choose('merge-data', 'many.csv', 'many records')
    await choose('merge-template', 'Letter.docx', 'the letter again')
    await set('merge-output', 'pdf', 'change')
    await set('merge-pattern', 'Many {n}')
    fs.mkdirSync(at('many'))
    picked = [at('many')]
    await click('merge-run')
    await until("/^[3-9] of 300/.test(document.querySelector('#merge-count').textContent)", 'some progress')
    await shot('10-progress')
    await click('merge-stop')
    await until("/^Stopped/.test(document.querySelector('#merge-message').textContent)", 'stopped')
    const made = fs.readdirSync(at('many'))
    assert.ok(made.length >= 2 && made.length < 300 && made.every((name) => /^Many \d+\.pdf$/.test(name)), made.join())
    assert.equal(await message(), `Stopped. ${made.length} files of 300 made; they are in “many”.`)
    for (const name of made) await PDFDocument.load(fs.readFileSync(path.join(at('many'), name)))

    // Both files dropped at once, the letter with a password; the result has none.
    const data = { items: [], files: [at('customers.xlsx'), at('Locked letter.docx')], dragOperationsMask: 1 }
    for (const type of ['dragEnter', 'dragOver', 'drop']) await window.webContents.debugger.sendCommand('Input.dispatchDragEvent', { type, x: 360, y: 300, data })
    await asking(false)
    await type('open')
    await until("document.querySelector('#merge-template-name').textContent === 'Locked letter.docx' && document.querySelector('#merge-data-name').textContent === 'customers.xlsx' && document.querySelector('#merge-of').textContent === 'of 4' && !document.querySelector('#merge-run').disabled", 'the dropped files')
    await set('merge-output', 'word', 'change')
    await set('merge-records', '2')
    await set('merge-pattern', 'Dropped {Name}')
    picked = [at('many')]
    await merge('the dropped letter')
    assert.match((await wordText(path.join(at('many'), 'Dropped Bo Li 😀.docx')))['word/document.xml'], /Bo Li 😀/)
    await key('Escape')
    await until("!document.querySelector('#merge-dialog').open", 'closed with Escape')

    if (process.env.QA_KEEP) for (const name of ['Letter.docx', 'customers.xlsx', 'Form.pdf', 'word', 'pdf', 'forms', 'All letters.pdf', 'All forms.pdf']) fs.cpSync(at(name), path.join(process.env.QA_KEEP, name), { recursive: true })
    const previewFolder = path.dirname(preview)
    assert.equal(fs.existsSync(previewFolder), true)
    app.once('quit', () => { console.log('preview folder removed:', !fs.existsSync(previewFolder)) })
    console.log('merge smoke: ok')
    exitCode = 0
  } catch (error) {
    console.error(error)
    if (process.env.QA_SHOTS && window && !window.isDestroyed()) fs.writeFileSync(path.join(process.env.QA_SHOTS, 'merge-failed.png'), (await window.webContents.capturePage()).toPNG())
  } finally {
    fs.rmSync(directory, { recursive: true, force: true })
    app.exit(exitCode)
  }
})
