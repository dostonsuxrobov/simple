'use strict'

// Protected sheets, a protected workbook structure and a password to modify in .xls, .xlsb, .ods
// and .xlsx files: they open protected, their passwords are checked, and an .xlsx copy keeps them.
// Every file is made here, record by record where no library writes these settings.
const assert = require('node:assert/strict')
const crypto = require('node:crypto')
const ExcelJS = require('exceljs')
const JSZip = require('jszip')
const XLSX = require('xlsx')
process.env.SIMPLE_FORCE_NO_OFFICE = '1'
const { serializeWorkbook, workbookPayloadFromBytes } = require('../electron/workbooks.cjs')
const { hashPassword, verifyPassword, legacyPasswordHash } = require('../electron/protection.cjs')

const tests = []
const test = (name, run) => tests.push([name, run])
const open = async (name, bytes) => (await workbookPayloadFromBytes(name, bytes)).workbook
const u16 = (...values) => Buffer.from(Uint16Array.from(values).buffer)
const u32 = (...values) => Buffer.from(Uint32Array.from(values).buffer)
const wide = (text) => Buffer.concat([u32(text.length), Buffer.from(text, 'utf16le')])
const block = (base64) => { const bytes = Buffer.from(base64, 'base64'); return Buffer.concat([u32(bytes.length), bytes]) }
const hex = (password) => parseInt(legacyPasswordHash(password), 16)
const digest = (name, text, encoding = 'utf8') => crypto.createHash(name).update(Buffer.from(text, encoding)).digest('base64')

/** A1 locked, B1 (a date format) not. */
function plainBook() {
  const sheet = XLSX.utils.aoa_to_sheet([['Name', 45000, 5]])
  sheet.B1.z = 'yyyy-mm-dd'
  const book = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(book, sheet, 'Form')
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['free']]), 'Open')
  return book
}

/** Saves as .xlsx and returns the model it opens with and the parts of the package. */
async function savedCopy(model) {
  const warnings = []
  const bytes = await serializeWorkbook(model, 'xlsx', { warnings })
  const zip = await JSZip.loadAsync(bytes)
  const text = (name) => zip.file(name).async('string')
  return { model: await open('copy.xlsx', bytes), warnings, workbook: await text('xl/workbook.xml'), sheet: await text('xl/worksheets/sheet1.xml') }
}

const lockOf = (sheet, address) => sheet.cells[address]?.style?.protection?.locked

// ---- .xls ----

const biff = (type, data) => Buffer.concat([u16(type, data.length), data])
const biffRecords = (stream) => { const list = []; for (let at = 0; at + 4 <= stream.length;) { const size = stream.readUInt16LE(at + 2); list.push({ type: stream.readUInt16LE(at), data: Buffer.from(stream.subarray(at + 4, at + 4 + size)) }); at += 4 + size } return list }

/** Adds records after the first one (BOF) of the workbook part and of the first sheet. */
function protectedXls(globals, sheet) {
  const container = XLSX.CFB.read(XLSX.write(plainBook(), { type: 'buffer', bookType: 'biff8' }), { type: 'buffer' })
  const entry = XLSX.CFB.find(container, 'Workbook')
  const parts = []
  for (const record of biffRecords(Buffer.from(entry.content).subarray(0, entry.size))) {
    if (record.type === 0x0809) parts.push([])
    parts.at(-1).push(record)
  }
  parts[0].splice(1, 0, ...globals)
  parts[1].splice(1, 0, ...sheet)
  for (const record of parts[0]) if (record.type === 0x00e0) record.data.writeUInt16LE((record.data.readUInt16LE(4) & ~1) | (record.data.readUInt16LE(2) ? 0 : 1), 4)
  const size = (part) => part.reduce((total, { data }) => total + 4 + data.length, 0)
  let position = size(parts[0])
  parts[0].filter(({ type }) => type === 0x0085).forEach((record, index) => { record.data.writeUInt32LE(position, 0); position += size(parts[index + 1]) })
  entry.content = Buffer.concat(parts.flat().map(({ type, data }) => biff(type, data)))
  entry.size = entry.content.length
  return Buffer.from(XLSX.CFB.write(container, { type: 'buffer' }))
}

test('.xls: protected sheet, structure and password to modify', async () => {
  const permissions = 0x4000 | 0x0400 | 0x0004 | 0x1000 // select both kinds of cells, format cells, AutoFilter
  const bytes = protectedXls([
    { type: 0x0012, data: u16(1) }, { type: 0x0013, data: u16(hex('structure')) },
    { type: 0x005b, data: Buffer.concat([u16(1, hex('modify'), 3), Buffer.from([0]), Buffer.from('Ann')]) },
  ], [
    { type: 0x0012, data: u16(1) }, { type: 0x0063, data: u16(1) }, { type: 0x0013, data: u16(hex('sheet')) },
    { type: 0x007d, data: u16(4, 5, 2560, 0, 0, 0) },
    { type: 0x0867, data: Buffer.concat([u16(0x0867, 0), Buffer.alloc(8), u16(2), Buffer.from([1]), u32(0xffffffff, permissions)]) },
  ])
  const model = await open('old.xls', bytes)
  const [form, free] = model.sheets
  assert.deepEqual(form.sheetProtection, { sheet: true, password: legacyPasswordHash('sheet'), objects: false, formatCells: true, autoFilter: true })
  assert.equal(free.sheetProtection, undefined, 'the other sheet stays open')
  assert.notEqual(lockOf(form, 'A1'), false)
  assert.equal(lockOf(form, 'B1'), false)
  assert.deepEqual(model.metadata.workbookProtection, { lockStructure: '1', workbookPassword: legacyPasswordHash('structure') })
  assert.deepEqual(model.metadata.fileSharing, { readOnlyRecommended: '1', userName: 'Ann', reservationPassword: legacyPasswordHash('modify') })
  for (const [protection, password] of [[form.sheetProtection, 'sheet'], [model.metadata.workbookProtection, 'structure'], [model.metadata.fileSharing, 'modify']]) {
    assert.equal(verifyPassword(protection, password), true)
    assert.equal(verifyPassword(protection, 'wrong'), false)
  }
  const copy = await savedCopy(model)
  assert.deepEqual(copy.model.sheets[0].sheetProtection.password, legacyPasswordHash('sheet'))
  assert.equal(copy.model.sheets[0].sheetProtection.formatCells, true)
  assert.equal(copy.model.sheets[0].sheetProtection.objects, false)
  assert.equal(lockOf(copy.model.sheets[0], 'B1'), false)
  assert.deepEqual(copy.model.metadata.workbookProtection, model.metadata.workbookProtection)
  assert.deepEqual(copy.model.metadata.fileSharing, model.metadata.fileSharing)
  assert.deepEqual(copy.warnings, [])

  const unprotected = await open('plain.xls', protectedXls([], []))
  assert.equal(unprotected.sheets[0].sheetProtection, undefined)
  assert.equal(unprotected.metadata.workbookProtection, undefined)
  // Without the newer record only the selection of cells is allowed; no password, no question.
  const basic = (await open('basic.xls', protectedXls([], [{ type: 0x0012, data: u16(1) }]))).sheets[0].sheetProtection
  assert.deepEqual(basic, { sheet: true })
  assert.equal(verifyPassword(basic, ''), true)
})

// ---- .xlsb ----

const variable = (value, bytes = []) => { do { bytes.push((value & 0x7f) | (value > 0x7f ? 0x80 : 0)); value >>>= 7 } while (value); return Buffer.from(bytes) }
const brt = (type, data) => Buffer.concat([variable(type), variable(data.length), data])
function brtRecords(bytes) {
  const list = []
  let at = 0
  const number = () => { let value = 0; let shift = 0; let byte; do { byte = bytes[at++]; value |= (byte & 0x7f) << shift; shift += 7 } while (byte & 0x80); return value }
  while (at < bytes.length) { const type = number(); const size = number(); list.push({ type, data: Buffer.from(bytes.subarray(at, at + size)) }); at += size }
  return list
}
const isoPassword = (hash) => Buffer.concat([block(hash.hashValue), block(hash.saltValue), wide(hash.algorithmName)])

async function protectedXlsb({ book = [], sheet, protect }) {
  const source = plainBook()
  if (protect) source.Sheets.Form['!protect'] = protect
  source.Sheets.Form['!cols'] = [{ wch: 9 }]
  const zip = await JSZip.loadAsync(XLSX.write(source, { type: 'buffer', bookType: 'xlsb' }))
  const change = async (name, edit) => zip.file(name, Buffer.concat(edit(brtRecords(await zip.file(name).async('nodebuffer'))).map(({ type, data }) => brt(type, data))))
  let inCells = false
  await change('xl/styles.bin', (records) => records.map((record) => {
    if (record.type === 617 || record.type === 618) inCells = record.type === 617
    if (inCells && record.type === 47) record.data.writeUInt16LE(record.data.readUInt16LE(2) ? 0 : 0x1000, 12)
    return record
  }))
  const insertBefore = (records, before, added) => { const at = records.findIndex(({ type }) => type === before); assert.ok(at > 0); return [...records.slice(0, at), ...added, ...records.slice(at)] }
  await change('xl/workbook.bin', (records) => insertBefore(records, 143, book)) // BrtBeginBundleShs
  if (sheet) await change('xl/worksheets/sheet1.bin', (records) => { const at = records.findIndex(({ type }) => type === 146); return [...records.slice(0, at + 1), ...sheet, ...records.slice(at + 1)] }) // BrtEndSheetData
  return zip.generateAsync({ type: 'nodebuffer' })
}

test('.xlsb: protected sheet, structure and password to modify, old and new hashes', async () => {
  // The sheet record comes from SheetJS here, not from this test.
  const old = await open('old.xlsb', await protectedXlsb({
    protect: { password: 'sheet', formatCells: false, autoFilter: false, objects: true },
    book: [{ type: 548, data: Buffer.concat([u16(0, hex('modify')), wide('Ann')]) }, { type: 534, data: u16(hex('structure'), 0, 1) }],
  }))
  const { sheetProtection } = old.sheets[0]
  assert.equal(sheetProtection.sheet, true)
  assert.equal(sheetProtection.formatCells, true)
  assert.equal(sheetProtection.autoFilter, true)
  assert.equal(sheetProtection.insertRows, undefined)
  assert.equal(old.sheets[1].sheetProtection, undefined)
  assert.notEqual(lockOf(old.sheets[0], 'A1'), false)
  assert.equal(lockOf(old.sheets[0], 'B1'), false)
  assert.equal(verifyPassword(sheetProtection, 'sheet'), true)
  assert.equal(verifyPassword(sheetProtection, 'wrong'), false)
  assert.deepEqual(old.metadata.workbookProtection, { lockStructure: '1', workbookPassword: legacyPasswordHash('structure') })
  assert.deepEqual(old.metadata.fileSharing, { userName: 'Ann', reservationPassword: legacyPasswordHash('modify') })

  const hashes = Object.fromEntries(['sheet', 'structure', 'modify'].map((password) => [password, hashPassword(password)]))
  const flags = (...allowed) => u32(1, ...Array.from({ length: 15 }, (_, index) => (allowed.includes(index) ? 1 : 0)))
  const model = await open('new.xlsb', await protectedXlsb({
    sheet: [
      { type: 678, data: Buffer.concat([u32(hashes.sheet.spinCount), flags(10, 14, 6), isoPassword(hashes.sheet)]) },
      { type: 535, data: Buffer.concat([u16(0), flags(10, 14, 6)]) },
    ],
    book: [
      { type: 676, data: Buffer.concat([u32(hashes.modify.spinCount), u16(1), wide('Ann'), isoPassword(hashes.modify)]) },
      { type: 677, data: Buffer.concat([u32(hashes.structure.spinCount, 0), u16(1), isoPassword(hashes.structure), u32(0, 0, 0xffffffff)]) },
      { type: 534, data: u16(0, 0, 1) },
    ],
  }))
  assert.deepEqual(model.sheets[0].sheetProtection, { sheet: true, ...hashes.sheet, objects: false, scenarios: false, insertRows: true })
  const copy = await savedCopy(model)
  for (const { sheets, metadata } of [model, copy.model]) {
    for (const [protection, password] of [[sheets[0].sheetProtection, 'sheet'], [metadata.workbookProtection, 'structure'], [metadata.fileSharing, 'modify']]) {
      assert.equal(verifyPassword(protection, password), true, password)
      assert.equal(verifyPassword(protection, `${password} `), false)
    }
    assert.equal(metadata.fileSharing.userName, 'Ann')
    assert.equal(lockOf(sheets[0], 'B1'), false)
  }
})

// ---- OpenDocument ----

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"'
const SHA1 = 'http://www.w3.org/2000/09/xmldsig#sha1'
const SHA256 = 'http://www.w3.org/2000/09/xmldsig#sha256'
const EXCEL_HASH = 'http://docs.oasis-open.org/office/ns/table/legacy-hash-excel'
const keyAttributes = (key, algorithm, second) => ` table:protection-key="${key}"${algorithm ? ` table:protection-key-digest-algorithm="${algorithm}"` : ''}${second ? ` table:protection-key-digest-algorithm-2="${second}"` : ''}`
const contentXml = ({ sheet = '', options = '', book = '' }) => `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS} office:version="1.3"><office:automatic-styles><style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Input"/><style:style style:name="ce2" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties style:cell-protect="protected"/></style:style></office:automatic-styles><office:body><office:spreadsheet${book}><table:table table:name="Form" table:protected="true"${sheet}>${options}<table:table-column table:number-columns-repeated="3" table:default-cell-style-name="Default"/><table:table-column table:default-cell-style-name="ce1"/><table:table-row><table:table-cell office:value-type="string"><text:p>Name</text:p></table:table-cell><table:table-cell table:style-name="ce1" office:value-type="float" office:value="7"><text:p>7</text:p></table:table-cell><table:table-cell/><table:table-cell office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell></table:table-row><table:table-row><table:table-cell table:number-columns-repeated="3"/><table:table-cell table:style-name="ce2" office:value-type="float" office:value="2"><text:p>2</text:p></table:table-cell></table:table-row></table:table><table:table table:name="Open"><table:table-column/><table:table-row><table:table-cell office:value-type="string"><text:p>free</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`
const STYLES = `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS} office:version="1.3"><office:styles><style:style style:name="Default" style:family="table-cell"/><style:style style:name="Input" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties style:cell-protect="none"/></style:style></office:styles></office:document-styles>`

async function ods(parts) {
  const zip = new JSZip()
  zip.file('mimetype', 'application/vnd.oasis.opendocument.spreadsheet', { compression: 'STORE' })
  zip.file('content.xml', contentXml(parts))
  zip.file('styles.xml', STYLES)
  zip.file('META-INF/manifest.xml', '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/></manifest:manifest>')
  return zip.generateAsync({ type: 'nodebuffer' })
}

test('.ods: protected sheet and structure with every kind of key', async () => {
  const legacy = Buffer.from(legacyPasswordHash('пароль é'), 'hex')
  const keys = [
    [digest('sha1', 'пароль é', 'utf16le'), ''], [digest('sha1', 'пароль é'), SHA1], [digest('sha256', 'пароль é'), SHA256],
    [digest('sha256', 'пароль é'), 'http://www.w3.org/2001/04/xmlenc#sha256'],
    [crypto.createHash('sha1').update(legacy).digest('base64'), EXCEL_HASH, SHA1],
  ]
  for (const key of keys) {
    const model = await open('form.ods', await ods({
      sheet: keyAttributes(...key), book: ` table:structure-protected="true"${keyAttributes(...key)}`,
      options: '<loext:table-protection loext:select-protected-cells="true" loext:select-unprotected-cells="true" loext:insert-rows="true"/>',
    }))
    const [form, free] = model.sheets
    assert.equal(form.sheetProtection.sheet, true)
    assert.equal(form.sheetProtection.insertRows, true)
    assert.equal(form.sheetProtection.deleteRows, undefined)
    assert.equal(form.sheetProtection.selectLockedCells, undefined)
    assert.equal(free.sheetProtection, undefined)
    assert.deepEqual(['A1', 'B1', 'D1', 'D2'].map((address) => lockOf(form, address) === false), [false, true, true, false], 'own, inherited and column styles')
    assert.equal(form.columnProperties['4'].style.protection.locked, false)
    for (const protection of [form.sheetProtection, model.metadata.workbookProtection]) {
      assert.equal(verifyPassword(protection, 'пароль é'), true, key[1])
      assert.equal(verifyPassword(protection, 'wrong'), false)
    }
    const copy = await savedCopy(model)
    assert.match(copy.sheet, /<sheetProtection sheet="1" insertRows="0"/)
    assert.match(copy.workbook, /<workbookProtection lockStructure="1"\/>/)
    assert.equal(copy.warnings.filter((warning) => /without its password/.test(warning)).length, 1)
  }
  // Excel's own hash can be kept in an .xlsx.
  const model = await open('form.ods', await ods({ sheet: keyAttributes(Buffer.from(legacyPasswordHash('secret'), 'hex').toString('base64'), EXCEL_HASH) }))
  assert.equal(model.sheets[0].sheetProtection.password, legacyPasswordHash('secret'))
  const copy = await savedCopy(model)
  assert.equal(verifyPassword(copy.model.sheets[0].sheetProtection, 'secret'), true)
  assert.deepEqual(copy.warnings, [])
  // No password: the protection can be removed at once.
  assert.equal(verifyPassword((await open('form.ods', await ods({}))).sheets[0].sheetProtection, ''), true)
  const flat = contentXml({ sheet: keyAttributes(...keys[2]) }).replace(/office:document-content/g, 'office:document').replace('<office:automatic-styles>', '<office:styles><style:style style:name="Input" style:family="table-cell"><style:table-cell-properties style:cell-protect="none"/></style:style></office:styles><office:automatic-styles>').replace('office:version', 'office:mimetype="application/vnd.oasis.opendocument.spreadsheet" office:version')
  const { sheetProtection, cells } = (await open('form.fods', Buffer.from(flat))).sheets[0]
  assert.equal(verifyPassword(sheetProtection, 'пароль é'), true)
  assert.equal(lockOf({ cells }, 'B1'), false)
})

// ---- .xlsx ----

async function xlsxWith({ sheet = '', workbook = '', sharing = '' }) {
  const book = new ExcelJS.Workbook()
  book.addWorksheet('Form').getCell('A1').value = 1
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer())
  const change = async (name, from, to) => { const xml = await zip.file(name).async('string'); assert.ok(from.test(xml)); zip.file(name, xml.replace(from, to)) }
  await change('xl/worksheets/sheet1.xml', /<\/sheetData>/, `$&${sheet}`)
  await change('xl/workbook.xml', /<sheets/, `${workbook}$&`)
  if (sharing) await change('xl/workbook.xml', /<workbookPr/, `${sharing}$&`)
  return zip.generateAsync({ type: 'nodebuffer' })
}
const attributes = (prefix, hash) => Object.entries(hash).map(([name, value]) => ` ${prefix ? `${prefix}${name[0].toUpperCase()}${name.slice(1)}` : name}="${value}"`).join('')

test('.xlsx: every hash is checked or reported, and all settings stay in an edited file', async () => {
  const structure = hashPassword('structure')
  const modify = hashPassword('modify')
  const source = await xlsxWith({
    sheet: `<sheetProtection${attributes('', hashPassword('sheet'))} sheet="true" formatCells="false" objects="true"/>`,
    workbook: `<workbookProtection${attributes('workbook', structure)} lockStructure="1" lockRevision="1"/>`,
    sharing: `<fileSharing readOnlyRecommended="1" userName="Ann"${attributes('', modify)}/>`,
  })
  const model = await open('all.xlsx', source)
  assert.deepEqual([model.sheets[0].sheetProtection.sheet, model.sheets[0].sheetProtection.formatCells, model.sheets[0].sheetProtection.objects], [true, true, false], 'true and false are read like 1 and 0')
  model.sheets[0].cells.A1 = { value: 2 }
  for (const baseBytes of [source, null]) {
    const saved = await open('all.xlsx', await serializeWorkbook(model, 'xlsx', { baseBytes }))
    assert.equal(saved.sheets[0].cells.A1.value, 2)
    assert.equal(verifyPassword(saved.sheets[0].sheetProtection, 'sheet'), true)
    assert.equal(verifyPassword(saved.metadata.workbookProtection, 'structure'), true)
    assert.equal(saved.metadata.workbookProtection.lockRevision, '1')
    assert.equal(verifyPassword(saved.metadata.fileSharing, 'modify'), true)
    assert.equal(verifyPassword(saved.metadata.fileSharing, 'Modify'), false)
    assert.equal(saved.metadata.fileSharing.readOnlyRecommended, '1')
  }
  // Removed settings do not come back from the original package.
  const open1 = structuredClone(model)
  open1.sheets[0].sheetProtection = null
  delete open1.metadata.workbookProtection
  delete open1.metadata.fileSharing
  const removed = await open('all.xlsx', await serializeWorkbook(open1, 'xlsx', { baseBytes: source }))
  assert.equal(removed.sheets[0].sheetProtection?.sheet, undefined)
  assert.equal(removed.metadata.workbookProtection, undefined)
  assert.equal(removed.metadata.fileSharing, undefined)

  // Hashes this program cannot compare: a clear message, never "wrong password" and never open.
  for (const [hash, message] of [
    ['algorithmName="WHIRLPOOL" hashValue="AAAA" saltValue="AAAA" spinCount="1"', /"WHIRLPOOL", which is not supported.*Remove the protection in the program/],
    ['hashValue="AAAA"', /an unnamed hash/],
    ['algorithmName="SHA-512" hashValue="AAAA" spinCount="4000000000"', /4000000000 rounds/],
    ['password="not hex"', /cannot be checked here/],
  ]) {
    const { sheetProtection } = (await open('odd.xlsx', await xlsxWith({ sheet: `<sheetProtection ${hash} sheet="1"/>` }))).sheets[0]
    assert.equal(sheetProtection.sheet, true)
    assert.throws(() => verifyPassword(sheetProtection, 'any'), { code: 'UNKNOWN_HASH', message })
  }
  // A hash without a salt is allowed.
  assert.equal(verifyPassword({ sheet: true, algorithmName: 'sha-256', hashValue: digest('sha256', 'x', 'utf16le') }, 'x'), true)
  // Excel 97-2003 used 15 letters; longer passwords match either way.
  assert.equal(verifyPassword({ password: legacyPasswordHash('fifteen letters') }, 'fifteen letters and more'), true)
  assert.equal(verifyPassword({ password: '0000' }, ''), true, 'zero means no password')
})

;(async () => {
  for (const [name, run] of tests) {
    try { await run() } catch (error) { error.message = `${name}: ${error.message}`; throw error }
  }
  process.stdout.write(`Protection files QA passed: ${tests.length} tests (.xls, .xlsb, .ods, .xlsx).\n`)
})().catch((error) => { process.stderr.write(`${error.stack || error}\n`); process.exitCode = 1 })
