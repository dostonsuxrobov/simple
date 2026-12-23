'use strict'

// Password-protected workbooks: the encryption itself, and opening, saving, exporting and crash
// recovery through the main process's handlers (electron/main.cjs) with a stand-in `electron`.
// Every file is made here. No window, no dialog, no network.
const assert = require('node:assert/strict')
const crypto = require('node:crypto')
const fs = require('node:fs')
const Module = require('node:module')
const os = require('node:os')
const path = require('node:path')
const ExcelJS = require('exceljs')
const JSZip = require('jszip')
const XLSX = require('xlsx')
const officeCrypto = require('officecrypto-tool')
const { encryptXls } = require('./lib/encrypted-xls.cjs')
const { encryptOdf } = require('../../simple_doc_source/tests/odf-fixtures.cjs')
const { DEFAULT_PASSWORD, isEncrypted, decryptWorkbook, encryptWorkbook } = require('../electron/workbook-password.cjs')
const { saveDocument } = require('../electron/workbook-save.cjs')

const sandbox = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-calc-password-qa-'))
process.env.TMPDIR = sandbox
process.env.TEMP = sandbox
process.env.TMP = sandbox
process.env.SIMPLE_FORCE_NO_OFFICE = '1'
process.env.SIMPLE_RECOVERY_DIR = path.join(sandbox, 'recovery')
const files = path.join(sandbox, 'files')
fs.mkdirSync(files)

const handlers = new Map()
let nextSavePath = null
let saveFiltersShown = null
const fakeElectron = {
  app: {
    setName() {}, requestSingleInstanceLock: () => true, on() {}, quit() {}, isPackaged: false,
    getPath: () => path.join(sandbox, 'user-data'), getVersion: () => '0.0.0',
    whenReady: () => ({ then: (callback) => { setImmediate(callback); return Promise.resolve() } }),
  },
  BrowserWindow: class {
    constructor() { this.webContents = { on() {}, once() {}, setWindowOpenHandler() {}, send() {}, id: 1 } }
    removeMenu() {} loadURL() {} loadFile() {} once() {} on() {}
    static fromWebContents() { return null }
    static getAllWindows() { return [] }
    static getFocusedWindow() { return null }
  },
  dialog: {
    showSaveDialog: async (_window, options) => { saveFiltersShown = options.filters.flatMap((filter) => filter.extensions); return nextSavePath ? { canceled: false, filePath: nextSavePath } : { canceled: true } },
    showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
  },
  ipcMain: { handle: (channel, handler) => handlers.set(channel, handler), on: (channel, handler) => handlers.set(channel, handler) },
  shell: {}, clipboard: {}, session: {},
}
const load = Module._load
Module._load = function patched(request, ...rest) { return request === 'electron' ? fakeElectron : load.call(this, request, ...rest) }

const frame = { url: 'file:///app/dist/index.html' }
const windowOf = (id) => ({ sender: { id, mainFrame: frame, send() {}, on() {}, once() {}, isDestroyed: () => false }, senderFrame: frame })
const callFrom = (event, channel, ...args) => handlers.get(channel)(event, ...args)
const firstWindow = windowOf(7)
const call = (channel, ...args) => callFrom(firstWindow, channel, ...args)

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')
const PASSWORDS = ['a', 'correct horse', 'пароль 密码 é😀', 'x'.repeat(255)]
const SECRET = 'Quarterly secret 4711'

/** A workbook with a picture, a chart and (as .xlsm) a macro project. */
async function richPackage(macros = false) {
  const book = new ExcelJS.Workbook()
  const sheet = book.addWorksheet('Data')
  sheet.addRows([['Month', 'Sales'], ['Jan', 10], ['Feb', 20], [SECRET, { formula: 'SUM(B2:B3)', result: 30 }]])
  sheet.addImage(book.addImage({ buffer: PNG, extension: 'png' }), { tl: { col: 0, row: 9 }, ext: { width: 20, height: 20 } })
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer())
  const change = async (name, from, to) => zip.file(name, (await zip.file(name).async('string')).replace(from, () => to))
  const c = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
  const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  zip.file('xl/charts/chart1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="${c}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>Data!$A$2:$A$3</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Data!$B$2:$B$3</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`)
  await change('xl/drawings/drawing1.xml', '</xdr:wsDr>', `<xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="9" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${c}"><c:chart xmlns:c="${c}" xmlns:r="${r}" r:id="rIdC1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`)
  await change('xl/drawings/_rels/drawing1.xml.rels', '</Relationships>', `<Relationship Id="rIdC1" Type="${r}/chart" Target="../charts/chart1.xml"/></Relationships>`)
  await change('[Content_Types].xml', '</Types>', '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>')
  if (macros) {
    zip.file('xl/vbaProject.bin', Buffer.from('macro project bytes'))
    await change('xl/_rels/workbook.xml.rels', '</Relationships>', '<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>')
    await change('[Content_Types].xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml')
    await change('[Content_Types].xml', '</Types>', '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>')
  }
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

function simpleBook() {
  const book = XLSX.utils.book_new()
  const rows = Array.from({ length: 400 }, (_, row) => [`Name ${row}`, row * 1.5, `é漢 ${row}`, row % 2 === 0])
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(rows), 'First')
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([[SECRET, 2]]), 'Second б')
  return book
}
const asText = (bytes) => { const book = XLSX.read(bytes); return book.SheetNames.map((name) => `${name}\n${XLSX.utils.sheet_to_csv(book.Sheets[name])}`).join('\n') }

/** The parts of a package, without the times that every save writes anew. */
async function partsOf(bytes) {
  const zip = await JSZip.loadAsync(bytes)
  const parts = {}
  for (const name of Object.keys(zip.files).sort()) if (!zip.files[name].dir && name !== 'docProps/core.xml') parts[name] = crypto.createHash('sha256').update(await zip.files[name].async('nodebuffer')).digest('hex')
  return parts
}

function filesBelow(folder) {
  return fs.readdirSync(folder, { recursive: true, withFileTypes: true }).filter((entry) => entry.isFile()).map((entry) => path.join(entry.parentPath, entry.name))
}

const tests = []
const test = (name, run) => tests.push([name, run])
const write = (name, bytes) => { const target = path.join(files, name); fs.writeFileSync(target, bytes); return target }
const read = (target) => fs.readFileSync(target)
const saveRequest = (opened, more = {}) => ({ documentId: opened.documentId, workbook: opened.workbook, saveAs: false, format: opened.sourceFormat, suggestedName: opened.name, sourceUnmodified: false, ...more })
async function unlock(channel, input, password, event = firstWindow) {
  const asked = await callFrom(event, channel, input)
  assert.equal(asked.passwordRequired, true)
  return callFrom(event, 'workbook:unlock', { token: asked.token, password })
}

test('current and older Excel encryption opens only with its password', async () => {
  const plain = await richPackage()
  for (const password of [...PASSWORDS, DEFAULT_PASSWORD]) {
    for (const encrypted of [encryptWorkbook(plain, password), await officeCrypto.encrypt(plain, { password, type: 'standard' })]) {
      assert.equal(isEncrypted(encrypted), true)
      assert.ok((await decryptWorkbook(encrypted, password)).bytes.equals(plain))
      for (const wrong of password === 'a' ? ['', 'wrong', 'a ', 'A'] : [`${password} `]) await assert.rejects(decryptWorkbook(encrypted, wrong), { code: 'WRONG_PASSWORD' })
    }
  }
  assert.ok((await officeCrypto.decrypt(encryptWorkbook(plain, 'a'), { password: 'a' })).equals(plain), 'the library alone reads what is written')
  assert.throws(() => encryptWorkbook(plain, ''), /1 to 255/)
  assert.throws(() => encryptWorkbook(plain, 'x'.repeat(256)), /1 to 255/)
  assert.equal(isEncrypted(plain), false)
  assert.equal(isEncrypted(XLSX.write(XLSX.utils.book_new(XLSX.utils.aoa_to_sheet([['EncryptionInfo EncryptedPackage']])), { type: 'buffer', bookType: 'biff8' })), false, 'text that only looks like it')
})

test('old .xls protection: XOR, RC4 and RC4 CryptoAPI', async () => {
  const plain = XLSX.write(simpleBook(), { type: 'buffer', bookType: 'biff8' })
  // A stream beside the workbook, like a macro project, has to survive.
  const container = XLSX.CFB.read(plain, { type: 'buffer' })
  XLSX.CFB.utils.cfb_add(container, '/_VBA_PROJECT_CUR/VBA/dir', Buffer.from('macro directory'))
  const source = Buffer.from(XLSX.CFB.write(container, { type: 'buffer' }))
  for (const type of ['xor', 'rc4', 'cryptoapi', 'cryptoapi-40']) {
    for (const password of type === 'xor' ? ['a', 'secret', 'fifteen letters'] : PASSWORDS) {
      const encrypted = encryptXls(source, password, type, { writeProtect: password === 'a' })
      assert.equal(isEncrypted(encrypted), true)
      const { bytes } = await decryptWorkbook(encrypted, password)
      assert.equal(asText(bytes), asText(plain), type)
      assert.equal(Buffer.from(XLSX.CFB.find(XLSX.CFB.read(bytes, { type: 'buffer' }), 'dir').content).toString(), 'macro directory')
      await assert.rejects(decryptWorkbook(encrypted, 'wrong'), { code: 'WRONG_PASSWORD' })
      if (type === 'xor' && password.length < 15) await assert.rejects(decryptWorkbook(encrypted, `${password} and longer than fifteen`), { code: 'WRONG_PASSWORD' })
    }
  }
  // XOR uses the first 15 letters of a password and ignores the rest.
  const long = encryptXls(source, 'fifteen letters', 'xor')
  assert.equal(asText((await decryptWorkbook(long, 'fifteen letters and some more')).bytes), asText(plain))
  await assert.rejects(decryptWorkbook(long, 'fifteen lettres and some more'), { code: 'WRONG_PASSWORD' })
})

test('damaged and shortened files are reported as damaged, not as a wrong password', async () => {
  const plain = await richPackage()
  for (const encrypted of [encryptWorkbook(plain, 'a'), await officeCrypto.encrypt(plain, { password: 'a', type: 'standard' }), encryptXls(XLSX.write(simpleBook(), { type: 'buffer', bookType: 'biff8' }), 'a', 'rc4')]) {
    for (const length of [600, 2000, Math.floor(encrypted.length / 2), encrypted.length - 1024]) {
      await assert.rejects(decryptWorkbook(encrypted.subarray(0, length), 'a'), { code: 'ENCRYPTED_DAMAGED' })
      await assert.rejects(call('workbook:open-bytes', { name: 'short.xlsx', data: encrypted.subarray(0, length) }).then((opened) => (opened.passwordRequired ? call('workbook:unlock', { token: opened.token, password: 'a' }) : opened)), /Unable to open short\.xlsx/)
    }
  }
  const changed = encryptWorkbook(Buffer.from('content '.repeat(4000)), 'a')
  changed[Math.floor(changed.length / 2)] ^= 1
  assert.equal((await decryptWorkbook(changed, 'a')).intact, false)
})

test('opening asks for the password, repeats after a wrong one, and forgets a canceled file', async () => {
  const target = write('Locked.xlsx', encryptWorkbook(await richPackage(), PASSWORDS[2]))
  let asked = await call('workbook:open-path', target)
  assert.deepEqual({ ...asked, token: '' }, { passwordRequired: true, token: '', name: 'Locked.xlsx', wrongPassword: false })
  for (const wrong of ['wrong', '', 'Пароль 密码 é😀']) {
    asked = await call('workbook:unlock', { token: asked.token, password: wrong })
    assert.equal(asked.passwordRequired, true)
  }
  // Another window cannot use this window's question.
  await assert.rejects(callFrom(windowOf(8), 'workbook:unlock', { token: asked.token, password: PASSWORDS[2] }), /Open the workbook again/)
  const opened = await call('workbook:unlock', { token: asked.token, password: PASSWORDS[2] })
  assert.equal(opened.passwordProtected, true)
  assert.equal(opened.path, target)
  assert.equal(opened.workbook.sheets[0].cells.A4.value, SECRET)
  assert.ok(!JSON.stringify(opened).includes(PASSWORDS[2]), 'the page never gets the password back')
  await assert.rejects(call('workbook:unlock', { token: asked.token, password: PASSWORDS[2] }), /Open the workbook again/)

  const again = await call('workbook:open-bytes', { name: 'Locked.xlsx', data: read(target) })
  await call('workbook:cancel-unlock')
  await assert.rejects(call('workbook:unlock', { token: again.token, password: PASSWORDS[2] }), /Open the workbook again/)
})

test('.xlsm, .xlsb and .xls inside; Excel\'s built-in password is not asked for', async () => {
  const cases = {
    'Macros.xlsm': encryptWorkbook(await richPackage(true), 'pw'),
    'Binary.xlsb': encryptWorkbook(XLSX.write(simpleBook(), { type: 'buffer', bookType: 'xlsb' }), 'pw'),
    'Old.xls': encryptXls(XLSX.write(simpleBook(), { type: 'buffer', bookType: 'biff8' }), 'pw', 'cryptoapi'),
  }
  for (const [name, bytes] of Object.entries(cases)) {
    const opened = await unlock('workbook:open-path', write(name, bytes), 'pw')
    assert.equal(opened.sourceFormat, path.extname(name).slice(1))
    assert.ok(JSON.stringify(opened.workbook).includes(SECRET), name)
  }
  for (const [name, bytes] of [['Auto.xlsx', encryptWorkbook(await richPackage(), DEFAULT_PASSWORD)], ['Auto.xls', encryptXls(XLSX.write(simpleBook(), { type: 'buffer', bookType: 'biff8' }), DEFAULT_PASSWORD, 'rc4')]]) {
    const opened = await call('workbook:open-path', write(name, bytes))
    assert.equal(opened.passwordProtected, false, 'it keeps nobody out, so it is not called protected')
    assert.ok(JSON.stringify(opened.workbook).includes(SECRET), name)
  }
})

test('saving keeps the password, and charts, pictures and macros like an unprotected save', async () => {
  const plain = await richPackage()
  const protectedPath = write('Rich.xlsx', encryptWorkbook(plain, 'pw one'))
  const plainPath = write('Rich plain.xlsx', plain)
  const reference = await call('workbook:open-path', plainPath)
  reference.workbook.sheets[0].cells.B2 = { value: 99 }
  await call('workbook:save', saveRequest(reference))
  const edited = await unlock('workbook:open-path', protectedPath, 'pw one')
  edited.workbook.sheets[0].cells.B2 = { value: 99 }
  const saved = await call('workbook:save', saveRequest(edited))
  assert.deepEqual([saved.path, saved.passwordProtected, saved.unprotected], [protectedPath, true, undefined])
  assert.equal(isEncrypted(read(protectedPath)), true)
  await assert.rejects(decryptWorkbook(read(protectedPath), 'pw'), { code: 'WRONG_PASSWORD' })
  const inside = (await decryptWorkbook(read(protectedPath), 'pw one')).bytes
  assert.deepEqual(await partsOf(inside), await partsOf(read(plainPath)))
  assert.ok((await JSZip.loadAsync(inside)).file('xl/charts/chart1.xml') && Object.keys((await JSZip.loadAsync(inside)).files).some((name) => /media\/.*png$/.test(name)))
  assert.equal((await unlock('workbook:open-path', protectedPath, 'pw one')).workbook.sheets[0].cells.B2.value, 99)

  // An unchanged copy is the same file, macros included.
  const macroPath = write('Macros copy.xlsm', encryptWorkbook(await richPackage(true), 'pw'))
  const macros = await unlock('workbook:open-path', macroPath, 'pw')
  nextSavePath = path.join(files, 'Second.xlsm')
  await call('workbook:save', saveRequest(macros, { saveAs: true, sourceUnmodified: true }))
  assert.ok(read(nextSavePath).equals(read(macroPath)))
})

test('a password is set, changed and removed; an unchanged file keeps its exact content', async () => {
  const plain = await richPackage(true)
  const target = write('Change.xlsm', plain)
  const opened = await call('workbook:open-path', target)
  const save = (password) => call('workbook:save', saveRequest(opened, { sourceUnmodified: true, password }))
  assert.equal((await save('first')).passwordProtected, true)
  assert.ok((await decryptWorkbook(read(target), 'first')).bytes.equals(plain))
  await save('second')
  await assert.rejects(decryptWorkbook(read(target), 'first'), { code: 'WRONG_PASSWORD' })
  assert.ok((await decryptWorkbook(read(target), 'second')).bytes.equals(plain))
  assert.equal((await save('')).passwordProtected, false)
  assert.ok(read(target).equals(plain))

  // A save that does not happen leaves the password as it was.
  const other = await unlock('workbook:open-path', write('Keep.xlsx', encryptWorkbook(await richPackage(), 'old')), 'old')
  nextSavePath = null
  assert.equal(await call('workbook:save', saveRequest(other, { saveAs: true, password: 'new' })), null)
  await call('workbook:save', saveRequest(other))
  assert.ok((await decryptWorkbook(read(other.path), 'old')).bytes.length)
})

test('an .xls with a password is saved as a protected .xlsx beside it', async () => {
  const original = encryptXls(XLSX.write(simpleBook(), { type: 'buffer', bookType: 'biff8' }), 'pw', 'rc4')
  const target = write('Ledger.xls', original)
  const opened = await unlock('workbook:open-path', target, 'pw')
  opened.workbook.sheets[0].cells.A1 = { value: 'edited' }
  const saved = await call('workbook:save', saveRequest(opened))
  assert.equal(saved.path, path.join(files, 'Ledger.xlsx'))
  assert.match(saved.message, /with the password.*"Ledger\.xls" was not changed\.$/)
  assert.ok(read(target).equals(original))
  assert.equal((await unlock('workbook:open-path', saved.path, 'pw')).workbook.sheets[0].cells.A1.value, 'edited')

  // Setting one on a plain .xls: the plain file that stays behind is mentioned.
  const plain = await call('workbook:open-path', write('Plain.xls', XLSX.write(simpleBook(), { type: 'buffer', bookType: 'biff8' })))
  const protectedCopy = await call('workbook:save', saveRequest(plain, { sourceUnmodified: true, password: 'pw' }))
  assert.match(protectedCopy.message, /"Plain\.xls" was not changed and does not have this password/)
  assert.equal(isEncrypted(read(protectedCopy.path)), true)
})

test('a protected .ods opens with its password and is saved as a protected .xlsx beside it', async () => {
  const plain = XLSX.write(simpleBook(), { type: 'buffer', bookType: 'ods' })
  const password = PASSWORDS[1]
  // System Node has no Blowfish; Electron, which runs the app, does.
  for (const kind of ['aes', 'package', 'package-pbkdf2', ...(crypto.getCiphers().includes('bf-cfb') ? ['blowfish'] : [])]) {
    const original = await encryptOdf(plain, password, kind)
    const target = write(`Ledger ${kind}.ods`, original)
    let asked = await call('workbook:open-path', target)
    assert.deepEqual([asked.passwordRequired, asked.wrongPassword, asked.name], [true, false, path.basename(target)])
    asked = await call('workbook:unlock', { token: asked.token, password: `${password}x` })
    assert.equal(asked.wrongPassword, true, kind)
    const opened = await call('workbook:unlock', { token: asked.token, password })
    assert.deepEqual([opened.sourceFormat, opened.passwordProtected], ['ods', true])
    assert.equal(opened.workbook.sheets[1].cells.A1.value, SECRET)

    opened.workbook.sheets[0].cells.A1 = { value: 'edited' }
    const saved = await call('workbook:save', saveRequest(opened))
    assert.equal(saved.path, path.join(files, `Ledger ${kind}.xlsx`))
    assert.match(saved.message, /with the password.*OpenDocument.*\.ods" was not changed\.$/)
    assert.ok(read(target).equals(original))
    assert.equal((await unlock('workbook:open-path', saved.path, password)).workbook.sheets[0].cells.A1.value, 'edited')
  }
  // The slow key step, 64 MB for Argon2id, stays off the thread that serves the windows.
  assert.ok(!Object.keys(require.cache).some((file) => file.startsWith(path.join(__dirname, '..', 'node_modules', 'hash-wasm'))))

  const target = write('Unchanged.ods', await encryptOdf(plain, 'pw', 'package'))
  const opened = await unlock('workbook:open-path', target, 'pw')
  nextSavePath = path.join(files, 'Unchanged copy.ods')
  assert.equal((await call('workbook:save', saveRequest(opened, { saveAs: true, sourceUnmodified: true }))).passwordProtected, true)
  assert.ok(read(nextSavePath).equals(read(target)), 'an unchanged copy keeps its encryption')
  await call('workbook:save', saveRequest(opened, { sourceUnmodified: true, password: '' }))
  assert.equal(asText(read(nextSavePath)), asText(plain), 'without its password it is an ordinary .ods')

  // Damaged, and encrypted for a certificate: said as such, without asking for a password in vain.
  const short = await JSZip.loadAsync(await encryptOdf(plain, 'pw', 'aes'))
  short.file('styles.xml', Buffer.alloc(16))
  short.file('content.xml', (await short.file('content.xml').async('nodebuffer')).subarray(0, -7))
  await assert.rejects(decryptWorkbook(await short.generateAsync({ type: 'nodebuffer' }), 'pw'), { code: 'ENCRYPTED_DAMAGED' })
  const certificate = await JSZip.loadAsync(await encryptOdf(plain, 'pw', 'aes'))
  certificate.file('META-INF/manifest.xml', (await certificate.file('META-INF/manifest.xml').async('string')).replace(/<manifest:key-derivation[^>]*>/g, ''))
  await assert.rejects(call('workbook:open-bytes', { name: 'Certificate.ods', data: await certificate.generateAsync({ type: 'nodebuffer' }) }), /Certificate\.ods: .*OpenPGP certificate/)
})

test('the document engine, which needs plain files on the disk, is not used for a protected workbook', async () => {
  const target = write('Engine.xls', encryptXls(XLSX.write(simpleBook(), { type: 'buffer', bookType: 'biff8' }), 'pw', 'rc4'))
  const { size, mtimeMs } = fs.statSync(target)
  const record = () => ({ path: target, sourceFormat: 'xls', originalName: 'Engine.xls', sourceSnapshot: { path: target, size, modified: mtimeMs }, password: 'pw', sourcePassword: 'pw' })
  const serialized = []
  const deps = {
    officeEngine: true,
    serialize: async (_workbook, format, options) => { serialized.push([format, options.officeEngine]); return Buffer.from('package') },
    encrypt: async (bytes) => ({ bytes: Buffer.concat([Buffer.from('sealed '), bytes]), sha256: '' }),
    verifyEncrypted: async () => {},
    writeFile: async (file, bytes, options) => { assert.equal(typeof options.validate, 'function'); fs.writeFileSync(file, bytes) },
    chooseSavePath: async () => { throw new Error('no dialog expected') },
  }
  const saved = await saveDocument(record(), { workbook: {}, format: 'xls' }, deps)
  assert.equal(saved.path, path.join(files, 'Engine.xlsx'))
  assert.deepEqual(serialized, [['xlsx', false]])
  // Removing the password makes it an ordinary .xls again.
  await saveDocument({ ...record(), backupPath: 'kept' }, { workbook: {}, format: 'xls', password: '' }, { ...deps, writeFile: async () => {} })
  assert.deepEqual(serialized[1], ['xls', true])
})

test('a format without passwords is written only after the user agreed, and every export says so', async () => {
  const opened = await unlock('workbook:open-path', write('Budget.xlsx', encryptWorkbook(await richPackage(), 'pw')), 'pw')
  const csv = path.join(files, 'Budget.csv')
  nextSavePath = csv
  const request = saveRequest(opened, { saveAs: true })
  const asked = await call('workbook:save', request)
  assert.deepEqual(asked, { unprotectedCopy: true, path: csv, name: 'Budget.csv', format: 'csv' })
  assert.deepEqual(saveFiltersShown, ['xlsx', 'csv', 'tsv'])
  assert.equal(fs.existsSync(csv), false, 'nothing is written yet')
  nextSavePath = null
  const saved = await call('workbook:save', { ...request, acceptUnprotected: true })
  assert.deepEqual([saved.path, saved.unprotected, saved.passwordProtected], [csv, true, true])
  assert.match(read(csv).toString(), /Quarterly secret/)
  // Not asked again for the same file, but asked for another one.
  assert.equal((await call('workbook:save', saveRequest(opened, { format: 'csv' }))).unprotected, true)
  nextSavePath = path.join(files, 'Other.tsv')
  assert.equal((await call('workbook:save', saveRequest(opened, { saveAs: true, format: 'tsv' }))).unprotectedCopy, true)
  // Back to a workbook: the password is still there.
  nextSavePath = path.join(files, 'Back.xlsx')
  assert.equal((await call('workbook:save', saveRequest(opened, { saveAs: true, format: 'xlsx' }))).unprotected, undefined)
  assert.ok((await decryptWorkbook(read(nextSavePath), 'pw')).bytes.length)

  const exportAs = async (format, more = {}) => {
    nextSavePath = path.join(files, `Export.${format}`)
    const result = await call('workbook:export', { documentId: opened.documentId, workbook: opened.workbook, format, suggestedName: 'Export', sourceUnmodified: false, ...more })
    return { result, bytes: read(nextSavePath) }
  }
  for (const format of ['csv', 'ods']) assert.equal((await exportAs(format)).result.unprotected, true)
  const xlsx = await exportAs('xlsx')
  assert.equal(xlsx.result.unprotected, undefined)
  assert.ok((await decryptWorkbook(xlsx.bytes, 'pw')).bytes.length)
})

test('a password to modify is needed to save over the file, not for a copy', async () => {
  const reserved = async (attributes) => {
    const zip = await JSZip.loadAsync(await richPackage())
    zip.file('xl/workbook.xml', (await zip.file('xl/workbook.xml').async('string')).replace('<workbookPr', () => `<fileSharing userName="Ann" ${attributes}/><workbookPr`))
    return zip.generateAsync({ type: 'nodebuffer' })
  }
  const verify = (protection, password) => call('protection:verify', { protection, password })
  const modern = await call('protection:hash', 'change me')
  const bytes = await reserved(Object.entries(modern).map(([name, value]) => `${name}="${value}"`).join(' '))
  const target = write('Reserved.xlsx', bytes)
  let opened = await call('workbook:open-path', target)
  opened.workbook.sheets[0].cells.B2 = { value: 11 }
  const asked = { modifyPasswordRequired: true, name: 'Reserved.xlsx' }
  assert.deepEqual(await call('workbook:save', saveRequest(opened)), asked)
  assert.deepEqual(await call('workbook:save', saveRequest(opened, { modifyPassword: 'wrong' })), asked)
  assert.ok(read(target).equals(bytes), 'nothing is written')
  // Also when the same file is chosen in the dialog; the dialog is not shown again.
  nextSavePath = target
  assert.deepEqual(await call('workbook:save', saveRequest(opened, { saveAs: true })), asked)
  nextSavePath = null
  assert.equal((await call('workbook:save', saveRequest(opened, { saveAs: true, modifyPassword: 'change me' }))).path, target)
  opened.workbook.sheets[0].cells.B2 = { value: 12 }
  assert.equal((await call('workbook:save', saveRequest(opened))).path, target, 'asked once while it is open')
  const again = await call('workbook:open-path', target)
  assert.equal(again.workbook.sheets[0].cells.B2.value, 12)
  assert.equal(await verify(again.workbook.metadata.fileSharing, 'change me'), true, 'the setting stays in the file')
  assert.deepEqual(await call('workbook:save', saveRequest(again)), asked, 'and is asked for after opening it again')
  // The export dialog does not go around it.
  nextSavePath = target
  await assert.rejects(call('workbook:export', { ...saveRequest(again, { format: 'xlsx' }), displayValues: {}, selection: { top: 0, bottom: 0, left: 0, right: 0 }, options: {}, name: 'Reserved.xlsx' }), /password to modify/)
  // A copy needs no password and keeps the setting.
  nextSavePath = path.join(files, 'Reserved copy.xlsx')
  assert.equal((await call('workbook:save', saveRequest(again, { saveAs: true }))).path, nextSavePath)
  assert.equal(await verify((await call('workbook:open-path', nextSavePath)).workbook.metadata.fileSharing, 'change me'), true)

  // Together with a password to open; older hash; removed after the page checked the password.
  const both = write('Both.xlsx', encryptWorkbook(await reserved('reservationPassword="DAA7"'), 'open me'))
  opened = await unlock('workbook:open-path', both, 'open me')
  assert.equal((await call('workbook:save', saveRequest(opened))).modifyPasswordRequired, true)
  const saved = await call('workbook:save', saveRequest(opened, { modifyPassword: 'secret' }))
  assert.deepEqual([saved.path, saved.passwordProtected], [both, true])
  opened = await unlock('workbook:open-path', both, 'open me')
  assert.equal(await verify(opened.workbook.metadata.fileSharing, 'secret'), true)
  delete opened.workbook.metadata.fileSharing
  assert.equal((await call('workbook:save', saveRequest(opened))).path, both)
  assert.equal((await unlock('workbook:open-path', both, 'open me')).workbook.metadata.fileSharing, undefined)

  // A hash nobody here can compare: a message, no change; a copy is still possible.
  const odd = write('Odd.xlsx', await reserved('algorithmName="WHIRLPOOL" hashValue="AAAA" saltValue="AAAA" spinCount="1"'))
  opened = await call('workbook:open-path', odd)
  await assert.rejects(call('workbook:save', saveRequest(opened, { modifyPassword: 'any' })), /"WHIRLPOOL", which is not supported/)
  nextSavePath = path.join(files, 'Odd copy.xlsx')
  assert.equal((await call('workbook:save', saveRequest(opened, { saveAs: true }))).path, nextSavePath)
})

test('a file that would not open with the password never replaces the original', async () => {
  const target = write('Safe.xlsx', encryptWorkbook(await richPackage(), 'pw'))
  const before = read(target)
  const opened = await unlock('workbook:open-path', target, 'pw')
  // Made in the worker; here the worker's answer is damaged on its way to the disk.
  const { safeWriteFile } = require('../electron/simple-io/safe-write.cjs')
  const { verifyEncryptedWorkbook, encryptWorkbook: encrypt } = require('../electron/workbook-worker.cjs')
  const sealed = await encrypt(await richPackage(), 'pw')
  const damaged = Buffer.from(sealed.bytes)
  damaged[damaged.length >> 1] ^= 1
  for (const [bytes, password] of [[damaged, 'pw'], [sealed.bytes, 'other']]) {
    await assert.rejects(safeWriteFile(target, bytes, { validate: (written) => verifyEncryptedWorkbook(written, password, sealed.sha256) }))
    assert.ok(read(target).equals(before))
  }
  await safeWriteFile(target, sealed.bytes, { validate: (written) => verifyEncryptedWorkbook(written, 'pw', sealed.sha256) })
  assert.ok(opened.documentId)
})

test('recovery copies of a protected workbook are encrypted and come back with the password', async () => {
  const target = write('Crash.xlsx', encryptWorkbook(await richPackage(), 'pw'))
  const opened = await unlock('workbook:open-path', target, 'pw')
  const snapshot = (revision, text) => ({
    docId: opened.documentId, revision, title: 'Crash.xlsx', format: 'xlsx',
    parts: [{ name: 'workbook.json', data: JSON.stringify({ note: SECRET }) }, { name: 'sheet-1.gz', data: new Uint8Array(Buffer.from(text)) }],
    extra: { version: 1, sourceFormat: 'xlsx', warnings: ['about Quarterly'], selection: null },
  })
  assert.equal((await call('io:recovery-write', snapshot(1, 'cells one'))).ok, true)
  const second = await call('io:recovery-write', snapshot(2, 'cells two'))
  assert.ok(second.reused.includes('workbook.json') && second.reused.includes('merge-base.xlsx'), 'a part that did not change is not written again')
  const folder = path.join(process.env.SIMPLE_RECOVERY_DIR, opened.documentId)
  const stored = filesBelow(folder)
  assert.ok(stored.length >= 4)
  for (const file of stored) {
    const text = read(file).toString('latin1')
    for (const secret of ['Quarterly', 'cells two', 'xl/workbook.xml', '"pw"']) assert.ok(!text.includes(secret), `${path.basename(file)} holds "${secret}"`)
  }

  const { recoveryStoresWithBase } = require('../electron/recovery-base.cjs')
  const later = recoveryStoresWithBase(require('../electron/simple-io/stores.cjs'), () => null)
  const store = later.stores.recoveryStore()
  assert.equal((await store.read(opened.documentId)).code, 'LOCKED')
  assert.equal(await later.unlock(opened.documentId, null), 'locked')
  assert.equal(await later.unlock(opened.documentId, 'wrong'), 'wrong')
  assert.equal((await store.read(opened.documentId)).code, 'LOCKED')
  assert.equal(await later.unlock(opened.documentId, 'pw'), 'unlocked')
  const restored = await store.read(opened.documentId)
  assert.deepEqual(restored.parts.map((part) => [part.name, String(part.data)]), [['workbook.json', JSON.stringify({ note: SECRET })], ['sheet-1.gz', 'cells two']])
  assert.deepEqual(restored.extra, snapshot(1, '').extra)
  assert.ok(later.takeBase(opened.documentId).equals((await decryptWorkbook(read(target), 'pw')).bytes))
  assert.equal(later.passwordFor(opened.documentId), 'pw')

  // The package of a large workbook is kept in a file of its own, which is encrypted too.
  const largeStore = require('../electron/simple-io/stores.cjs').createRecoveryStore({ root: path.join(sandbox, 'large'), processToken: 'one' })
  const largeBase = Buffer.from('xl/workbook.xml '.repeat(500))
  const large = recoveryStoresWithBase({ recoveryStore: () => largeStore }, () => largeBase, { maxPartBytes: 1000, passwordOf: () => 'pw' })
  assert.equal((await large.stores.recoveryStore().write({ ...snapshot(1, 'x'), docId: 'large' })).ok, true)
  assert.ok(!read(path.join(sandbox, 'large', 'large', 'merge-base.xlsx')).includes('workbook.xml'))
  assert.equal((await large.stores.recoveryStore().read('large')).ok, true)
  assert.deepEqual(large.takeBase('large'), largeBase)
})

test('setting a password drops the readable recovery copy made before', async () => {
  const opened = await call('workbook:open-path', write('Later.xlsx', await richPackage()))
  const snapshot = (revision) => ({ docId: opened.documentId, revision, parts: [{ name: 'workbook.json', data: SECRET }] })
  await call('io:recovery-write', snapshot(1))
  const folder = path.join(process.env.SIMPLE_RECOVERY_DIR, opened.documentId)
  assert.ok(filesBelow(folder).some((file) => read(file).includes(SECRET)))
  await call('workbook:save', saveRequest(opened, { password: 'pw' }))
  assert.equal(fs.existsSync(folder), false)
  await call('io:recovery-write', snapshot(2))
  assert.ok(filesBelow(folder).length && !filesBelow(folder).some((file) => read(file).includes(SECRET)))
})

test('nothing readable is left on the disk', () => {
  const known = new Set(['Rich plain.xlsx', 'Change.xlsm', 'Plain.xls', 'Budget.csv', 'Unchanged copy.ods', 'Export.csv', 'Export.ods', 'Later.xlsx', 'Reserved.xlsx', 'Reserved copy.xlsx', 'Odd.xlsx', 'Odd copy.xlsx'])
  for (const file of filesBelow(sandbox)) {
    if (known.has(path.basename(file))) continue
    const bytes = read(file)
    assert.ok(!bytes.includes('xl/workbook.xml') && !bytes.includes(SECRET) && !bytes.includes(Buffer.from(SECRET, 'utf16le')), file)
  }
})

async function main() {
  require('../electron/main.cjs')
  await new Promise((resolve) => setTimeout(resolve, 100))
  let failed = 0
  for (const [name, run] of tests) {
    try {
      const started = Date.now()
      await run()
      console.log(`ok - ${name} (${Date.now() - started} ms)`)
    } catch (error) {
      failed += 1
      console.error(`FAILED - ${name}\n`, error)
    }
  }
  if (failed) throw new Error(`${failed} password tests failed`)
  console.log(`Password QA passed: ${tests.length} tests.`)
}

main()
  .catch((error) => { console.error(error.message); process.exitCode = 1 })
  .finally(async () => {
    Module._load = load
    await require('../electron/workbook-worker.cjs').stopWorkbookWorker()
    fs.rmSync(sandbox, { recursive: true, force: true })
  })
