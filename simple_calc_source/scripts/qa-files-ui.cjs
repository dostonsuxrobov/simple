'use strict'

// Files in and out of the real app: passwords (asked, wrong, canceled, set, removed, recovered
// after a crash), dropping every format on the start page and on an open workbook, and dragging
// the workbook's name out as a PDF. Real mouse input and the system's own drag and drop (X11),
// against a second window that stands in for another program. The app's main process stands
// still while the system drags, so the test runs outside of it, through the DevTools protocol.
// Linux only, after npm run build:web:
//   xvfb-run -a -s "-screen 0 1800x900x24" node scripts/qa-files-ui.cjs      (QA_SHOTS=folder keeps pictures)
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const readline = require('node:readline')
const { spawn } = require('node:child_process')

const root = path.resolve(__dirname, '..')
if (process.versions.electron && process.type === 'browser') runApp()
else runTest()

/** The app under test, with the other program's window beside it. */
function runApp() {
  const { app, BrowserWindow, dialog, ipcMain } = require('electron')
  const directory = process.env.FILES_TEST_DIRECTORY
  app.setAppPath(root)
  app.setPath('userData', path.join(directory, process.env.FILES_TEST_PROFILE))
  if (process.env.FILES_TEST_OPEN) process.argv.push(process.env.FILES_TEST_OPEN)
  // The answer of the system's file dialogs.
  const chosen = () => fs.readFileSync(path.join(directory, 'chosen.txt'), 'utf8')
  dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [chosen()] })
  dialog.showSaveDialog = async () => ({ canceled: false, filePath: chosen() })
  require('../electron/main.cjs')
  app.whenReady().then(async () => {
    while (!BrowserWindow.getAllWindows()[0]) await new Promise((resolve) => setTimeout(resolve, 20))
    BrowserWindow.getAllWindows()[0].setBounds({ x: 0, y: 0, width: 1240, height: 860 })
    const program = new BrowserWindow({ x: 1290, y: 0, width: 480, height: 860, frame: false, webPreferences: { nodeIntegration: true, contextIsolation: false } })
    ipcMain.on('program-drag', (event, files) => event.sender.startDrag({ file: files[0], files, icon: path.join(root, 'public', 'brand-icon.png') }))
    await program.loadFile(path.join(directory, 'program.html'))
  })
}

async function connect(target, onEvent) {
  const socket = new WebSocket(target.webSocketDebuggerUrl)
  await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject })
  const waiting = new Map()
  let last = 0
  socket.onmessage = ({ data }) => {
    const message = JSON.parse(data)
    if (!message.id) return onEvent?.(message)
    const { resolve, reject } = waiting.get(message.id)
    waiting.delete(message.id)
    if (message.error) reject(new Error(message.error.message))
    else resolve(message.result)
  }
  const call = (method, params = {}) => new Promise((resolve, reject) => { waiting.set(++last, { resolve, reject }); socket.send(JSON.stringify({ id: last, method, params })) })
  await call('Runtime.enable')
  return {
    call,
    js: async (expression) => {
      const { result, exceptionDetails } = await call('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true })
      if (exceptionDetails) throw new Error(`${exceptionDetails.exception?.description || exceptionDetails.text} in ${expression.slice(0, 120)}`)
      return result.value
    },
  }
}

async function runTest() {
  const XLSX = require('xlsx')
  const { electronBinary } = require('./electron-binary.cjs')
  const { encryptXls } = require('./lib/encrypted-xls.cjs')
  const { encryptWorkbook, decryptWorkbook, isEncrypted } = require('../electron/workbook-password.cjs')
  const { hashPassword } = require('../electron/protection.cjs')
  const { serializeWorkbook, workbookPayloadFromBytes } = require('../electron/workbooks.cjs')
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-calc-files-'))
  const temporary = path.join(directory, 'tmp')
  fs.mkdirSync(temporary)
  const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms))
  const failures = []
  let passed = 0
  const check = (value, label) => { console.log(`${value ? 'ok  ' : 'FAIL'} ${label}`); if (value) passed += 1; else failures.push(label) }

  const mouse = spawn('python3', ['-I', path.join(__dirname, 'lib', 'xtest-mouse.py')], { stdio: ['pipe', 'pipe', 'inherit'] })
  const answers = readline.createInterface({ input: mouse.stdout })[Symbol.asyncIterator]()
  const send = async (line) => { mouse.stdin.write(`${line}\n`); await answers.next() }
  let pointer = { x: 5, y: 5 }
  const glide = async (to, steps = 14) => {
    const from = pointer
    for (let k = 1; k <= steps; k += 1) {
      await send(`move ${Math.round(from.x + ((to.x - from.x) * k) / steps)} ${Math.round(from.y + ((to.y - from.y) * k) / steps)}`)
      await pause(16)
    }
    pointer = to
  }
  const drag = async (from, ...stops) => {
    await glide(from)
    await pause(60)
    await send('down')
    await pause(60)
    for (const stop of stops) {
      if (stop.wait) await pause(stop.wait)
      else await glide(stop)
    }
    await pause(250)
    await send('up')
    await pause(250)
  }

  // ---- Files ----
  const PASSWORD = 'pässwörd ключ'
  const at = (name) => path.join(directory, name)
  const book = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['Item', 'Cost'], ['Paper', 12]]), 'Costs')
  const bytesOf = (bookType) => XLSX.write(book, { type: 'buffer', bookType })
  const formats = { xlsx: 'xlsx', xlsm: 'xlsm', xlsb: 'xlsb', xls: 'biff8', ods: 'ods', fods: 'fods', csv: 'csv', tsv: 'csv', txt: 'txt', html: 'html', slk: 'sylk', dif: 'dif', dbf: 'dbf', xml: 'xlml' }
  for (const [extension, type] of Object.entries(formats)) fs.writeFileSync(at(`File.${extension}`), bytesOf(type))
  const locked = at('Locked.xlsx')
  fs.writeFileSync(locked, encryptWorkbook(bytesOf('xlsx'), PASSWORD))
  fs.writeFileSync(at('Old locked.xls'), encryptXls(bytesOf('biff8'), PASSWORD, 'cryptoapi'))
  // A new LibreOffice's encryption, the slowest to open.
  const sealed = await require('../../simple_doc_source/tests/odf-fixtures.cjs').encryptOdf(bytesOf('ods'), PASSWORD, 'package')
  fs.writeFileSync(at('Sealed.ods'), sealed)
  const guarded = at('Guarded.xlsx')
  const hashes = ['sheet', 'structure', 'modify'].map(hashPassword)
  fs.writeFileSync(guarded, await serializeWorkbook({
    version: 1, name: 'Guarded.xlsx', activeSheetId: 's1',
    sheets: ['Costs', 'Notes'].map((name, index) => ({ id: `s${index + 1}`, name, state: 'visible', rowCount: 10, colCount: 5, cells: { A1: { value: 1 } }, merges: [], colWidths: {}, rowHeights: {}, ...(index ? {} : { sheetProtection: { sheet: true, ...hashes[0] } }) })),
    metadata: { workbookProtection: { lockStructure: '1', ...Object.fromEntries(Object.entries(hashes[1]).map(([name, value]) => [`workbook${name[0].toUpperCase()}${name.slice(1)}`, String(value)])) }, fileSharing: { userName: 'Ann', ...hashes[2] } },
  }, 'xlsx'))
  fs.mkdirSync(at('A folder'))
  fs.writeFileSync(at('photo.png'), fs.readFileSync(path.join(root, 'public', 'brand-icon.png')))
  const large = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(large, XLSX.utils.aoa_to_sheet(Array.from({ length: 9000 }, (_, row) => [`Row ${row}`, row, row * 2, row * 3, 'text', 'more text'])), 'Large')
  fs.writeFileSync(at('Large.xlsx'), XLSX.write(large, { type: 'buffer', bookType: 'xlsx' }))
  fs.writeFileSync(at('program.html'), `<title>Other program</title><body style="margin:0;height:100vh;background:#ddd"><script>
    const { ipcRenderer, webUtils } = require('electron')
    window.got = []
    window.carried = []
    addEventListener('dragover', (e) => { e.preventDefault(); e.dataTransfer.dropEffect = 'copy' })
    addEventListener('drop', (e) => { e.preventDefault(); window.got.push([...e.dataTransfer.files].map((f) => webUtils.getPathForFile(f))) })
    let armed = false
    addEventListener('mousedown', () => { armed = true })
    addEventListener('mousemove', (e) => { if (armed && e.buttons) { armed = false; ipcRenderer.send('program-drag', window.carried) } })
  </script></body>`)

  const electrons = []
  const errors = []
  const launch = async (profile, open = '') => {
    const port = 9900 + ((process.pid + electrons.length) % 80)
    const env = { ...process.env, FILES_TEST_DIRECTORY: directory, FILES_TEST_PROFILE: profile, FILES_TEST_OPEN: open, XDG_SESSION_TYPE: 'x11', TMPDIR: temporary, SIMPLE_FORCE_NO_OFFICE: '1' }
    for (const name of ['WAYLAND_DISPLAY', 'ELECTRON_RUN_AS_NODE', 'VITE_DEV_SERVER_URL', 'SIMPLE_RECOVERY_DIR']) delete env[name]
    const child = spawn(electronBinary(), ['--no-sandbox', '--ozone-platform=x11', `--remote-debugging-port=${port}`, __filename], { env, stdio: ['ignore', 'ignore', process.env.QA_LOG ? 'inherit' : 'ignore'] })
    electrons.push(child)
    const pages = () => fetch(`http://127.0.0.1:${port}/json/list`).then((answer) => answer.json(), () => []).then((all) => all.filter((target) => target.type === 'page'))
    let targets = []
    // Attaching to a window's first, blank page makes Electron's own preload code fail.
    for (let k = 0; k < 200 && targets.length < 2; k += 1) { await pause(100); targets = (await pages()).filter((target) => ['simple', 'Other program'].includes(target.title)) }
    const app = await connect(targets.find((target) => !target.url.endsWith('program.html')), ({ method, params }) => {
      if (method === 'Runtime.exceptionThrown') errors.push(params.exceptionDetails.exception?.description || params.exceptionDetails.text)
      if (method === 'Runtime.consoleAPICalled' && params.type === 'error') errors.push(params.args.map((arg) => arg.value || arg.description).join(' '))
    })
    const program = await connect(targets.find((target) => target.url.endsWith('program.html')))
    const until = async (code, label, timeout = 20_000) => {
      const deadline = Date.now() + timeout
      let value
      while (!(value = await app.js(`((found) => (found instanceof Element ? true : found))(${code})`))) {
        if (Date.now() > deadline) throw new Error(`Timed out: ${label}; page says: ${await app.js("document.body.innerText.slice(0, 300) + ' | ' + [...document.querySelectorAll('.toast, [role=dialog], [role=alertdialog]')].map((e) => e.textContent).join(' | ')")}`)
        await pause(40)
      }
      return value
    }
    const press = async (selector, text) => {
      const point = await until(`(() => { const item = [...document.querySelectorAll(${JSON.stringify(selector)})].find((e) => !${JSON.stringify(text || '')} || e.textContent.trim().startsWith(${JSON.stringify(text || '')})); if (!item || item.disabled) return null; const r = item.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 } })()`, `${selector} ${text || ''}`)
      for (const type of ['mouseMoved', 'mousePressed', 'mouseReleased']) await app.call('Input.dispatchMouseEvent', { type, ...point, button: type === 'mouseMoved' ? 'none' : 'left', clickCount: 1 })
      await pause(80)
    }
    const key = async (name, code, keyCode) => { for (const type of ['keyDown', 'keyUp']) await app.call('Input.dispatchKeyEvent', { type, key: name, code, windowsVirtualKeyCode: keyCode, ...(name === 'Enter' && type === 'keyDown' ? { text: '\r' } : {}) }) }
    const type = (text) => app.call('Input.insertText', { text })
    const got = () => program.js('window.got')
    return {
      ...app, child, pages, until, press, key, type,
      title: () => app.js(`document.querySelector('.document-title')?.textContent || ''`),
      dialog: () => app.js(`[...document.querySelectorAll('[role=dialog], [role=alertdialog]')].map((e) => e.textContent).join(' | ')`),
      box: (selector) => app.js(`(() => { const r = document.querySelector(${JSON.stringify(selector)}).getBoundingClientRect(); return { x: Math.round(r.left + r.width / 2), y: Math.round(r.top + r.height / 2) } })()`),
      shot: async (name) => { if (process.env.QA_SHOTS) fs.writeFileSync(path.join(process.env.QA_SHOTS, `${name}.png`), Buffer.from((await app.call('Page.captureScreenshot', { format: 'png' })).data, 'base64')) },
      enterPassword: async (password) => {
        await until(`document.activeElement?.type === 'password'`, 'the password field')
        await app.js('document.activeElement.select()')
        await type(password)
        await key('Enter', 'Enter', 13)
      },
      carry: (...names) => program.js(`window.carried = ${JSON.stringify(names.map(at))}; true`),
      dropOn: async (point = { x: 620, y: 560 }) => drag({ x: 1500, y: 600 }, { x: 1470, y: 580 }, point, { wait: 150 }),
      taken: async (count) => {
        for (let k = 0; k < 60 && (await got()).length < count; k += 1) await pause(50)
        return (await got())[count - 1] || []
      },
      count: async () => (await got()).length,
    }
  }

  let current = null
  try {
    // ---- Command line, wrong and right password ----
    let app = current = await launch('one', locked)
    await app.until(`document.querySelector('.workbook-password-dialog')`, 'the password dialog')
    check((await app.dialog()).includes('“Locked.xlsx” is password-protected'), 'a protected file given on the command line asks for its password by name')
    await app.enterPassword('wrong')
    await app.until(`document.querySelector('.workbook-password-dialog .dt-error')`, 'the wrong password message')
    check(/not correct/.test(await app.dialog()), 'a wrong password is said, and the dialog stays')
    await app.shot('password-wrong')
    await app.enterPassword(PASSWORD)
    await app.until(`document.querySelector('[data-status-password]')`, 'the workbook')
    check(await app.title() === 'Locked.xlsx', 'the right password opens it')
    await app.shot('password-open')

    // ---- Out ----
    const outside = { x: 1500, y: 400 }
    const name = await app.box('.document-title')
    check(/save it as a PDF\. The PDF has no password\./.test(await app.js(`document.querySelector('.document-title').title`)), 'the name says that it can be dragged out, and that the PDF has no password')
    await drag(name, { x: 700, y: 300 }, { wait: 1500 }, outside)
    let files = await app.taken(1)
    check(files.length === 1 && path.basename(files[0]) === 'Locked.pdf' && fs.readFileSync(files[0]).subarray(0, 5).toString() === '%PDF-', `the name dragged out gives a PDF (${files.map((file) => path.basename(file))})`)
    if (process.env.QA_SHOTS) fs.copyFileSync(files[0], path.join(process.env.QA_SHOTS, 'dragged.pdf'))
    await drag(name, { x: 700, y: 300 }, { wait: 300 }, outside, { x: 900, y: 500 }, { x: 640, y: 560 }, { wait: 200 })
    await pause(700)
    check(await app.count() === 1 && await app.title() === 'Locked.xlsx' && !(await app.dialog()), 'dropped back on its own window it opens nothing')
    const before = fs.readdirSync(temporary, { recursive: true }).filter((file) => file.endsWith('.pdf')).length
    await drag(name, { x: 700, y: 300 }, { wait: 300 })
    check(!(await app.js(`Boolean(document.querySelector('.workbook-drag-ghost') || document.body.dataset.draggingWorkbook)`)) && fs.readdirSync(temporary, { recursive: true }).filter((file) => file.endsWith('.pdf')).length === before, 'released inside the window nothing happens, and no file is written')
    await glide(name); await send('down'); await glide({ x: 700, y: 300 })
    check(/Drop outside/.test(await app.js(`document.querySelector('.workbook-drag-ghost')?.textContent || ''`)), 'a label follows the pointer')
    await app.shot('drag-label')
    await app.key('Escape', 'Escape', 27); await pause(60)
    check(!(await app.js(`Boolean(document.querySelector('.workbook-drag-ghost'))`)), 'Escape gives up the drag')
    await glide({ x: 640, y: 400 }, 5)
    await send('up')
    check(await app.js(`document.querySelector('.name-box').value`) === 'A1', 'none of this selects cells')

    // ---- Remove and set the password ----
    const tools = async (label) => {
      await app.js(`(() => { const tools = document.querySelector('.tools-toggle'); if (tools?.getAttribute('aria-pressed') !== 'true') tools?.click() })()`)
      await app.press('[data-menu-trigger="tools"]')
      await app.press('[data-menu-action="tools-password"]', label)
    }
    await tools('Workbook password…')
    await app.shot('password-change')
    await app.press('.protect-workbook-dialog button', 'Remove password')
    await app.until(`/anyone who has it can open it/.test([...document.querySelectorAll('[role=dialog], [role=alertdialog]')].map((e) => e.textContent).join())`, 'the question')
    check(isEncrypted(fs.readFileSync(locked)), 'removing it asks first')
    await app.key('Enter', 'Enter', 13)
    await app.until(`!document.querySelector('[data-status-password]')`, 'the removal')
    check(!isEncrypted(fs.readFileSync(locked)), 'the file opens without a password now')
    await tools('Protect with password…')
    check(/cannot be recovered/.test(await app.dialog()), 'the dialog warns that a forgotten password cannot be recovered')
    await app.shot('password-set')
    await app.until(`document.activeElement?.type === 'password'`, 'the field')
    await app.type('new one'); await app.key('Enter', 'Enter', 13)
    check(/do not match/.test(await app.dialog()), 'the password is entered twice')
    await app.js(`document.querySelector('[aria-label="Confirm password"]').focus(); true`)
    await app.type('new one'); await app.key('Enter', 'Enter', 13)
    await app.until(`document.querySelector('[data-status-password]')`, 'the protection')
    check((await decryptWorkbook(fs.readFileSync(locked), 'new one')).bytes.length > 0, 'the file is encrypted with the new password')
    check(/opens only with the password/.test(await app.js(`document.querySelector('.toast')?.textContent || ''`)), 'and the message says so')

    // ---- Export: the copy has no password ----
    await app.js(`window.dispatchEvent(new KeyboardEvent('keydown', { key: 'e', ctrlKey: true, shiftKey: true, bubbles: true })); true`)
    await app.until(`document.querySelector('[data-export-password]')`, 'the export note')
    check(/PDF copy will have no password/.test(await app.dialog()), 'the export dialog says that the PDF has no password')
    await app.shot('export-note')
    fs.writeFileSync(at('chosen.txt'), at('Exported.pdf'))
    await app.press('.export-card .primary-action')
    await app.until(`/This copy has no password/.test(document.querySelector('.toast')?.textContent || '')`, 'the export')
    check(fs.readFileSync(at('Exported.pdf')).subarray(0, 5).toString() === '%PDF-', 'and the PDF is made')

    // ---- In, on an open workbook ----
    const opens = async (file) => app.until(`document.querySelector('.document-title')?.textContent === ${JSON.stringify(file)} && !document.querySelector('.busy-overlay')`, `${file} to open`)
    for (const extension of Object.keys(formats)) {
      await app.carry(`File.${extension}`)
      await app.dropOn()
      await opens(`File.${extension}`)
      const paths = await app.js(`JSON.parse(localStorage.getItem(Object.keys(localStorage).find((key) => /recent/i.test(key))) || '[]').map((item) => item.path)`)
      check(paths[0] === at(`File.${extension}`), `a dropped .${extension} opens from its place on the disk`)
    }
    await app.carry('Old locked.xls')
    await app.dropOn()
    await app.until(`document.querySelector('.workbook-password-dialog')`, 'the password dialog')
    await app.key('Escape', 'Escape', 27)
    await app.until(`!document.querySelector('.workbook-password-dialog')`, 'the dialog to close')
    check(await app.title() === 'File.xml', 'canceling the password leaves the open workbook')
    fs.writeFileSync(at('chosen.txt'), at('Old locked.xls'))
    await app.js(`window.dispatchEvent(new KeyboardEvent('keydown', { key: 'o', ctrlKey: true, bubbles: true })); true`)
    await app.enterPassword(PASSWORD)
    await opens('Old locked.xls')
    check(true, 'the same file opens from the file dialog with its password')

    await app.js(`window.longest = 0; window.counting = true; { let last = performance.now(); const tick = () => { const now = performance.now(); window.longest = Math.max(window.longest, now - last); last = now; if (window.counting) setTimeout(tick, 10) }; tick() } true`)
    const shortcut = (letter) => app.js(`window.dispatchEvent(new KeyboardEvent('keydown', { key: '${letter}', ctrlKey: true, bubbles: true })); true`)
    fs.writeFileSync(at('chosen.txt'), at('Sealed.ods'))
    await shortcut('o')
    await app.enterPassword('wrong')
    await app.until(`document.querySelector('.workbook-password-dialog .dt-error')`, 'the wrong password message')
    await app.enterPassword(PASSWORD)
    await opens('Sealed.ods')
    check(await app.js(`Boolean(document.querySelector('[data-status-password]'))`), 'a protected .ods opens with its password')
    console.log(`     longest pause of the window: ${Math.round(await app.js('window.counting = false; window.longest'))} ms`)

    // ---- Protected sheet, workbook structure and password to modify ----
    const toast = (pattern, label) => app.until(`${pattern}.test(document.querySelector('.toast')?.textContent || '')`, label)
    const enter = async (digit) => {
      await app.js(`document.querySelector('.sheet-viewport').focus(); true`)
      await app.key('ArrowUp', 'ArrowUp', 38)
      await app.call('Input.dispatchKeyEvent', { type: 'keyDown', key: digit, text: digit })
      await app.call('Input.dispatchKeyEvent', { type: 'keyUp', key: digit })
      await app.key('Enter', 'Enter', 13)
    }
    const menuItem = async (id) => { await app.press('[data-menu-trigger="tools"]'); await app.press(`[data-menu-action="${id}"]`) }
    fs.writeFileSync(at('chosen.txt'), guarded)
    await shortcut('o')
    await opens('Guarded.xlsx')
    await enter('7')
    await toast('/on a protected sheet/', 'the message about the sheet')
    await app.press('[aria-label="Add sheet"]')
    await toast('/structure is protected/', 'the message about the structure')
    check(await app.js(`document.querySelectorAll('.sheet-tab').length`) === 2, 'a protected sheet and structure cannot be changed')
    await app.press('[data-menu-trigger="tools"]')
    await app.shot('protection-menu')
    await app.press('[data-menu-action="tools-unprotect"]')
    await app.enterPassword('structure')
    await app.until(`document.querySelector('.workbook-password-dialog .dt-error')`, 'the wrong password message')
    await app.shot('unprotect-sheet')
    await app.enterPassword('sheet')
    await toast('/Unprotected “Costs”/', 'the sheet to open')
    await enter('7')
    await menuItem('tools-unprotect-workbook')
    await app.enterPassword('structure')
    await toast('/Sheets can be added/', 'the structure to open')
    await app.press('[aria-label="Add sheet"]')
    await app.until(`document.querySelectorAll('.sheet-tab').length === 3`, 'the new sheet')
    check(true, 'each is removed with its own password')
    const original = fs.readFileSync(guarded)
    await shortcut('s')
    await app.until(`/Password to modify/.test(document.querySelector('.workbook-password-dialog')?.textContent || '')`, 'the password to modify')
    await app.shot('modify-password')
    await app.enterPassword('wrong')
    await app.until(`document.querySelector('.workbook-password-dialog .dt-error')`, 'the wrong password message')
    check(fs.readFileSync(guarded).equals(original), 'saving over a file with a password to modify asks for it')
    await app.enterPassword('modify')
    await toast('/Saved Guarded.xlsx/', 'the save')
    const changed = (await workbookPayloadFromBytes('Guarded.xlsx', fs.readFileSync(guarded))).workbook
    if (process.env.QA_LOG) console.log(JSON.stringify([changed.sheets.map((sheet) => [sheet.name, sheet.cells, sheet.sheetProtection?.sheet]), changed.metadata.workbookProtection]))
    check(changed.sheets.length === 3 && changed.sheets[0].cells.A1.value === 7 && !changed.sheets[0].sheetProtection?.sheet && !changed.metadata.workbookProtection && changed.metadata.fileSharing.hashValue === hashes[2].hashValue, 'the edits are saved, what was removed is gone and the password to modify stays')
    await menuItem('tools-modify-password')
    await app.enterPassword('modify')
    await toast('/removed when you save/', 'the removal')
    await shortcut('s')
    await toast('/Saved Guarded.xlsx/', 'the save')
    check(!(await workbookPayloadFromBytes('Guarded.xlsx', fs.readFileSync(guarded))).workbook.metadata.fileSharing, 'it is removed with its password and the next save')

    // Saving a copy needs no password.
    fs.writeFileSync(guarded, original)
    fs.writeFileSync(at('chosen.txt'), at('File.csv'))
    await shortcut('o'); await opens('File.csv')
    fs.writeFileSync(at('chosen.txt'), guarded)
    await shortcut('o'); await opens('Guarded.xlsx')
    await app.press('.sheet-tab', 'Notes')
    await enter('8')
    fs.writeFileSync(at('chosen.txt'), at('Guarded copy.xlsx'))
    await shortcut('s')
    await app.press('.workbook-password-dialog button', 'Save a copy')
    await opens('Guarded copy.xlsx')
    const copied = (await workbookPayloadFromBytes('Guarded copy.xlsx', fs.readFileSync(at('Guarded copy.xlsx')))).workbook
    check(copied.sheets[1].cells.A1.value === 8 && copied.sheets[0].sheetProtection.hashValue === hashes[0].hashValue && copied.metadata.workbookProtection.lockStructure === '1' && Boolean(copied.metadata.fileSharing) && fs.readFileSync(guarded).equals(original), 'a copy is saved without the password, keeps every protection, and the file is unchanged')

    await app.carry('photo.png')
    await app.dropOn()
    check(/“photo.png” cannot be opened here: it is not a spreadsheet/.test(await app.dialog()), 'a file that is no spreadsheet is named')
    await app.shot('refused')
    await app.key('Enter', 'Enter', 13)
    const windows = (await app.pages()).length
    await app.carry('File.csv', 'photo.png', 'A folder', 'File.ods', 'Locked.xlsx')
    await app.dropOn()
    await opens('File.csv')
    await app.until(`/Not everything was opened/.test([...document.querySelectorAll('[role=dialog], [role=alertdialog]')].map((e) => e.textContent).join())`, 'the summary')
    check(/“photo.png”, “A folder” cannot be opened here: they are not spreadsheets/.test(await app.dialog()), 'what could not be opened is named')
    await app.key('Enter', 'Enter', 13)
    for (let k = 0; k < 100 && (await app.pages()).length < windows + 2; k += 1) await pause(50)
    const extra = (await app.pages()).filter((page) => !page.url.endsWith('program.html'))
    check(extra.length === 3, `several files: the first opens here, the others in their own windows (${extra.length})`)
    let asking = false
    for (const page of extra) {
      const other = await connect(page)
      for (let k = 0; k < 40 && !asking; k += 1) { asking = await other.js(`Boolean(document.querySelector('.workbook-password-dialog'))`); if (!asking) await pause(50) }
    }
    check(asking, 'a protected file in another window asks there')
    app.child.kill('SIGKILL')
    await pause(400)

    // ---- Start page, a large workbook, recovery after a crash ----
    app = current = await launch('two')
    await app.until(`document.querySelector('.welcome')`, 'the start page')
    await pause(500)
    await app.carry('photo.png')
    await app.dropOn({ x: 620, y: 430 })
    check(/not a spreadsheet/.test(await app.dialog()), 'the start page also names a file it cannot open')
    await app.key('Enter', 'Enter', 13)
    await app.carry('Large.xlsx')
    await app.dropOn({ x: 620, y: 430 })
    await app.until(`document.querySelector('.document-title')?.textContent === 'Large.xlsx' && !document.querySelector('.busy-overlay')`, 'the large workbook')
    check(true, 'a file dropped on the start page opens')
    const largeName = await app.box('.document-title')
    await app.js(`window.longest = 0; { let last = performance.now(); const tick = () => { const now = performance.now(); window.longest = Math.max(window.longest, now - last); last = now; setTimeout(tick, 10) }; tick() } true`)
    await glide(largeName); await send('down'); await glide({ x: 1100, y: 200 }, 6); await glide(outside, 6)
    await app.until(`/Making a PDF/.test(document.querySelector('.workbook-drag-ghost')?.textContent || '')`, 'the label')
    await app.shot('drag-making')
    await send('up')
    await app.until(`/PDF is ready now/.test(document.querySelector('.toast')?.textContent || '')`, 'the PDF', 90_000)
    check(true, 'a large workbook: the label says that the PDF is being made, and a message when it is ready')
    console.log(`     longest pause of the window: ${Math.round(await app.js('window.longest'))} ms`)
    await drag(largeName, { x: 700, y: 300 }, outside)
    files = await app.taken(1)
    check(files.length === 1 && path.basename(files[0]) === 'Large.pdf', 'then it drags out at once')

    await app.carry('Locked.xlsx')
    await app.dropOn()
    await app.enterPassword('new one')
    await app.until(`document.querySelector('[data-status-password]')`, 'the protected workbook')
    await app.press('.grid-cell[data-cell-address="D4"]')
    await app.key('F2', 'F2', 113)
    await app.type('unsaved words'); await app.key('Enter', 'Enter', 13)
    const recovery = path.join(directory, 'two', 'recovery')
    for (let k = 0; k < 200 && !(fs.existsSync(recovery) && fs.readdirSync(recovery, { recursive: true }).some((file) => file.endsWith('protection.json.1'))); k += 1) await pause(100)
    await pause(300)
    app.child.kill('SIGKILL')
    await pause(500)
    const kept = fs.readdirSync(directory, { recursive: true, withFileTypes: true }).filter((entry) => entry.isFile() && /(?:^|\/)(?:two|tmp)(?:\/|$)/.test(path.relative(directory, entry.parentPath)) && !entry.name.endsWith('.pdf')).map((entry) => path.join(entry.parentPath, entry.name))
    check(kept.length > 10 && !kept.some((file) => { const bytes = fs.readFileSync(file); return bytes.includes('unsaved words') || bytes.includes('new one') }), `neither the cells nor the password are in the profile or the temporary folder (${kept.length} files)`)
    app = current = await launch('two')
    await app.until(`/Locked\\.xlsx/.test(document.querySelector('.welcome')?.textContent || '')`, 'the recovery offer')
    await app.press('.welcome button', 'Restore')
    await app.enterPassword('no')
    await app.until(`document.querySelector('.workbook-password-dialog .dt-error')`, 'the wrong password message')
    await app.enterPassword('new one')
    await app.until(`[...document.querySelectorAll('.grid-cell')].some((cell) => cell.textContent.includes('unsaved words'))`, 'the restored cells')
    check(await app.js(`Boolean(document.querySelector('[data-status-password]'))`), 'after a crash the unsaved edits come back with the password, still protected')
    await app.js(`window.dispatchEvent(new KeyboardEvent('keydown', { key: 's', ctrlKey: true, bubbles: true })); true`)
    await app.until(`/^Saved /.test(document.querySelector('.toast')?.textContent || '')`, 'the save')
    const saved = (await decryptWorkbook(fs.readFileSync(locked), 'new one')).bytes
    check(XLSX.utils.sheet_to_csv(XLSX.read(saved).Sheets.Costs).includes('unsaved words'), 'and are saved with it')
    app.child.kill()
    await new Promise((resolve) => { app.child.once('exit', resolve); setTimeout(resolve, 4000) })

    check(errors.length === 0, `no errors in the console (${errors.join(' | ').slice(0, 400)})`)
  } catch (error) {
    failures.push(String(error?.stack || error))
    if (current) await current.shot('failure').catch(() => {})
  }
  await send('up').catch(() => {})
  mouse.kill()
  for (const child of electrons) if (child.exitCode === null) child.kill('SIGKILL')
  await pause(300)
  console.log(failures.length ? `\n${failures.length} failed:\n${failures.join('\n')}` : `\n${passed} checks passed`)
  fs.rmSync(directory, { recursive: true, force: true })
  process.exit(failures.length ? 1 : 0)
}
