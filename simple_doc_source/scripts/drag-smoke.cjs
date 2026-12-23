'use strict'

// Drags the document out of the real app by its name, and files into it, with real mouse
// input and the system's own drag and drop (X11), against a second window that stands in for
// another program. The app's main process stands still while the system drags, so the test
// runs outside of it and talks to the windows through the DevTools protocol.
// Linux only, after npm run build:web (ELECTRON_BIN: another Electron; QA_SHOTS: a folder for pictures):
//   xvfb-run -a -s "-screen 0 1800x900x24" node scripts/drag-smoke.cjs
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
  const { app, BrowserWindow, ipcMain } = require('electron')
  const directory = process.env.DRAG_TEST_DIRECTORY
  app.setAppPath(root)
  app.setPath('userData', path.join(directory, `profile-${process.env.DRAG_TEST_FILE || 'start'}`))
  if (process.env.DRAG_TEST_FILE) process.argv.push(path.join(directory, process.env.DRAG_TEST_FILE))
  require('../electron/main.cjs')
  app.whenReady().then(async () => {
    while (!BrowserWindow.getAllWindows()[0]) await new Promise((resolve) => setTimeout(resolve, 20))
    const { webContents } = BrowserWindow.getAllWindows()[0]
    // The test connects once both windows show a page: Electron reports an error in a window
    // that the DevTools protocol reaches while its page is still starting.
    if (webContents.isLoading()) await new Promise((resolve) => webContents.once('did-finish-load', resolve))
    BrowserWindow.getAllWindows()[0].setBounds({ x: 0, y: 0, width: 1240, height: 860 })
    const program = new BrowserWindow({ x: 1290, y: 0, width: 480, height: 860, frame: false, webPreferences: { nodeIntegration: true, contextIsolation: false } })
    ipcMain.on('program-drag', (event, files) => event.sender.startDrag({ file: files[0], files, icon: path.join(root, 'public', 'brand-icon.png') }))
    await program.loadFile(path.join(directory, 'program.html'))
  })
}

/** A window of the app, through the DevTools protocol. */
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

async function docx(text) {
  const JSZip = require('jszip')
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${Array.from({ length: 6 }, (_, index) => `<w:p><w:r><w:t>${text} ${index + 1}</w:t></w:r></w:p>`).join('')}</w:body></w:document>`)
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function runTest() {
  const { PDFDocument } = require('pdf-lib')
  const { encryptPackage } = require('../electron/docx-password.cjs')
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-doc-drag-test-'))
  const at = (name) => path.join(directory, name)
  const temp = at('temp')
  fs.mkdirSync(temp)
  const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms))
  const failures = []
  let count = 0
  const check = (value, label) => { console.log(`${value ? 'ok  ' : 'FAIL'} ${label}`); count += 1; if (!value) failures.push(label) }

  const report = await docx('Report line')
  fs.writeFileSync(at('report.docx'), report)
  fs.writeFileSync(at('other.docx'), await docx('Other line'))
  fs.writeFileSync(at('locked.docx'), encryptPackage(report, 'open'))
  fs.writeFileSync(at('data.bin'), 'not a document')
  fs.copyFileSync(path.join(root, 'public', 'brand-icon.png'), at('picture.png'))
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

  const mouse = spawn('python3', ['-I', path.join(__dirname, 'xtest-mouse.py')], { stdio: ['pipe', 'pipe', 'inherit'] })
  const answers = readline.createInterface({ input: mouse.stdout })[Symbol.asyncIterator]()
  const send = async (line) => { mouse.stdin.write(`${line}\n`); await answers.next() }
  let pointer = { x: 5, y: 500 }
  const glide = async (to, steps = 14) => {
    const from = pointer
    for (let k = 1; k <= steps; k += 1) {
      await send(`move ${Math.round(from.x + ((to.x - from.x) * k) / steps)} ${Math.round(from.y + ((to.y - from.y) * k) / steps)}`)
      await pause(16)
    }
    pointer = to
  }
  const drag = async (from, ...stops) => {
    await glide(from); await pause(60); await send('down'); await pause(60)
    for (const stop of stops) await (stop.wait ? pause(stop.wait) : glide(stop))
    await pause(250); await send('up'); await pause(300)
  }

  const errors = []
  const apps = []
  /** Starts the app with a file (or on its start page) and gives its window and the other program's. */
  const launch = async (name = '') => {
    const port = 9300 + ((process.pid + apps.length) % 600)
    const env = { ...process.env, DRAG_TEST_DIRECTORY: directory, DRAG_TEST_FILE: name, TMPDIR: temp, XDG_SESSION_TYPE: 'x11' }
    delete env.WAYLAND_DISPLAY
    delete env.ELECTRON_RUN_AS_NODE
    const app = spawn(process.env.ELECTRON_BIN || path.join(root, 'node_modules', 'electron', 'dist', 'electron'), ['--no-sandbox', '--ozone-platform=x11', `--remote-debugging-port=${port}`, __filename], { env, stdio: ['ignore', 'ignore', 'inherit'] })
    apps.push(app)
    const closed = new Promise((resolve) => app.once('exit', resolve))
    const pages = () => fetch(`http://127.0.0.1:${port}/json/list`).then((answer) => answer.json(), () => []).then((all) => all.filter((target) => target.type === 'page'))
    let targets = []
    for (let k = 0; k < 200 && targets.length < 2; k += 1) { await pause(100); targets = (await pages()).filter((target) => target.url.endsWith('.html')) }
    const window = await connect(targets.find((target) => !target.url.endsWith('program.html')), ({ method, params }) => {
      if (method === 'Runtime.exceptionThrown') errors.push(params.exceptionDetails.exception?.description || params.exceptionDetails.text)
      if (method === 'Runtime.consoleAPICalled' && params.type === 'error') errors.push(params.args.map((arg) => arg.value || arg.description).join(' '))
    })
    const program = await connect(targets.find((target) => target.url.endsWith('program.html')))
    const { js } = window
    const toast = () => js(`document.querySelector('#toast').textContent`)
    const until = async (code, label) => {
      const deadline = Date.now() + 20_000
      while (!(await js(code))) {
        if (Date.now() > deadline) throw new Error(`Timed out: ${label}; toast: ${await toast()}`)
        await pause(40)
      }
    }
    let taken = 0
    return {
      quit: async () => { app.kill('SIGTERM'); await Promise.race([closed, pause(8000)]) },
      program, js, toast, until, call: window.call,
      shown: (title) => until(`document.querySelector('#editor.is-active') && document.querySelector('#loading-overlay')?.hidden && document.querySelector('#document-title').textContent === ${JSON.stringify(title)}`, title),
      stage: () => until(`document.querySelector('#loading-overlay')?.hidden && !document.querySelector('#welcome').hidden`, 'the start page'),
      /** How many windows show a document (the other program is not one). */
      windows: async () => (await pages()).length - 1,
      titles: async () => (await pages()).map((target) => target.title),
      name: () => js(`(() => { const r = document.querySelector('#document-title').getBoundingClientRect(); return { x: Math.round(r.left + r.width / 2), y: Math.round(r.top + r.height / 2) } })()`),
      tip: () => js(`document.querySelector('#document-title').title.split('\\n')[1]`),
      carry: (...files) => program.js(`window.carried = ${JSON.stringify(files.map(at))}; document.title`),
      drops: async () => (await program.js('window.got')).length,
      next: async () => {
        for (let k = 0; k < 60 && (await program.js('window.got')).length <= taken; k += 1) await pause(50)
        const drops = await program.js('window.got')
        const files = drops.length === taken + 1 ? drops[taken] : []
        taken = drops.length
        return { count: files.length, name: path.basename(files[0] ?? ''), bytes: files[0] ? fs.readFileSync(files[0]) : Buffer.alloc(0) }
      },
      clear: () => js(`document.querySelector('#toast').textContent = ''`),
      said: (pattern) => until(`${pattern}.test(document.querySelector('#toast').textContent)`, String(pattern)),
      shot: async (name) => { if (process.env.QA_SHOTS) fs.writeFileSync(path.join(process.env.QA_SHOTS, `${name}.png`), Buffer.from((await window.call('Page.captureScreenshot', { format: 'png' })).data, 'base64')) },
    }
  }

  const outside = { x: 1500, y: 300 }
  const start = { x: 1500, y: 600 }
  const page = { x: 620, y: 420 }
  const model = 'window.__cw.handle.getDocument()'
  const pictures = `JSON.stringify(${model}).split('"kind":"image"').length - 1`
  try {
    // ---- Out ----
    const doc = await launch('report.docx')
    await doc.shown('report')
    await pause(700)
    check(/Drag out of the window for a PDF copy/.test(await doc.tip()), `the tooltip says what the name does (${await doc.tip()})`)
    // (The very first drag of the system takes longer to reach the other program.)
    await drag(await doc.name(), outside, { wait: 600 })
    let file = await doc.next()
    const pagesOf = async (bytes) => (bytes.length ? (await PDFDocument.load(bytes)).getPageCount() : 0)
    check(file.count === 1 && file.name === 'report.pdf' && await pagesOf(file.bytes) === 1, `the document leaves as a PDF (${file.name}, ${file.bytes.length} bytes)`)
    const before = file.bytes

    await doc.js(`(() => { const h = window.__cw.handle, b = h.getDocument().blocks[0]; h.setSelection({ anchor: { blockId: b.id, offset: 0 }, focus: { blockId: b.id, offset: 0 } }); h.focus() })()`)
    await doc.call('Input.insertText', { text: 'Edited: ' })
    await pause(300)
    await drag(await doc.name(), { x: 500, y: 300 }, outside)
    file = await doc.next()
    check(file.name === 'report.pdf' && !file.bytes.equals(before), 'after an edit the PDF has the edit')
    check(fs.readFileSync(at('report.docx')).equals(report) && await doc.js(`document.querySelector('#save-state').textContent`) === 'Unsaved', 'the file on disk and the unsaved state stay as they were')
    await doc.call('Input.insertText', { text: 'and more ' })
    await pause(200)
    check((await doc.js(`${model}.blocks[0].runs.map((run) => run.text).join('')`)).startsWith('Edited: and more Report'), 'the caret is still in the document')

    await drag(await doc.name(), outside, { x: 900, y: 400 }, { x: 300, y: 500 }, { wait: 200 })
    await pause(600)
    check(await doc.drops() === 2 && await doc.windows() === 1 && await doc.js(`document.querySelector('#drop-overlay').hidden`), 'dropped back on its own window nothing happens')
    await drag(await doc.name(), { x: 500, y: 300 })
    await glide(await doc.name()); await send('down'); await glide({ x: 400, y: 200 })
    await doc.call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 })
    await glide(outside); await send('up'); await pause(300)
    check(await doc.drops() === 2 && await doc.js('!document.body.dataset.draggingOut'), 'let go inside the window, or stopped with Escape, nothing leaves')

    // ---- Into an open document ----
    await doc.carry('picture.png')
    await glide(start); await send('down'); await pause(60); await glide({ x: 1470, y: 580 }); await pause(150); await glide(page); await pause(200)
    await send('up')
    await doc.until(`${pictures} === 1`, 'the picture')
    check(await doc.windows() === 1, 'a picture dropped on the page is inserted there')
    await doc.clear(); await doc.carry('data.bin')
    await drag(start, { x: 1470, y: 580 }, page, { wait: 200 })
    await doc.said(/can’t open “data\.bin”/)
    check(true, `a file Simple cannot read is refused in words (${await doc.toast()})`)
    await doc.carry('other.docx')
    await glide(start); await send('down'); await pause(60); await glide({ x: 1470, y: 580 }); await pause(150); await glide(page); await pause(200)
    check(await doc.js(`!document.querySelector('#drop-overlay').hidden && document.querySelector('#drop-overlay-title').textContent`) === 'Open in Simple', 'over an open document the window says that a document opens')
    await doc.shot('drop')
    await send('up')
    for (let k = 0; k < 100 && !(await doc.titles()).some((title) => title.startsWith('other')); k += 1) await pause(100)
    check(await doc.windows() === 2 && await doc.js(`document.querySelector('#document-title').textContent`) === 'report', `a document opens in a window of its own (${await doc.titles()})`)
    const left = () => fs.readdirSync(temp).filter((name) => name.startsWith('simple-doc-drag-'))
    const during = left().length
    // With nothing unsaved the app quits without a question.
    await doc.clear(); await doc.js(`document.querySelector('#save-button').click()`); await doc.said(/Saved/)
    await doc.quit()
    check(during === 1 && left().length === 0, `the PDF copies are removed when the app quits (${during} folder, then ${left().length})`)

    // ---- A protected document stays inside ----
    const locked = await launch('locked.docx')
    await locked.until(`Boolean(document.querySelector('.form-dialog input'))`, 'the password question')
    await pause(300)
    await locked.call('Input.insertText', { text: 'open' })
    await locked.call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13, text: '\r' })
    await locked.shown('locked')
    await pause(500)
    await drag(await locked.name(), outside)
    await pause(500)
    check(await locked.drops() === 0 && /Protected with a password/.test(await locked.tip()) && !left().length, `a protected document is not dragged out (${await locked.tip()})`)
    await locked.quit()

    // ---- On the start page ----
    const home = await launch()
    await home.stage()
    await pause(700)
    await home.clear(); await home.carry('report.docx', 'other.docx', 'picture.png')
    await drag(start, { x: 1470, y: 580 }, page, { wait: 200 })
    await home.shown('report')
    for (let k = 0; k < 100 && !(await home.titles()).some((title) => title.startsWith('other')); k += 1) await pause(100)
    await home.said(/2 of 3 dropped files opened/)
    check(await home.windows() === 2, `several documents dropped on the start page all open (${await home.toast()})`)
    await home.quit()
    fs.rmSync(at('profile-start'), { recursive: true, force: true })
    const fresh = await launch()
    await fresh.stage()
    await pause(700)
    await fresh.carry('picture.png')
    await drag(start, { x: 1470, y: 580 }, page, { wait: 200 })
    await fresh.shown('Untitled document')
    await fresh.until(`${pictures} === 1`, 'the picture')
    check(true, 'a picture dropped on the start page starts a document with it')
    await fresh.shot('start-picture')

    check(errors.length === 0, `no errors in the windows (${errors.join(' | ').slice(0, 400)})`)
  } catch (error) {
    failures.push(String(error?.stack || error))
  }
  await send('up').catch(() => {})
  mouse.kill()
  for (const app of apps) app.kill()
  await pause(500)
  for (const app of apps) if (app.exitCode === null && app.signalCode === null) app.kill('SIGKILL')
  console.log(failures.length ? `\n${failures.length} failed:\n${failures.join('\n')}` : `\n${count} checks passed`)
  fs.rmSync(directory, { recursive: true, force: true })
  process.exit(failures.length ? 1 : 0)
}
