'use strict'

// Drags pages out of the real app and files into it with real mouse input and the system's own drag and drop
// (X11), against a second window that stands in for another program. The app's main process stands still while
// the system drags, so the test runs outside of it and talks to the windows through the DevTools protocol.
// Linux only, after npm run build:web:
//   xvfb-run -a -s "-screen 0 1800x900x24" node scripts/page-drag-smoke.cjs      (QA_SHOTS=folder keeps pictures)
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const readline = require('node:readline')
const { spawn } = require('node:child_process')
const { PDFDocument, StandardFonts } = require('pdf-lib')
const XLSX = require('xlsx')

const root = path.resolve(__dirname, '..')
if (process.versions.electron && process.type === 'browser') runApp()
else runTest()

/** The app under test, with the other program's window beside it. */
function runApp() {
  const { app, BrowserWindow, ipcMain } = require('electron')
  const directory = process.env.DRAG_TEST_DIRECTORY
  app.setAppPath(root)
  app.setPath('userData', path.join(directory, process.env.DRAG_TEST_PROFILE || 'profile'))
  if (!process.env.DRAG_TEST_HOME) process.argv.push(path.join(directory, 'report.pdf'))
  require('../electron/main.cjs')
  app.whenReady().then(async () => {
    while (!BrowserWindow.getAllWindows()[0]) await new Promise((resolve) => setTimeout(resolve, 20))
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

async function runTest() {
const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-pdf-drag-'))
const report = path.join(directory, 'report.pdf')
const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms))
const results = []
const failures = []
const check = (value, label) => { console.log(`${value ? 'ok  ' : 'FAIL'} ${label}`); results.push(label); if (!value) failures.push(label) }

const mouse = spawn('python3', ['-I', path.join(__dirname, 'xtest-mouse.py')], { stdio: ['pipe', 'pipe', 'inherit'] })
const answers = readline.createInterface({ input: mouse.stdout })[Symbol.asyncIterator]()
async function send(line) { mouse.stdin.write(`${line}\n`); await answers.next() }
let pointer = { x: 5, y: 5 }
async function glide(to, steps = 14) {
  const from = pointer
  for (let k = 1; k <= steps; k += 1) {
    await send(`move ${Math.round(from.x + ((to.x - from.x) * k) / steps)} ${Math.round(from.y + ((to.y - from.y) * k) / steps)}`)
    await pause(16)
  }
  pointer = to
}
async function drag(from, ...stops) {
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

async function makePdf(target, pages, label) {
  const pdf = await PDFDocument.create()
  const font = await pdf.embedFont(StandardFonts.Helvetica)
  for (let index = 1; index <= pages; index += 1) {
    const page = pdf.addPage([500, 640])
    page.drawText(`${label} ${index}`, { x: 60, y: 560, size: 28, font })
    page.drawText('Text to select in the first half of the page', { x: 60, y: 510, size: 14, font })
  }
  fs.writeFileSync(target, await pdf.save())
}

  let exitCode = 1
  const electrons = []
  let windowUnderTest
  try {
    await makePdf(report, 5, 'Report page')
    const other = path.join(directory, 'other.pdf')
    await makePdf(other, 2, 'Other page')
    const sheet = path.join(directory, 'Budget.xlsx')
    const book = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['Item', 'Cost'], ['Paper', 12]]), 'Costs')
    XLSX.writeFile(book, sheet)
    const notes = path.join(directory, 'folder')
    fs.mkdirSync(notes)
    fs.writeFileSync(path.join(notes, 'note 10.txt'), 'tenth note')
    fs.writeFileSync(path.join(notes, 'note 2.md'), '# second note')
    fs.writeFileSync(path.join(notes, 'settings.conf'), 'key = value')
    const odd = path.join(directory, 'program.bin')
    fs.writeFileSync(odd, Buffer.from([0, 1, 2, 3, 0, 255, 254, 0, 9, 0, 0, 7]))
    const picture = path.join(root, 'public', 'brand-icon.png')

    fs.writeFileSync(path.join(directory, 'program.html'), `<title>Other program</title><body style="margin:0;height:100vh;background:#ddd"><script>
      const { ipcRenderer, webUtils } = require('electron')
      window.got = []
      window.carried = []
      addEventListener('dragover', (e) => { e.preventDefault(); e.dataTransfer.dropEffect = 'copy' })
      addEventListener('drop', (e) => { e.preventDefault(); window.got.push([...e.dataTransfer.files].map((f) => webUtils.getPathForFile(f))) })
      let armed = false
      addEventListener('mousedown', () => { armed = true })
      addEventListener('mousemove', (e) => { if (armed && e.buttons) { armed = false; ipcRenderer.send('program-drag', window.carried) } })
    </script></body>`)
    const errors = []
    const launch = async (extra = {}) => {
      const port = 9300 + ((process.pid + electrons.length) % 600)
      const env = { ...process.env, DRAG_TEST_DIRECTORY: directory, XDG_SESSION_TYPE: 'x11', ...extra }
      delete env.WAYLAND_DISPLAY
      delete env.ELECTRON_RUN_AS_NODE
      electrons.push(spawn(path.join(root, 'node_modules', 'electron', 'dist', 'electron'), ['--no-sandbox', '--ozone-platform=x11', `--remote-debugging-port=${port}`, __filename], { env, stdio: ['ignore', 'inherit', 'inherit'] }))
      let targets = []
      for (let k = 0; k < 200 && targets.length < 2; k += 1) {
        await pause(100)
        targets = await fetch(`http://127.0.0.1:${port}/json/list`).then((answer) => answer.json(), () => []).then((all) => all.filter((target) => target.type === 'page'))
      }
      return {
        window: await connect(targets.find((target) => !target.url.endsWith('program.html')), ({ method, params }) => {
          if (method === 'Runtime.exceptionThrown') errors.push(params.exceptionDetails.exception?.description || params.exceptionDetails.text)
          if (method === 'Runtime.consoleAPICalled' && params.type === 'error') errors.push(params.args.map((arg) => arg.value || arg.description).join(' '))
        }),
        program: await connect(targets.find((target) => target.url.endsWith('program.html'))),
      }
    }
    const { window, program } = await launch()
    windowUnderTest = window
    const js = window.js
    const until = async (code, label, timeout = 20_000) => {
      const deadline = Date.now() + timeout
      let value
      while (!(value = await js(code))) {
        if (Date.now() > deadline) throw new Error(`Timed out: ${label}; toast: ${await js("document.querySelector('.toast')?.textContent")}`)
        await pause(40)
      }
      return value
    }

    const carry = (...files) => program.js(`window.carried = ${JSON.stringify(files)}; true`)
    const got = () => program.js('window.got')
    const taken = async (count) => {
      for (let k = 0; k < 60 && (await got()).length < count; k += 1) await pause(50)
      return (await got()).slice(count - 1)[0] || []
    }
    const pagesOf = async (file) => (await PDFDocument.load(fs.readFileSync(file))).getPageCount()
    const shot = async (name) => { if (process.env.QA_SHOTS) fs.writeFileSync(path.join(process.env.QA_SHOTS, `${name}.png`), Buffer.from((await window.call('Page.captureScreenshot', { format: 'png' })).data, 'base64')) }

    await until(`document.querySelectorAll('.continuous-page-slot').length === 5 && document.querySelector('.continuous-page-slot[data-page-index="0"] [data-text-item]') !== null`, 'the document')
    if (!(await js(`document.querySelector('.thumbnails') !== null`))) { await js(`window.dispatchEvent(new KeyboardEvent('keydown', { key: 'F4', bubbles: true }))`) }
    await until(`document.querySelectorAll('.thumbnail-item canvas').length >= 2`, 'thumbnails')
    await pause(700)
    const box = (selector, fx = 0.5, fy = 0.5) => js(`(() => { const r = document.querySelector(${JSON.stringify(selector)}).getBoundingClientRect(); return { x: Math.round(r.left + r.width * ${fx}), y: Math.round(r.top + r.height * ${fy}) } })()`)
    const thumb = (index, fy) => box(`.thumbnail-item[data-page-index="${index}"]`, 0.5, fy)
    const count = () => js(`document.querySelectorAll('.continuous-page-slot').length`)
    const settled = (pages) => until(`document.querySelectorAll('.continuous-page-slot').length === ${pages} && !document.querySelector('.busy-overlay') && !document.querySelector('.document-update-guard') && !document.querySelector('.document-refreshing')`, `${pages} pages`)
    const toast = () => js(`document.querySelector('.toast')?.textContent || ''`)
    const textOf = async (index) => { return until(`(document.querySelector('.continuous-page-slot[data-page-index="${index}"]').scrollIntoView(), [...document.querySelectorAll('.continuous-page-slot[data-page-index="${index}"] [data-text-item]')].map((e) => e.textContent).join(' '))`, `text of page ${index + 1}`) }
    const top = async () => { await js(`document.querySelector('.continuous-page-slot[data-page-index="0"]').scrollIntoView(); document.querySelector('.thumbnails').scrollTop = 0; true`); await pause(500); await until(`(document.querySelector('.continuous-page-slot[data-page-index="0"]').scrollIntoView(), document.querySelector('.continuous-page-slot[data-page-index="0"] .page-surface') !== null)`, 'the first page'); await pause(250) }
    const outside = { x: 1500, y: 400 }
    const nothingLeft = () => js(`!document.querySelector('.page-drag-ghost, .page-drop-line, .page-drop-label') && !document.body.dataset.draggingPages`)

    // ---- Out ----
    await drag(await thumb(1, 0.4), outside)
    let files = await taken(1)
    check(files.length === 1 && path.basename(files[0]) === 'report - page 2.pdf' && await pagesOf(files[0]) === 1, `a thumbnail dragged from its middle leaves as a PDF (${files.map((f) => path.basename(f))})`)
    check(await nothingLeft() && await count() === 5, 'nothing is left behind in the window')

    // The page itself, from an empty part of its middle.
    await top()
    await drag(await box('.continuous-page-slot[data-page-index="0"] .page-surface', 0.5, 0.5), { x: 1100, y: 420 }, outside)
    files = await taken(2)
    check(files.length === 1 && path.basename(files[0]) === 'report - page 1.pdf', `the page dragged from its centre leaves as a PDF (${files.map((f) => path.basename(f))})`)

    // Over text: a normal drag selects, holding still picks the page up.
    await top()
    const words = await js(`(() => { const r = [...document.querySelectorAll('.continuous-page-slot[data-page-index="0"] [data-text-item]')].find((e) => e.textContent.startsWith('Text to')).getBoundingClientRect(); return { x: Math.round(r.left + 6), y: Math.round(r.top + r.height / 2), right: Math.round(r.right - 10) } })()`)
    await drag(words, { x: words.right, y: words.y })
    check((await js('String(getSelection())')).includes('select in the first'), 'dragging over text still selects it')
    await drag(words, { wait: 800 }, { x: words.x + 60, y: words.y + 90 }, outside)
    files = await taken(3)
    check(files.length === 1 && path.basename(files[0]) === 'report - page 1.pdf', 'holding still on text, then dragging, takes the page')

    // Several selected pages, and the whole document by its name.
    await js(`document.querySelector('.thumbnail-item[data-page-index="0"]').click(); true`)
    await js(`document.querySelector('.thumbnail-item[data-page-index="1"]').dispatchEvent(new MouseEvent('click', { bubbles: true, ctrlKey: true })); true`)
    await pause(150)
    await drag(await thumb(1, 0.4), outside)
    files = await taken(4)
    check(files.length === 1 && path.basename(files[0]) === 'report - 2 pages.pdf' && await pagesOf(files[0]) === 2, 'selected pages leave together as one PDF')
    await drag(await box('.document-title.is-draggable'), { x: 700, y: 300 }, outside)
    files = await taken(5)
    check(files.length === 1 && path.basename(files[0]) === 'report.pdf' && await pagesOf(files[0]) === 5, 'the document\'s name drags the whole document')

    // ---- Moving inside ----
    await js(`document.querySelector('.thumbnail-item[data-page-index="0"]').click(); true`)
    await top()
    const third = await thumb(2, 0.1)
    await glide(await thumb(0, 0.4)); await send('down'); await pause(80); await glide({ x: third.x, y: third.y - 60 }); await glide(third); await pause(120)
    check(/Move between pages 2 and 3/.test(await js(`document.querySelector('.page-drop-label')?.textContent || ''`)), 'a line and a label show where the page will go')
    await shot('move')
    await send('up')
    await until(`/moved/.test(document.querySelector('.toast')?.textContent || '')`, 'the move')
    await settled(5)
    check((await textOf(1)).includes('Report page 1'), 'dragging a thumbnail in the list still moves the page')
    await js(`document.querySelector('button[aria-label="Undo (Ctrl+Z)"]').click(); true`)
    await pause(300); await settled(5)
    check((await textOf(0)).includes('Report page 1'), 'and Undo puts it back')

    // Out of the window and back in: still a move, not a second copy.
    await top()
    const back = await thumb(2, 0.1)
    await drag(await thumb(0, 0.4), outside, { x: 900, y: 500 }, back, { wait: 200 })
    await pause(400); await settled(5)
    check((await textOf(1)).includes('Report page 1') && await count() === 5, 'pages that come back into the window are moved, not added')
    await js(`document.querySelector('button[aria-label="Undo (Ctrl+Z)"]').click(); true`)
    await pause(300); await settled(5)

    // Escape.
    await top()
    await glide(await thumb(0, 0.4)); await send('down'); await pause(60); await glide(await thumb(2, 0.1))
    await window.call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 })
    await pause(100)
    check(await nothingLeft(), 'Escape gives up the drag')
    await send('up'); await pause(200)
    check(await count() === 5 && (await textOf(0)).includes('Report page 1'), 'and nothing moved')

    // ---- In ----
    const start = { x: 1500, y: 600 }
    await top()
    await carry(sheet)
    const slot = await box('.continuous-page-slot[data-page-index="0"]', 0.5, 0.2)
    await glide(start); await send('down'); await pause(60); await glide({ x: 1470, y: 580 }); await pause(150); await glide(slot); await pause(200)
    check(/Drop to add before page 1/.test(await js(`document.querySelector('.page-drop-label')?.textContent || ''`)), 'files over a page show where they will go')
    await shot('files-over')
    await send('up')
    await settled(6)
    let said = await toast()
    check(/“Budget.xlsx” was converted to PDF and is now part of this document \(page 1\)/.test(said) && /Undo/.test(said), `an Excel file is converted, added and named (${said})`)
    await shot('added')
    check((await textOf(0)).includes('Paper'), 'its pages are in the document')
    await js(`[...document.querySelectorAll('.toast button')].find((b) => b.textContent === 'Undo').click(); true`)
    await pause(300); await settled(5)
    check(true, 'Undo in the message takes it out again')

    // Anywhere: the toolbar, several files, a folder, something that cannot be a page.
    await carry(other, notes, odd)
    await drag(start, { x: 1470, y: 580 }, await box('.document-body', 0.012, 0.8), { wait: 200 })
    await settled(10)
    said = await toast()
    check(/other\.pdf/.test(said) && /program\.bin was not added/.test(said), `a PDF and a folder of files are added wherever they are dropped; what cannot be is named (${said})`)
    check((await textOf(1)).includes('Other page 1') && (await textOf(3)).includes('second note') && (await textOf(4)).includes('tenth note'), 'in order, folders by name')
    await js(`document.querySelector('button[aria-label="Undo (Ctrl+Z)"]').click(); true`)
    await pause(300); await settled(5)

    // Organize: the same from its cards.
    await js(`[...document.querySelectorAll('button')].find((b) => b.textContent.trim() === 'Organize').click(); true`)
    await until(`document.querySelectorAll('.organize-card').length === 5`, 'Organize')
    await pause(500)
    await drag(await box('.organize-card[data-organize-page="3"]'), outside)
    files = await taken(6)
    check(files.length === 1 && path.basename(files[0]) === 'report - page 4.pdf', 'a card in Organize leaves as a PDF')
    await carry(picture)
    await drag(start, { x: 1470, y: 580 }, await box('.organize-card[data-organize-page="1"]', 0.2), { wait: 150 })
    await settled(6)
    check(/brand-icon.png” was converted to PDF and is now part of this document \(page 2\)/.test(await toast()), 'a picture dropped in Organize becomes a page there')
    await shot('organize')

    await js(`[...document.querySelectorAll('button')].find((b) => b.textContent.trim() === 'Done').click(); true`)
    await js(`document.querySelector('button[aria-label="Undo (Ctrl+Z)"]').click(); true`)
    await pause(300); await settled(5)

    // One picture in the middle of a page goes onto it.
    await top()
    const middle = await box('.continuous-page-slot[data-page-index="0"] .page-surface', 0.5, 0.6)
    await glide(start); await send('down'); await pause(60); await glide({ x: 1470, y: 580 }); await pause(150); await glide(middle); await pause(200)
    check(/place the picture here/.test(await js(`document.querySelector('.page-drop-label')?.textContent || ''`)), 'a picture over the middle of a page is offered to be placed there')
    await send('up'); await pause(1200); await settled(5)
    const placed = await js(`(() => { const image = document.querySelector('.continuous-page-slot[data-page-index="0"] .page-surface img'); if (!image) return null; const r = image.getBoundingClientRect(); const p = image.closest('.page-surface').getBoundingClientRect(); return { x: (r.left + r.width / 2 - p.left) / p.width, y: (r.top + r.height / 2 - p.top) / p.height } })()`)
    check(placed && Math.hypot(placed.x - 0.5, placed.y - 0.6) < 0.02 && await count() === 5, `and is placed where it was dropped (${JSON.stringify(placed)})`)
    await shot('placed')
    await js(`document.querySelector('button[aria-label="Undo (Ctrl+Z)"]').click(); true`)
    await pause(300); await settled(5)

    // The hand moves the view; holding still takes the page.
    await top()
    await js(`document.querySelector('button[aria-label^="Pan"], button[aria-label^="Hand"]').click(); true`)
    await pause(200)
    const scrolled = () => js(`Math.round(document.querySelector('.viewer').scrollTop)`)
    const was = await scrolled()
    await drag(middle, { x: middle.x, y: middle.y - 200 })
    check(Math.abs(await scrolled() - was - 200) < 15, 'the hand still moves the view')
    await top()
    await drag(middle, { wait: 800 }, { x: 1100, y: 420 }, outside)
    files = await taken(7)
    check(files.length === 1 && path.basename(files[0]) === 'report - page 1.pdf', 'holding still with the hand takes the page')

    // Home screen: several files become one new document.
    const home = await launch({ DRAG_TEST_HOME: '1', DRAG_TEST_PROFILE: 'home' })
    await home.window.js(`new Promise((resolve) => { const look = () => document.querySelector('.drop-card, [class*="drop"]') ? resolve(true) : setTimeout(look, 50); look() })`)
    await pause(600)
    await home.program.js(`window.carried = ${JSON.stringify([report, sheet])}; true`)
    await drag(start, { x: 1470, y: 580 }, { x: 620, y: 430 }, { wait: 200 })
    for (let k = 0; k < 200 && !(await home.window.js(`document.querySelectorAll('.continuous-page-slot').length`)); k += 1) await pause(50)
    await pause(400)
    said = await home.window.js(`document.querySelector('.toast')?.textContent || ''`)
    check(await home.window.js(`document.querySelectorAll('.continuous-page-slot').length`) === 6 && /2 of 2 files are now one new document/.test(said), `files dropped on the home screen become one document (${said})`)

    check(errors.length === 0, `no errors in the console (${errors.join(' | ').slice(0, 400)})`)
    exitCode = failures.length ? 1 : 0
  } catch (error) {
    failures.push(String(error?.stack || error))
    if (process.env.QA_SHOTS && windowUnderTest) fs.writeFileSync(path.join(process.env.QA_SHOTS, 'failure.png'), Buffer.from((await windowUnderTest.call('Page.captureScreenshot', { format: 'png' })).data, 'base64'))
  }
  await send('up').catch(() => {})
  mouse.kill()
  for (const one of electrons) one.kill()
  await pause(300)
  console.log(failures.length ? `\n${failures.length} failed:\n${failures.join('\n')}` : `\n${results.length} checks passed`)
  fs.rmSync(directory, { recursive: true, force: true })
  process.exit(exitCode)
}
