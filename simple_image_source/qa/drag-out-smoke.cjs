'use strict'

// Drags the picture out of the real app by its name, and files onto it, with real mouse input and the system's own
// drag and drop (X11), against a second window that stands in for another program. The app's main process stands
// still while the system drags, so the test runs outside of it and talks to the windows through the DevTools
// protocol. Linux only, after npm run build:web:
//   xvfb-run -a -s "-screen 0 1800x900x24" node qa/drag-out-smoke.cjs      (QA_SHOTS=folder keeps pictures)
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
  app.setPath('userData', path.join(directory, 'profile'))
  process.argv.push(path.join(directory, 'pictures', 'a-photo.jpg'))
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
  const jpeg = require('jpeg-js')
  const { extractMetadata, spliceMetadata } = require('../electron/image-metadata.cjs')
  const { imageDimensions } = require('../electron/image-files.cjs')
  const { buildExif, buildHeic, picture } = require('../tests/heic-fixtures.cjs')
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-image-drag-test-'))
  const pictures = path.join(directory, 'pictures')
  const temp = path.join(directory, 'temp')
  for (const one of [pictures, temp]) fs.mkdirSync(one)
  const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms))
  const failures = []
  let count = 0
  const check = (value, label) => { console.log(`${value ? 'ok  ' : 'FAIL'} ${label}`); count += 1; if (!value) failures.push(label) }

  const pixels = Buffer.alloc(600 * 400 * 4, 255)
  for (let index = 0; index < pixels.length; index += 4) { pixels[index] = (index / 4) % 600 >> 2; pixels[index + 1] = 90 }
  const plain = jpeg.encode({ width: 600, height: 400, data: pixels }, 90).data
  const photo = Buffer.from(spliceMetadata(plain, { ...extractMetadata(plain), exif: Buffer.from(buildExif({ orientation: 1 })) }).bytes)
  fs.writeFileSync(path.join(pictures, 'a-photo.jpg'), photo)
  const drawing = fs.readFileSync(path.join(root, 'public', 'brand-icon.png'))
  fs.writeFileSync(path.join(pictures, 'b-drawing.png'), drawing)
  const phone = buildHeic({ items: [picture(1, 'quad')] })
  fs.writeFileSync(path.join(pictures, 'c-phone.heic'), phone)
  const letter = path.join(directory, 'letter.txt')
  fs.writeFileSync(letter, 'not a picture')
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

  const port = 9300 + (process.pid % 600)
  const env = { ...process.env, DRAG_TEST_DIRECTORY: directory, TMPDIR: temp, XDG_SESSION_TYPE: 'x11' }
  delete env.WAYLAND_DISPLAY
  delete env.ELECTRON_RUN_AS_NODE
  const app = spawn(path.join(root, 'node_modules', 'electron', 'dist', 'electron'), ['--no-sandbox', '--ozone-platform=x11', `--remote-debugging-port=${port}`, __filename], { env, stdio: ['ignore', 'ignore', 'inherit'] })
  const closed = new Promise((resolve) => app.once('exit', resolve))
  try {
    let targets = []
    for (let k = 0; k < 200 && targets.length < 2; k += 1) {
      await pause(100)
      targets = await fetch(`http://127.0.0.1:${port}/json/list`).then((answer) => answer.json(), () => []).then((all) => all.filter((target) => target.type === 'page'))
    }
    const errors = []
    const window = await connect(targets.find((target) => !target.url.endsWith('program.html')), ({ method, params }) => {
      if (method === 'Runtime.exceptionThrown') errors.push(params.exceptionDetails.exception?.description || params.exceptionDetails.text)
    })
    const program = await connect(targets.find((target) => target.url.endsWith('program.html')))
    const { js } = window
    const until = async (code, label) => {
      const deadline = Date.now() + 20_000
      while (!(await js(code))) {
        if (Date.now() > deadline) throw new Error(`Timed out: ${label}; toast: ${await js("document.querySelector('.toast')?.textContent")}`)
        await pause(40)
      }
    }
    const shot = async (name) => { if (process.env.QA_SHOTS) fs.writeFileSync(path.join(process.env.QA_SHOTS, `${name}.png`), Buffer.from((await window.call('Page.captureScreenshot', { format: 'png' })).data, 'base64')) }
    const shown = (name) => until(`document.querySelector('.document-title')?.textContent === ${JSON.stringify(name)}`, name)
    const title = () => js(`(() => { const r = document.querySelector('.document-title').getBoundingClientRect(); return { x: Math.round(r.left + r.width / 2), y: Math.round(r.top + r.height / 2) } })()`)
    const tip = () => js(`document.querySelector('.document-title').title.split('\\n')[1]`)
    const key = (name, options = '') => js(`window.dispatchEvent(new KeyboardEvent('keydown', { key: '${name}', bubbles: true, cancelable: true, ${options} })); true`)
    const press = (text) => js(`[...document.querySelectorAll('button')].find((button) => button.offsetParent && (button.textContent.trim() === ${JSON.stringify(text)} || button.title.startsWith(${JSON.stringify(text)}))).click(); true`)
    const got = () => program.js('window.got')
    let taken = 0
    const next = async () => {
      for (let k = 0; k < 60 && (await got()).length <= taken; k += 1) await pause(50)
      const drops = await got()
      const files = drops.length === taken + 1 ? drops[taken] : []
      taken = drops.length
      return { count: files.length, name: path.basename(files[0] ?? ''), bytes: files[0] ? fs.readFileSync(files[0]) : Buffer.alloc(0) }
    }
    const outside = { x: 1500, y: 300 }

    await shown('a-photo.jpg')
    await pause(700)
    check(await tip() === 'Drag out of the window for a copy of the file', `the tooltip says what an unchanged picture gives (${await tip()})`)
    await drag(await title(), outside)
    let file = await next()
    check(file.count === 1 && file.name === 'a-photo.jpg' && file.bytes.equals(photo), `an unchanged photo leaves as its own file (${file.name}, ${file.bytes.length} bytes)`)

    await press('Tools'); await pause(200)
    await press('Rotate right')
    await until(`document.querySelector('.save-state')?.textContent === 'Modified'`, 'the rotation')
    check(await tip() === 'Drag out of the window for a JPEG of the picture as it is now', `the tooltip of an edited JPEG (${await tip()})`)
    await drag(await title(), { x: 500, y: 300 }, outside)
    file = await next()
    const size = file.bytes.length ? imageDimensions(file.bytes, '.jpg') : {}
    const notes = file.bytes.length ? extractMetadata(file.bytes).exif : null
    check(file.name === 'a-photo.jpg' && size.width === 400 && size.height === 600, `edited, it leaves as a JPEG with the edit (${file.name}, ${size.width} x ${size.height})`)
    check(Boolean(notes) && Buffer.from(notes).includes('Apple'), 'with its camera notes')
    check(fs.readFileSync(path.join(pictures, 'a-photo.jpg')).equals(photo) && await js(`document.querySelector('.save-state').textContent`) === 'Modified', 'the file on disk and the unsaved state stay as they were')

    // Out and back in: this window does not open its own picture.
    await drag(await title(), outside, { x: 900, y: 400 }, { x: 300, y: 500 }, { wait: 200 })
    await pause(600)
    check((await got()).length === taken && await js(`!document.querySelector('.drop-overlay') && !document.querySelector('.advanced-root') && document.querySelector('.document-title').textContent === 'a-photo.jpg' && ![...document.querySelectorAll('button')].some((button) => /Don.t save/.test(button.textContent))`), 'dropped back on its own window nothing happens')

    // A click, a short drag inside, and Escape.
    await drag(await title(), { x: 500, y: 300 })
    await glide(await title()); await send('down'); await glide({ x: 400, y: 200 })
    await window.call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 })
    await glide(outside); await send('up'); await pause(300)
    check((await got()).length === taken && await js('!document.body.dataset.draggingOut'), 'let go inside the window, or stopped with Escape, nothing leaves')

    // The layer editor gives the flattened picture.
    await press('Edit layers')
    await until(`Boolean(document.querySelector('.ae-shell'))`, 'the layer editor')
    await pause(500)
    await drag(await title(), outside)
    file = await next()
    check(file.name === 'a-photo.jpg' && imageDimensions(file.bytes, '.jpg').width === 400, 'the layer editor gives the flattened picture')
    await press('Done'); await pause(500)

    await key('ArrowRight')
    await pause(400)
    await press("Don't save")
    await shown('b-drawing.png')
    await pause(500)
    await press('Rotate right')
    await until(`document.querySelector('.save-state')?.textContent === 'Modified'`, 'the rotation')
    await drag(await title(), outside)
    file = await next()
    check(file.name === 'b-drawing.png' && file.bytes.subarray(1, 4).toString() === 'PNG' && !file.bytes.equals(drawing), `an edited PNG leaves as a PNG (${file.name})`)
    await key('ArrowRight')
    await pause(400)
    await press("Don't save")
    await shown('c-phone.heic')
    await pause(500)
    await drag(await title(), outside)
    file = await next()
    check(file.name === 'c-phone.heic' && file.bytes.equals(phone), `an unchanged HEIC leaves as the HEIC (${file.count} ${file.name}, ${file.bytes.length} of ${phone.length} bytes)`)
    await press('Rotate right')
    await until(`document.querySelector('.save-state')?.textContent === 'Modified'`, 'the rotation')
    check(/a PNG of the picture/.test(await tip()), `an edited one says PNG (${await tip()})`)
    await drag(await title(), outside)
    file = await next()
    check(file.name === 'c-phone.png' && imageDimensions(file.bytes, '.png').width === 64, `and leaves as a PNG (${file.name})`)
    await key('z', "code: 'KeyZ', ctrlKey: true"); await pause(300)

    // Files dropped on the open picture.
    const start = { x: 1500, y: 600 }
    const carry = (...files) => program.js(`window.carried = ${JSON.stringify(files)}; true`)
    await carry(letter)
    await drag(start, { x: 1470, y: 580 }, { x: 300, y: 450 }, { wait: 200 })
    await until(`/not supported|not a picture/.test(document.querySelector('.toast')?.textContent ?? '')`, 'the message')
    check(true, `a file that is no picture is refused in words (${await js(`document.querySelector('.toast').textContent`)})`)
    await carry(path.join(pictures, 'b-drawing.png'))
    await glide(start); await send('down'); await pause(60); await glide({ x: 1470, y: 580 }); await pause(150); await glide({ x: 300, y: 450 }); await pause(200)
    check(await js(`document.querySelector('.drop-overlay .is-target')?.textContent.startsWith('Open')`), 'over an open picture the window offers to open or add')
    await shot('drop')
    await send('up')
    await shown('b-drawing.png')
    check(true, 'a picture dropped on the left half opens')
    await pause(400)
    await carry(path.join(pictures, 'c-phone.heic'))
    await drag(start, { x: 1470, y: 580 }, { x: 1000, y: 450 }, { wait: 200 })
    await until(`document.querySelector('.advanced-root')?.innerText.includes('c-phone')`, 'the layer')
    check(true, 'and on the right half it becomes a layer')
    await shot('layer')

    check(errors.length === 0, `no errors in the window (${errors.join(' | ').slice(0, 400)})`)
    const left = () => fs.readdirSync(temp).filter((name) => name.startsWith('simple-image-drag-'))
    const during = left().length
    await program.js('window.close(); true').catch(() => {})
    window.js('window.close(); true').catch(() => {})
    await pause(500)
    window.js(`[...document.querySelectorAll('button')].find((button) => /Don.t save/.test(button.textContent))?.click(); true`).catch(() => {})
    await Promise.race([closed, pause(8000)])
    check(during === 1 && left().length === 0, `the files made for dragging are removed when the app quits (${during} folder, then ${left().length})`)
  } catch (error) {
    failures.push(String(error?.stack || error))
  }
  await send('up').catch(() => {})
  mouse.kill()
  app.kill()
  await Promise.race([closed, pause(3000)])
  console.log(failures.length ? `\n${failures.length} failed:\n${failures.join('\n')}` : `\n${count} checks passed`)
  fs.rmSync(directory, { recursive: true, force: true })
  process.exit(failures.length ? 1 : 0)
}
