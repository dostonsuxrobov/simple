// qa/photo-formats-smoke.cjs: npm run smoke:formats (after npm run build:web)
// The real backend and the production renderer in a hidden window with an isolated profile: a HEIC photo opens
// from the command line, Next goes to a TIFF with two pages, the other page is chosen, Save offers a PNG, and
// both kinds are dropped on the layer editor. The files are the ones the unit tests make.
// Environment: SIMPLE_IMAGE_QA_DIR (work folder; default a new temp folder), SIMPLE_IMAGE_QA_PHOTOS (more files,
// separated by ":", that are only opened and timed).
'use strict'

const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const Module = require('node:module')
const electron = require('electron')
const { buildHeic, irot, picture } = require('../tests/heic-fixtures.cjs')
const { buildTiff, pageTags, quarters } = require('../tests/tiff-fixtures.cjs')

const { app } = electron
const projectRoot = path.join(__dirname, '..')
const workDir = process.env.SIMPLE_IMAGE_QA_DIR ? path.resolve(process.env.SIMPLE_IMAGE_QA_DIR) : fs.mkdtempSync(path.join(os.tmpdir(), 'simple-image-formats-'))
const tempDir = path.join(workDir, 'temp')
const photos = path.join(workDir, 'photos')
for (const directory of [tempDir, photos]) fs.mkdirSync(directory, { recursive: true })
process.env.TEMP = tempDir
process.env.TMP = tempDir
app.setPath('userData', path.join(workDir, 'user-data'))
setTimeout(() => { console.error('photo-formats-smoke: timed out'); app.exit(2) }, 180_000).unref()

const heic = buildHeic({ items: [picture(1, 'quad', [irot(3)])] })
const tiff = buildTiff([
  { tags: pageTags(80, 50), pieces: [quarters(80, 50)] },
  { tags: pageTags(60, 90, { bits: [8], photometric: 1 }), pieces: [Buffer.alloc(60 * 90, 77)] },
])
const heicPath = path.join(photos, 'a.heic')
const tiffPath = path.join(photos, 'b.tif')
fs.writeFileSync(heicPath, heic)
fs.writeFileSync(tiffPath, tiff)

const windows = []
const saveDialogs = []
class HiddenWindow extends electron.BrowserWindow {
  constructor(options = {}) { super({ ...options, show: false }); windows.push(this) }
  show() {}
  focus() {}
}
const dialogStub = new Proxy(electron.dialog, {
  get: (target, key) => (key === 'showSaveDialog'
    ? async (_window, options) => { saveDialogs.push(options); return { canceled: false, filePath: path.join(workDir, 'saved.png') } }
    : Reflect.get(target, key)),
})
const electronStub = new Proxy(electron, { get: (target, key) => (key === 'BrowserWindow' ? HiddenWindow : key === 'dialog' ? dialogStub : Reflect.get(target, key)) })
const originalLoad = Module._load
Module._load = function load(request, parent, isMain) { return request === 'electron' ? electronStub : originalLoad.call(this, request, parent, isMain) }
process.argv.push(heicPath)
require(path.join(projectRoot, 'electron', 'main.cjs'))

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms))

app.whenReady().then(async () => {
  const failures = []
  const check = (condition, message) => { console.log(`${condition ? 'ok' : 'FAILED'}: ${message}`); if (!condition) failures.push(message) }
  try {
    while (!windows.length) await sleep(50)
    const window = windows[0]
    const js = (code) => window.webContents.executeJavaScript(code)
    const waitFor = async (expression, timeout = 20_000) => {
      const started = Date.now()
      while (Date.now() - started < timeout) {
        if (await js(expression).catch(() => false)) return Date.now() - started
        await sleep(25)
      }
      throw new Error(`Timed out waiting for ${expression}`)
    }
    const shows = (name, width, height) => `document.querySelector('.document-title')?.textContent === ${JSON.stringify(name)} && document.querySelector('main canvas')?.width === ${width} && document.querySelector('main canvas')?.height === ${height}`
    const colour = (x, y) => js(`[...document.querySelector('main canvas').getContext('2d').getImageData(${x}, ${y}, 1, 1).data]`)
    const near = (actual, expected, tolerance = 14) => expected.every((value, index) => Math.abs(actual[index] - value) <= tolerance)
    // A hidden window hands out its previous frame first.
    const capture = async () => { await window.webContents.capturePage(); await sleep(400); return (await window.webContents.capturePage()).toPNG() }
    const key = (name, options = '') => js(`window.dispatchEvent(new KeyboardEvent('keydown', { key: '${name}', bubbles: true, cancelable: true, ${options} }))`)

    await waitFor(shows('a.heic', 64, 96))
    const corners = [await colour(8, 8), await colour(56, 8), await colour(8, 88), await colour(56, 88)]
    // The stored picture has red, green, blue and white quarters; irot 3 turns it a quarter clockwise.
    check(near(corners[0], [26, 26, 230, 255], 30) && near(corners[1], [230, 26, 26, 255], 30), `the HEIC photo is upright and in colour (${JSON.stringify(corners)})`)

    await key('ArrowRight')
    await waitFor(shows('b.tif', 80, 50))
    check(near(await colour(5, 5), [230, 26, 26, 255], 0) && near(await colour(75, 45), [230, 230, 230, 255], 0), 'Next shows the TIFF')
    check((await js(`document.querySelector('.page-choice')?.textContent`)) === 'Page12of 2', 'the status bar offers its two pages')
    await js(`(() => { const select = document.querySelector('.page-choice select'); Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value').set.call(select, '2'); select.dispatchEvent(new Event('change', { bubbles: true })) })()`)
    await waitFor(shows('b.tif', 60, 90))
    check(near(await colour(5, 5), [77, 77, 77, 255], 0) && (await js(`document.querySelector('.page-choice select').value`)) === '2', 'page 2 is shown')
    fs.writeFileSync(path.join(workDir, 'pages.png'), await capture())
    await key('s', `code: 'KeyS', ctrlKey: true`)
    await waitFor(`document.title.includes('saved.png') || document.querySelector('.document-title')?.textContent === 'saved.png'`)
    check(saveDialogs.length === 1 && path.basename(saveDialogs[0].defaultPath) === 'b (page 2).png', `Save asks for a PNG (${saveDialogs[0]?.defaultPath})`)
    check(fs.readFileSync(tiffPath).equals(tiff) && fs.readFileSync(heicPath).equals(heic), 'the originals are untouched')

    const drop = (files, right) => js(`(() => {
      const transfer = new DataTransfer()
      for (const [name, data] of ${JSON.stringify(files.map(([name, bytes]) => [name, bytes.toString('base64')]))}) transfer.items.add(new File([Uint8Array.from(atob(data), (c) => c.charCodeAt(0))], name))
      const target = document.querySelector('main')
      const clientX = ${right ? 'innerWidth * 0.75' : 'innerWidth * 0.2'}
      for (const type of ['dragenter', 'dragover', 'drop']) target.dispatchEvent(new DragEvent(type, { bubbles: true, cancelable: true, dataTransfer: transfer, clientX, clientY: 300 }))
    })()`)
    await drop([['dropped.heic', heic]], false)
    await waitFor(shows('dropped.heic', 64, 96))
    check(true, 'a HEIC file dropped on the open picture opens')
    await drop([['broken.heic', heic.subarray(0, 300)]], false)
    await waitFor(`/damaged|incomplete/i.test(document.querySelector('.toast')?.textContent ?? '')`)
    check(await js(shows('dropped.heic', 64, 96)), `a damaged one says so and leaves the picture (${await js(`document.querySelector('.toast').textContent`)})`)
    await drop([['one.heif', heic], ['two.tiff', tiff], ['really-heic.jpg', heic]], true)
    await waitFor(`['one', 'two', 'really-heic'].every((name) => document.querySelector('.advanced-root')?.innerText.includes(name))`)
    check(true, 'HEIC and TIFF files dropped on Add as layer become layers')
    check(/Only page 1 of 2 of two\.tiff/.test(await js(`document.querySelector('.advanced-root').innerText + (document.querySelector('.toast')?.textContent ?? '')`)), 'the layer drop says that a second page was left out')
    fs.writeFileSync(path.join(workDir, 'layers.png'), await capture())

    for (const extra of (process.env.SIMPLE_IMAGE_QA_PHOTOS || '').split(':').filter(Boolean)) {
      const leave = `[...document.querySelectorAll('button')].find((button) => /don.t save/i.test(button.textContent))`
      const named = `document.querySelector('.document-title')?.textContent === ${JSON.stringify(path.basename(extra))}`
      const modified = await js(`document.querySelector('.save-state')?.textContent === 'Modified'`)
      window.webContents.send('file:open-external', extra)
      if (modified) { await waitFor(`Boolean(${leave})`); await js(`${leave}.click()`) }
      let announced = false
      const watch = waitFor(`document.querySelector('.working-state')?.textContent === 'Opening…'`, 5000).then(() => { announced = true }, () => {})
      const took = await waitFor(named, 60_000)
      await watch
      const size = await js(`[document.querySelector('main canvas').width, document.querySelector('main canvas').height]`)
      console.log(`opened ${path.basename(extra)} ${size.join(' x ')} in ${took} ms; "Opening…" shown: ${announced}; main process ${Math.round(process.memoryUsage().rss / 1048576)} MB`)
    }
    console.log(failures.length ? `photo-formats-smoke failed: ${failures.length}` : `photo-formats-smoke passed. Pictures: ${workDir}`)
    app.exit(failures.length ? 1 : 0)
  } catch (error) {
    console.error(error)
    try { fs.writeFileSync(path.join(workDir, 'error.png'), (await windows[0].webContents.capturePage()).toPNG()) } catch {}
    app.exit(1)
  }
})
