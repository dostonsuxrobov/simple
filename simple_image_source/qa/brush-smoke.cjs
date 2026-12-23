'use strict'

// Smoke of the brushes in the built renderer (npm run build:web first), with real mouse and key input:
//   the picker (options bar and right-click), every built-in brush paints, right-drag resizes, airbrush,
//   symmetry, a brush from the picture, importing a GIMP brush, the Brush panel, and brushes that survive
//   closing the window. Pictures of each step go to QA_SHOTS when it is set.
// Run: electron qa/brush-smoke.cjs   (prints one JSON line; exit 1 on failure)

const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const zlib = require('node:zlib')
const { app, BrowserWindow, ipcMain } = require('electron')

const projectRoot = path.join(__dirname, '..')
const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-image-brush-'))
app.setPath('userData', path.join(workDir, 'profile'))

const W = 900
const H = 600

function crc32(buffer) {
  let crc = ~0
  for (const byte of buffer) {
    crc ^= byte
    for (let bit = 0; bit < 8; bit += 1) crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1))
  }
  return ~crc >>> 0
}

function chunk(type, data) {
  const length = Buffer.alloc(4)
  length.writeUInt32BE(data.length)
  const body = Buffer.concat([Buffer.from(type, 'ascii'), data])
  const crc = Buffer.alloc(4)
  crc.writeUInt32BE(crc32(body))
  return Buffer.concat([length, body, crc])
}

function encodePng(width, height, pixel) {
  const raw = Buffer.alloc((width * 4 + 1) * height)
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) raw.set(pixel(x, y), y * (width * 4 + 1) + 1 + x * 4)
  }
  const header = Buffer.alloc(13)
  header.writeUInt32BE(width, 0)
  header.writeUInt32BE(height, 4)
  header[8] = 8
  header[9] = 6
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk('IHDR', header), chunk('IDAT', zlib.deflateSync(raw)), chunk('IEND', Buffer.alloc(0))])
}

const fixtureBytes = encodePng(W, H, () => [255, 255, 255, 255])
const fixturePath = path.join(workDir, 'white.png')
fs.writeFileSync(fixturePath, fixtureBytes)

ipcMain.handle('file:open-path', () => ({ data: new Uint8Array(fixtureBytes), name: 'white.png', path: fixturePath, size: fixtureBytes.length, format: 'png', mime: 'image/png', directSave: true }))
ipcMain.handle('file:open-dialog', () => null)
ipcMain.handle('file:list-siblings', () => [fixturePath])
ipcMain.handle('clipboard:read-image', () => null)
ipcMain.handle('clipboard:has-image', () => false)
ipcMain.handle('clipboard:write-png', () => ({ width: 1, height: 1 }))
ipcMain.handle('app:get-version', () => '0.0.0-smoke')
for (const channel of ['window:set-title', 'window:minimize', 'window:toggle-maximize', 'window:confirm-close']) ipcMain.on(channel, () => {})

const result = { checks: [], failures: [], consoleErrors: [] }
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms))
function check(condition, message) {
  result.checks.push(message)
  if (!condition) result.failures.push(message)
}


function gimpBrush() {
  const name = Buffer.from('Test cross\0')
  const head = Buffer.alloc(28)
  ;[28 + name.length, 2, 16, 16, 1, 0x47494d50, 60].forEach((value, k) => head.writeUInt32BE(value, k * 4))
  const body = Buffer.alloc(256)
  for (let k = 0; k < 16; k += 1) { body[7 * 16 + k] = 255; body[8 * 16 + k] = 255; body[k * 16 + 7] = 255; body[k * 16 + 8] = 255 }
  return Buffer.concat([head, name, body])
}

async function open() {
  const window = new BrowserWindow({
    width: 1400, height: 900, show: true,
    webPreferences: { preload: path.join(projectRoot, 'electron', 'preload.cjs'), contextIsolation: true, nodeIntegration: false, sandbox: true },
  })
  window.webContents.on('console-message', (event) => {
    const level = event.level ?? event.params?.level
    if (level === 'error' || level === 3) result.consoleErrors.push(String(event.message ?? event.params?.message).slice(0, 300))
  })
  const contents = window.webContents
  const js = (expression) => contents.executeJavaScript(expression)
  const waitFor = async (expression, label, timeout = 15_000) => {
    const started = Date.now()
    let last
    while (Date.now() - started < timeout) {
      try { last = await js(expression); if (last) return last } catch (error) { last = String(error) }
      await sleep(60)
    }
    throw new Error(`Timed out waiting for ${label} (last: ${JSON.stringify(last)})`)
  }
  await window.loadFile(path.join(process.env.SIMPLE_IMAGE_QA_DIST || path.join(projectRoot, 'dist'), 'index.html'))
  await sleep(200)
  contents.focus()
  await js('window.__SIMPLE_IMAGE_QA__ = true; true')
  contents.send('file:open-external', fixturePath)
  await waitFor(`document.querySelector('canvas')?.width === ${W} && document.querySelector('.advanced-button:not(:disabled)') !== null`, 'the picture')
  await js(`document.querySelector('.advanced-button').click(); true`)
  await waitFor(`document.querySelector('.ae-shell .ae-layer-row') !== null && Boolean(window.__simpleAdvanced)`, 'the layer editor')
  await js(`window.__simpleAdvanced.compositor.settle().then(() => true)`)
  // The picture is centred: before that, positions on it are not known.
  await waitFor(`window.__simpleAdvanced.editor.getState().view.offsetX > 0`, 'the view')
  const key = async (keyCode, modifiers = []) => {
    contents.sendInputEvent({ type: 'keyDown', keyCode, modifiers })
    if (keyCode.length === 1) contents.sendInputEvent({ type: 'char', keyCode, modifiers })
    contents.sendInputEvent({ type: 'keyUp', keyCode, modifiers })
    await sleep(60)
  }
  const mouse = (type, point, button = 'left', extra = {}) => contents.sendInputEvent({ type, x: Math.round(point.x), y: Math.round(point.y), button, clickCount: 1, ...extra })
  /** Window position of a document point. */
  const at = (x, y) => js(`(() => { const v = window.__simpleAdvanced.editor.getState().view; const r = document.querySelector('.ae-stage').getBoundingClientRect(); return { x: r.left + v.offsetX + ${x} * v.zoom, y: r.top + v.offsetY + ${y} * v.zoom } })()`)
  const drag = async (points, button = 'left', { hold = 0, modifiers = [] } = {}) => {
    const screen = []
    for (const [x, y] of points) screen.push(await at(x, y))
    mouse('mouseMove', screen[0], button, { modifiers })
    mouse('mouseDown', screen[0], button, { modifiers })
    const held = button === 'left' ? ['leftButtonDown'] : ['rightButtonDown']
    for (let k = 1; k < screen.length; k += 1) {
      for (let s = 1; s <= 8; s += 1) {
        const t = s / 8
        mouse('mouseMove', { x: screen[k - 1].x + (screen[k].x - screen[k - 1].x) * t, y: screen[k - 1].y + (screen[k].y - screen[k - 1].y) * t }, button, { modifiers: [...modifiers, ...held] })
        await sleep(6)
      }
    }
    if (hold) await sleep(hold)
    mouse('mouseUp', screen[screen.length - 1], button, { modifiers })
    await sleep(60)
  }
  const click = async (selector) => {
    const box = await js(`(() => { const e = document.querySelector(${JSON.stringify(selector)}); if (!e) return null; e.scrollIntoView({ block: 'nearest' }); const r = e.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 } })()`)
    if (!box) throw new Error(`Nothing matches ${selector}`)
    mouse('mouseMove', box)
    mouse('mouseDown', box)
    mouse('mouseUp', box)
    await sleep(80)
  }
  const options = (tool = 'brush') => js(`window.__simpleAdvanced.editor.getState().options.${tool}`)
  const shot = async (name) => {
    if (!process.env.QA_SHOTS) return
    await sleep(350)
    fs.writeFileSync(path.join(process.env.QA_SHOTS, `${name}.png`), (await contents.capturePage()).toPNG())
  }
  /** Painted (non-white) pixels in a document rectangle. */
  const painted = (x, y, w, h) => js(`(async () => { const a = window.__simpleAdvanced; await a.compositor.settle(); let n = 0; for (let y = ${y}; y < ${y + h}; y += 3) for (let x = ${x}; x < ${x + w}; x += 3) { const c = a.compositor.sample(x, y, 1, 'all'); if (c.a > 0 && c.r + c.g + c.b < 740) n += 1 } return n })()`)
  return { window, contents, js, waitFor, key, mouse, at, drag, click, options, shot, painted }
}

// The window is closed and opened again below: that must not quit the app.
app.on('window-all-closed', () => {})

app.whenReady().then(async () => {
  try {
    let ui = await open()
    const color = { r: 30, g: 90, b: 160 }
    await ui.js(`window.__simpleAdvanced.editor.update({ foreground: ${JSON.stringify(color)}, background: { r: 230, g: 170, b: 40 } }); true`)
    await ui.key('b')
    check((await ui.js(`window.__simpleAdvanced.editor.getState().tool`)) === 'brush', 'B selects the brush')

    // The picker in the options bar.
    await ui.click('.ae-brush-button')
    await ui.waitFor(`document.querySelectorAll('.ae-brush-picker [role="option"]').length >= 25`, 'the picker')
    await ui.shot('1-picker')
    await ui.click('.ae-brush-picker [data-brush="chalk"]')
    check((await ui.options()).look.tip === 'chalk', 'choosing Chalk sets its tip')
    await ui.key('Escape')
    check(await ui.js(`document.querySelector('.ae-brush-picker') === null`), 'Escape closes the picker')

    // Every built-in brush paints a visible stroke, one history step each.
    const ids = await ui.js(`(() => { document.querySelector('.ae-brush-button').click(); return new Promise((resolve) => setTimeout(() => { const all = [...document.querySelectorAll('.ae-brush-picker [role="option"]')].map((e) => e.dataset.brush); document.querySelector('.ae-brush-button').click(); resolve(all) }, 200)) })()`)
    const empty = []
    for (let k = 0; k < ids.length; k += 1) {
      const column = k % 4
      const row = Math.floor(k / 4)
      const x = 25 + column * 222
      const y = 45 + row * 82
      await ui.click('.ae-brush-button')
      await ui.waitFor(`document.querySelector('.ae-brush-picker [data-brush="${ids[k]}"]') !== null`, ids[k])
      await ui.click(`.ae-brush-picker [data-brush="${ids[k]}"]`)
      await ui.key('Escape')
      if ((await ui.options()).look.preset !== ids[k]) empty.push(`${ids[k]} was not chosen`)
      await ui.drag([[x, y], [x + 60, y - 22], [x + 120, y + 18], [x + 180, y - 6]], 'left', ids[k] === 'airbrush' ? { hold: 300 } : {})
      if (!(await ui.painted(x - 10, y - 40, 200, 80))) empty.push(ids[k])
    }
    check(ids.length >= 25 && empty.length === 0, `all ${ids.length} brushes paint (${empty.join(', ') || 'none missing'})`)
    const steps = await ui.js(`window.__simpleAdvanced.store.history.getState().entries?.length ?? -1`)
    result.historyEntries = steps
    await ui.shot('2-all-brushes')

    // Undo back to an empty picture, on a fresh layer.
    for (let k = 0; k < ids.length + 2; k += 1) await ui.key('z', ['control'])
    check((await ui.painted(0, 0, W, H)) === 0, 'undo removes every stroke')

    // Right-drag resizes and changes hardness; a right-click opens the picker at the pointer.
    await ui.js(`window.__simpleAdvanced.editor.updateOptions('brush', { size: 40, hardness: 0.5 }); true`)
    await ui.drag([[200, 300], [240, 300]], 'right')
    const grown = (await ui.options()).size
    check(grown > 90 && grown < 150, `right-drag sideways resizes (${grown})`)
    await ui.drag([[200, 300], [200, 340]], 'right')
    check((await ui.options()).hardness > 0.6, 'right-drag downwards hardens')
    const spot = await ui.at(300, 200)
    ui.mouse('mouseDown', spot, 'right')
    ui.mouse('mouseUp', spot, 'right')
    await ui.waitFor(`document.querySelector('.ae-brush-picker') !== null`, 'the picker at the pointer')
    check(true, 'a right-click opens the brushes')
    await ui.key('Escape')
    check((await ui.painted(0, 0, W, H)) === 0, 'the right button never paints')

    // Keys: . and , step through the list.
    await ui.js(`document.querySelector('.ae-stage').focus(); true`)
    const before = (await ui.options()).look.preset
    await ui.key('.')
    const after = (await ui.options()).look.preset
    await ui.key(',')
    check(after !== before && (await ui.options()).look.preset === before, `. and , step through the brushes (${before}, ${after})`)

    // An airbrush keeps painting while it rests.
    await ui.click('.ae-brush-button')
    await ui.waitFor(`document.querySelector('.ae-brush-picker [data-brush="airbrush"]') !== null`, 'airbrush')
    await ui.click('.ae-brush-picker [data-brush="airbrush"]')
    await ui.key('Escape')
    const gray = (x, y) => ui.js(`(async () => { const a = window.__simpleAdvanced; await a.compositor.settle(); return a.compositor.sample(${x}, ${y}, 1, 'all').r })()`)
    await ui.drag([[150, 300], [151, 300]])
    await ui.drag([[450, 300], [451, 300]], 'left', { hold: 900 })
    const quick = await gray(150, 300)
    const rested = await gray(450, 300)
    check(rested < quick - 60, `a resting airbrush builds up (${quick} then ${rested})`)

    // The panel: symmetry, seen on both sides.
    await ui.key('F5')
    await ui.waitFor(`document.querySelector('.ae-brush-panel') !== null`, 'the Brush panel')
    await ui.js(`[...document.querySelectorAll('.ae-section > summary')].find((e) => e.textContent.startsWith('Symmetry')).click(); true`)
    await ui.waitFor(`[...document.querySelectorAll('.ae-section select')].some((e) => [...e.options].some((o) => o.value === 'mandala'))`, 'the symmetry choice')
    await ui.js(`(() => { const e = [...document.querySelectorAll('.ae-section select')].find((s) => [...s.options].some((o) => o.value === 'mandala')); Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value').set.call(e, 'vertical'); e.dispatchEvent(new Event('change', { bubbles: true })); return true })()`)
    await ui.js(`window.__simpleAdvanced.editor.updateOptions('brush', { size: 20, flow: 1, hardness: 1 }); true`)
    await ui.drag([[60, 60], [140, 100]])
    check((await ui.painted(50, 50, 100, 60)) > 0 && (await ui.painted(W - 150, 50, 100, 60)) > 0, 'left and right symmetry paints both sides')
    await ui.shot('3-panel-symmetry')
    await ui.click('.ae-opt-text-button')
    check((await ui.options()).symmetry === 'none', 'Symmetry on turns it off')

    // A brush from the picture, then an imported one.
    await ui.click('[aria-label="New brush from picture"]')
    await ui.waitFor(`document.querySelector('.ae-brushes-head')?.textContent === 'My brushes'`, 'My brushes')
    const made = (await ui.options()).look
    check(made.tip.startsWith('custom:'), 'New Brush from Picture makes and chooses a brush')
    await ui.js(`(() => { const bytes = Uint8Array.from(atob(${JSON.stringify(gimpBrush().toString('base64'))}), (c) => c.charCodeAt(0)); const input = document.querySelector('.ae-brush-now input[type="file"]'); const data = new DataTransfer(); data.items.add(new File([bytes], 'cross.gbr')); input.files = data.files; input.dispatchEvent(new Event('change', { bubbles: true })); return true })()`)
    await ui.waitFor(`[...document.querySelectorAll('[role="option"]')].some((e) => e.textContent.includes('Test cross'))`, 'the imported brush')
    await sleep(150)
    const cross = await ui.options()
    check(cross.size === 16 && Math.abs(cross.spacing - 0.6) < 1e-6, 'a GIMP brush is imported with its size and spacing')
    await ui.drag([[300, 480], [420, 500]])
    check((await ui.painted(290, 470, 140, 40)) > 0, 'the imported brush paints')
    await ui.shot('4-own-brushes')
    await sleep(700)
    ui.window.destroy()

    // A new window still has them, and the chosen one still paints with its picture.
    ui = await open()
    await ui.key('b')
    await ui.waitFor(`document.querySelectorAll('.ae-brush-delete').length === 2`, 'the stored brushes')
    const stored = await ui.options()
    check(stored.look.tip === cross.look.tip, 'the chosen brush is remembered')
    await ui.drag([[300, 200], [300, 201]])
    const arm = await gray2(ui, 300, 194)
    const corner = await gray2(ui, 294, 194)
    check(arm < 200 && corner > 230, `and paints its picture (${arm} on the arm, ${corner} in the corner)`)
    // Deleting asks once more.
    await ui.js(`document.querySelector('.ae-brush-delete').click(); true`)
    check(await ui.js(`document.querySelectorAll('.ae-brush-delete').length === 2 && document.querySelector('.ae-brush-delete').textContent === 'Delete?'`), 'the first press only asks')
    await ui.js(`document.querySelector('.ae-brush-delete').click(); true`)
    await ui.waitFor(`document.querySelectorAll('.ae-brush-delete').length === 1`, 'the deleted brush to go')
    check(true, 'the second press deletes')

    // The eraser and the clone stamp use the same brushes.
    await ui.key('e')
    await ui.click('.ae-brush-panel [data-brush="spatter"]')
    check((await ui.options('eraser')).look.tip === 'spatter' && (await ui.options('brush')).look.tip !== 'spatter', 'the eraser has a brush of its own')
    const seen = await ui.js(`(() => { const e = document.querySelector('.ae-brushes [aria-selected="true"]').getBoundingClientRect(); const r = document.querySelector('.ae-brushes').getBoundingClientRect(); return e.top >= r.top && e.bottom <= r.bottom + 1 })()`)
    check(seen, 'the list shows the chosen brush')
    await ui.shot('5-eraser')
    // Cloning through a picture tip: the blue cross is copied elsewhere.
    await ui.js(`document.querySelector('.ae-stage').focus(); true`)
    await ui.key('s')
    await ui.click('.ae-brush-panel [data-brush="sponge"]')
    check((await ui.options('clone')).look.tip === 'sponge', 'the clone stamp has a brush of its own')
    await ui.js(`window.__simpleAdvanced.editor.updateOptions('clone', { size: 60 }); true`)
    const source = await ui.at(300, 200)
    ui.contents.sendInputEvent({ type: 'keyDown', keyCode: 'Alt', modifiers: ['alt'] })
    ui.mouse('mouseMove', source, 'left', { modifiers: ['alt'] })
    ui.mouse('mouseDown', source, 'left', { modifiers: ['alt'] })
    ui.mouse('mouseUp', source, 'left', { modifiers: ['alt'] })
    ui.contents.sendInputEvent({ type: 'keyUp', keyCode: 'Alt' })
    await sleep(120)
    await ui.drag([[600, 400], [604, 402], [598, 399]])
    check((await ui.painted(585, 385, 40, 40)) > 0, 'and copies through its tip')

    // On a layer mask, black paint of a brush with varying colours hides the layer.
    await ui.js(`(() => { const a = window.__simpleAdvanced; a.editor.update({ foreground: { r: 0, g: 0, b: 0 } }); a.run('layer.add-mask'); return true })()`)
    await sleep(150)
    check((await ui.js(`window.__simpleAdvanced.store.getState().editTarget`)) === 'mask', 'the new mask is painted on')
    await ui.key('b')
    await ui.click('.ae-brush-panel [data-brush="oil"]')
    await ui.drag([[100, 450], [260, 450]])
    const hidden = await ui.js(`(async () => { const a = window.__simpleAdvanced; await a.compositor.settle(); return a.compositor.sample(180, 450, 1, 'all').a })()`)
    check(hidden < 120, `oil paint on the mask hides the layer (alpha ${hidden})`)
    await ui.key('e')

    // Every section open, seen from top to bottom.
    await ui.js(`document.querySelectorAll('.ae-section:not([open]) > summary').forEach((e) => e.click()); [...document.querySelectorAll('.ae-section > summary')][0].click(); true`)
    await sleep(150)
    for (let k = 0; k < 3; k += 1) {
      await ui.js(`(() => { const e = document.querySelector('.ae-section').closest('[role="tabpanel"], .ae-panel-body') ?? document.querySelector('.ae-brush-panel').parentElement; let s = document.querySelector('.ae-brush-panel'); while (s && s.scrollHeight <= s.clientHeight + 1) s = s.parentElement; s.scrollTop = ${k * 440}; return true })()`)
      await ui.shot(`6-settings-${k + 1}`)
    }
    const wide = await ui.js(`(() => { const p = document.querySelector('.ae-brush-panel').getBoundingClientRect(); return [...document.querySelectorAll('.ae-brush-panel *')].filter((e) => e.getClientRects().length && e.getBoundingClientRect().right > p.right + 1).map((e) => e.className || e.tagName).slice(0, 5) })()`)
    check(wide.length === 0, `nothing is wider than the panel (${wide.join(', ')})`)
  } catch (error) {
    result.failures.push(String(error?.stack ?? error))
  }
  check(result.consoleErrors.length === 0, `no errors in the console (${result.consoleErrors.join(' | ')})`)
  console.log(JSON.stringify(result))
  fs.rmSync(workDir, { recursive: true, force: true })
  app.exit(result.failures.length ? 1 : 0)
})

function gray2(ui, x, y) {
  return ui.js(`(async () => { const a = window.__simpleAdvanced; await a.compositor.settle(); return a.compositor.sample(${x}, ${y}, 1, 'all').r })()`)
}
