'use strict'

// Signs in the real app: the question after a signature, "No" on Enter, and a certified copy when wanted.
//   xvfb-run -a node_modules/electron/dist/electron --no-sandbox --ozone-platform=x11 scripts/certify-smoke.cjs
//   (after npm run build:web; QA_SHOTS=folder keeps pictures)
const { app, BrowserWindow, dialog } = require('electron')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const { PDFDocument } = require('pdf-lib')

const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-pdf-certify-'))
const source = path.join(directory, 'plain.pdf')
app.setAppPath(path.resolve(__dirname, '..'))
app.setPath('userData', path.join(directory, 'profile'))
dialog.showSaveDialog = async (...args) => ({ canceled: false, filePath: path.join(directory, path.basename(args.at(-1).defaultPath)) })
const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms))

app.whenReady().then(async () => {
  let exitCode = 1
  try {
    const pdf = await PDFDocument.create()
    pdf.addPage([420, 560]).drawText('Contract', { x: 40, y: 510, size: 20 })
    fs.writeFileSync(source, await pdf.save())
    process.argv.push(source)
    require('../electron/main.cjs')
    let window
    while (!(window = BrowserWindow.getAllWindows()[0])) await pause(20)
    window.setBounds({ x: 0, y: 0, width: 1240, height: 860 })
    const errors = []
    window.webContents.on('console-message', (event) => { if (event.level === 'error') errors.push(event.message) })
    const js = (code) => window.webContents.executeJavaScript(code)
    const until = async (code, label) => {
      const deadline = Date.now() + 15_000
      let value
      while (!(value = await js(code))) {
        if (Date.now() > deadline) throw new Error(`Timed out: ${label}; toast: ${await js("document.querySelector('.toast')?.textContent")}`)
        await pause(40)
      }
      return value
    }
    window.webContents.debugger.attach()
    const mouse = (type, x, y, buttons) => window.webContents.debugger.sendCommand('Input.dispatchMouseEvent', { type, x, y, button: 'left', buttons, clickCount: 1 })
    const drag = async (from, to) => {
      await mouse('mouseMoved', from.x, from.y, 0)
      await mouse('mousePressed', from.x, from.y, 1)
      if (to) for (let k = 1; k <= 6; k += 1) await mouse('mouseMoved', from.x + ((to.x - from.x) * k) / 6, from.y + ((to.y - from.y) * k) / 6, 1)
      const end = to ?? from
      await mouse('mouseReleased', end.x, end.y, 0)
      await pause(80)
    }
    const type = (text) => window.webContents.debugger.sendCommand('Input.insertText', { text })
    const press = async (key) => { for (const kind of ['keyDown', 'keyUp']) await window.webContents.debugger.sendCommand('Input.dispatchKeyEvent', { type: kind, key, code: key, windowsVirtualKeyCode: { Enter: 13, Delete: 46, Tab: 9 }[key], ...(kind === 'keyDown' && key === 'Enter' && { text: '\r' }) }) }
    const button = (label) => js(`(() => { const b = [...document.querySelectorAll('button')].find((one) => one.textContent.trim() === ${JSON.stringify(label)}); if (!b) throw new Error('no button ' + ${JSON.stringify(label)}); b.click(); return true })()`)
    const at = (x, y) => js(`(() => { const r = document.querySelector('.page-surface').getBoundingClientRect(); return { x: r.left + r.width * ${x}, y: r.top + r.height * ${y} } })()`)
    const shot = async (name) => { if (process.env.QA_SHOTS) fs.writeFileSync(path.join(process.env.QA_SHOTS, `${name}.png`), (await window.webContents.capturePage()).toPNG()) }
    const dialogOpen = (title) => until(`document.querySelector('[role="dialog"]')?.getAttribute('aria-label') === ${JSON.stringify(title)}`, title)

    await until(`document.querySelector('[data-text-item]') !== null`, 'the document')
    await pause(500)
    const typeInto = (index, text) => js(`document.querySelectorAll('[role="dialog"] input')[${index}].focus(); true`).then(() => type(text))
    const before = fs.readFileSync(source)
    await js(`localStorage.setItem('folio:signatures:v1', '[]'); true`)
    await button('Fill & sign')
    await button('Sign')
    await until(`document.querySelector('.signature-panel, [class*="signature"] canvas') !== null`, 'the signature panel')
    await pause(300)
    const canvas = await js(`(() => { const r = [...document.querySelectorAll('canvas')].find((one) => one.closest('[class*="signature"]')).getBoundingClientRect(); return { x: r.left, y: r.top, w: r.width, h: r.height } })()`)
    await drag({ x: canvas.x + canvas.w * 0.2, y: canvas.y + canvas.h * 0.6 }, { x: canvas.x + canvas.w * 0.8, y: canvas.y + canvas.h * 0.3 })
    await shot('certify-panel')
    await js(`(() => { const b = [...document.querySelectorAll('button')].find((one) => /^(Use|Place|Add)\\b/.test(one.textContent.trim()) && one.closest('[class*="signature"]')); b.click(); return true })()`)
    await pause(400)
    await drag(await at(0.4, 0.6))
    await pause(900)
    assert.equal(await js(`document.querySelector('[role="dialog"]') !== null`), false, 'the signature can be adjusted before anything is asked')
    await drag(await at(0.8, 0.2))
    await dialogOpen('Certify the document too?')
    assert.equal(await js('document.activeElement.textContent'), 'No, only the signature')
    await shot('certify-question')
    await press('Enter')
    await until(`document.querySelector('[role="dialog"]') === null`, 'the answer')
    assert.deepEqual(fs.readdirSync(directory).filter((name) => /certified|p12/.test(name)), [], 'No does nothing')

    await button('Fill & sign')
    await button('Certify…')
    await dialogOpen('Certify a copy')
    await button('Create…')
    await dialogOpen('Create a certificate')
    await typeInto(0, 'Ada Test')
    await typeInto(1, 'test-only-1')
    await typeInto(2, 'test-only-1')
    await shot('certify-create')
    await button('Create and save')
    await dialogOpen('Certify a copy')
    await until(`document.querySelector('.certificate-file strong').textContent === 'Ada Test.p12'`, 'the new certificate')
    await js(`document.querySelector('[role="dialog"] input[type=password]').select(); true`)
    await type('wrong')
    await button('Certify and save copy')
    await until(`/not right/.test(document.querySelector('.dialog-error')?.textContent)`, 'the wrong password')
    await js(`document.querySelector('[role="dialog"] input[type=password]').select(); true`)
    await type('test-only-1')
    await shot('certify-dialog')
    await button('Certify and save copy')
    await until(`/Certified copy saved/.test(document.querySelector('.toast')?.textContent)`, 'the copy')
    const copy = fs.readFileSync(path.join(directory, 'plain (certified).pdf'))
    assert.equal(require('../electron/pdf-signatures.cjs').detectSignatures(copy).intact, true)
    assert.equal(copy.includes('/DocMDP'), false)
    assert.deepEqual(fs.readFileSync(source), before, 'the original is not touched')
    assert.equal(fs.readFileSync(path.join(directory, 'profile', 'certificate.json'), 'utf8').includes('test-only'), false)
    assert.deepEqual(errors, [])
    console.log('certify smoke passed')
    exitCode = 0
  } catch (error) {
    console.error(error)
    if (process.env.QA_SHOTS) await BrowserWindow.getAllWindows()[0]?.webContents.capturePage().then((image) => fs.writeFileSync(path.join(process.env.QA_SHOTS, 'certify-failure.png'), image.toPNG())).catch(() => {})
  }
  fs.rmSync(directory, { recursive: true, force: true })
  app.exit(exitCode)
})
