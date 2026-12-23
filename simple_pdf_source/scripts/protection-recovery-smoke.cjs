'use strict'

// A crash with unsaved changes in a protected PDF: the copy is encrypted, and restoring asks for the password.
//   xvfb-run -a node_modules/electron/dist/electron --no-sandbox --ozone-platform=x11 scripts/protection-recovery-smoke.cjs
const { app, BrowserWindow, dialog } = require('electron')
const assert = require('node:assert/strict')
const { spawnSync } = require('node:child_process')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')

const crashing = Boolean(process.env.RECOVERY_SMOKE_DIR)
const directory = process.env.RECOVERY_SMOKE_DIR || fs.mkdtempSync(path.join(os.tmpdir(), 'simple-pdf-recovery-'))
const source = path.join(directory, 'mine.pdf')
app.setAppPath(path.resolve(__dirname, '..'))
app.setPath('userData', path.join(directory, 'profile'))
dialog.showSaveDialog = async () => { throw new Error('Save must not ask for a place') }
const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms))

async function drive() {
  require('../electron/main.cjs')
  let window
  while (!(window = BrowserWindow.getAllWindows()[0])) await pause(20)
  window.setBounds({ x: 0, y: 0, width: 1240, height: 860 })
  const js = (code) => window.webContents.executeJavaScript(code)
  const until = async (code, label) => {
    const deadline = Date.now() + 20_000
    let value
    while (!(value = await js(code))) {
      if (Date.now() > deadline) throw new Error(`Timed out: ${label}; ${await js('document.body.innerText.slice(0, 600)')}`)
      await pause(40)
    }
    return value
  }
  window.webContents.debugger.attach()
  const send = (method, parameters) => window.webContents.debugger.sendCommand(method, parameters)
  const password = async (text) => {
    await until("document.querySelector('[role=dialog][aria-label=\"Password required\"]') && document.activeElement?.type === 'password' && document.activeElement.value === ''", 'the password question')
    await send('Input.insertText', { text })
    for (const type of ['keyDown', 'keyUp']) await send('Input.dispatchKeyEvent', { type, key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13, ...(type === 'keyDown' && { text: '\r' }) })
  }
  const button = (label) => until(`(() => { const b = [...document.querySelectorAll('button')].find((one) => one.textContent.trim() === ${JSON.stringify(label)}); b?.click(); return Boolean(b) })()`, label)
  return { js, until, password, button, send }
}

app.whenReady().then(async () => {
  let exitCode = 1
  try {
    if (crashing) {
      process.argv.push(source)
      const { until, password, button } = await drive()
      await password('open')
      await until("document.querySelector('[data-text-item]') !== null", 'the document')
      await button('Organize')
      await button('Duplicate')
      const folder = path.join(directory, 'profile', 'recovery')
      const deadline = Date.now() + 20_000
      while (!(fs.existsSync(folder) && fs.readdirSync(folder, { recursive: true }).some((name) => name.endsWith('manifest.json')))) { if (Date.now() > deadline) throw new Error('no recovery copy'); await pause(100) }
      process.kill(process.pid, 'SIGKILL')
      return
    }
    const { encryptedPdf } = require('../tests/helpers/encrypted-fixtures.cjs')
    fs.writeFileSync(source, await encryptedPdf('My secret', 'encrypt=aes-256,user-password=open,owner-password=own'))
    const crashed = spawnSync(process.execPath, ['--no-sandbox', '--ozone-platform=x11', __filename], { env: { ...process.env, RECOVERY_SMOKE_DIR: directory }, encoding: 'utf8', timeout: 60_000 })
    assert.equal(crashed.signal, 'SIGKILL', crashed.stderr)
    const { js, until, password, button, send } = await drive()
    await button('Restore')
    await password('guess')
    await until("document.querySelector('[role=dialog]')?.textContent.includes('incorrect')", 'a second try')
    await password('own')
    await until("document.querySelector('.document-notice')?.textContent.includes('keeps its password') && document.querySelector('[data-text-item]') !== null", 'the restored document')
    assert.equal(await js("document.querySelector('.document-title').textContent"), 'mine.pdf')
    for (const type of ['keyDown', 'keyUp']) await send('Input.dispatchKeyEvent', { type, key: 's', code: 'KeyS', modifiers: 2, windowsVirtualKeyCode: 83 })
    await until("document.querySelector('.toast')?.textContent.includes('Saved with its password')", 'saved')
    const { unlockPdf } = require('../electron/pdf-unlock.cjs')
    assert.equal((await unlockPdf(fs.readFileSync(source), '')).status, 'needs-password')
    const { data } = await unlockPdf(fs.readFileSync(source), 'open')
    assert.equal((await require('pdf-lib').PDFDocument.load(data)).getPageCount(), 2)
    console.log('protection recovery smoke: ok')
    exitCode = 0
  } catch (error) {
    console.error(error)
  }
  if (!crashing) fs.rmSync(directory, { recursive: true, force: true })
  app.exit(exitCode)
})
