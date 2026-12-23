'use strict'

// Opens, edits, saves, re-protects and unprotects PDFs with passwords in the real app, and adds protected files.
//   xvfb-run -a node_modules/electron/dist/electron --no-sandbox --ozone-platform=x11 scripts/protection-smoke.cjs
//   (after npm run build:web; QA_SHOTS=folder keeps pictures)
const { app, BrowserWindow, dialog } = require('electron')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const { encryptedPdf } = require('../tests/helpers/encrypted-fixtures.cjs')
const { unlockPdf } = require('../electron/pdf-unlock.cjs')

const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-pdf-protection-'))
const source = path.join(directory, 'mine.pdf')
const restricted = path.join(directory, 'restricted.pdf')
const addition = path.join(directory, 'addition.pdf')
const copy = path.join(directory, 'copy.pdf')
app.setAppPath(path.resolve(__dirname, '..'))
app.setPath('userData', path.join(directory, 'profile'))
const saveDialogs = []
dialog.showSaveDialog = async (...args) => { saveDialogs.push(args.at(-1)); return { canceled: false, filePath: copy } }
const openAnswers = []
dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [openAnswers.shift()] })
const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms))

app.whenReady().then(async () => {
  let exitCode = 1
  try {
    fs.writeFileSync(source, await encryptedPdf('My secret', 'encrypt=aes-256,user-password=open,owner-password=own'))
    fs.writeFileSync(restricted, await encryptedPdf('Do not change', 'encrypt=aes-128,owner-password=own,permissions=-44'))
    fs.writeFileSync(addition, await encryptedPdf('Added page', 'encrypt=aes-256,user-password=more,owner-password=own'))
    process.argv.push(source)
    require('../electron/main.cjs')
    let window
    while (!(window = BrowserWindow.getAllWindows()[0])) await pause(20)
    window.setBounds({ x: 0, y: 0, width: 1240, height: 860 })
    const errors = []
    window.webContents.on('console-message', (event) => { if (['error', 'warning'].includes(event.level)) errors.push(event.message) })
    const js = (code) => window.webContents.executeJavaScript(code)
    const until = async (code, label) => {
      const deadline = Date.now() + 15_000
      let value
      while (!(value = await js(code))) {
        if (Date.now() > deadline) throw new Error(`Timed out: ${label}; title: ${await js("document.querySelector('.document-title')?.textContent")}; errors: ${errors.slice(1)}; toast: ${await js("document.querySelector('.toast')?.textContent")}; dialog: ${await js("document.querySelector('[role=dialog]')?.textContent")}`)
        await pause(40)
      }
      return value
    }
    const attach = () => window.webContents.debugger.attach()
    attach()
    const type = (text) => window.webContents.debugger.sendCommand('Input.insertText', { text })
    const press = async (key, modifiers = 0) => { for (const kind of ['keyDown', 'keyUp']) await window.webContents.debugger.sendCommand('Input.dispatchKeyEvent', { type: kind, key, code: key.length === 1 ? `Key${key.toUpperCase()}` : key, modifiers, windowsVirtualKeyCode: { Enter: 13, Tab: 9, s: 83 }[key], ...(kind === 'keyDown' && key === 'Enter' && { text: '\r' }) }) }
    const button = (label) => js(`(() => { const b = [...document.querySelectorAll('[role="dialog"] button, button')].find((one) => one.textContent.trim() === ${JSON.stringify(label)}); if (!b) throw new Error('no button ' + ${JSON.stringify(label)}); b.click(); return true })()`)
    const shot = async (name) => { if (process.env.QA_SHOTS) fs.writeFileSync(path.join(process.env.QA_SHOTS, `${name}.png`), (await window.webContents.capturePage()).toPNG()) }
    const dialogOpen = (title) => until(`document.querySelector('[role="dialog"]')?.getAttribute('aria-label') === ${JSON.stringify(title)} && document.activeElement?.matches('[role="dialog"] input')`, title)
    const noDialog = () => until(`!document.querySelector('[role="dialog"], .busy-overlay, .document-update-guard')`, 'no dialog')
    const notice = (text) => until(`document.querySelector('.document-notice')?.textContent.includes(${JSON.stringify(text)})`, `notice: ${text}`)
    const toast = (text) => until(`document.querySelector('.toast')?.textContent.includes(${JSON.stringify(text)})`, `toast: ${text}`)
    const status = async (file, password) => (await unlockPdf(fs.readFileSync(file), password)).status
    const recovery = () => fs.readdirSync(path.join(directory, 'profile'), { recursive: true, withFileTypes: true }).filter((entry) => entry.isFile() && /recovery/i.test(entry.parentPath)).map((entry) => path.join(entry.parentPath, entry.name))

    // Open with a wrong and the right password.
    await dialogOpen('Password required')
    await type('nope')
    await press('Enter')
    await until("document.querySelector('[role=dialog]')?.textContent.includes('incorrect') && document.activeElement?.value === ''", 'a second try')
    await type('open')
    await press('Enter')
    await until("document.querySelector('[data-text-item]') !== null", 'the document')
    await notice('Save keeps its password')
    await shot('protected-open')

    // Turn the page, see that the recovery copy is encrypted, and save over the file.
    openAnswers.push(addition)
    await button('Organize')
    await until("[...document.querySelectorAll('button')].some((one) => /^(Add|Insert)/.test(one.textContent.trim()))", 'organize')
    await shot('protected-organize')
    await js("[...document.querySelectorAll('button')].find((one) => /^(Add|Insert)/.test(one.textContent.trim())).click()")
    await dialogOpen('Password required')
    assert.match(await js("document.querySelector('[role=dialog]').textContent"), /addition\.pdf/)
    await pause(250)
    await shot('protected-add')
    await type('more')
    await press('Enter')
    await noDialog()
    await until("document.querySelectorAll('.organize-page, .organize-item, [data-organize-page]').length !== 1", 'two pages')
    const deadline = Date.now() + 15_000
    while (!recovery().some((file) => file.endsWith('manifest.json') && fs.readFileSync(file, 'utf8').includes('base.sealed'))) { if (Date.now() > deadline) throw new Error(`no sealed recovery copy: ${recovery()} ${errors}`); await pause(200) }
    for (const file of recovery()) assert.equal(/My secret|Added page|%PDF-1\.\d[\s\S]*\/Type\s*\/Page\b/.test(fs.readFileSync(file, 'latin1')), false, file)
    await press('s', 2)
    await toast('Saved with its password')
    assert.equal(saveDialogs.length, 0, 'it is saved in its own place')
    assert.deepEqual([await status(source, ''), await status(source, 'open'), await status(source, 'own')], ['needs-password', 'unlocked', 'unlocked'])

    // A new password.
    await button('Protect')
    await dialogOpen('Change the protection')
    await type('new, "one"')
    await press('Tab')
    await type('new, "one"')
    await shot('protected-change')
    await press('Enter')
    await toast('protected from the next save on')
    assert.equal(await status(source, 'open'), 'unlocked', 'not before saving')
    await press('s', 2)
    await toast('Saved with its password')
    assert.deepEqual([await status(source, 'open'), await status(source, 'own'), await status(source, 'new, "one"')], ['wrong-password', 'wrong-password', 'unlocked'])

    // No password any more.
    await button('Protect')
    await dialogOpen('Change the protection')
    await button('Remove protection')
    await toast('without protection')
    await press('s', 2)
    await toast('Saved successfully')
    assert.equal(await status(source, ''), 'none')
    assert.equal(await js("document.querySelector('.document-notice') === null"), true)

    // The first password of a document with unsaved changes: its readable recovery copy goes at once.
    const manifests = () => recovery().filter((file) => file.endsWith('manifest.json')).map((file) => fs.readFileSync(file, 'utf8')).join()
    const copied = async (part) => { const end = Date.now() + 20_000; while (!manifests().includes(part)) { if (Date.now() > end) throw new Error(`no ${part}: ${manifests()}`); await pause(100) } }
    await button('Duplicate')
    await copied('base.pdf')
    await button('Protect')
    await dialogOpen('Protect with a password')
    await type('first')
    await press('Tab')
    await type('first')
    await press('Enter')
    await toast('protected from the next save on')
    await copied('base.sealed')
    assert.deepEqual(recovery().filter((file) => /base\.pdf|edits\.json/.test(file)), [])
    await press('s', 2)
    await toast('Saved with its password')
    assert.equal(await status(source, 'first'), 'unlocked')

    // A restricted file: its restrictions stay, and Save makes a copy.
    window.webContents.send('file:open-external', restricted)
    const first = window
    while (!(window = BrowserWindow.getAllWindows().find((one) => one !== first))) await pause(20)
    window.setBounds({ x: 0, y: 0, width: 1240, height: 860 })
    attach()
    await until("document.querySelector('.document-title')?.textContent === 'restricted.pdf'", 'the restricted file')
    await notice('Save makes a copy')
    await shot('restricted-open')
    await button('Protect')
    await dialogOpen('Change the protection')
    await shot('restricted-change')
    await type('guess')
    await button('Remove protection')
    await until("document.querySelector('.dialog-error')?.textContent.includes('not the password')", 'refused')
    await button('Cancel')
    await noDialog()
    await press('s', 2)
    await toast('Saved')
    assert.equal(saveDialogs.length, 1)
    assert.match(fs.readFileSync(copy, 'latin1'), /\/P -44/)
    assert.deepEqual(errors.filter((message) => !/font|Autofill|Security Warning/i.test(message)), [])
    console.log('protection smoke: ok')
    exitCode = 0
  } catch (error) {
    console.error(error)
  } finally {
    fs.rmSync(directory, { recursive: true, force: true })
    app.exit(exitCode)
  }
})
