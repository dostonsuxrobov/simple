'use strict'

// Combines a protected PDF in the real launcher window: a wrong password, the right one, and Cancel.
//   xvfb-run -a <electron> --no-sandbox --ozone-platform=x11 scripts/combine-password-smoke.cjs
//   (after scripts/sync-build.cjs; QA_SHOTS=folder keeps pictures)
const { app, BrowserWindow, dialog } = require('electron')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const { pathToFileURL } = require('node:url')
const { PDFDocument } = require('../../simple_pdf_source/node_modules/pdf-lib')

const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-combine-password-'))
process.env.SIMPLE_IO_JOURNAL_DIR = path.join(directory, 'journal')
process.env.SIMPLE_USER_DATA_DIR = path.join(directory, 'profile')
app.setPath('userData', path.join(directory, 'profile', 'launcher'))
const [locked, plain, target] = ['locked.pdf', 'plain.pdf', 'Combined.pdf'].map((name) => path.join(directory, name))
dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [locked, plain] })
dialog.showSaveDialog = async () => ({ canceled: false, filePath: target })
const launched = []
require('../electron/launch.cjs').launchDetached = async (list) => { launched.push(...list) }
const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms))

app.whenReady().then(async () => {
  let exitCode = 1
  try {
    const pdf = await PDFDocument.create()
    pdf.addPage([300, 300])
    const bytes = await pdf.save()
    fs.writeFileSync(plain, bytes)
    const mupdf = await import(pathToFileURL(require('../launcher/combine-host.cjs').mupdfPath()).href)
    const document = mupdf.Document.openDocument(bytes, 'application/pdf')
    fs.writeFileSync(locked, document.saveToBuffer('encrypt=aes-256,user-password=open,owner-password=own').asUint8Array())
    require('../launcher/main.cjs')
    let window
    while (!(window = BrowserWindow.getAllWindows()[0])) await pause(20)
    const js = (code) => window.webContents.executeJavaScript(code)
    const until = async (code, label) => {
      const deadline = Date.now() + 15_000
      while (!(await js(code))) {
        if (Date.now() > deadline) throw new Error(`Timed out: ${label}; ${await js("document.querySelector('#combine-message')?.textContent")}`)
        await pause(40)
      }
    }
    while (window.webContents.isLoading()) await pause(20)
    window.webContents.debugger.attach()
    const enter = async (text) => {
      await window.webContents.debugger.sendCommand('Input.insertText', { text })
      for (const type of ['keyDown', 'keyUp']) await window.webContents.debugger.sendCommand('Input.dispatchKeyEvent', { type, key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13, ...(type === 'keyDown' && { text: '\r' }) })
    }
    const asking = (wrong) => until(`document.querySelector('#password-dialog').open && document.querySelector('#password-wrong').hidden === ${!wrong} && document.activeElement.id === 'password-input'`, 'the password question')
    const shot = async (name) => { if (process.env.QA_SHOTS) { await pause(200); fs.writeFileSync(path.join(process.env.QA_SHOTS, `${name}.png`), (await window.webContents.capturePage()).toPNG()) } }

    await js("document.querySelector('#combine').click(); document.querySelector('#combine-add').click()")
    await until("document.querySelectorAll('#combine-list li').length === 2", 'two files')
    await js("document.querySelector('#combine-save').click()")
    await asking(false)
    await js("document.querySelector('#password-cancel').click()")
    await until("/no password was entered/.test(document.querySelector('#combine-message').textContent)", 'cancelled')
    assert.equal(fs.existsSync(target), false)

    await js("document.querySelector('#combine-save').click()")
    await asking(false)
    await enter('wrong')
    await asking(true)
    await shot('combine-password')
    await enter('open')
    await until("/Combined\\.pdf/.test(document.querySelector('#combine-message').textContent)", 'combined')
    assert.equal((await PDFDocument.load(fs.readFileSync(target))).getPageCount(), 2)
    assert.deepEqual(launched, [target])
    console.log('combine password smoke: ok')
    exitCode = 0
  } catch (error) {
    console.error(error)
  } finally {
    fs.rmSync(directory, { recursive: true, force: true })
    app.exit(exitCode)
  }
})
