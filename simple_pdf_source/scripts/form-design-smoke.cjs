'use strict'

// Makes a form in the real app with the mouse and keyboard, fills it in, saves it and reads the file.
//   xvfb-run -a node_modules/electron/dist/electron --no-sandbox --ozone-platform=x11 scripts/form-design-smoke.cjs
//   (after npm run build:web; QA_SHOTS=folder keeps pictures)
const { app, BrowserWindow, dialog } = require('electron')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const { PDFDocument } = require('pdf-lib')

const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-pdf-form-'))
const source = path.join(directory, 'plain.pdf')
app.setAppPath(path.resolve(__dirname, '..'))
app.setPath('userData', path.join(directory, 'profile'))
dialog.showSaveDialog = async () => ({ canceled: false, filePath: path.join(directory, 'form.pdf') })
const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms))

app.whenReady().then(async () => {
  let exitCode = 1
  try {
    const pdf = await PDFDocument.create()
    pdf.addPage([420, 560]).drawText('Registration', { x: 40, y: 510, size: 20 })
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
    const boxOf = (name, x = 0.5, y = 0.5) => js(`(() => { const r = document.querySelector('[data-field-box="${name}"]').getBoundingClientRect(); return { x: r.left + r.width * ${x}, y: r.top + r.height * ${y} } })()`)
    const boxes = (count) => until(`document.querySelectorAll('[data-field-box]').length === ${count} && !document.querySelector('.document-update-guard, .busy-overlay, [role="dialog"]')`, `${count} fields`).then(() => pause(250))
    const shot = async (name) => { if (process.env.QA_SHOTS) fs.writeFileSync(path.join(process.env.QA_SHOTS, `${name}.png`), (await window.webContents.capturePage()).toPNG()) }
    const dialogOpen = (title) => until(`document.querySelector('[role="dialog"]')?.getAttribute('aria-label') === ${JSON.stringify(title)}`, title)

    await until(`document.querySelector('[data-text-item]') !== null`, 'the document')
    await pause(500)
    await button('Forms')
    await pause(600)

    // A click puts a field of the usual size; Enter confirms the dialog.
    await drag(await at(0.12, 0.2))
    await dialogOpen('Add text field')
    await type('Full name')
    await shot('form-dialog')
    await press('Enter')
    await boxes(1)

    await button('Dropdown')
    await drag(await at(0.12, 0.27), await at(0.5, 0.31))
    await dialogOpen('Add dropdown')
    await type('Size')
    await press('Tab')
    await type('Small\nLarge\nБольшой')
    await button('Add')
    await boxes(2)

    await button('Option button')
    for (const [index, choice] of ['Yes', 'No'].entries()) {
      await drag(await at(0.14 + index * 0.1, 0.4))
      await dialogOpen('Add option button')
      if (!index) { await type('Member'); await press('Tab') }
      await type(choice)
      await press('Enter')
      await boxes(3 + index)
    }

    await button('Check box')
    await drag(await at(0.14, 0.5))
    await dialogOpen('Add check box')
    await type('Terms')
    await press('Enter')
    await boxes(5)
    await shot('form-design')

    // Move, resize, change, remove.
    const before = await boxOf('Full name', 0, 0)
    await drag(await boxOf('Full name'), await boxOf('Full name', 0.5, 2))
    await until(`Math.abs(document.querySelector('[data-field-box="Full name"]').getBoundingClientRect().top - ${before.y}) > 15 && !document.querySelector('.document-update-guard')`, 'the move')
    await pause(300)
    const width = await js(`document.querySelector('[data-field-box="Full name"]').getBoundingClientRect().width`)
    await drag(await boxOf('Full name', 1, 1), await boxOf('Full name', 1.3, 1))
    await until(`document.querySelector('[data-field-box="Full name"]').getBoundingClientRect().width > ${width * 1.2} && !document.querySelector('.document-update-guard')`, 'the resize')
    await pause(300)
    await drag(await boxOf('Terms'))
    await dialogOpen('Change check box')
    await type('Accepts terms')
    await press('Enter')
    await until(`document.querySelector('[data-field-box="Accepts terms"]') !== null`, 'the new name')
    await pause(300)

    // Fill it in, rename a field that has been typed in, save.
    await button('Try it')
    await until(`document.querySelector('[data-form-field="Full name"]') !== null`, 'the form')
    await js(`document.querySelector('[data-form-field="Full name"]').focus(); true`)
    await type('Ada Lovelace')
    await js(`document.querySelectorAll('[data-form-field="Member"]')[1].click(); document.querySelector('[data-form-field="Accepts terms"]').click(); true`)
    await shot('form-filled')
    await button('Text field')
    await drag(await boxOf('Full name'))
    await dialogOpen('Change text field')
    await type('Name')
    await press('Enter')
    await until(`document.querySelector('[data-field-box="Name"]') !== null`, 'the renamed field')
    await pause(300)
    await js(`document.querySelector('[data-field-box="Size"]').focus(); true`)
    await press('Delete')
    await boxes(4)
    await js(`document.querySelector('button[aria-label="Undo (Ctrl+Z)"]').click(); true`)
    await boxes(5)
    await js(`window.dispatchEvent(new KeyboardEvent('keydown', { key: 's', ctrlKey: true, bubbles: true })); true`)
    await until(`document.querySelector('.titlebar .dirty-dot, .titlebar [aria-label*="nsaved"]') === null`, 'the save')
    await pause(1200)

    const target = fs.existsSync(path.join(directory, 'form.pdf')) ? path.join(directory, 'form.pdf') : source
    const form = (await PDFDocument.load(fs.readFileSync(target))).getForm()
    assert.deepEqual(form.getFields().map((field) => field.getName()).sort(), ['Accepts terms', 'Member', 'Name', 'Size'])
    assert.equal(form.getTextField('Name').getText(), 'Ada Lovelace')
    assert.equal(form.getRadioGroup('Member').getSelected(), 'No')
    assert.equal(form.getCheckBox('Accepts terms').isChecked(), true)
    assert.deepEqual(form.getDropdown('Size').getOptions(), ['Small', 'Large', 'Большой'])
    assert.deepEqual(errors, [])
    console.log('form design smoke passed')
    exitCode = 0
  } catch (error) {
    console.error(error)
    if (process.env.QA_SHOTS) await BrowserWindow.getAllWindows()[0]?.webContents.capturePage().then((image) => fs.writeFileSync(path.join(process.env.QA_SHOTS, 'form-failure.png'), image.toPNG())).catch(() => {})
  }
  fs.rmSync(directory, { recursive: true, force: true })
  app.exit(exitCode)
})
