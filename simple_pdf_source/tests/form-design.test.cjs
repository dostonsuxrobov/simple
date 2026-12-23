'use strict'

const assert = require('node:assert/strict')
const test = require('node:test')
const { PDFArray, PDFDict, PDFDocument, PDFName } = require('pdf-lib')
const { loadMain } = require('./helpers/electron-harness.cjs')

async function blank(rotation = 0) {
  const pdf = await PDFDocument.create()
  const page = pdf.addPage([400, 500])
  page.node.set(PDFName.of('Rotate'), pdf.context.obj(rotation))
  return new Uint8Array(await pdf.save())
}

const main = loadMain()
const change = (bytes, operation) => main.invoke('pdf:mutate', bytes, { type: 'form-field', pageIndex: 0, ...operation })

async function widgets(bytes) {
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const pdf = await pdfjs.getDocument({ data: new Uint8Array(bytes), disableWorker: true, isEvalSupported: false, verbosity: 0 }).promise
  try { return (await (await pdf.getPage(1)).getAnnotations()).filter((one) => one.subtype === 'Widget') } finally { await pdf.destroy() }
}

const fill = async (bytes, values) => {
  const report = await main.invoke('pdf:flatten-overlays', bytes, [], values, { report: true })
  assert.deepEqual(report.failures, [])
  return report.data
}

test('every kind of field can be added, filled in and read back', async () => {
  let bytes = await blank()
  bytes = await change(bytes, { action: 'add', kind: 'text', name: 'Full name', tooltip: 'As in the passport', required: true, maxLength: 40, rect: { x: 40, y: 440, width: 200, height: 20 } })
  bytes = await change(bytes, { action: 'add', kind: 'text', name: 'Notes', multiline: true, rect: { x: 40, y: 340, width: 200, height: 80 } })
  bytes = await change(bytes, { action: 'add', kind: 'checkbox', name: 'Agree', rect: { x: 40, y: 310, width: 14, height: 14 } })
  bytes = await change(bytes, { action: 'add', kind: 'dropdown', name: 'City', options: ['Ташкент', 'London', ' ', 'London'], rect: { x: 40, y: 280, width: 120, height: 20 } })
  bytes = await change(bytes, { action: 'add', kind: 'list', name: 'Days', options: ['Mon', 'Tue', 'Среда'], multiselect: true, rect: { x: 40, y: 200, width: 120, height: 60 } })
  for (const [value, y] of [['Yes', 170], ['No', 150]]) bytes = await change(bytes, { action: 'add', kind: 'radio', name: 'Answer', value, rect: { x: 40, y, width: 14, height: 14 } })

  const found = await widgets(bytes)
  assert.deepEqual(found.map((one) => one.fieldName), ['Full name', 'Notes', 'Agree', 'City', 'Days', 'Answer', 'Answer'])
  assert.equal(found[0].alternativeText, 'As in the passport')
  assert.equal(found[0].required ?? Boolean(found[0].fieldFlags & 2), true)
  assert.equal(found[0].maxLen, 40)
  assert.equal(found[1].multiLine, true)
  assert.deepEqual(found[3].options.map((one) => one.displayValue), ['Ташкент', 'London'])
  assert.notEqual(found[5].buttonValue, found[6].buttonValue)

  const filled = await fill(bytes, { 'Full name': 'Анна Müller', Agree: true, City: 'Ташкент', Days: ['Mon', 'Среда'], Answer: found[6].buttonValue })
  const form = (await PDFDocument.load(filled)).getForm()
  assert.equal(form.getTextField('Full name').getText(), 'Анна Müller')
  assert.equal(form.getCheckBox('Agree').isChecked(), true)
  assert.deepEqual(form.getDropdown('City').getSelected(), ['Ташкент'])
  assert.deepEqual(form.getOptionList('Days').getSelected(), ['Mon', 'Среда'])
  assert.equal(form.getRadioGroup('Answer').getSelected(), 'No')
})

test('fields are renamed, changed, moved and removed; typed values stay', async () => {
  let bytes = await blank()
  bytes = await change(bytes, { action: 'add', kind: 'text', name: 'First', rect: { x: 40, y: 440, width: 200, height: 20 } })
  bytes = await change(bytes, { action: 'add', kind: 'dropdown', name: 'Size', options: ['S', 'M'], rect: { x: 40, y: 400, width: 100, height: 20 } })
  bytes = await fill(bytes, { First: 'Привет', Size: 'M' })
  const [first, size] = await widgets(bytes)
  bytes = await change(bytes, { action: 'edit', ref: first.id, name: 'Given name', multiline: true, required: true })
  bytes = await change(bytes, { action: 'move', ref: first.id, rect: { x: 60, y: 300, width: 250, height: 50 } })
  bytes = await change(bytes, { action: 'edit', ref: size.id, options: ['S', 'M', 'L'] })
  let found = await widgets(bytes)
  assert.deepEqual(found.map((one) => [one.fieldName, one.fieldValue]), [['Given name', 'Привет'], ['Size', ['M']]])
  assert.deepEqual(found[0].rect, [60, 300, 310, 350])
  bytes = await change(bytes, { action: 'edit', ref: size.id, options: ['S', 'L'] })
  found = await widgets(bytes)
  assert.equal(found[1].fieldValue?.length || 0, 0, 'a choice that no longer exists is not kept as the answer')
  await assert.rejects(change(bytes, { action: 'edit', ref: size.id, name: 'Given name' }), /already a field called/)
  await assert.rejects(change(bytes, { action: 'edit', ref: first.id, maxLength: 3 }), /already holds more than 3/)
  bytes = await change(bytes, { action: 'delete', ref: first.id })
  bytes = await change(bytes, { action: 'delete', ref: size.id })
  assert.deepEqual(await widgets(bytes), [])
  const pdf = await PDFDocument.load(bytes)
  assert.equal(pdf.getForm().getFields().length, 0)
  await assert.rejects(change(bytes, { action: 'delete', ref: size.id }), /no longer in the document/)
})

test('a radio button can be removed and another added without two sharing a state', async () => {
  let bytes = await blank()
  for (const [index, value] of ['A', 'B', 'C'].entries()) bytes = await change(bytes, { action: 'add', kind: 'radio', name: 'Pick', value, rect: { x: 40, y: 400 - index * 20, width: 12, height: 12 } })
  let found = await widgets(bytes)
  bytes = await fill(bytes, { Pick: found[0].buttonValue })
  bytes = await change(bytes, { action: 'delete', ref: found[0].id })
  bytes = await change(bytes, { action: 'add', kind: 'radio', name: 'Pick', value: 'D', rect: { x: 40, y: 200, width: 12, height: 12 } })
  found = await widgets(bytes)
  assert.equal(new Set(found.map((one) => one.buttonValue)).size, 3)
  assert.equal((await PDFDocument.load(bytes)).getForm().getRadioGroup('Pick').getSelected(), undefined)
  for (const [index, value] of ['B', 'C', 'D'].entries()) {
    const filled = await fill(bytes, { Pick: found[index].buttonValue })
    assert.equal((await PDFDocument.load(filled)).getForm().getRadioGroup('Pick').getSelected(), value)
  }
  await assert.rejects(change(bytes, { action: 'add', kind: 'radio', name: 'Pick', value: 'D', rect: { x: 40, y: 100, width: 12, height: 12 } }), /already has the choice/)
})

test('names must be free, areas large enough, and LiveCycle forms stay as they are', async () => {
  let bytes = await blank()
  const rect = { x: 40, y: 440, width: 100, height: 20 }
  bytes = await change(bytes, { action: 'add', kind: 'text', name: 'Address.Street', rect })
  await assert.rejects(change(bytes, { action: 'add', kind: 'checkbox', name: 'Address.Street', rect }), /already a field called/)
  await assert.rejects(change(bytes, { action: 'add', kind: 'text', name: 'Address', rect }), /already a field called/)
  await assert.rejects(change(bytes, { action: 'add', kind: 'text', name: ' ', rect }), /Give the field a name/)
  await assert.rejects(change(bytes, { action: 'add', kind: 'text', name: 'Small', rect: { ...rect, height: 2 } }), /larger area/)
  await assert.rejects(change(bytes, { action: 'add', kind: 'list', name: 'Empty', options: [], rect }), /at least one choice/)
  const pdf = await PDFDocument.load(bytes)
  pdf.catalog.lookup(PDFName.of('AcroForm'), PDFDict).set(PDFName.of('XFA'), PDFArray.withContext(pdf.context))
  await assert.rejects(change(new Uint8Array(await pdf.save()), { action: 'add', kind: 'text', name: 'More', rect }), /LiveCycle/)
})

test('on a turned page the field keeps the drawn area and reads upright', async () => {
  for (const rotation of [90, 180, 270]) {
    const bytes = await change(await blank(rotation), { action: 'add', kind: 'text', name: 'Side', rotation, rect: { x: 100, y: 100, width: 20, height: 150 } })
    const [field] = await widgets(bytes)
    assert.deepEqual(field.rect, [100, 100, 120, 250])
    assert.equal(field.rotation, rotation)
  }
})
