'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const JSZip = require('../../simple_pdf_source/node_modules/jszip')
const { PDFDocument, StandardFonts } = require('../../simple_pdf_source/node_modules/pdf-lib')
const XLSX = require('../../simple_calc_source/node_modules/xlsx')
const { readTable } = require('../launcher/merge-table.cjs')
const { fillForm, isEncryptedPdf, readForm } = require('../launcher/merge-pdf.cjs')
const { folderWriter } = require('../launcher/merge-main.cjs')
const text = require('../launcher/merge-text.cjs')

const csv = (content, extension = '.csv') => readTable(Buffer.from(content), { extension })
const cells = (table) => table.rows.map((row) => row.cells)

test('CSV and TSV: values stay as written, empty rows are left out, names are made unique', () => {
  const table = csv('\u{feff}Name;Zip;name;;Note\r\n"Berg; Ann";00123;x;;"a ""b""\nc"\r\n;;;;\r\n  ;\r\nLi;1.250,5;;extra;\r\n')
  assert.deepEqual(table.columns, ['Name', 'Zip', 'name (2)', 'Column D', 'Note'])
  assert.deepEqual(cells(table), [['Berg; Ann', '00123', 'x', '', 'a "b"\nc'], ['Li', '1.250,5', '', 'extra', '']])
  assert.deepEqual(cells(csv('A\tB\n1,5\t007', '.tsv')), [['1,5', '007']])
  assert.deepEqual(csv('sep=|\na|b\n1,2|3').columns, ['a', 'b'])
  assert.deepEqual(cells(csv('Name\nAnn\n\nBo')), [['Ann'], ['Bo']])
  assert.deepEqual(csv('').rows, [])
  assert.deepEqual(csv('Name,City').columns, ['Name', 'City'])
})

test('a title above the table is not taken for the column names', () => {
  const table = csv('Customers 2026\n\nName,City\nAnn,Köln')
  assert.deepEqual([table.columns, table.headerRow, table.rows[0].row], [['Name', 'City'], 3, 4])
})

function workbook() {
  const sheet = XLSX.utils.aoa_to_sheet([['Name', 'Zip', 'Date', 'Sum', 'Share', 'Paid', 'Account', 'When', 'Plain'], ['Ann', '00123', 45000, 1234.5, 0.05, true, 1234.5, 45000.5, 0.1], [], ['Bo']])
  Object.entries({ C2: 'm/d/yy', D2: '"$"#,##0.00', E2: '0%', G2: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\)', H2: 'd mmmm yyyy h:mm' }).forEach(([cell, format]) => { sheet[cell].z = format })
  const book = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([]), 'Empty')
  XLSX.utils.book_append_sheet(book, sheet, 'A & B')
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['Secret'], ['x']]), 'Hidden')
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['Other'], [7]]), 'Last')
  book.Workbook = { Sheets: [{ Hidden: 0 }, { Hidden: 0 }, { Hidden: 1 }, { Hidden: 0 }] }
  return book
}

test('workbooks: values as shown, hidden sheets left out, the first sheet with records first', () => {
  for (const type of ['xlsx', 'xls']) {
    const bytes = XLSX.write(workbook(), { type: 'buffer', bookType: type })
    const table = readTable(bytes, { extension: `.${type}` })
    assert.deepEqual(table.sheets, [{ index: 0, name: 'Empty' }, { index: 1, name: 'A & B' }, { index: 3, name: 'Last' }])
    assert.equal(table.sheet, 1)
    assert.deepEqual(cells(table), [['Ann', '00123', '3/15/2023', '$1,234.50', '5%', 'TRUE', '$1,234.50', '15 March 2023 12:00', '0.1'], ['Bo', '', '', '', '', '', '', '', '']])
    assert.deepEqual(table.rows[0].dates, { 2: 45000, 7: 45000.5 })
    assert.equal(table.rows[0].numbers[4], 0.05)
    assert.equal(table.rows[1].row, 4)
    assert.deepEqual(cells(readTable(bytes, { extension: `.${type}`, sheet: 3 })), [['7']])
    assert.throws(() => readTable(bytes, { extension: `.${type}`, sheet: 2 }), { code: 'INVALID' })
  }
})

test('OpenDocument sheets show the text the program saved, or the value in its format', async () => {
  const ods = readTable(XLSX.write(workbook(), { type: 'buffer', bookType: 'ods' }), { extension: '.ods' })
  assert.equal(ods.sheets[1].name, 'A & B')
  assert.deepEqual(ods.rows[0].cells.slice(0, 2), ['Ann', '00123'])
  assert.deepEqual([2, 3, 4, 7].map((index) => ods.rows[0].cells[index]), ['3/15/2023', '$1,234.50', '5%', '3/15/2023 12:00'])
  const sample = path.resolve(__dirname, '..', '..', 'Simple test examples', 'Complex workbook.ods')
  const table = readTable(fs.readFileSync(sample), { extension: '.ods', sheet: 1 })
  assert.equal(table.columns[0], 'Invoice')
  assert.deepEqual(table.rows[0].cells.slice(0, 5), ['INV-00001', '2026-01-01', 'North', '7', '$15.00'])
})

test('damaged and mislabelled data files', () => {
  assert.throws(() => readTable(Buffer.from('Name,City'), { extension: '.xlsx' }), { code: 'DAMAGED' })
  assert.throws(() => readTable(Buffer.from('PK\x03\x04 broken'), { extension: '.xlsx' }), { code: 'DAMAGED' })
  assert.deepEqual(readTable(XLSX.write(workbook(), { type: 'buffer', bookType: 'xlsx' }), { extension: '.csv' }).sheet, 1)
})

test('fields find their columns whatever the case, spaces and punctuation', () => {
  const fields = ['First_Name', 'M_2nd', 'E-Mail', 'form1[0].page[0].ZipCode[0]', 'Straße', 'Nowhere'].map((name) => ({ key: name, name }))
  assert.deepEqual({ ...text.matchFields(fields, ['first name', '2nd', 'email', 'Zip code', 'strasse', 'STRAßE']) },
    { First_Name: 0, M_2nd: 1, 'E-Mail': 2, 'form1[0].page[0].ZipCode[0]': 3, Straße: 5, Nowhere: -1 })
})

test('record ranges', () => {
  assert.deepEqual(text.recordRange('', 3), [0, 1, 2])
  assert.deepEqual(text.recordRange(' 2-3, 5 ,3,', 6), [1, 2, 4])
  assert.deepEqual(text.recordRange('1–2;4', 4), [0, 1, 3])
  for (const wrong of ['0', '3-2', '7', 'x', '1-', ',']) assert.throws(() => text.recordRange(wrong, 6), { code: 'INVALID' })
})

test('file names are safe on every system', () => {
  const name = (pattern, row = ['Ann / Bo', '..', 'x'.repeat(400), 'CON', '']) => text.fileName(text.readPattern(pattern, ['Name', 'Dots', 'Long', 'Reserved', 'Nothing']), row, 7)
  assert.equal(name('{name} letter {n}'), 'Ann Bo letter 7')
  assert.equal(name('../{Dots}/{Name}'), 'Ann Bo')
  assert.equal(name('{Nothing}'), 'Record 7')
  assert.equal(name('{Reserved}'), '_CON')
  assert.equal(name('a:b*c?"<>|\\d. '), 'a b c d')
  assert.ok(Buffer.byteLength(name('{Long}')) <= 180)
  assert.equal(name('{Name}', ['😀'.repeat(100)]), '😀'.repeat(45))
  assert.throws(() => name('{Nmae}'), /\{Nmae\}, but the data has no column/)
  assert.equal(text.suggestPattern(['Id', 'Customer name'], 'Offer {x}.docx'), '{Customer name} Offer x')
  assert.equal(text.suggestPattern([], 'Offer.docx'), 'Offer {n}')
})

test('files get a free name and never replace another', async () => {
  const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-merge-test-'))
  try {
    fs.writeFileSync(path.join(folder, 'Ann.docx'), 'mine')
    fs.writeFileSync(path.join(folder, 'Bo (2).docx'), 'mine too')
    const write = folderWriter(folder)
    for (const name of ['Ann', 'Ann', 'ann', 'Bo', 'Bo']) await write(name, '.docx', Buffer.from('new'))
    const files = fs.readdirSync(folder).sort()
    assert.equal(files.length, 7)
    assert.equal(fs.readFileSync(path.join(folder, 'Ann.docx'), 'utf8'), 'mine')
    assert.equal(fs.readFileSync(path.join(folder, 'Bo (2).docx'), 'utf8'), 'mine too')
    assert.ok(files.includes('Ann (2).docx') && files.includes('Ann (3).docx') && files.includes('Bo (3).docx'))
    fs.rmSync(folder, { recursive: true })
    await assert.rejects(write('x', '.docx', Buffer.from('y')), { code: 'FOLDER' })
  } finally { fs.rmSync(folder, { recursive: true, force: true }) }
})

async function form() {
  const pdf = await PDFDocument.create()
  const page = pdf.addPage([400, 400])
  page.drawText('Form', { x: 20, y: 370, font: await pdf.embedFont(StandardFonts.Helvetica) })
  const fields = pdf.getForm()
  fields.createTextField('person.First Name').addToPage(page, { x: 20, y: 320, width: 200, height: 20 })
  const short = fields.createTextField('Code')
  short.setMaxLength(3)
  short.addToPage(page, { x: 20, y: 290, width: 100, height: 20 })
  fields.createCheckBox('Member').addToPage(page, { x: 20, y: 260, width: 15, height: 15 })
  const color = fields.createRadioGroup('Color')
  color.addOptionToPage('Red', page, { x: 20, y: 230, width: 15, height: 15 })
  color.addOptionToPage('Blue', page, { x: 50, y: 230, width: 15, height: 15 })
  const city = fields.createDropdown('City')
  city.setOptions(['Köln', 'Oslo'])
  city.addToPage(page, { x: 20, y: 200, width: 100, height: 20 })
  const tags = fields.createOptionList('Tags')
  tags.setOptions(['a', 'b', 'c'])
  tags.enableMultiselect()
  tags.addToPage(page, { x: 20, y: 120, width: 100, height: 60 })
  return pdf.save()
}

test('PDF forms: the fields, and values of every kind', async () => {
  const bytes = await form()
  assert.equal(await isEncryptedPdf(bytes), false)
  const { fields } = await readForm(bytes)
  assert.deepEqual(fields.map(({ name, kind }) => [name, kind]), [['person.First Name', 'text'], ['Code', 'text'], ['Member', 'check'], ['Color', 'radio'], ['City', 'choice'], ['Tags', 'choice']])
  assert.equal({ ...text.matchFields(fields, ['x', 'FIRST NAME']) }['person.First Name'], 1)
  const row = { 'person.First Name': 'Ånn ąę <b>', Code: '12345', Member: 'Yes', Color: 'blue', City: 'oslo', Tags: 'c; a' }
  const values = fields.map((field) => ({ name: field.name, ...text.formValue(field, row[field.name]) }))
  assert.ok(values.every(({ fits }) => fits))
  const { bytes: filled, problems } = await fillForm(bytes, values)
  assert.equal(problems.length, 1)
  assert.match(problems[0], /at most 3 characters/)
  const result = (await PDFDocument.load(filled)).getForm()
  assert.equal(result.getTextField('person.First Name').getText(), 'Ånn ąę <b>')
  assert.equal(result.getTextField('Code').getText(), '123')
  assert.equal(result.getCheckBox('Member').isChecked(), true)
  assert.equal(result.getRadioGroup('Color').getSelected(), 'Blue')
  assert.deepEqual(result.getDropdown('City').getSelected(), ['Oslo'])
  assert.deepEqual(result.getOptionList('Tags').getSelected().sort(), ['a', 'c'])
  const [, , member, color] = fields
  for (const [value, expected] of [['x', true], ['1', true], ['', false], ['No', false]]) assert.deepEqual(text.formValue(member, value), { value: expected, fits: true })
  assert.equal(text.formValue(member, 'perhaps').fits, false)
  assert.equal(text.formValue(color, 'Green').fits, false)
})

test('a PDF without fields is refused with what to do', async () => {
  const pdf = await PDFDocument.create()
  pdf.addPage()
  await assert.rejects(readForm(await pdf.save()), { code: 'NO_FIELDS', message: /no form fields/ })
  await assert.rejects(isEncryptedPdf(Buffer.from('%PDF-1.4 nothing')), { code: 'DAMAGED' })
})
