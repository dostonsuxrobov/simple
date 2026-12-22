'use strict'

// Worksheet content ExcelJS leaves out or changes: what a hand-written package holds must
// still be there after open, edit and save, or be named in a warning.
const assert = require('node:assert/strict')
const ExcelJS = require('exceljs')
const JSZip = require('jszip')
const { importWorkbookBytes, serializeWorkbook } = require('../electron/workbooks.cjs')

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

async function rewrite(zip, name, change) {
  const before = await zip.file(name).async('string')
  const after = change(before)
  assert.notEqual(after, before, `the fixture changes ${name}`)
  zip.file(name, after)
}

async function fixture() {
  const book = new ExcelJS.Workbook()
  const sheet = book.addWorksheet('Main')
  book.addWorksheet('Lists').getCell('A1').value = 'one'
  sheet.getCell('A1').value = 1
  sheet.getCell('C3').note = 'on an empty cell'
  sheet.getCell('A2').value = 'x'
  sheet.getCell('A2').note = 'on a value'
  sheet.addTable({ name: 'Tbl', ref: 'E20', headerRow: true, columns: [{ name: 'N' }, { name: 'V' }, { name: 'W' }], rows: [[1, 2, 'a'], [2, 4, 'b']] })
  sheet.getRow(5).addPageBreak()
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer())
  // Notes the way openpyxl stores them: another folder, absolute targets.
  zip.file('xl/comments/comment1.xml', await zip.file('xl/comments1.xml').async('string'))
  zip.file('xl/drawings/commentsDrawing1.vml', await zip.file('xl/drawings/vmlDrawing1.vml').async('string'))
  zip.remove('xl/comments1.xml')
  zip.remove('xl/drawings/vmlDrawing1.vml')
  await rewrite(zip, '[Content_Types].xml', (xml) => xml.replace('/xl/comments1.xml', '/xl/comments/comment1.xml')
    .replace('</Types>', '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>'))
  await rewrite(zip, 'xl/worksheets/_rels/sheet1.xml.rels', (xml) => xml.replace('../comments1.xml', '/xl/comments/comment1.xml')
    .replace('../drawings/vmlDrawing1.vml', '/xl/drawings/commentsDrawing1.vml').replace('../tables/table1.xml', '/xl/tables/table1.xml')
    .replace('</Relationships>', `<Relationship Id="rLink" Type="${REL}/hyperlink" Target="https://example.com/" TargetMode="External"/><Relationship Id="rPlace" Type="${REL}/hyperlink" Target="#Lists!A1" TargetMode="External"/></Relationships>`))
  await rewrite(zip, 'xl/tables/table1.xml', (xml) => xml.replace(/(<tableColumn id="2" name="V"[^>]*?)\/>/, '$1><calculatedColumnFormula>Tbl[[#This Row],[N]]*2</calculatedColumnFormula></tableColumn>'))
  zip.file('xl/externalLinks/externalLink1.xml', `<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook xmlns:r="${REL}" r:id="rId1"><sheetNames><sheetName val="S"/></sheetNames></externalBook></externalLink>`)
  zip.file('xl/externalLinks/_rels/externalLink1.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/externalLinkPath" Target="other.xlsx" TargetMode="External"/></Relationships>`)
  await rewrite(zip, 'xl/_rels/workbook.xml.rels', (xml) => xml.replace('</Relationships>', `<Relationship Id="rExt" Type="${REL}/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>`))
  await rewrite(zip, 'xl/workbook.xml', (xml) => xml.replace('</sheets>', '</sheets><externalReferences><externalReference r:id="rExt"/></externalReferences>'))
  await rewrite(zip, 'xl/worksheets/sheet1.xml', (xml) => xml
    .replace('</sheetData>', `<row r="30"><c r="A30"><v>12</v></c><c r="B30" t="b"><v>1</v></c><c r="C30" t="e"><v>#N/A</v></c><c r="D30" t="d"><v>2020-02-03T12:00:00</v></c><c r="E30"><f t="dataTable" ref="E30:E31" dt2D="0" dtr="0" r1="A1"/><v>7</v></c><c r="F30"><f>[1]S!A1</f><v>42</v></c><c r="G30"><v>3</v></c></row></sheetData><protectedRanges><protectedRange name="R" sqref="A1"/></protectedRanges><hyperlinks>${['A30', 'B30', 'C30'].map((ref) => `<hyperlink ref="${ref}" r:id="rLink"/>`).join('')}<hyperlink ref="G30" r:id="rPlace" location="#Lists!A1"/></hyperlinks>`)
    .replace('</rowBreaks>', '</rowBreaks><colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="1"/></colBreaks>')
    .replace(/<legacyDrawing[^>]*>/, (tag) => `${tag}<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}"><x14:dataValidations count="1" xmlns:xm="${XM}"><x14:dataValidation type="list" allowBlank="1" showErrorMessage="1"><x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>H12:H14 H20</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`))
  return zip.generateAsync({ type: 'nodebuffer' })
}

function check(workbook, label) {
  const sheet = workbook.sheets[0]
  const { cells } = sheet
  assert.equal(cells.C3 && cells.C3.note, 'on an empty cell', `${label}: a note on an empty cell`)
  assert.equal(cells.A2.note, 'on a value')
  assert.deepEqual(sheet.rowBreaks.map((item) => item.id), [5], `${label}: row page breaks`)
  assert.deepEqual(sheet.colBreaks.map((item) => item.id), [3], `${label}: column page breaks`)
  assert.equal(cells.A30.value, 12, `${label}: a linked number stays a number`)
  assert.equal(cells.B30.value, true)
  assert.deepEqual([cells.C30.value, cells.C30.type], ['#N/A', 'error'])
  for (const address of ['A30', 'B30', 'C30']) assert.equal(cells[address].hyperlink, 'https://example.com/')
  assert.equal(cells.G30.hyperlink, '#Lists!A1')
  assert.equal(cells.D30.value, 43864.5, `${label}: an ISO date`)
  assert.equal(cells.E30.value, 7, `${label}: a data table's result`)
  assert.equal(cells.F30.formula, '[1]S!A1')
  for (const key of ['H12:H14', 'H20']) assert.deepEqual([sheet.dataValidations[key].type, sheet.dataValidations[key].formulae], ['list', ['Lists!$A$1:$A$3']], `${label}: a rule from the extension`)
  assert.deepEqual(sheet.tables[0].columns.map((column) => column.name), ['N', 'V', 'W'], `${label}: columns after a calculated one`)
}

// Names that cover many cells, or a formula over a sheet called 2024, used to end in out of memory.
async function largeNames() {
  const book = new ExcelJS.Workbook()
  book.addWorksheet('2024').getCell('A1').value = 1
  book.definedNames.add("'2024'!$A$1", 'One')
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer())
  const names = { Fx: "SUM('2024'!$A$1:$A$12)", Big: "'2024'!$A$1:$XFD$1048576", Gone: "'2024'!#REF!" }
  await rewrite(zip, 'xl/workbook.xml', (xml) => xml.replace('<definedNames>', `<definedNames>${Object.entries(names).map(([name, ref]) => `<definedName name="${name}">${ref}</definedName>`).join('')}<definedName name="_xlnm.Print_Area" localSheetId="0">'2024'!#REF!</definedName>`))
  let bytes = await zip.generateAsync({ type: 'nodebuffer' })
  for (let round = 0; round < 2; round += 1) {
    const { payload, mergeBase } = await importWorkbookBytes('names.xlsx', bytes)
    assert.equal(payload.workbook.metadata.importedWith, 'exceljs')
    for (const [name, ref] of Object.entries(names)) assert.equal(payload.workbook.definedNames.find((item) => item.name === name)?.ref, ref)
    assert.ok(payload.workbook.definedNames.some((item) => item.name === 'One'))
    bytes = await serializeWorkbook(payload.workbook, 'xlsx', { baseBytes: mergeBase, sourceFormat: 'xlsx' })
  }
}

// A date format does not turn a formula's error or text result into a broken date.
async function dateFormattedResults() {
  const book = new ExcelJS.Workbook()
  const sheet = book.addWorksheet('Main')
  const results = { A1: { error: '#N/A' }, A2: 'open', A3: true }
  for (const [address, result] of Object.entries(results)) {
    sheet.getCell(address).value = { formula: 'VENDOR.FN()', result }
    sheet.getCell(address).numFmt = 'm/d/yyyy'
  }
  let bytes = Buffer.from(await book.xlsx.writeBuffer())
  for (let round = 0; round < 2; round += 1) {
    const { payload, mergeBase } = await importWorkbookBytes('dates.xlsx', bytes)
    const { cells } = payload.workbook.sheets[0]
    assert.deepEqual(['A1', 'A2', 'A3'].map((address) => cells[address].result), ['#N/A', 'open', true])
    bytes = await serializeWorkbook(payload.workbook, 'xlsx', { baseBytes: mergeBase, sourceFormat: 'xlsx' })
  }
}

// A merged column (and a merged rest of the sheet) opens and saves without a cell for each row.
async function largeMerges() {
  const cells = { A1: { value: 'title', style: { border: { top: { style: 'thin' } } } }, C1: { value: 'column' }, C9: { style: { fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } } } } }
  const workbook = { version: 1, name: 'merged.xlsx', activeSheetId: 's', metadata: {}, sheets: [{ id: 's', name: 'S', state: 'visible', rowCount: 100, colCount: 20, cells, merges: ['A1:B2', 'C1:C1048576', 'E1:XFD1048576'], colWidths: {}, rowHeights: {} }] }
  let bytes = await serializeWorkbook(workbook, 'xlsx')
  for (let round = 0; round < 2; round += 1) {
    const { payload, mergeBase } = await importWorkbookBytes('merged.xlsx', bytes)
    const [sheet] = payload.workbook.sheets
    assert.deepEqual([...sheet.merges].sort(), ['A1:B2', 'C1:C1048576', 'E1:XFD1048576'])
    assert.equal(sheet.cells.C1.value, 'column')
    assert.ok(Object.keys(sheet.cells).length < 20)
    bytes = await serializeWorkbook(payload.workbook, 'xlsx', { baseBytes: mergeBase, sourceFormat: 'xlsx' })
  }
}

// A link over whole columns stays on the filled cells, and the rest is announced.
async function largeLinkRange() {
  const book = new ExcelJS.Workbook()
  const sheet = book.addWorksheet('Main')
  sheet.getCell('A1').value = 'inside'
  sheet.getCell('D1').value = 'outside'
  const zip = await JSZip.loadAsync(Buffer.from(await book.xlsx.writeBuffer()))
  const part = 'xl/worksheets/sheet1.xml'
  zip.file(part, (await zip.file(part).async('string')).replace('</sheetData>', '</sheetData><hyperlinks><hyperlink ref="A1:B1048576" location="Main!D1"/></hyperlinks>'))
  const { payload, mergeBase } = await importWorkbookBytes('links.xlsx', await zip.generateAsync({ type: 'nodebuffer' }))
  assert.equal(payload.workbook.sheets[0].cells.A1.hyperlink, '#Main!D1')
  assert.equal(payload.workbook.sheets[0].cells.D1.hyperlink, undefined)
  assert.match(JSON.stringify(payload.warnings), /covers a very large range/)
  const again = await importWorkbookBytes('links.xlsx', await serializeWorkbook(payload.workbook, 'xlsx', { baseBytes: mergeBase, sourceFormat: 'xlsx' }))
  assert.equal(again.payload.workbook.sheets[0].cells.A1.hyperlink, '#Main!D1')
}

async function main() {
  await largeLinkRange()
  await largeMerges()
  await largeNames()
  await dateFormattedResults()
  const source = await fixture()
  const opened = await importWorkbookBytes('parts.xlsx', source)
  assert.equal(opened.payload.workbook.metadata.importedWith, 'exceljs', 'opened by the full reader')
  check(opened.payload.workbook, 'opened')
  assert.ok(opened.payload.warnings.some((note) => /"Main" contains what-if data tables.*stay editable/.test(note)), 'what is not kept is named')

  const model = opened.payload.workbook
  const literal = '_x0041_ and _x000D_'
  model.sheets[0].cells.Z1 = { value: literal }
  const saved = await serializeWorkbook(model, 'xlsx', { baseBytes: opened.mergeBase, sourceFormat: 'xlsx' })
  const again = await importWorkbookBytes('parts.xlsx', saved)
  check(again.payload.workbook, 'saved')
  assert.equal(again.payload.workbook.sheets[0].cells.Z1.value, literal, 'text that looks like an escape is stored as typed')
  const zip = await JSZip.loadAsync(saved)
  assert.match(await zip.file('xl/workbook.xml').async('string'), /<\/sheets><externalReferences><externalReference r:id="rIdExternal1"\/>/)
  assert.ok(zip.file('xl/externalLinks/_rels/externalLink1.xml.rels'), 'the linked workbook is still known')
  const table = Object.keys(zip.files).find((name) => /^xl\/tables\//.test(name) && name.endsWith('.xml'))
  assert.match(await zip.file(table).async('string'), /<calculatedColumnFormula>Tbl\[\[#This Row\],\[N\]\]\*2<\/calculatedColumnFormula>/)
  process.stdout.write('Sheet parts XLSX QA passed: notes on empty cells, page breaks, linked values, ISO dates, extension rules, calculated columns, external links, literal escapes.\n')
}

main().catch((error) => { console.error(error); process.exitCode = 1 })
