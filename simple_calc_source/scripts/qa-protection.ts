import assert from 'node:assert/strict'
import { enablePatches, produceWithPatches } from 'immer'
import { cellLocked, protectionAllows, protectionHasPassword, protectionViolation, removeModifyPassword, removeWorkbookProtection, sheetProtection, structureLocked, workbookProtection } from '../src/lib/protection'
import type { WorkbookModel } from '../src/spreadsheet-types'

enablePatches()
const base = (protection: Record<string, unknown> | null): WorkbookModel => ({
  version: 1, name: 'p.xlsx', activeSheetId: 's',
  sheets: [{
    id: 's', name: 'S', rowCount: 20, colCount: 10, merges: [], colWidths: {}, rowHeights: {},
    cells: { A1: { value: 1 }, B1: { value: 2, style: { protection: { locked: false } } }, C1: { formula: 'A1*2', result: 2 } },
    columnProperties: { '4': { style: { protection: { locked: false } } } },
    sheetProtection: protection,
  }],
})
const check = (book: WorkbookModel, recipe: (draft: WorkbookModel) => void) => {
  const [next, patches] = produceWithPatches(book, recipe)
  return protectionViolation(book, next, patches)
}
const locked = base({ sheet: true, objects: false })
assert.ok(sheetProtection(locked.sheets[0]))
assert.equal(cellLocked(locked.sheets[0], 'A1'), true, 'cells are locked by default')
assert.equal(cellLocked(locked.sheets[0], 'B1'), false)
assert.equal(cellLocked(locked.sheets[0], 'D7'), false, 'a column style can unlock its cells')
assert.ok(check(locked, (d) => { d.sheets[0].cells.A1 = { value: 9 } }), 'a locked cell cannot be edited')
assert.ok(check(locked, (d) => { d.sheets[0].cells.E5 = { value: 'x' } }), 'nor can a new locked cell')
assert.equal(check(locked, (d) => { d.sheets[0].cells.B1.value = 5 }), null, 'unlocked cells stay editable')
assert.equal(check(locked, (d) => { d.sheets[0].cells.D3 = { value: 'ok' } }), null)
assert.ok(check(locked, (d) => { d.sheets[0].cells.B1.style = { font: { bold: true }, protection: { locked: false } } }), 'formatting needs permission')
// Review F5: typing '00123 sets the apostrophe flag; it is part of the entry, not formatting.
assert.equal(check(locked, (d) => { d.sheets[0].cells.B1 = { value: '00123', style: { protection: { locked: false }, quotePrefix: 1 } } }), null, "an apostrophe entry is accepted in an unlocked cell")
assert.equal(check(locked, (d) => { d.sheets[0].cells.D4 = { value: '007', style: { quotePrefix: 1 } } }), null, 'also in a cell unlocked by its column')
assert.ok(check(locked, (d) => { d.sheets[0].cells.A1 = { value: '00123', style: { quotePrefix: 1 } } }), 'a locked cell still refuses it')
assert.ok(check(locked, (d) => { d.sheets[0].cells.B1.style = { font: { bold: true }, protection: { locked: false }, quotePrefix: 1 } }), 'real formatting still needs permission')
assert.equal(check(locked, (d) => { d.sheets[0].cells.C1.result = 4; d.sheets[0].cells.C1.display = '4' }), null, 'recalculated results are not edits')
assert.ok(check(locked, (d) => { d.sheets[0].colWidths['2'] = 20 }))
assert.ok(check(locked, (d) => { d.sheets[0].images = [] }), 'objects are protected')
assert.ok(check(locked, (d) => { d.sheets[0].merges = ['A5:B5'] }))
assert.equal(check(locked, (d) => { d.sheets[0].sheetProtection = null }), null, 'unprotecting is always allowed (the command checks the password)')
assert.equal(check(locked, (d) => { d.sheets[0].frozen = { rows: 1, columns: 0 } }), null, 'view settings are not protected')

const permissive = base({ sheet: true, formatCells: true, formatColumns: true, autoFilter: true })
assert.equal(check(permissive, (d) => { d.sheets[0].cells.B1.style = { font: { bold: true }, protection: { locked: false } } }), null)
assert.equal(check(permissive, (d) => { d.sheets[0].colWidths['2'] = 20 }), null)
assert.equal(check(permissive, (d) => { d.sheets[0].hiddenRows = [3]; d.sheets[0].filteredRows = [3] }), null, 'filtering is allowed with AutoFilter permission')
assert.equal(check(permissive, (d) => { d.sheets[0].images = [] }), null, 'objects are editable unless protected')
assert.equal(protectionAllows(sheetProtection(permissive.sheets[0]), 'insertRows'), false)

const open = base(null)
assert.equal(check(open, (d) => { d.sheets[0].cells.A1 = { value: 9 }; d.sheets[0].merges = ['A1:B1'] }), null, 'unprotected sheets are never limited')
assert.equal(check(open, (d) => { d.sheets[0].sheetProtection = { sheet: true } }), null, 'protecting is allowed')
// A locked workbook structure: which sheets there are, their names, order and visibility.
const structured: WorkbookModel = {
  ...base(null),
  metadata: { creator: 'Ann', workbookProtection: { lockStructure: '1', lockRevision: '1', workbookPassword: 'DAA7', revisionsPassword: '83AF' }, fileSharing: { readOnlyRecommended: '1', userName: 'Ann', reservationPassword: 'DAA7' } },
}
structured.sheets.push({ ...structured.sheets[0], id: 't', name: 'T', state: 'visible' })
assert.equal(structureLocked(structured), true)
assert.ok(check(structured, (d) => { d.sheets.push({ ...d.sheets[0], id: 'u', name: 'U' }) }), 'adding')
assert.ok(check(structured, (d) => { d.sheets.splice(0, 1) }), 'deleting')
assert.ok(check(structured, (d) => { d.sheets[1].name = 'Renamed' }), 'renaming')
assert.ok(check(structured, (d) => { d.sheets[1].state = 'hidden' }), 'hiding')
assert.ok(check(structured, (d) => { d.sheets.reverse() }), 'moving')
assert.equal(check(structured, (d) => { d.sheets[0].cells.A1 = { value: 9 }; d.activeSheetId = 't' }), null, 'cells stay editable')
const [freed] = produceWithPatches(structured, removeWorkbookProtection)
assert.equal(check(structured, removeWorkbookProtection), null)
assert.equal(workbookProtection(freed), null)
assert.deepEqual(freed.metadata?.workbookProtection, { lockRevision: '1', revisionsPassword: '83AF' }, 'the lock on tracked changes is another one')
assert.equal(check(freed, (d) => { d.sheets.splice(0, 1) }), null)
const [changeable] = produceWithPatches(structured, removeModifyPassword)
assert.deepEqual(changeable.metadata?.fileSharing, { readOnlyRecommended: '1', userName: 'Ann' })
assert.equal(changeable.metadata?.creator, 'Ann')
assert.equal(structureLocked({ ...structured, metadata: { workbookProtection: { lockStructure: 'false' } } }), false)
for (const [protection, expected] of [[{ sheet: true }, false], [{ password: '0000' }, false], [{ password: 'DAA7' }, true], [{ hashValue: 'x' }, true], [{ workbookPassword: 'DAA7' }, true], [{ reservationPassword: 'DAA7' }, true], [{ openDocumentPassword: { key: 'x' } }, true], [undefined, false]] as const) assert.equal(protectionHasPassword(protection), expected)
console.log('Protection QA passed: locked defaults, row/column unlocks, content vs formatting, derived results, objects, permissions, and toggling.')
