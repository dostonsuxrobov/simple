/**
 * Undo steps for inserting and deleting rows, columns and cells: the operation itself and the
 * cells it could not simply move (deleted ones, rewritten formulas), instead of two copies of
 * the workbook.
 */

import type { CellData, SheetData, WorkbookModel } from '../spreadsheet-types'
import { relocatedCellAddress } from './sheet-operations'
import type { SheetStructureOperation } from './sheet-operations'

type Cells = SheetData['cells']
type SheetRest = Omit<SheetData, 'cells'>
type BookRest = Partial<Omit<WorkbookModel, 'sheets' | 'activeSheetId' | 'name'>>

interface SheetStep {
  /** The rows, columns or cells that moved; none on the other sheets. */
  operation: SheetStructureOperation | null
  before: SheetRest
  after: SheetRest
  /** Cells the operation deleted, at their old address. */
  removed: Cells
  /** Cells that only exist afterwards, at their new address. */
  added: Cells
  /** Cells that moved and changed (rewritten formulas), by new address: [before, after]. */
  changed: Record<string, [CellData, CellData]>
}

export interface StructureStep {
  book: { before: BookRest; after: BookRest }
  /** By sheet id; sheets the operation left alone are not listed. */
  sheets: Record<string, SheetStep>
}

function inverseOperation(operation: SheetStructureOperation): SheetStructureOperation {
  return { ...operation, kind: operation.kind === 'insert' ? 'delete' : 'insert' }
}

function moveAddress(address: string, operation: SheetStructureOperation | null) {
  return operation ? relocatedCellAddress(address, operation) : address
}

function restOf(sheet: SheetData): SheetRest {
  const { cells: _cells, ...rest } = sheet
  return rest
}

function bookRest(workbook: WorkbookModel): BookRest {
  const { sheets: _sheets, activeSheetId: _active, name: _name, ...rest } = workbook
  return rest
}

function sameValue(a: unknown, b: unknown): boolean {
  if (Object.is(a, b)) return true
  if (!a || !b || typeof a !== 'object' || typeof b !== 'object' || Array.isArray(a) !== Array.isArray(b)) return false
  const left = a as Record<string, unknown>
  const right = b as Record<string, unknown>
  for (const key of new Set([...Object.keys(left), ...Object.keys(right)])) if (!sameValue(left[key], right[key])) return false
  return true
}

/**
 * What `operation` on `sheetId` changed between two workbooks that share their unchanged cells.
 * `workbook` is `after` with every sheet the operation left alone back to its original object.
 */
export function createStructureStep(before: WorkbookModel, after: WorkbookModel, sheetId: string, operation: SheetStructureOperation): { workbook: WorkbookModel; step: StructureStep } {
  const sheets: StructureStep['sheets'] = {}
  const originals = new Map(before.sheets.map((sheet) => [sheet.id, sheet]))
  const kept = after.sheets.map((sheet) => {
    const original = originals.get(sheet.id)
    if (!original) return sheet
    const moved = sheet.id === sheetId ? operation : null
    const back = moved && inverseOperation(moved)
    const removed: Cells = {}
    const added: Cells = {}
    const changed: SheetStep['changed'] = {}
    let untouched = !moved
    for (const address in original.cells) {
      const cell = original.cells[address]
      const target = moveAddress(address, moved)
      const next = target === null ? undefined : sheet.cells[target]
      if (next === cell) continue
      untouched = false
      if (target === null || !next) removed[address] = cell
      else changed[target] = [cell, next]
    }
    for (const address in sheet.cells) {
      const source = moveAddress(address, back)
      if (source !== null && original.cells[source] && !(source in removed)) continue
      untouched = false
      added[address] = sheet.cells[address]
    }
    if (untouched && sameValue(restOf(original), restOf(sheet))) return original
    sheets[sheet.id] = { operation: moved, before: restOf(original), after: restOf(sheet), removed, added, changed }
    return sheet
  })
  return { workbook: { ...after, sheets: kept }, step: { book: { before: bookRest(before), after: bookRest(after) }, sheets } }
}

/** Undo (or, with `forward`, redo) a structure step on the workbook it left behind. */
export function applyStructureStep(workbook: WorkbookModel, step: StructureStep, forward: boolean): WorkbookModel {
  return {
    ...(forward ? step.book.after : step.book.before),
    name: workbook.name,
    activeSheetId: workbook.activeSheetId,
    sheets: workbook.sheets.map((sheet) => {
      const change = step.sheets[sheet.id]
      if (!change) return sheet
      const operation = forward || !change.operation ? change.operation : inverseOperation(change.operation)
      const leaving = forward ? change.removed : change.added
      const cells: Cells = {}
      for (const address in sheet.cells) {
        if (address in leaving) continue
        const target = moveAddress(address, operation)
        if (target === null) continue
        const changed = change.changed[forward ? target : address]
        cells[target] = changed ? changed[forward ? 1 : 0] : sheet.cells[address]
      }
      Object.assign(cells, forward ? change.added : change.removed)
      return { ...(forward ? change.after : change.before), cells }
    }),
  } as WorkbookModel
}

/** Roughly how much memory an undo step holds, counting no further than `limit` bytes. */
export function estimateBytes(value: unknown, limit = Infinity): number {
  let bytes = 0
  const queue: unknown[] = [value]
  while (queue.length && bytes < limit) {
    const item = queue.pop()
    if (typeof item === 'string') bytes += 16 + item.length * 2
    else if (item && typeof item === 'object') {
      const values = Object.values(item)
      bytes += 32 + values.length * 16
      for (const child of values) if (child && (typeof child === 'object' || typeof child === 'string')) queue.push(child)
    } else bytes += 8
  }
  return bytes
}
