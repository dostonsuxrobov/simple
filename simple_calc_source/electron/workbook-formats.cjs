'use strict'

// What the main process needs to know about spreadsheet formats without loading ExcelJS and
// SheetJS (they live in the workbook worker, see workbook-worker.cjs).

const path = require('path')

// SheetJS is deliberately used for the long tail of spreadsheet formats.  The
// model itself is format-neutral and JSON serializable, so it can cross an
// Electron IPC boundary without retaining library-specific objects.
const SUPPORTED_EXTENSIONS = new Set([
  '.xlsx',
  '.xlsm',
  '.xlsb',
  '.xls',
  '.xltx',
  '.xltm',
  '.xlt',
  '.xlam',
  '.xla',
  '.xml',
  '.ods',
  '.fods',
  '.csv',
  '.tsv',
  '.tab',
  '.txt',
  '.numbers',
  '.slk',
  '.sylk',
  '.dif',
  '.dbf',
  '.prn',
  '.wk1',
  '.wk2',
  '.wk3',
  '.wk4',
  '.wks',
  '.wq1',
  '.wq2',
  '.wb1',
  '.wb2',
  '.wb3',
  '.123',
  '.qpw',
  '.html',
  '.htm',
])

function extensionFromName(name) {
  if (typeof name !== 'string' || !name.trim()) {
    throw new TypeError('A spreadsheet file name is required.')
  }
  return path.extname(name.trim()).toLowerCase()
}

/** Kept for callers that only need the extension check (SUPPORTED_EXTENSIONS or no extension). */
function supportedOrExtensionless(name) {
  const extension = extensionFromName(name)
  return !extension || SUPPORTED_EXTENSIONS.has(extension)
}

function unwrapWorkbookModel(model) {
  if (model && model.workbook && Array.isArray(model.workbook.sheets)) return model.workbook
  return model
}

function countWhere(model, predicate) {
  let count = 0
  for (const sheet of model.sheets) for (const cell of Object.values(sheet.cells || {})) if (cell && predicate(cell)) count += 1
  return count
}

function anySheet(model, predicate) {
  return model.sheets.some((sheet) => predicate(sheet))
}

/**
 * What a workbook loses when written by the basic XLS (values only) or ODS writer. Only the
 * features this workbook actually uses are listed, in plain words.
 */
function nativeExportLosses(input, format) {
  const model = unwrapWorkbookModel(input)
  if (!model || !Array.isArray(model.sheets)) return []
  const losses = []
  const formulas = countWhere(model, (cell) => Boolean(cell.formula))
  if (format === 'xls' && formulas) losses.push(`${formulas.toLocaleString('en-US')} ${formulas === 1 ? 'formula' : 'formulas'} (their current results are kept as values)`)
  if (countWhere(model, (cell) => Boolean(cell.style && (cell.style.font || cell.style.fill || cell.style.border || cell.style.alignment)))) losses.push('fonts, fills, borders and alignment')
  if (countWhere(model, (cell) => Array.isArray(cell.richText) && cell.richText.length > 1)) losses.push('mixed text formatting inside cells')
  if (format === 'xls' && anySheet(model, (sheet) => Object.keys(sheet.rowHeights || {}).length || (sheet.hiddenRows || []).length)) losses.push('row heights and hidden rows')
  if (anySheet(model, (sheet) => sheet.frozen && (Number(sheet.frozen.rows) > 0 || Number(sheet.frozen.columns) > 0))) losses.push('frozen panes')
  if (format === 'xls' && (Array.isArray(model.definedNames) ? model.definedNames : []).some((item) => item && item.name && !/^_xlnm\./.test(item.name))) losses.push('named ranges')
  if (anySheet(model, (sheet) => sheet.dataValidations && Object.keys(sheet.dataValidations).length)) losses.push('dropdowns and data validation')
  if (anySheet(model, (sheet) => Array.isArray(sheet.conditionalFormattings) && sheet.conditionalFormattings.length)) losses.push('conditional formatting')
  if (anySheet(model, (sheet) => Array.isArray(sheet.tables) && sheet.tables.length)) losses.push('tables (their cells are kept)')
  if (anySheet(model, (sheet) => Array.isArray(sheet.charts) && sheet.charts.length)) losses.push('charts')
  if (anySheet(model, (sheet) => (Array.isArray(sheet.images) && sheet.images.length) || (sheet.requiresSourcePackage || []).includes('images'))) losses.push('pictures')
  if (anySheet(model, (sheet) => Array.isArray(sheet.sparklineGroups) && sheet.sparklineGroups.length)) losses.push('sparklines')
  if (anySheet(model, (sheet) => Array.isArray(sheet.pivots) && sheet.pivots.length)) losses.push('pivot table settings (their cells are kept)')
  if (anySheet(model, (sheet) => Boolean(sheet.sheetProtection))) losses.push('sheet protection')
  if (anySheet(model, (sheet) => sheet.pageSetup && (sheet.pageSetup.printArea || sheet.pageSetup.printTitlesRow || sheet.pageSetup.orientation === 'landscape'))) losses.push('print settings')
  return losses
}

/**
 * The dialect to keep when a delimited document is saved in its own format: the one recorded
 * at open (model metadata), else the one main kept on the document record.
 */
function delimitedDialectFor(input, format, fallback) {
  const model = unwrapWorkbookModel(input)
  const recorded = model && model.metadata && model.metadata.dialect
  const dialect = recorded && typeof recorded === 'object' ? recorded : fallback
  if (!dialect || typeof dialect !== 'object') return undefined
  const source = String(dialect.format || '').toLowerCase()
  const family = (value) => (value === 'tsv' || value === 'tab' ? 'tsv' : value)
  if (source && family(source) !== family(String(format || '').toLowerCase())) return undefined
  return dialect
}

module.exports = {
  SUPPORTED_EXTENSIONS,
  extensionFromName,
  supportedOrExtensionless,
  unwrapWorkbookModel,
  delimitedDialectFor,
  nativeExportLosses,
  countWhere,
  anySheet,
}
