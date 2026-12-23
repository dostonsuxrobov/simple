'use strict'

// The records for Mail merge: one sheet of a workbook, or a CSV or TSV file, with every value
// as the spreadsheet shows it. Runs in the merge worker (it needs the Calc workspace's readers).

const XLSX = require('../../simple_calc_source/node_modules/xlsx')
const { decodeText, parseRecords, sniffDelimiter } = require('../../simple_calc_source/electron/delimited-text.cjs')
const { sniffContainer } = require('./combine-native.cjs')
const { CombineError } = require('./combine-policy.cjs')
const { nameKey } = require('./merge-text.cjs')

const MAX_RECORDS = 100_000
const MAX_CELLS = 2_000_000
/** Excel's short date follows the system; Simple's spreadsheets show it like this. */
const SHORT_DATE = 'm/d/yyyy'
const TITLE_ROWS = 20

function quietly(task) {
  // SheetJS reports harmless format notes on the console.
  const { error, warn } = console
  console.error = () => {}
  console.warn = () => {}
  try { return task() } finally { Object.assign(console, { error, warn }) }
}

const damaged = (technical) => new CombineError('DAMAGED', "Simple couldn't read this spreadsheet. It may be damaged.", { technical })
const tooLarge = () => new CombineError('TOO_LARGE', `This sheet is too large to merge. Use one with up to ${MAX_RECORDS.toLocaleString('en-US')} rows.`)

const isDate = (format) => { try { return Boolean(XLSX.SSF.is_date(format)) } catch { return false } }

function cellText(cell) {
  if (!cell || cell.t === 'z') return ''
  let text = cell.w
  // Some .ods files store no shown text, only the value and its format; of a date's format little is left by now.
  if (cell.t === 'n' && cell.z && cell.z !== 'General' && (text === undefined || text === String(cell.v))) {
    try { text = XLSX.SSF.format(isDate(cell.z) ? `${SHORT_DATE}${cell.v % 1 ? ' h:mm' : ''}` : cell.z, cell.v) } catch { /* The plain number then. */ }
  }
  if (text === undefined || text === null) text = cell.t === 'b' ? (cell.v ? 'TRUE' : 'FALSE') : cell.v ?? ''
  text = String(text).replace(/\r\n?/g, '\n')
  // Number formats pad with spaces to line up digits in a column.
  return cell.t === 'n' ? text.trim() : text
}

/** The rows of one sheet: {row: its number in the file, cells, numbers, dates}. */
function* sheetRows(sheet) {
  const data = sheet?.['!data'] || []
  for (let index = 0; index < data.length; index += 1) {
    const source = data[index]
    if (!source) continue
    const row = { row: index + 1, cells: [] }
    for (let column = 0; column < source.length; column += 1) {
      const cell = source[column]
      const text = cellText(cell)
      row.cells.push(text)
      if (cell?.t === 'n' && text) {
        const kind = cell.z && isDate(cell.z) ? 'dates' : 'numbers'
        ;(row[kind] ??= {})[column] = cell.v
      }
    }
    yield row
  }
}

function* textRows(bytes, extension) {
  let { text } = decodeText(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))
  text = text.replace(/^\u{feff}/u, '')
  const hint = /^"?sep=(.)"?\r?\n/i.exec(text)
  const delimiter = hint ? hint[1] : sniffDelimiter(text, extension === '.tsv' ? '\t' : ',')
  let number = hint ? 1 : 0
  for (const cells of parseRecords(hint ? text.slice(hint[0].length) : text, delimiter)) {
    number += 1
    yield { row: number, cells: cells.map((cell) => cell.replace(/\r\n?/g, '\n')) }
  }
}

const filled = (row) => row.cells.reduce((count, cell) => count + (cell.trim() ? 1 : 0), 0)

/** Splits rows into column names and records; rows without any text are left out. */
function toTable(source) {
  const rows = []
  let width = 0
  let cells = 0
  for (const row of source) {
    if (!filled(row)) continue
    rows.push(row)
    width = Math.max(width, row.cells.length)
    cells += row.cells.length
    if (rows.length > MAX_RECORDS + TITLE_ROWS || cells > MAX_CELLS) throw tooLarge()
  }
  // A title of one cell above the table is not its column names.
  const start = rows.slice(0, TITLE_ROWS).findIndex((row) => filled(row) > 1)
  const header = rows[Math.max(start, 0)]
  const records = rows.slice(Math.max(start, 0) + 1)
  if (records.length > MAX_RECORDS) throw tooLarge()
  const used = new Array(width).fill(false)
  for (const row of records) row.cells.forEach((cell, index) => { if (cell.trim()) used[index] = true })
  const columns = []
  const kept = []
  const taken = new Set()
  for (let index = 0; index < width; index += 1) {
    const title = (header?.cells[index] || '').replace(/\s+/g, ' ').trim()
    if (!title && !used[index]) continue
    const base = title || `Column ${XLSX.utils.encode_col(index)}`
    let name = base
    for (let number = 2; taken.has(nameKey(name)); number += 1) name = `${base} (${number})`
    taken.add(nameKey(name))
    columns.push(name)
    kept.push(index)
  }
  const place = (values) => {
    if (!values) return undefined
    const moved = {}
    kept.forEach((from, to) => { if (values[from] !== undefined) moved[to] = values[from] })
    return moved
  }
  return {
    columns,
    headerRow: header?.row || 0,
    rows: records.map((row) => ({
      row: row.row, cells: kept.map((index) => row.cells[index] ?? ''),
      ...(row.numbers && { numbers: place(row.numbers) }), ...(row.dates && { dates: place(row.dates) }),
    })),
  }
}

const xmlText = (value) => value.replace(/&(lt|gt|quot|apos|amp);/g, (_match, name) => ({ lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' })[name])

/**
 * @param {Uint8Array} bytes an unencrypted file
 * @param {{extension: string, sheet?: number}} options sheet: its place in the workbook; without it, the first with records
 * @returns {{sheets: Array<{index: number, name: string}>, sheet: number, columns: string[], headerRow: number, rows: object[]}}
 * @throws {CombineError} DAMAGED or TOO_LARGE
 */
function readTable(bytes, { extension, sheet }) {
  const container = sniffContainer(bytes)
  if (['.csv', '.tsv'].includes(extension) && container !== 'zip' && container !== 'cfb') return { sheets: [], sheet: 0, ...toTable(textRows(bytes, extension)) }
  if (container !== 'zip' && container !== 'cfb') throw damaged('Not a workbook.')
  const read = (index) => {
    try {
      return quietly(() => XLSX.read(bytes, { type: 'buffer', dense: true, cellNF: true, cellHTML: false, cellFormula: false, cellDates: false, dateNF: SHORT_DATE, sheets: index }))
    } catch (error) { throw damaged(error.message) }
  }
  let workbook = read(sheet ?? 0)
  const names = workbook.SheetNames || []
  const hidden = (index) => Number(workbook.Workbook?.Sheets?.[index]?.Hidden || 0) > 0
  let sheets = names.map((name, index) => ({ index, name: container === 'zip' && workbook.bookType === 'ods' ? xmlText(name) : name })).filter(({ index }) => !hidden(index))
  if (!sheets.length) sheets = names.map((name, index) => ({ index, name }))
  if (!sheets.length) throw damaged('No sheets.')
  const wanted = sheet !== undefined ? sheets.filter(({ index }) => index === sheet) : sheets
  let first = null
  for (const { index } of wanted) {
    if (workbook.Sheets[names[index]] === undefined) workbook = read(index)
    const table = { sheets, sheet: index, ...toTable(sheetRows(workbook.Sheets[names[index]])) }
    if (table.rows.length) return table
    first ??= table
  }
  if (!first) throw new CombineError('INVALID', 'This workbook has no such sheet.')
  return first
}

module.exports = { MAX_RECORDS, readTable }
