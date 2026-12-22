/**
 * What a cell's contents look like while they are edited, how typed text becomes a cell again,
 * and what Find and Replace compare: the same text in all three places.
 */

import type { CellData } from '../spreadsheet-types'
import { isDateTimeFormat } from './format-codes'
import { formulaFromSignedEntry, parseCellInput, textNeedsQuotePrefix } from './input-parsing'
import { splitFormatSections, tokenizeFormat } from './number-format'

const PLAIN_NUMBER = /^[+-]?[\d,]*\.?\d*(?:e[+-]?\d+)?$/i

/** The letters of a format's first section, without quoted text, escapes and [brackets]. */
function formatLetters(numFmt: string) {
  return tokenizeFormat(splitFormatSections(numFmt)[0] || '').filter((token) => token.kind === 'char').map((token) => token.text).join('').toLowerCase()
}

function isPercentFormat(numFmt: string | undefined) {
  return Boolean(numFmt) && numFmt !== 'General' && formatLetters(numFmt!).includes('%')
}

/** Whether a date format writes the day before a numeric month (dd/mm/yyyy). */
function isDayFirstFormat(numFmt: string | undefined) {
  if (!numFmt || !isDateTimeFormat(numFmt)) return false
  // Weekday names (ddd) are not the day of the date.
  return /^[^m]*d[^m]*m{1,2}(?!m)/.test(formatLetters(numFmt).replace(/d{3,}/g, ''))
}

function clockText(seconds: number) {
  const rest = seconds % 60
  const whole = Number(rest.toFixed(3))
  const pad = (value: number) => String(value).padStart(2, '0')
  const hours = Math.floor(seconds / 3600)
  const secondsText = whole ? `:${whole < 10 ? '0' : ''}${whole}` : ''
  return `${hours % 12 || 12}:${pad(Math.floor(seconds / 60) % 60)}${secondsText} ${hours < 12 ? 'AM' : 'PM'}`
}

function dateText(serial: number, dayFirst: boolean, hasTime: boolean) {
  let day = Math.floor(serial)
  let seconds = Number(((serial - day) * 86_400).toFixed(3))
  if (seconds >= 86_400) { day += 1; seconds = 0 }
  if (day < 1) return hasTime ? clockText(seconds) : null
  const date = day === 60 ? { month: 2, day: 29, year: 1900 } : (() => {
    const utc = new Date(Date.UTC(1899, 11, day < 60 ? 31 : 30) + day * 86_400_000)
    return { month: utc.getUTCMonth() + 1, day: utc.getUTCDate(), year: utc.getUTCFullYear() }
  })()
  const text = `${dayFirst ? `${date.day}/${date.month}` : `${date.month}/${date.day}`}/${date.year}`
  return seconds ? `${text} ${clockText(seconds)}` : text
}

/**
 * A stored number as the editor shows it: 1/5/2024 for a date cell and 15% for a percent cell.
 * A value whose text would not be read back as the same value is shown as the plain number.
 */
export function editableNumberText(value: number, numFmt: string | undefined): string {
  if (!Number.isFinite(value) || !numFmt || numFmt === 'General' || numFmt === '@') return String(value)
  if (isPercentFormat(numFmt)) {
    for (const digits of [15, 16, 17]) {
      const text = `${Number((value * 100).toPrecision(digits))}%`
      if (parseCellInput(text)?.value === value || digits === 17) return text
    }
  }
  if (isDateTimeFormat(numFmt) && value >= 0) {
    const dayFirst = isDayFirstFormat(numFmt)
    const text = dateText(value, dayFirst, /[hs]/.test(formatLetters(numFmt)))
    const back = text === null ? undefined : parseCellInput(text, undefined, { dayFirst })?.value
    if (text !== null && typeof back === 'number' && Math.abs(back - value) < 1e-8) return text
  }
  return String(value)
}

export function normalizeFormula(formula: string) {
  return formula.trim().replace(/^=/, '')
}

export function rawCellValue(cell?: CellData) {
  if (!cell) return ''
  if (cell.formula) return `=${normalizeFormula(cell.formula)}`
  if (cell.value === null || cell.value === undefined) return ''
  // Never stringify a structured value into "[object Object]" — fall back to the text the
  // file rendered.
  if (typeof cell.value === 'object') return cell.display ?? ''
  // Text shows Excel's leading apostrophe when it was typed with one or would otherwise be read
  // back as a number, date, logical, or formula, so editing it again keeps it text.
  if (typeof cell.value === 'string') {
    const textFormat = (cell.numFmt || cell.style?.numFmt) === '@'
    if (textFormat ? cell.value.startsWith("'") : cell.style?.quotePrefix || textNeedsQuotePrefix(cell.value)) return `'${cell.value}`
  }
  return typeof cell.value === 'number' ? editableNumberText(cell.value, cell.numFmt || cell.style?.numFmt) : String(cell.value)
}

export function parseDraft(draft: string, previous: CellData = {}): CellData {
  const next: CellData = { ...previous }
  delete next.display
  delete next.result
  delete next.resultType
  delete next.formula
  delete next.formulaType
  delete next.formulaRange
  delete next.dynamicFormula
  delete next.value
  delete next.type
  delete next.richText
  delete next.arrayMember
  // New content drops the legacy-formula marker and the apostrophe style of the old content.
  delete (next as CellData & { implicitIntersection?: boolean }).implicitIntersection
  if (next.style?.quotePrefix !== undefined) {
    const style = { ...next.style }
    delete style.quotePrefix
    if (Object.keys(style).length) next.style = style
    else delete next.style
  }

  const textFormat = (previous.numFmt || previous.style?.numFmt) === '@'
  if (draft.startsWith("'") || textFormat) {
    next.value = draft.startsWith("'") ? draft.slice(1) : draft
    // Excel's quotePrefix style remembers the apostrophe, so the text stays text when edited.
    if (draft.startsWith("'") && !textFormat) next.style = { ...next.style, quotePrefix: 1 }
    return next
  }
  if (draft.startsWith('=')) {
    const formula = normalizeFormula(draft)
    if (formula) next.formula = formula
    return next
  }
  if (!draft.length) return next
  const existingFormat = previous.numFmt || previous.style?.numFmt
  const parsed = parseCellInput(draft, undefined, { dayFirst: isDayFirstFormat(existingFormat) })
  if (!parsed) {
    // "+B1+C1" and "-A1*2" typed without "=" are formulas, as in Excel.
    const formula = formulaFromSignedEntry(draft)
    if (formula) next.formula = formula
    else next.value = draft
    return next
  }
  next.value = parsed.value
  // In a percent cell, 15 means 15%; a fraction such as 0.15 is already the value (Excel).
  if (typeof parsed.value === 'number' && Math.abs(parsed.value) >= 1 && isPercentFormat(existingFormat) && PLAIN_NUMBER.test(draft.trim())) {
    next.value = Number((parsed.value / 100).toPrecision(15))
  }
  if (parsed.type) next.type = parsed.type
  // An entry only brings its implied format into a General cell (a typed "15%" keeps an
  // existing percent format; a date typed into a currency cell keeps the currency format).
  if (parsed.numFmt && (!existingFormat || existingFormat === 'General')) next.numFmt = parsed.numFmt
  return next
}

export interface SearchOptions {
  matchCase: boolean
  entireCell: boolean
  workbook: boolean
  lookIn: 'values' | 'formulas'
}

export function textMatches(text: string, query: string, options: SearchOptions) {
  if (!query) return false
  if (options.matchCase) return options.entireCell ? text === query : text.includes(query)
  const haystack = text.toLocaleLowerCase()
  const needle = query.toLocaleLowerCase()
  return options.entireCell ? haystack === needle : haystack.includes(needle)
}

export function replaceAllOccurrences(source: string, query: string, replacement: string, matchCase = false) {
  if (!query) return source
  if (matchCase) return source.split(query).join(replacement)
  // Compare per candidate position instead of index-mapping across a
  // lowercased copy: toLocaleLowerCase can change string length (e.g. 'İ'),
  // which would scatter haystack indices across the original source.
  const needle = query.toLocaleLowerCase()
  let output = ''
  let position = 0
  let index = 0
  while (index + query.length <= source.length) {
    if (source.slice(index, index + query.length).toLocaleLowerCase() === needle) {
      output += source.slice(position, index) + replacement
      index += query.length
      position = index
    } else {
      index += 1
    }
  }
  return output + source.slice(position)
}

/**
 * What Find compares for a cell's contents: the formula, or the entry without the display
 * apostrophe rawCellValue adds to number-like text (Excel finds text "100" by 100).
 */
export function searchableCellText(cell: CellData) {
  if (!cell.formula && typeof cell.value === 'string') return cell.value
  return rawCellValue(cell)
}

export function replacementDraft(cell: CellData, query: string, replacement: string, options?: SearchOptions) {
  const matchCase = Boolean(options?.matchCase)
  if (cell.formula) {
    if (options?.entireCell) return textMatches(`=${cell.formula}`, query, options) ? replacement : null
    const replaced = replaceAllOccurrences(cell.formula, query, replacement, matchCase)
    return replaced === cell.formula ? null : `=${replaced}`
  }
  // Dates and percentages are replaced as they are edited (1/5/2024, 15%), not as serials.
  const source = searchableCellText(cell)
  // Text that shows an apostrophe ('100) stays text after Replace, as in Excel.
  const keepText = typeof cell.value === 'string' && rawCellValue(cell).startsWith("'") ? "'" : ''
  if (options?.entireCell) return textMatches(source, query, options) ? `${keepText}${replacement}` : null
  const replaced = replaceAllOccurrences(source, query, replacement, matchCase)
  return replaced === source ? null : `${keepText}${replaced}`
}
