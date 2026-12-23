'use strict'

// The parts of Mail merge that are only text: matching fields to columns, Word's field codes
// and their switches, record ranges and file names. Node built-ins only: the home screen's
// main process loads this unbundled, and the merge worker has it too.

const { CombineError } = require('./combine-policy.cjs')

// ---------------------------------------------------------------------------
// Fields and columns
// ---------------------------------------------------------------------------

/** What a name is compared by: letters and digits only, in lower case and without accents. */
function nameKey(name) {
  const text = String(name ?? '').normalize('NFKD').replace(/\p{M}/gu, '').toLowerCase()
  return text.replace(/[^\p{L}\p{N}]/gu, '') || text.trim()
}

/** The names a field may be found by: its own, Word's M_ form, and the last part of a PDF field's path. */
function fieldKeys(name) {
  const keys = [nameKey(name)]
  if (/^M_/i.test(name)) keys.push(nameKey(name.slice(2)))
  const last = String(name).split('.').at(-1).replace(/\[\d+\]$/, '')
  if (last !== name) keys.push(nameKey(last))
  return keys.filter(Boolean)
}

/**
 * @param {Array<{key: string, name: string}>} fields
 * @param {string[]} columns
 * @returns {Record<string, number>} field key → column index, -1 when no column has that name
 */
function matchFields(fields, columns) {
  const byKey = new Map()
  columns.forEach((column, index) => { const key = nameKey(column); if (!byKey.has(key)) byKey.set(key, index) })
  const matches = Object.create(null)
  for (const field of fields) {
    const key = fieldKeys(field.name).find((candidate) => byKey.has(candidate))
    matches[field.key] = key === undefined ? -1 : byKey.get(key)
  }
  return matches
}

// ---------------------------------------------------------------------------
// Values: numbers and dates
// ---------------------------------------------------------------------------

/** The number a text shows, or null: "$1,234.50", "1.234,50 €", "(12)", "5%". */
function parseNumber(value) {
  let text = String(value ?? '').trim()
  if (!/\d/.test(text) || /\p{L}{4,}/u.test(text)) return null
  const negative = /^\(.*\)$/.test(text) || /^[^\d]*[-−]/.test(text)
  const percent = text.includes('%')
  text = text.replace(/[^\d.,]/g, '')
  const last = Math.max(text.lastIndexOf(','), text.lastIndexOf('.'))
  if (last >= 0) {
    const mark = text[last]
    const other = mark === ',' ? '.' : ','
    const groups = text.indexOf(mark) !== last || (mark === ',' && !text.includes(other) && /^[1-9]\d{0,2},\d{3}$/.test(text))
    text = groups ? text.replace(/[.,]/g, '') : text.slice(0, last).replace(/[.,]/g, '') + '.' + text.slice(last + 1)
  }
  const number = Number(text)
  if (!Number.isFinite(number)) return null
  return (negative ? -number : number) / (percent ? 100 : 1)
}

/** Excel's day number as a UTC time in milliseconds. */
function serialTime(serial) {
  return Math.round(((serial < 60 ? serial + 1 : serial) - 25569) * 86400) * 1000
}

function dayFirst() {
  try {
    const order = new Intl.DateTimeFormat(undefined, { day: 'numeric', month: 'numeric', year: 'numeric' }).formatToParts(0).map((part) => part.type)
    return order.indexOf('day') < order.indexOf('month')
  } catch { return false }
}

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']

/** The date a text shows, as a UTC time, or null. */
function parseDate(value) {
  const text = String(value ?? '').trim()
  const clock = /(?:^|[\sT])(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.\d+)?\s*([ap]m)?\s*Z?$/i.exec(text)
  const head = clock ? text.slice(0, clock.index).trim() : text
  let day, month, year
  let match
  if ((match = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(head))) [, year, month, day] = match.map(Number)
  else if ((match = /^(\d{1,2})([-/.])(\d{1,2})\2(\d{2}|\d{4})$/.exec(head))) {
    const [first, second] = [Number(match[1]), Number(match[3])]
    const daysFirst = match[2] === '.' || first > 12 || (second <= 12 && dayFirst())
    ;[day, month] = daysFirst ? [first, second] : [second, first]
    year = Number(match[4])
  } else {
    const words = /^(?:\p{L}+,?\s+)?(?:(\d{1,2})(?:st|nd|rd|th)?[\s-]+(\p{L}{3,})\.?|(\p{L}{3,})\.?\s+(\d{1,2})(?:st|nd|rd|th)?),?[\s-]+(\d{4}|\d{2})$/u.exec(head)
    if (!words) return null
    day = Number(words[1] || words[4])
    month = MONTHS.indexOf((words[2] || words[3]).slice(0, 3).toLowerCase()) + 1
    year = Number(words[5])
  }
  if (year < 100) year += year < 50 ? 2000 : 1900
  if (month < 1 || month > 12 || day < 1 || day > new Date(Date.UTC(year, month, 0)).getUTCDate()) return null
  let hour = clock ? Number(clock[1]) : 0
  if (clock?.[4]) hour = (hour % 12) + (/p/i.test(clock[4]) ? 12 : 0)
  if (hour > 23) return null
  return Date.UTC(year, month - 1, day, hour, clock ? Number(clock[2]) : 0, clock?.[3] ? Number(clock[3]) : 0)
}

function datePart(language, time, options, type) {
  for (const locale of [language, 'en-US']) {
    try { return new Intl.DateTimeFormat(locale, { timeZone: 'UTC', ...options }).formatToParts(time).find((part) => part.type === type)?.value ?? '' } catch { /* Not a language it knows. */ }
  }
  return ''
}

/** Word's date picture (\@): d, dd, ddd, dddd, M … MMMM, yy, yyyy, h, H, m, s, AM/PM and 'text'. */
function formatDate(time, picture, language = 'en-US') {
  const date = new Date(time)
  const two = (value) => String(value).padStart(2, '0')
  const afternoon = date.getUTCHours() >= 12
  return picture.replace(/'([^']*)'|am\/pm|y+|M+|m+|d+|D+|h+|H+|s+/gi, (token, quoted) => {
    if (quoted !== undefined) return quoted
    if (/^am\/pm$/i.test(token)) return token[0] === 'a' ? (afternoon ? 'pm' : 'am') : (afternoon ? 'PM' : 'AM')
    const long = token.length >= 4
    switch (token[0]) {
      case 'y': case 'Y': return token.length > 2 ? String(date.getUTCFullYear()) : two(date.getUTCFullYear() % 100)
      case 'M':
        if (token.length <= 2) return token.length === 2 ? two(date.getUTCMonth() + 1) : String(date.getUTCMonth() + 1)
        return datePart(language, time, { month: long ? 'long' : 'short', ...(/d/i.test(picture) ? { day: 'numeric' } : {}) }, 'month')
      case 'd': case 'D':
        if (token.length <= 2) return token.length === 2 ? two(date.getUTCDate()) : String(date.getUTCDate())
        return datePart(language, time, { weekday: long ? 'long' : 'short' }, 'weekday')
      case 'H': return token.length > 1 ? two(date.getUTCHours()) : String(date.getUTCHours())
      case 'h': { const hour = date.getUTCHours() % 12 || 12; return token.length > 1 ? two(hour) : String(hour) }
      case 'm': return token.length > 1 ? two(date.getUTCMinutes()) : String(date.getUTCMinutes())
      default: return token.length > 1 ? two(date.getUTCSeconds()) : String(date.getUTCSeconds())
    }
  })
}

/** Word's number picture (\#), without the spaces Word puts where a # has no digit. */
function formatNumber(value, picture) {
  const sections = []
  let start = 0
  let quoted = false
  for (let index = 0; index <= picture.length; index += 1) {
    if (picture[index] === "'") quoted = !quoted
    if (index === picture.length || (picture[index] === ';' && !quoted)) { sections.push(picture.slice(start, index)); start = index + 1 }
  }
  let section = sections[0]
  let sign = value < 0 ? '-' : ''
  if (value < 0 && sections.length > 1) { section = sections[1]; sign = '' } else if (value === 0 && sections.length > 2) section = sections[2]
  const digits = /[.,]?[0#x](?:[0#x.,\s]*[0#x])?/i.exec(section.replace(/'[^']*'/g, (text) => '\0'.repeat(text.length)))
  const literal = (text) => text.replace(/'([^']*)'/g, '$1').replace(/'/g, '')
  if (!digits) return literal(section)
  const pattern = digits[0]
  const marks = pattern.replace(/[^.,]/g, '')
  const last = marks.at(-1)
  // The last separator is the decimal one, unless it is repeated or a single comma in front or before three digits.
  const decimal = last && marks.indexOf(last) === marks.lastIndexOf(last) && !(last === ',' && marks.length === 1 && /^,|,[0#x]{3}$/i.test(pattern))
  const point = decimal ? pattern.lastIndexOf(last) : -1
  const whole = point < 0 ? pattern : pattern.slice(0, point)
  const decimals = point < 0 ? '' : pattern.slice(point + 1)
  const group = /[.,\s]/.exec(whole)?.[0] || ''
  const scaled = Math.abs(value) * (section.includes('%') ? 100 : 1)
  let [integer, fraction = ''] = Number(scaled.toPrecision(15)).toFixed(Math.min(decimals.length, 20)).split('.')
  const required = decimals.replace(/[^0]+$/, '').length
  while (fraction.length > required && fraction.endsWith('0')) fraction = fraction.slice(0, -1)
  const minimum = (whole.match(/0/g) || []).length
  integer = integer === '0' && !minimum ? '' : integer.padStart(minimum, '0')
  if (!Number(integer + fraction)) sign = ''
  if (group) integer = integer.replace(/\B(?=(\d{3})+$)/g, group)
  const before = section.slice(0, digits.index)
  const after = section.slice(digits.index + pattern.length)
  if (/[-+]/.test(before + after)) sign = ''
  return sign + literal(before) + integer + (fraction ? pattern[point] + fraction : '') + literal(after)
}

// ---------------------------------------------------------------------------
// Word's field codes
// ---------------------------------------------------------------------------

/**
 * Splits a field code into words, quoted texts, operators and switches.
 * @param {Array<string|object>} parts the code; an object stands for a field inside it
 * @returns {Array<{type: 'word'|'quoted'|'operator'|'switch', parts: Array<string|object>}>}
 */
function codeTokens(parts) {
  const items = parts.flatMap((part) => (typeof part === 'string' ? Array.from(part) : [part]))
  const tokens = []
  let token = null
  const add = (value) => {
    if (typeof value === 'string' && typeof token.parts.at(-1) === 'string') token.parts[token.parts.length - 1] += value
    else token.parts.push(value)
  }
  const start = (type) => { token = { type, parts: [] }; tokens.push(token) }
  let quoted = false
  for (let index = 0; index < items.length; index += 1) {
    const item = items[index]
    if (quoted) {
      if (item === '\\' && ['"', '\\', '“', '”'].includes(items[index + 1])) { index += 1; add(items[index]) }
      else if (item === '"' || item === '”') { quoted = false; token = null }
      else add(item)
      continue
    }
    if (item === '"' || item === '“') { start('quoted'); quoted = true; continue }
    if (typeof item === 'string' && /\s/.test(item)) { token = null; continue }
    if (item === '\\' && typeof items[index + 1] === 'string' && token?.type !== 'word') { index += 1; start('switch'); add(items[index].toLowerCase()); token = null; continue }
    if (item === '=' || item === '<' || item === '>') { if (token?.type !== 'operator') start('operator'); add(item); continue }
    if (token?.type !== 'word') start('word')
    add(item)
  }
  return tokens
}

const plain = (token) => (token ? token.parts.filter((part) => typeof part === 'string').join('') : '')

/** Reads the switches from token index on into a field description. */
function readSwitches(tokens, index, field) {
  for (; index < tokens.length; index += 1) {
    if (tokens[index].type !== 'switch') continue
    const name = plain(tokens[index])
    const argument = tokens[index + 1]
    if (!['*', '@', '#', 'b', 'f'].includes(name) || !argument || argument.type === 'switch') continue
    index += 1
    // An unquoted picture goes on until the next switch.
    let text = plain(argument)
    if (argument.type !== 'quoted' && (name === '@' || name === '#')) {
      while (tokens[index + 1] && tokens[index + 1].type !== 'switch') { index += 1; text += (name === '@' ? ' ' : '') + plain(tokens[index]) }
    }
    if (name === '*') {
      const format = text.toLowerCase()
      if (['upper', 'lower', 'firstcap', 'caps'].includes(format)) field.letters = format
      if (format === 'charformat') field.codeFormat = true
    } else field[{ '@': 'date', '#': 'number', b: 'before', f: 'after' }[name]] = text
  }
  return field
}

/**
 * What a field code asks for, when it is one Simple fills itself.
 * @param {Array<string|object>} parts the code; an object is the description of a field inside it
 * @returns {{type: 'field'|'number'|'if'|'next'}|null}
 */
function readFieldCode(parts) {
  const tokens = codeTokens(parts)
  const keyword = tokens[0]?.type === 'word' ? plain(tokens[0]).toUpperCase() : ''
  if (keyword === 'MERGEFIELD') {
    let index = 1
    const words = []
    if (tokens[1]?.type === 'quoted') { words.push(plain(tokens[1])); index = 2 } else for (; index < tokens.length && tokens[index].type !== 'switch'; index += 1) words.push(plain(tokens[index]))
    const name = words.join(' ').replace(/\s+/g, ' ').trim()
    return name ? readSwitches(tokens, index, { type: 'field', name }) : null
  }
  if (keyword === 'MERGEREC' || keyword === 'MERGESEQ') return { type: 'number', which: keyword === 'MERGEREC' ? 'record' : 'sequence' }
  if (keyword === 'NEXT' || keyword === 'NEXTIF' || keyword === 'SKIPIF') return { type: 'next' }
  if (keyword === 'IF') {
    const [left, operator, right, yes, no] = tokens.slice(1)
    const value = (token) => token && (token.type === 'word' || token.type === 'quoted')
    if (!value(left) || operator?.type !== 'operator' || !['=', '<>', '<', '>', '<=', '>='].includes(plain(operator)) || !value(right)) return null
    return readSwitches(tokens, 4, {
      type: 'if', left: left.parts, operator: plain(operator), right: right.parts,
      yes: value(yes) ? yes.parts : [], no: value(yes) && value(no) ? no.parts : [],
    })
  }
  return null
}

/** Every merge field a description needs, also those inside an IF. */
function fieldNames(field) {
  if (field.type === 'field') return [field.name]
  if (field.type !== 'if') return []
  return [...field.left, ...field.right, ...field.yes, ...field.no].flatMap((part) => (typeof part === 'string' ? [] : fieldNames(part)))
}

function changeLetters(text, letters) {
  switch (letters) {
    case 'upper': return text.toUpperCase()
    case 'lower': return text.toLowerCase()
    case 'firstcap': return text.replace(/\p{L}/u, (letter) => letter.toUpperCase())
    case 'caps': return text.replace(/(^|\s)(\p{L})/gu, (_match, space, letter) => space + letter.toUpperCase())
    default: return text
  }
}

/** Word's comparison in an IF: numbers by value, text by its exact letters; = and <> allow * and ? on the right. */
function compare(left, operator, right) {
  const numbers = [left, right].map((text) => (/\p{L}/u.test(text) ? null : parseNumber(text)))
  const numeric = !numbers.includes(null)
  if (operator === '=' || operator === '<>') {
    let same = numeric ? numbers[0] === numbers[1] : left === right
    if (!numeric && /[*?]/.test(right)) {
      const pattern = right.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*+/g, '[^]*').replace(/\?/g, '[^]')
      same = new RegExp('^' + pattern + '$', 'u').test(left)
    }
    return operator === '=' ? same : !same
  }
  const [a, b] = numeric ? numbers : [left, right]
  return operator === '<' ? a < b : operator === '>' ? a > b : operator === '<=' ? a <= b : a >= b
}

/**
 * The text a field gets for one record.
 * @param {object} field from readFieldCode
 * @param {{value: (name: string) => {text: string, number?: number, date?: number}, record: number, sequence: number, language?: string}} record
 */
function fieldText(field, record) {
  if (field.type === 'number') return String(record[field.which])
  if (field.type === 'next') return ''
  if (field.type === 'if') {
    const text = (parts) => parts.map((part) => (typeof part === 'string' ? part : fieldText(part, record))).join('')
    return changeLetters(text(compare(text(field.left), field.operator, text(field.right)) ? field.yes : field.no), field.letters)
  }
  const value = record.value(field.name)
  let { text } = value
  if (text && field.date) {
    const time = value.date !== undefined ? serialTime(value.date) : value.number === undefined ? parseDate(text) : null
    if (time !== null) text = formatDate(time, field.date, record.language)
  }
  if (text && field.number && value.date === undefined) {
    const number = value.number !== undefined ? value.number : parseNumber(text)
    if (number !== null) text = formatNumber(number, field.number)
  }
  text = changeLetters(text, field.letters)
  return text ? (field.before || '') + text + (field.after || '') : ''
}

// ---------------------------------------------------------------------------
// PDF form fields
// ---------------------------------------------------------------------------

const YES = new Set(['yes', 'y', 'true', '1', 'x', 'on', 'checked', 'ja', 'oui', 'si', '✓', '✔', '☑', '☒'])
const NO = new Set(['', 'no', 'n', 'false', '0', 'off', 'unchecked', 'nein', 'non', '☐', '-'])

/**
 * The value a PDF form field gets for a text from the data.
 * @param {{kind: string, choices?: Array<{value: string, label: string}>, many?: boolean, free?: boolean}} field
 * @returns {{value: any, fits: boolean}} fits: false when the text is not one of the field's choices
 */
function formValue(field, text) {
  if (field.kind === 'text') return { value: text, fits: true }
  const wanted = text.trim()
  const find = (candidate) => field.choices.find((choice) => choice.label === candidate) || field.choices.find((choice) => choice.value === candidate)
    || field.choices.find((choice) => nameKey(choice.label) === nameKey(candidate) || nameKey(choice.value) === nameKey(candidate))
  const exact = wanted && find(wanted)
  if (exact) return { value: exact.value, fits: true }
  if (field.kind === 'check') {
    const word = wanted.toLowerCase()
    if (YES.has(word)) return { value: true, fits: true }
    return { value: false, fits: NO.has(word) }
  }
  if (!wanted) return { value: '', fits: true }
  if (field.many) {
    const found = wanted.split(/[\n;,]/).filter((part) => part.trim()).map((part) => find(part.trim()))
    if (found.length && !found.includes(undefined)) return { value: [...new Set(found.map((choice) => choice.value))], fits: true }
  }
  return field.free ? { value: wanted, fits: true } : { value: '', fits: false }
}

// ---------------------------------------------------------------------------
// Records and file names
// ---------------------------------------------------------------------------

/**
 * @param {string} value "" for all, or "1-20, 25"
 * @param {number} count
 * @returns {number[]} record numbers from 0, in order and without repeats
 */
function recordRange(value, count) {
  const text = String(value || '').trim()
  if (!text) return Array.from({ length: count }, (_, index) => index)
  const chosen = new Set()
  for (const part of text.split(/[,;]/)) {
    if (!part.trim()) continue
    const match = /^\s*(\d+)\s*(?:[-–—]\s*(\d+)\s*)?$/.exec(part)
    if (!match) throw new CombineError('INVALID', 'Write the records as numbers, such as 1-20, 25.')
    const first = Number(match[1])
    const last = Number(match[2] || match[1])
    if (first < 1 || last < first || last > count) throw new CombineError('INVALID', `Choose records between 1 and ${count}.`)
    for (let number = first; number <= last; number += 1) chosen.add(number - 1)
  }
  if (!chosen.size) throw new CombineError('INVALID', 'Write the records as numbers, such as 1-20, 25.')
  return [...chosen].sort((a, b) => a - b)
}

const RESERVED = /^(?:con|prn|aux|nul|com[0-9¹²³]|lpt[0-9¹²³]|conin\$|conout\$)(?:\.|$)/i
const MAX_NAME_BYTES = 180

/** A file name (without extension) that every system accepts. */
function safeName(value) {
  const name = String(value ?? '').toWellFormed().normalize('NFC')
    .replace(/[\p{Cc}\p{Zl}\p{Zp}\u{202a}-\u{202e}\u{2066}-\u{2069}<>:"/\\|?*]+/gu, ' ').replace(/\s+/g, ' ').trim()
  let short = ''
  for (const character of name) { if (Buffer.byteLength(short + character) > MAX_NAME_BYTES) break; short += character }
  short = short.replace(/^[.\s]+|[.\s]+$/g, '')
  return RESERVED.test(short) ? '_' + short : short
}

/** Reads a pattern such as "{Name} letter {n}". Throws for a name that is not a column. */
function readPattern(pattern, columns) {
  const text = String(pattern ?? '')
  const keys = columns.map(nameKey)
  const parts = []
  let last = 0
  for (const match of text.matchAll(/\{([^{}]*)\}/g)) {
    parts.push(text.slice(last, match.index))
    last = match.index + match[0].length
    if (match[1].trim().toLowerCase() === 'n') { parts.push({ number: true }); continue }
    const column = keys.indexOf(nameKey(match[1]))
    if (!match[1].trim() || column < 0) throw new CombineError('INVALID', `The file name uses {${match[1]}}, but the data has no column with that name.`)
    parts.push({ column })
  }
  parts.push(text.slice(last))
  return parts
}

/** @returns {string} the file name of one record, without extension */
function fileName(parts, cells, number) {
  return safeName(parts.map((part) => (typeof part === 'string' ? part : part.number ? number : cells[part.column] ?? '')).join('')) || `Record ${number}`
}

/** The pattern shown first: the column that looks like a name, and the template's own name. */
function suggestPattern(columns, templateName) {
  const keys = columns.map(nameKey)
  let index = ['name', 'fullname', 'company', 'customer'].map((key) => keys.indexOf(key)).find((found) => found >= 0)
  index ??= keys.findIndex((key) => key.includes('name'))
  const column = columns[Math.max(index, 0)]
  const stem = String(templateName).replace(/\.[^.]+$/, '').replace(/[{}]/g, '')
  return !column || /[{}]/.test(column) ? `${stem} {n}` : `{${column}} ${stem}`
}

/** A record as fieldText wants it. */
function recordReader(row, matches, { record, sequence, language }) {
  return {
    record, sequence, language,
    value: (name) => {
      const column = matches[nameKey(name)]
      if (!(column >= 0)) return { text: '' }
      return { text: row.cells[column] ?? '', number: row.numbers?.[column], date: row.dates?.[column] }
    },
  }
}

/** How a record is called in messages: its number and its first filled cell. */
function recordLabel(row, number) {
  const text = (row.cells.find((cell) => cell.trim()) || '').replace(/\s+/g, ' ').trim()
  return `Record ${number}${text ? ` (${text.length > 40 ? `${text.slice(0, 39)}…` : text})` : ''}`
}

module.exports = {
  codeTokens, fieldNames, fieldText, fileName, formValue, formatDate, formatNumber, matchFields, nameKey, parseDate, parseNumber,
  readFieldCode, readPattern, recordLabel, recordRange, recordReader, safeName, serialTime, suggestPattern,
}
