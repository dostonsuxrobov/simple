'use strict'

// Protection of sheets and workbooks in the files SheetJS reads: it leaves out who may change
// what, the password, and which cells stay open. The model has the attribute names of .xlsx
// (<sheetProtection>, <workbookProtection>, <fileSharing>), whichever file it came from.

const JSZip = require('jszip')

// In the order of the bits of EnhancedProtection (.xls) and the fields of BrtSheetProtection (.xlsb).
const PERMISSIONS = ['objects', 'scenarios', 'formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks', 'deleteColumns', 'deleteRows', 'selectLockedCells', 'sort', 'autoFilter', 'pivotTables', 'selectUnlockedCells']
// Allowed on a protected sheet unless the file says otherwise.
const ALLOWED_BY_DEFAULT = new Set(['objects', 'scenarios', 'selectLockedCells', 'selectUnlockedCells'])
const MAX_OPEN_COLUMNS = 1_024
// Empty cells that are added to the sheet only to say that they are open, and cells looked at.
const MAX_ADDED_CELLS = 50_000
const MAX_OPEN_CELLS = 2_000_000

const legacyHash = (value) => value.toString(16).toUpperCase().padStart(4, '0')

/** `isAllowed` answers for each name in PERMISSIONS. */
function sheetProtectionFrom(isAllowed, password = {}) {
  const protection = { sheet: true, ...password }
  PERMISSIONS.forEach((name, index) => {
    const allowed = Boolean(isAllowed(name, index))
    if (allowed !== ALLOWED_BY_DEFAULT.has(name)) protection[name] = allowed
  })
  return protection
}

function columnNumber(address) {
  let column = 0
  for (const letter of /^[A-Z]*/.exec(address)[0]) column = column * 26 + letter.charCodeAt(0) - 64
  return column
}

function columnName(column) {
  let name = ''
  for (let rest = column; rest > 0; rest = Math.floor((rest - 1) / 26)) name = String.fromCharCode(65 + (rest - 1) % 26) + name
  return name
}

/** Marks the cells and columns ([first, last], from 1) that can be changed on a protected sheet. */
function unlockCells(sheet, { cells = [], columns = [] }) {
  const mark = (item, locked) => ({ ...item, style: { ...item?.style, protection: { ...item?.style?.protection, locked } } })
  let added = 0
  for (const address of cells) {
    if (!sheet.cells[address] && (added += 1) > MAX_ADDED_CELLS) continue
    sheet.cells[address] = mark(sheet.cells[address], false)
    sheet.rowCount = Math.max(sheet.rowCount || 1, Number(/\d+$/.exec(address)[0]))
    sheet.colCount = Math.max(sheet.colCount || 1, columnNumber(address))
  }
  const open = new Set()
  for (const [first, last] of columns) for (let column = first; column <= Math.min(last, MAX_OPEN_COLUMNS); column += 1) open.add(column)
  if (!open.size) return
  sheet.columnProperties = sheet.columnProperties || {}
  for (const column of open) sheet.columnProperties[String(column)] = mark(sheet.columnProperties[String(column)], false)
  // A cell has its own setting; without one it would follow the column.
  for (const [address, cell] of Object.entries(sheet.cells)) {
    if (open.has(columnNumber(address)) && cell.style?.protection?.locked !== false) sheet.cells[address] = mark(cell, true)
  }
}

// ---- .xlsb (MS-XLSB) ----

// Cells are the records 1 to 11 and 62; 12 to 18 are short ones without a column: the next after the last.
const BRT = { ROW: 0, LAST_CELL: 11, LAST_SHORT_CELL: 18, RICH_CELL: 62, XF: 47, COLUMN: 60, SHEET: 156, CELL_XFS: 617, CELL_XFS_END: 618, SHEET_PROTECTION: 535, SHEET_PROTECTION_ISO: 678, BOOK_PROTECTION: 534, BOOK_PROTECTION_ISO: 677, FILE_SHARING: 548, FILE_SHARING_ISO: 676 }

function* binaryRecords(bytes) {
  let offset = 0
  const number = (most) => {
    let value = 0
    for (let index = 0; index < most && offset < bytes.length; index += 1) {
      const byte = bytes[offset]
      offset += 1
      value |= (byte & 0x7f) << (7 * index)
      if (byte < 0x80) break
    }
    return value
  }
  while (offset < bytes.length) {
    const type = number(2)
    const size = number(4)
    if (offset + size > bytes.length) return
    yield { type, data: bytes.subarray(offset, offset + size) }
    offset += size
  }
}

function fieldReader(data, start) {
  let offset = start
  const block = (unit) => {
    const count = data.readUInt32LE(offset)
    offset += 4
    if (count === 0xffffffff) return Buffer.alloc(0)
    const bytes = data.subarray(offset, offset + count * unit)
    offset += count * unit
    return bytes
  }
  const text = () => block(2).toString('utf16le')
  return {
    text,
    password(spinCount) {
      const [hash, salt] = [block(1), block(1)]
      const algorithmName = text()
      return hash.length ? { algorithmName, hashValue: hash.toString('base64'), saltValue: salt.toString('base64'), spinCount } : {}
    },
  }
}

const forWorkbook = (password) => Object.fromEntries(Object.entries(password).map(([key, value]) => [`workbook${key[0].toUpperCase()}${key.slice(1)}`, String(value)]))

function workbookLocks(structure, windows, password) {
  return structure || windows ? { ...(structure ? { lockStructure: '1' } : {}), ...(windows ? { lockWindows: '1' } : {}), ...password } : null
}

function fileSharingFrom(readOnlyRecommended, userName, password) {
  if (!readOnlyRecommended && !Object.keys(password).length) return null
  return { ...(readOnlyRecommended ? { readOnlyRecommended: '1' } : {}), ...(userName ? { userName } : {}), ...password }
}

async function importXlsbProtection(buffer, model) {
  const zip = await JSZip.loadAsync(buffer)
  const read = (name) => zip.file(name)?.async('nodebuffer') ?? null
  const relationships = new Map()
  for (const [tag] of (await zip.file('xl/_rels/workbook.bin.rels').async('string')).matchAll(/<Relationship\b[^>]*>/g)) {
    const [id, target] = ['Id', 'Target'].map((name) => new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1] || '')
    relationships.set(id, target.startsWith('/') ? target.slice(1) : `xl/${target}`)
  }
  const parts = []
  for (const { type, data } of binaryRecords(await read('xl/workbook.bin'))) {
    if (type === BRT.SHEET) parts.push(relationships.get(fieldReader(data, 8).text()))
    else if (type === BRT.BOOK_PROTECTION && !model.metadata.workbookProtection) {
      const hash = data.readUInt16LE(0)
      const flags = data.readUInt16LE(4)
      const locks = workbookLocks(flags & 1, flags & 2, hash ? { workbookPassword: legacyHash(hash) } : {})
      if (locks) model.metadata.workbookProtection = locks
    } else if (type === BRT.BOOK_PROTECTION_ISO) {
      const flags = data.readUInt16LE(8)
      const locks = workbookLocks(flags & 1, flags & 2, forWorkbook(fieldReader(data, 10).password(data.readUInt32LE(0))))
      if (locks) model.metadata.workbookProtection = locks
    } else if (type === BRT.FILE_SHARING && !model.metadata.fileSharing) {
      const hash = data.readUInt16LE(2)
      const sharing = fileSharingFrom(data.readUInt16LE(0), fieldReader(data, 4).text(), hash ? { reservationPassword: legacyHash(hash) } : {})
      if (sharing) model.metadata.fileSharing = sharing
    } else if (type === BRT.FILE_SHARING_ISO) {
      const fields = fieldReader(data, 6)
      const userName = fields.text()
      const { spinCount, ...password } = fields.password(data.readUInt32LE(0))
      model.metadata.fileSharing = fileSharingFrom(data.readUInt16LE(4), userName, { ...password, spinCount: String(spinCount) })
    }
  }

  let openStyles = null
  for (const [index, sheet] of model.sheets.entries()) {
    const bytes = parts[index] && await read(parts[index])
    if (!bytes) continue
    let protection = null
    for (const { type, data } of binaryRecords(bytes)) {
      if (type !== BRT.SHEET_PROTECTION && type !== BRT.SHEET_PROTECTION_ISO) continue
      const iso = type === BRT.SHEET_PROTECTION_ISO
      const start = iso ? 4 : 2
      if (!data.readUInt32LE(start)) break
      const hash = iso ? 0 : data.readUInt16LE(0)
      const password = iso ? fieldReader(data, 68).password(data.readUInt32LE(0)) : hash ? { password: legacyHash(hash) } : {}
      protection = sheetProtectionFrom((_name, field) => data.readUInt32LE(start + 4 + field * 4), password)
      // The older record that follows the newer one repeats it without the password.
      break
    }
    if (!protection) continue
    sheet.sheetProtection = protection
    if (!openStyles) {
      openStyles = []
      let inCells = false
      for (const { type, data } of binaryRecords(await read('xl/styles.bin') || Buffer.alloc(0))) {
        if (type === BRT.CELL_XFS || type === BRT.CELL_XFS_END) inCells = type === BRT.CELL_XFS
        else if (inCells && type === BRT.XF) openStyles.push(!(data.readUInt16LE(12) & 0x1000))
      }
    }
    const cells = []
    const columns = []
    let row = 0
    let column = 0
    for (const { type, data } of binaryRecords(bytes)) {
      if (type === BRT.ROW) {
        row = data.readUInt32LE(0) + 1
        column = 0
      } else if (type <= BRT.LAST_SHORT_CELL || type === BRT.RICH_CELL) {
        const short = type > BRT.LAST_CELL && type <= BRT.LAST_SHORT_CELL
        column = short ? column + 1 : data.readUInt32LE(0) + 1
        if (openStyles[data.readUIntLE(short ? 0 : 4, 3)] && cells.length < MAX_OPEN_CELLS) cells.push(`${columnName(column)}${row}`)
      } else if (type === BRT.COLUMN && openStyles[data.readUInt32LE(12)]) columns.push([data.readUInt32LE(0) + 1, data.readUInt32LE(4) + 1])
    }
    unlockCells(sheet, { cells, columns })
  }
}

// ---- OpenDocument ----

const ATTRIBUTES = '((?:[^>"\']|"[^"]*"|\'[^\']*\')*)'

function attributesOf(text) {
  return Object.fromEntries([...text.matchAll(/([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map(([, name, double, single]) => [name, double ?? single]))
}

function openDocumentPassword(attributes) {
  const key = attributes['protection-key']
  if (!key) return {}
  const digest = attributes['protection-key-digest-algorithm'] || ''
  const secondDigest = attributes['protection-key-digest-algorithm-2'] || ''
  // Excel's own legacy hash, which .xlsx can hold as well.
  if (/legacy-hash-excel$/i.test(digest) && !secondDigest) return { password: Buffer.from(key, 'base64').toString('hex').toUpperCase().padStart(4, '0') }
  return { openDocumentPassword: { key, digest, secondDigest } }
}

/** The names of the cell styles, own or inherited, that leave a cell open to changes. */
function openCellStyles(xml) {
  const styles = new Map()
  for (const [, head, body = ''] of xml.matchAll(new RegExp(`<style:style\\b${ATTRIBUTES}(?<!/)>([\\s\\S]*?)</style:style>`, 'g'))) {
    const attributes = attributesOf(head)
    if (attributes.family !== 'table-cell') continue
    styles.set(attributes.name, { parent: attributes['parent-style-name'], protect: /\bstyle:cell-protect\s*=\s*["']([^"']*)/.exec(body)?.[1] })
  }
  // Styles without content only pass on their parent's setting.
  for (const [, head] of xml.matchAll(new RegExp(`<style:style\\b${ATTRIBUTES}(?<=/)>`, 'g'))) {
    const attributes = attributesOf(head)
    if (attributes.family === 'table-cell') styles.set(attributes.name, { parent: attributes['parent-style-name'] })
  }
  const settingOf = (name, depth = 0) => {
    const style = styles.get(name)
    if (!style || depth > 20) return undefined
    return style.protect ?? settingOf(style.parent, depth + 1)
  }
  return new Set([...styles.keys()].filter((name) => /^(?:none|formula-hidden)$/.test(settingOf(name) || '')))
}

/** `content` and `styles`: the text of content.xml and styles.xml (a .fods has both in one). */
function importOpenDocumentProtection(content, styles, model) {
  const body = new RegExp(`<office:spreadsheet\\b${ATTRIBUTES}>`).exec(content)
  const book = body ? attributesOf(body[1]) : {}
  if (book['structure-protected'] === 'true') model.metadata.workbookProtection = { lockStructure: '1', ...Object.fromEntries(Object.entries(openDocumentPassword(book)).map(([key, value]) => [key === 'password' ? 'workbookPassword' : key, value])) }
  if (!new RegExp(`<table:table\\s(?:[^>"']|"[^"]*"|'[^']*')*\\btable:protected\\s*=\\s*["']true`).test(content)) return

  const openStyles = openCellStyles(content + styles)
  let depth = 0
  let index = -1
  let state = null
  const finish = () => {
    if (!state) return
    const { sheet, options, attributes, cells, columns } = state
    const allowed = { selectLockedCells: true, selectUnlockedCells: true }
    if (options) {
      for (const [name, option] of Object.entries({ selectLockedCells: 'select-protected-cells', selectUnlockedCells: 'select-unprotected-cells', insertColumns: 'insert-columns', insertRows: 'insert-rows', deleteColumns: 'delete-columns', deleteRows: 'delete-rows', autoFilter: 'use-autofilter', pivotTables: 'use-pivot' })) allowed[name] = options[option] === 'true'
    }
    sheet.sheetProtection = sheetProtectionFrom((name) => allowed[name], openDocumentPassword(attributes))
    unlockCells(sheet, { cells, columns })
    state = null
  }
  for (const [, closing, name, text] of content.matchAll(new RegExp(`<(/?)(table:(?:table|table-column|table-row|table-cell|covered-table-cell)|(?:table|loext):table-protection)(?=[\\s/>])${ATTRIBUTES}>`, 'g'))) {
    if (name === 'table:table') {
      if (closing) { depth -= 1; if (!depth) finish() } else {
        depth += 1
        if (depth > 1) continue
        index += 1
        const attributes = attributesOf(text)
        if (attributes.protected === 'true' && model.sheets[index]) state = { sheet: model.sheets[index], attributes, options: null, cells: [], columns: [], columnStyles: [], column: 1, row: 0, next: 1, repeat: 1, rowStyle: '' }
      }
      continue
    }
    if (!state || depth !== 1 || closing) continue
    const attributes = attributesOf(text)
    if (name.endsWith('table-protection')) state.options = attributes
    else if (name === 'table:table-column') {
      const last = state.column + (Number(attributes['number-columns-repeated']) || 1) - 1
      if (openStyles.has(attributes['default-cell-style-name'])) state.columns.push([state.column, last])
      state.columnStyles.push([last, attributes['default-cell-style-name']])
      state.column = last + 1
    } else if (name === 'table:table-row') {
      state.row += state.repeat
      state.repeat = Number(attributes['number-rows-repeated']) || 1
      state.rowStyle = attributes['default-cell-style-name']
      state.next = 1
    } else {
      const first = state.next
      state.next += Number(attributes['number-columns-repeated']) || 1
      const ownStyle = attributes['style-name'] || state.rowStyle
      if (ownStyle && !openStyles.has(ownStyle)) continue
      // Long runs only fill the sheet up to its edge.
      const lastColumn = state.next - first > 256 ? Math.min(state.next, (state.sheet.colCount || 1) + 1) : state.next
      const lastRow = state.row + (state.repeat > 1_000 ? Math.min(state.repeat, Math.max(0, (state.sheet.rowCount || 1) + 1 - state.row)) : state.repeat)
      for (let row = state.row; row < lastRow; row += 1) {
        for (let column = first; column < lastColumn; column += 1) {
          if (state.cells.length >= MAX_OPEN_CELLS) break
          const address = `${columnName(column)}${row}`
          // An empty cell without a style of its own is covered by its column.
          if (ownStyle || (state.sheet.cells[address] && openStyles.has(state.columnStyles.find(([last]) => column <= last)?.[1]))) state.cells.push(address)
        }
        if (state.cells.length >= MAX_OPEN_CELLS) break
      }
    }
  }
}

module.exports = { legacyHash, sheetProtectionFrom, workbookLocks, fileSharingFrom, unlockCells, importXlsbProtection, importOpenDocumentProtection }
