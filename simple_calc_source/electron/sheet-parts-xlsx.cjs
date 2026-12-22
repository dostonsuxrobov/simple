'use strict'

// Worksheet content ExcelJS drops when it reads or writes a package:
// - notes on cells that hold nothing else (such a cell has no <c> element);
// - manual row page breaks on read, and column page breaks both ways;
// - dates stored as ISO text (t="d"), read as their year, and results of what-if data tables;
// - data-validation rules in the x14 extension (Excel writes rules there that refer to other
//   sheets), which are kept as ordinary rules;
// - text that looks like an escape (_x0041_) and carriage returns, which it writes unescaped;
// - links to other workbooks, which formulas such as [1]Sheet1!A1 need.
// What cannot be kept is named in a warning.

const WorksheetXform = require('exceljs/lib/xlsx/xform/sheet/worksheet-xform')
const CellXform = require('exceljs/lib/xlsx/xform/sheet/cell-xform')
const RowBreaksXform = require('exceljs/lib/xlsx/xform/sheet/row-breaks-xform')
const TextXform = require('exceljs/lib/xlsx/xform/strings/text-xform')
const Worksheet = require('exceljs/lib/doc/worksheet')
const DefinedNames = require('exceljs/lib/doc/defined-names')
const Enums = require('exceljs/lib/doc/enums')
const { contentTypeFor, contentTypesOf, escapeXml, parseXml, workbookSheetParts, readRelationships, relsPathFor, renderRelationships } = require('./chart-xlsx.cjs')
const { normalizeValidationKey } = require('./validation-xlsx.cjs')

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const EXTERNAL_LINK_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml'
const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?)?(?:Z)?$/
const ISO_TIME = /^T?(\d{2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?$/
const NUMBER = /^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/
const DAY = 86_400_000
const MAX_MERGED_CELLS = 50_000

let patched = false
const namesModel = Object.getOwnPropertyDescriptor(DefinedNames.prototype, 'model')

/** The 1900-based serial of an ISO date, time or both; null for anything else. */
function serialFromIso(text) {
  const time = (hours, minutes, seconds) => (Number(hours || 0) * 3600 + Number(minutes || 0) * 60 + Number(seconds || 0)) / 86_400
  const clock = ISO_TIME.exec(text)
  if (clock) return time(clock[1], clock[2], clock[3])
  const match = ISO_DATE.exec(text)
  if (!match) return null
  const days = Math.round((Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3])) - Date.UTC(1899, 11, 30)) / DAY)
  return (days < 61 ? days - 1 : days) + time(match[4], match[5], match[6])
}

function installSheetPartPatches() {
  if (patched) return
  patched = true

  // ExcelJS keeps a cell object for every cell a name covers and takes a formula such as
  // SUM('2024'!$A$1:$A$12) for a huge range: out of memory on open and on save. The names
  // themselves are read and written by workbooks.cjs, so here they stay a plain list.
  Object.defineProperty(DefinedNames.prototype, 'model', {
    configurable: true,
    get() { return [...(this.listed || []), ...namesModel.get.call(this)] },
    set(value) { this.matrixMap = {}; this.listed = Array.isArray(value) ? value : [] },
  })

  // ExcelJS creates every cell of a merged range: out of memory for a merged column. For a large
  // range only the cells that exist are marked as merged.
  const mergeCells = Worksheet.prototype._mergeCellsInternal
  Worksheet.prototype._mergeCellsInternal = function mergeLargeRange(range, ignoreStyle) {
    if ((range.bottom - range.top + 1) * (range.right - range.left + 1) <= MAX_MERGED_CELLS) return mergeCells.call(this, range, ignoreStyle)
    if (Object.values(this._merges).some((merge) => merge && merge.intersects(range))) throw new Error('Cannot merge already merged cells')
    const master = this.getCell(range.top, range.left)
    for (const row of this._rows) {
      if (!row || row.number < range.top || row.number > range.bottom) continue
      for (const cell of row._cells) {
        if (cell && cell !== master && cell.col >= range.left && cell.col <= range.right) cell.merge(master, ignoreStyle)
      }
    }
    this._merges[master.address] = range
  }
  // The file lists the merged ranges themselves, not what the cells that exist add up to.
  const prepareSheet = WorksheetXform.prototype.prepare
  WorksheetXform.prototype.prepare = function prepareWithMerges(model, options) {
    prepareSheet.call(this, model, options)
    if (Array.isArray(model.merges)) model.mergeCells = model.merges.filter((range) => /^([A-Z]+\d+):(?!\1$)/.test(range))
  }

  const parseClose = CellXform.prototype.parseClose
  CellXform.prototype.parseClose = function parseCellClose(name) {
    if (name === 'c' && this.t === 'd' && this.model && typeof this.model.value === 'string') {
      const serial = serialFromIso(this.model.value.trim())
      this.t = serial === null ? 'str' : undefined
      if (serial !== null) {
        this.model.value = String(serial)
        this.model.isoDate = true
      }
    }
    // A what-if data table has no formula text; its cells hold plain results.
    if (name === 'c' && this.model && this.model.shareType === 'dataTable' && !this.model.formula) {
      delete this.model.shareType
      delete this.model.ref
    }
    return parseClose.call(this, name)
  }
  const reconcileCell = CellXform.prototype.reconcile
  CellXform.prototype.reconcile = function reconcileIsoDate(model, options) {
    if (model.isoDate) {
      delete model.isoDate
      if (options && options.date1904) {
        if (typeof model.value === 'number' && model.value >= 1) model.value -= 1462
        if (typeof model.result === 'number' && model.result >= 1) model.result -= 1462
      }
    }
    // In a date-formatted cell only a number is a date: a formula's error, text or TRUE stays.
    const result = model.type === Enums.ValueType.Formula && model.result !== undefined && typeof model.result !== 'number' ? model.result : undefined
    if (result === undefined) return reconcileCell.call(this, model, options)
    model.result = undefined
    reconcileCell.call(this, model, options)
    model.result = result
  }

  const reconcileSheet = WorksheetXform.prototype.reconcile
  WorksheetXform.prototype.reconcile = function reconcileWithNotes(model, options) {
    const rel = (model.relationships || []).find((item) => item.Type === `${REL}/comments`)
    const part = rel && options.comments && options.comments[rel.Target]
    if (part && Array.isArray(part.comments) && part.comments.length) addNoteCells(model, part.comments)
    return reconcileSheet.call(this, model, options)
  }

  const renderText = TextXform.prototype.render
  TextXform.prototype.render = function renderEscapedText(xmlStream, model) {
    const text = typeof model === 'string' ? model.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_').replace(/\r/g, '_x000D_') : model
    return renderText.call(this, xmlStream, text)
  }

  const renderBreaks = RowBreaksXform.prototype.render
  RowBreaksXform.prototype.render = function renderRowAndColumnBreaks(xmlStream, model) {
    renderBreaks.call(this, xmlStream, model)
    const columns = model && model.columnBreaks
    if (!Array.isArray(columns) || !columns.length) return
    xmlStream.openNode('colBreaks', { count: columns.length, manualBreakCount: columns.length })
    for (const item of columns) xmlStream.leafNode('brk', item)
    xmlStream.closeNode()
  }
}

function addNoteCells(model, comments) {
  model.rows = (model.rows || []).filter(Boolean)
  const rows = new Map(model.rows.map((row) => [row.number, row]))
  const known = new Map()
  for (const comment of comments) {
    const match = /^([A-Z]{1,3})([1-9]\d*)$/.exec(String((comment && comment.ref) || ''))
    if (!match) continue
    const number = Number(match[2])
    let row = rows.get(number)
    if (!row) {
      row = { number, min: 0, max: 0, cells: [] }
      rows.set(number, row)
      model.rows.push(row)
    }
    if (!known.has(row)) known.set(row, new Map((row.cells || []).filter(Boolean).map((cell) => [cell.address, cell])))
    const cell = known.get(row).get(comment.ref)
    if (!cell) row.cells = [...(row.cells || []), { address: comment.ref, type: Enums.ValueType.Null }]
    // A <c> without value or style reads as a merged cell, which ExcelJS skips.
    else if (cell.type === Enums.ValueType.Merge) cell.type = Enums.ValueType.Null
  }
}

const localName = (name) => String(name || '').replace(/^.*:/, '')
const textOf = (node) => (node ? (node.text || '') + node.children.map(textOf).join('') : '')

function readBreaks(tail, tag) {
  const block = new RegExp(`<(?:\\w+:)?${tag}\\b[^>]*>([\\s\\S]*?)</(?:\\w+:)?${tag}>`).exec(tail)
  if (!block) return []
  const breaks = []
  for (const match of block[1].matchAll(/<(?:\w+:)?brk\b([^>]*)>/g)) {
    const item = {}
    for (const attribute of match[1].matchAll(/\b(id|min|max|man)="(\d+)"/g)) item[attribute[1]] = Number(attribute[2])
    if (item.id >= 1) breaks.push(item)
  }
  return breaks
}

function readExtensionValidations(tail) {
  const block = /<(\w+:)?dataValidations\b[^>]*>(?:(?!<\/?(?:\w+:)?dataValidations\b)[\s\S])*?<(?:\w+:)?sqref>[\s\S]*?<\/\1dataValidations>/.exec(tail)
  if (!block) return []
  const root = parseXml(block[0]).children[0]
  const rules = []
  for (const node of root ? root.children : []) {
    if (localName(node.name) !== 'dataValidation') continue
    const rule = { type: node.attrs.type || 'any', formulae: [] }
    for (const key of ['operator', 'errorStyle', 'errorTitle', 'error', 'promptTitle', 'prompt']) if (node.attrs[key]) rule[key] = node.attrs[key]
    for (const key of ['allowBlank', 'showInputMessage', 'showErrorMessage', 'showDropDown']) if (['1', 'true'].includes(node.attrs[key])) rule[key] = true
    const child = (name) => node.children.find((item) => localName(item.name) === name)
    for (const name of ['formula1', 'formula2']) {
      const text = textOf(child(name)).trim()
      if (text) rule.formulae.push(NUMBER.test(text) && !['list', 'custom'].includes(rule.type) ? Number(text) : text)
    }
    if (!rule.formulae.length) delete rule.formulae
    else if (!rule.operator && ['whole', 'decimal', 'date', 'time', 'textLength'].includes(rule.type)) rule.operator = 'between'
    const keys = textOf(child('sqref')).split(/\s+/).map(normalizeValidationKey).filter(Boolean)
    if (keys.length) rules.push({ keys, rule })
  }
  return rules
}

/** Read what ExcelJS leaves out of every sheet into the model, and warn about what is not kept. */
async function importSheetParts(zipOrBuffer, sheets, warnings) {
  const zip = typeof zipOrBuffer.file === 'function' ? zipOrBuffer : await require('jszip').loadAsync(zipOrBuffer)
  const spilling = await dynamicArrayMetadata(zip)
  for (const part of await workbookSheetParts(zip)) {
    const sheet = sheets.find((item) => item.sourceSheetName === part.name)
    const entry = zip.file(part.part)
    if (!sheet || !entry) continue
    const xml = await entry.async('string')
    if (spilling.size) for (const match of xml.matchAll(/<(?:\w+:)?c\b(?=[^>]*\bcm="(\d+)")[^>]*\br="([A-Z]+\d+)"/g)) {
      const cell = spilling.has(match[1]) && sheet.cells[match[2]]
      if (cell && cell.formulaType === 'array') cell.dynamicFormula = true
    }
    const dataEnd = Math.max(0, xml.search(/<\/(?:\w+:)?sheetData>/))
    const tail = xml.slice(dataEnd)
    const rowBreaks = readBreaks(tail, 'rowBreaks')
    const colBreaks = readBreaks(tail, 'colBreaks')
    if (rowBreaks.length) sheet.rowBreaks = rowBreaks
    if (colBreaks.length) sheet.colBreaks = colBreaks
    for (const { keys, rule } of readExtensionValidations(tail)) {
      sheet.dataValidations = sheet.dataValidations || {}
      for (const key of keys) if (!sheet.dataValidations[key]) sheet.dataValidations[key] = rule
    }

    const lost = []
    if (/<(?:\w+:)?f\b[^>]*\bt="dataTable"/.test(xml)) lost.push('what-if data tables (their results stay as values)')
    if (/<(?:\w+:)?protectedRange\b/.test(tail)) lost.push('ranges that stay editable on the protected sheet')
    if (/<(?:\w+:)?scenario\b/.test(tail)) lost.push('scenarios')
    if (/<(?:\w+:)?customSheetView\b/.test(tail) || /<(?:\w+:)?customSheetView\b/.test(xml.slice(0, dataEnd))) lost.push('custom views')
    if (/<(?:\w+:)?legacyDrawingHF\b/.test(tail)) lost.push('header or footer pictures')
    const relationships = await readRelationships(zip, part.part)
    let filtered = /<(?:\w+:)?filterColumn\b[^>]*[^/]>/.test(tail)
    for (const rel of relationships) {
      const table = rel.type === `${REL}/table` && rel.resolved && zip.file(rel.resolved)
      if (table && /<(?:\w+:)?filterColumn\b[^>]*[^/]>/.test(await table.async('string'))) filtered = true
    }
    if (filtered) lost.push('filter criteria (filtered rows stay hidden)')
    if (/<(?:\w+:)?drawing\b/.test(tail)) {
      const drawing = relationships.find((rel) => rel.type === `${REL}/drawing`)
      const drawingEntry = drawing && drawing.resolved && zip.file(drawing.resolved)
      if (drawingEntry && /<xdr:(?:sp|cxnSp|grpSp|contentPart)\b/.test(await drawingEntry.async('string'))) lost.push('shapes or text boxes')
    }
    if (lost.length) warnings.push(`Sheet "${sheet.name}" contains ${lost.join(', ')} that simple_calc cannot keep when it saves an edited copy.`)
  }
}

// ExcelJS finds these parts by the exact names and relative targets Excel writes.
const SHEET_PARTS = {
  [`${REL}/comments`]: [/^xl\/comments\d+\.xml$/, (number) => `xl/comments${number}.xml`],
  [`${REL}/vmlDrawing`]: [/^xl\/drawings\/vmlDrawing\d+\.vml$/, (number) => `xl/drawings/vmlDrawing${number}.vml`],
  [`${REL}/table`]: [/^xl\/tables\/table\d+\.xml$/, (number) => `xl/tables/table${number}.xml`],
}

/**
 * Packages by other writers (openpyxl puts notes in xl/comments/comment1.xml and uses absolute
 * targets) with their sheet parts named and addressed the way ExcelJS expects, so they open
 * with everything in them. A package that already is comes back as it is.
 */
async function normalizeSheetPartNames(buffer) {
  const zip = await require('jszip').loadAsync(buffer)
  let changed = false
  let number = 9000
  for (const name of Object.keys(zip.files)) {
    const match = /^xl\/worksheets\/_rels\/([^/]+)\.rels$/.exec(name)
    if (!match) continue
    const relationships = await readRelationships(zip, `xl/worksheets/${match[1]}`)
    let rewritten = false
    const kept = []
    for (const rel of relationships) {
      const known = rel.external ? undefined : SHEET_PARTS[rel.type]
      if (known) {
        const source = rel.resolved && zip.file(rel.resolved)
        if (!source) { rewritten = true; continue }
        let part = rel.resolved
        if (!known[0].test(part)) {
          do { number += 1; part = known[1](number) } while (zip.file(part))
          zip.file(part, await source.async('nodebuffer'))
        }
        const target = `../${part.slice(3)}`
        if (rel.target !== target) { rel.target = target; rewritten = true }
      }
      kept.push(rel)
    }
    if (!rewritten) continue
    zip.file(name, renderRelationships(kept))
    changed = true
  }
  return changed ? zip.generateAsync({ type: 'nodebuffer', compression: 'STORE' }) : buffer
}

/** Copy the links to other workbooks from the source package; formulas refer to them by number. */
async function copyExternalLinks(zip, baseBuffer) {
  if (!baseBuffer) return
  const base = await require('jszip').loadAsync(baseBuffer)
  const source = base.file('xl/workbook.xml')
  const target = zip.file('xl/workbook.xml')
  if (!source || !target) return
  const ids = [...(await source.async('string')).matchAll(/<(?:\w+:)?externalReference\b[^>]*?\b\w+:id="([^"]+)"/g)].map((match) => match[1])
  if (!ids.length) return
  const sourceRels = await readRelationships(base, 'xl/workbook.xml')
  const links = ids.map((id) => sourceRels.find((rel) => rel.id === id))
  // A missing one would shift the numbers of the ones after it.
  if (links.some((rel) => !rel || !rel.resolved || !base.file(rel.resolved))) return
  let xml = await target.async('string')
  if (/<(?:\w+:)?externalReferences\b/.test(xml)) return
  const rels = await readRelationships(zip, 'xl/workbook.xml')
  let types = await zip.file('[Content_Types].xml').async('string')
  const references = []
  for (const [index, link] of links.entries()) {
    const id = `rIdExternal${index + 1}`
    references.push(`<externalReference r:id="${id}"/>`)
    rels.push({ id, type: link.type, target: `/${link.resolved}`, external: false })
    zip.file(link.resolved, await base.file(link.resolved).async('nodebuffer'))
    const linkRels = base.file(relsPathFor(link.resolved))
    if (linkRels) zip.file(relsPathFor(link.resolved), await linkRels.async('nodebuffer'))
    types = types.replace('</Types>', `<Override PartName="/${link.resolved}" ContentType="${EXTERNAL_LINK_TYPE}"/></Types>`)
  }
  xml = xml.replace(/<\/sheets>/, (tag) => `${tag}<externalReferences>${references.join('')}</externalReferences>`)
  zip.file('xl/workbook.xml', xml)
  zip.file(relsPathFor('xl/workbook.xml'), renderRelationships(rels))
  zip.file('[Content_Types].xml', types)
}

const SPREADSHEET = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const DYNAMIC_ARRAY = 'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray'
/** The cell metadata Excel gives a formula that spills; every such cell refers to it with cm="1". */
const DYNAMIC_METADATA = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
  + `<metadata xmlns="${SPREADSHEET}" xmlns:xda="${DYNAMIC_ARRAY}"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>`
  + '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>'
  + '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>'

/** The cm="…" numbers that mean "this array formula spills" in a package. */
async function dynamicArrayMetadata(zip) {
  const rel = (await readRelationships(zip, 'xl/workbook.xml')).find((item) => item.type === `${REL}/sheetMetadata` && item.resolved)
  const entry = rel && zip.file(rel.resolved)
  const numbers = new Set()
  if (!entry) return numbers
  const root = parseXml(await entry.async('string')).children.find((node) => localName(node.name) === 'metadata')
  const childrenNamed = (node, name) => (node ? node.children.filter((item) => localName(item.name) === name) : [])
  const types = childrenNamed(childrenNamed(root, 'metadataTypes')[0], 'metadataType')
  childrenNamed(childrenNamed(root, 'cellMetadata')[0], 'bk').forEach((block, index) => {
    for (const record of childrenNamed(block, 'rc')) {
      const type = types[Number(record.attrs.t) - 1]
      if (type && type.attrs.name === 'XLDAPR') numbers.add(String(index + 1))
    }
  })
  return numbers
}

/** Mark the array formulas that spill, so Excel lets them grow and shrink again. */
async function writeDynamicArrays(zip, model) {
  let written = false
  for (const part of await workbookSheetParts(zip)) {
    const sheet = model.sheets.find((item) => item.name === part.name)
    const spilling = new Set(Object.keys((sheet && sheet.cells) || {}).filter((address) => {
      const cell = sheet.cells[address]
      return cell && cell.formula && cell.dynamicFormula === true && cell.formulaType === 'array'
    }))
    if (!spilling.size) continue
    const xml = await zip.file(part.part).async('string')
    zip.file(part.part, xml.replace(/<c r="([A-Z]+\d+)"(?=[^>]*><f t="array")/g, (tag, address) => (spilling.has(address) ? `${tag} cm="1"` : tag)))
    written = true
  }
  if (!written) return
  zip.file('xl/metadata.xml', DYNAMIC_METADATA)
  const rels = await readRelationships(zip, 'xl/workbook.xml')
  rels.push({ id: 'rIdMetadata', type: `${REL}/sheetMetadata`, target: 'metadata.xml', external: false })
  zip.file(relsPathFor('xl/workbook.xml'), renderRelationships(rels))
  const types = await zip.file('[Content_Types].xml').async('string')
  zip.file('[Content_Types].xml', types.replace('</Types>', '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>'))
}

const CUSTOM_XML = /\/relationships\/customXml$/
const PRINTER_SETTINGS = /\/relationships\/printerSettings$/
const SENSITIVITY_LABEL = /\/relationships\/classificationlabels$/

/** Copy a part, and what it refers to, from the source package under the same name. */
async function carryPart(base, zip, types, part) {
  const entry = base.file(part)
  if (!entry || zip.file(part)) return
  zip.file(part, await entry.async('nodebuffer'), { createFolders: false })
  const type = contentTypeFor(types.base, part)
  const known = types.saved.overrides.get(part.toLowerCase()) || types.saved.defaults.get(part.slice(part.lastIndexOf('.') + 1).toLowerCase())
  if (type && known !== type) types.added.push(`<Override PartName="/${escapeXml(part)}" ContentType="${escapeXml(type)}"/>`)
  const rels = base.file(relsPathFor(part))
  if (!rels) return
  zip.file(relsPathFor(part), await rels.async('nodebuffer'), { createFolders: false })
  for (const rel of await readRelationships(base, part)) if (rel.resolved) await carryPart(base, zip, types, rel.resolved)
}

/**
 * Copy what the editor does not model and ExcelJS leaves out: custom XML data (document
 * properties, add-in data), the sensitivity label, and each sheet's printer settings.
 */
async function copyPackageExtras(zip, model, baseBuffer) {
  if (!baseBuffer) return
  const base = await require('jszip').loadAsync(baseBuffer)
  const types = { base: await contentTypesOf(base), saved: await contentTypesOf(zip), added: [] }
  const addRelationship = (rels, rel, target) => {
    let number = 1
    while (rels.some((item) => item.id === `rIdKept${number}`)) number += 1
    rels.push({ id: `rIdKept${number}`, type: rel.type, target, external: false })
    return `rIdKept${number}`
  }
  for (const [owner, pattern] of [['xl/workbook.xml', CUSTOM_XML], ['', SENSITIVITY_LABEL]]) {
    const kept = (await readRelationships(base, owner)).filter((rel) => pattern.test(rel.type) && rel.resolved && base.file(rel.resolved))
    if (!kept.length) continue
    const rels = await readRelationships(zip, owner)
    for (const rel of kept) {
      await carryPart(base, zip, types, rel.resolved)
      // Relative, as Excel writes them and pivot-xlsx.cjs looks for them.
      addRelationship(rels, rel, owner ? `../${rel.resolved}` : rel.resolved)
    }
    zip.file(relsPathFor(owner), renderRelationships(rels))
  }

  const sources = await workbookSheetParts(base)
  for (const part of await workbookSheetParts(zip)) {
    const sheet = model.sheets.find((item) => item.name === part.name)
    const source = sheet && sheet.sourceSheetName && sources.find((item) => item.name === sheet.sourceSheetName)
    if (!source) continue
    const rel = (await readRelationships(base, source.part)).find((item) => PRINTER_SETTINGS.test(item.type) && item.resolved && base.file(item.resolved))
    if (!rel) continue
    const xml = await zip.file(part.part).async('string')
    const setup = /<pageSetup\b(?![^>]*\br:id=)[^>]*?(?=\/?>)/.exec(xml)
    if (!setup) continue
    const rels = await readRelationships(zip, part.part)
    await carryPart(base, zip, types, rel.resolved)
    const id = addRelationship(rels, rel, `/${rel.resolved}`)
    const namespace = /<worksheet\b[^>]*\sxmlns:r=/.test(xml) ? '' : ` xmlns:r="${REL}"`
    zip.file(part.part, `${xml.slice(0, setup.index)}${setup[0]}${namespace} r:id="${id}"${xml.slice(setup.index + setup[0].length)}`)
    zip.file(relsPathFor(part.part), renderRelationships(rels))
  }
  if (types.added.length) {
    const xml = await zip.file('[Content_Types].xml').async('string')
    zip.file('[Content_Types].xml', xml.replace('</Types>', () => `${types.added.join('')}</Types>`))
  }
}

module.exports = { writeDynamicArrays, copyPackageExtras, installSheetPartPatches, importSheetParts, normalizeSheetPartNames, copyExternalLinks }
