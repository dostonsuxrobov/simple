'use strict'

// Fills the fields of a Word document (.docx) straight in its XML. A template is read once:
// each part becomes a list of unchanged XML and places for values, so a record only joins
// strings, and everything that is not a field stays byte for byte the same.
//
// Fields are Word's own MERGEFIELD (w:fldSimple, or fldChar with instrText over several runs),
// MERGEREC, MERGESEQ and IF with merge fields in it, and typed {{Name}} or «Name», also when
// Word has split them over runs. A value goes where the field's shown text began, so it keeps
// the formatting of that run.

const { CombineError } = require('./combine-policy.cjs')
const { fieldNames, fieldText, nameKey, readFieldCode } = require('./merge-text.cjs')
const { openPackage } = require('./merge-zip.cjs')

const WORD_NAMESPACES = new Set(['http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'http://purl.oclc.org/ooxml/wordprocessingml/main'])
const FILLED_PART = /\.(?:main|header|footer|footnotes|endnotes)\+xml$/i
const DATA_SOURCE_LINK = /\/(?:mailMergeSource|mailMergeHeaderSource|recipientData)$/i
const PLACEHOLDER = /\{\{([^{}«»\n]{1,250})\}\}|«([^«»\n]{1,250})»/g
/** What a field shows, and its own marks: all of it makes room for the value. */
const FIELD_CONTENT = new Set(['t', 'tab', 'br', 'cr', 'sym', 'noBreakHyphen', 'softHyphen', 'lastRenderedPageBreak'])
/** Deleted text and settings have no text of the document in them. */
const SKIPPED = new Set(['del', 'moveFrom', 'pPr', 'rPr', 'sectPr', 'tblPr', 'trPr', 'tcPr', 'sdtPr'])
const MAX_DEPTH = 1000

const damaged = (technical) => new CombineError('DAMAGED', "Simple couldn't read this Word document. It may be damaged.", { technical })

// ---------------------------------------------------------------------------
// XML
// ---------------------------------------------------------------------------

const ENTITIES = { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' }

function decodeXml(text) {
  if (!text.includes('&')) return text
  return text.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(lt|gt|quot|apos|amp));/gi, (match, hex, digits, name) => {
    if (name) return ENTITIES[name] ?? match
    const code = hex ? Number.parseInt(hex, 16) : Number(digits)
    return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : ''
  })
}

/** Text for XML content, without the characters XML does not allow. */
function escapeXml(text) {
  return String(text).toWellFormed().replace(/[^\t\n\r\x20-\u{d7ff}\u{e000}-\u{fffd}\u{10000}-\u{10ffff}]/gu, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

function attribute(tag, name) {
  const match = new RegExp(`[\\s:]${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(tag)
  return match ? decodeXml(match[1] ?? match[2]) : undefined
}

/** Index of the > that ends the tag opened at start. */
function tagEnd(xml, start) {
  let from = start
  for (;;) {
    const end = xml.indexOf('>', from)
    if (end < 0) throw damaged('A tag is not closed.')
    let quote = ''
    let at = from
    while (at < end) {
      const character = xml[at]
      if (!quote && (character === '"' || character === "'")) quote = character
      else if (character === quote) quote = ''
      at += 1
    }
    if (!quote) return end
    const close = xml.indexOf(quote, end)
    if (close < 0) throw damaged('An attribute is not closed.')
    from = close + 1
  }
}

/**
 * The elements of a document with their places in the text.
 * word: the name of a WordprocessingML element, null for any other.
 */
function parseXml(xml) {
  const root = { name: '#document', word: null, prefix: '', start: 0, open: 0, close: xml.length, end: xml.length, children: [], parent: null }
  let current = root
  let depth = 0
  let scopes = [new Map()]
  let at = xml.indexOf('<')
  while (at >= 0) {
    if (xml.startsWith('<!--', at)) { at = after(xml, '-->', at) } else if (xml.startsWith('<![CDATA[', at)) at = after(xml, ']]>', at)
    else if (xml.startsWith('<?', at)) at = after(xml, '?>', at)
    // Word never writes one, and its entities could be anything.
    else if (xml.startsWith('<!', at)) throw damaged('The document has a DTD.')
    else {
      const end = tagEnd(xml, at + 1) + 1
      if (xml[at + 1] === '/') {
        if (xml.slice(at + 2, end - 1).trim() !== current.name) throw damaged(`${current.name} is not closed.`)
        current.close = at
        current.end = end
        current = current.parent
        scopes.pop()
        depth -= 1
      } else {
        const closed = xml[end - 2] === '/'
        const name = /^[^\s/>]+/.exec(xml.slice(at + 1, Math.min(end, at + 200)))?.[0]
        if (!name) throw damaged('A tag has no name.')
        let scope = scopes.at(-1)
        const tag = xml.slice(at, end)
        if (tag.includes('xmlns')) {
          scope = new Map(scope)
          for (const match of tag.matchAll(/\sxmlns(?::([^\s=]+))?\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) scope.set(match[1] || '', match[2] ?? match[3])
        }
        const colon = name.indexOf(':')
        const prefix = colon < 0 ? '' : name.slice(0, colon)
        const node = {
          name, word: WORD_NAMESPACES.has(scope.get(prefix)) ? name.slice(colon + 1) : null, prefix: colon < 0 ? '' : `${prefix}:`,
          start: at, open: end, close: end, end, children: [], parent: current,
        }
        current.children.push(node)
        if (!closed) {
          current = node
          scopes.push(scope)
          depth += 1
          if (depth > MAX_DEPTH) throw damaged('Elements are nested too deeply.')
        }
      }
      at = end
    }
    at = xml.indexOf('<', at)
  }
  if (current !== root) throw damaged(`${current.name} is not closed.`)
  scopes = null
  return root
}

function after(xml, mark, from) {
  const end = xml.indexOf(mark, from)
  if (end < 0) throw damaged(`${mark} is missing.`)
  return end + mark.length
}

// ---------------------------------------------------------------------------
// Reading one part
// ---------------------------------------------------------------------------

/**
 * @param {string} xml
 * @param {{fields: Map<string, object>, notes: Set<string>, length?: number}} found gets the fields and what can't be filled
 * @param {(code: Array<string|object>) => object|null} [readCode] what a field code asks for
 * @returns {Array<string|object>|null} the part as unchanged XML and places for values; null when it has no fields
 */
function readPart(xml, found, readCode = readFieldCode) {
  const tree = parseXml(xml)
  /** node → what is written instead of it */
  const edits = new Map()
  const textOf = (node) => decodeXml(xml.slice(node.open, node.close).replace(/<!\[CDATA\[([^]*?)\]\]>/g, (_match, text) => text.replace(/&/g, '&amp;')))
  const mark = (node, edit) => {
    edits.set(node, edit)
    for (let parent = node.parent; parent && !parent.changed; parent = parent.parent) parent.changed = true
  }

  /** A story is text that flows on its own: the part itself, or one text box. */
  const readStory = (start) => {
    const roots = []
    const stack = []
    const paragraphs = []
    let paragraph = null
    const item = (node, kind) => {
      for (const field of stack) field.items.push({ node, kind, zone: field.zone })
      const field = stack.at(-1)
      if (kind === 'code' || (kind === 't' && field?.zone === 'code')) field?.code.push(textOf(node))
      paragraph?.push({ node, text: kind === 't' && field?.zone !== 'code' ? textOf(node) : null })
    }
    const finish = (field) => { (stack.at(-1)?.fields || roots).push(field) }
    const walk = (node) => {
      for (const child of node.children) {
        const kind = child.word
        if (SKIPPED.has(kind)) continue
        if (kind === 'txbxContent') { readStory(child); continue }
        if (kind === 'p') {
          const outer = paragraph
          paragraph = []
          paragraphs.push(paragraph)
          if (stack.at(-1)?.zone === 'code') stack.at(-1).code.push('\n')
          walk(child)
          paragraph = outer
          continue
        }
        if (kind === 'fldSimple') {
          const field = { simple: child, code: [attribute(xml.slice(child.start, child.open), 'instr') || ''], fields: [], items: [], zone: 'result' }
          if (stack.at(-1)?.zone === 'code') stack.at(-1).code.push(field)
          stack.push(field)
          walk(child)
          stack.pop()
          for (const outer of stack) outer.items.push({ node: child, kind: 'simple', zone: outer.zone })
          finish(field)
          continue
        }
        if (kind === 'fldChar') {
          const type = attribute(xml.slice(child.start, child.open), 'fldCharType')
          if (type === 'begin') {
            const field = { begin: child, code: [], fields: [], items: [], zone: 'code' }
            if (stack.at(-1)?.zone === 'code') stack.at(-1).code.push(field)
            stack.push(field)
          }
          const field = stack.at(-1)
          item(child, 'mark')
          if (type === 'separate' && field?.begin) field.zone = 'result'
          if (type === 'end' && field?.begin) { stack.pop(); finish(field) }
          continue
        }
        if (kind === 'instrText') { item(child, 'code'); continue }
        if (FIELD_CONTENT.has(kind)) { item(child, kind); continue }
        // A picture or a table in a field code is more than a text can stand for.
        if (['drawing', 'pict', 'object', 'tbl'].includes(kind) && stack.at(-1)?.zone === 'code') stack.at(-1).complex = true
        walk(child)
      }
    }
    walk(start)
    // Fields that never end are left alone; whole ones inside them still count.
    for (const field of stack) roots.push(...field.fields)
    for (const field of roots) fillField(field)
    for (const items of paragraphs) fillPlaceholders(items)
  }

  /** The description of a field with every field in its code described too, or null. */
  const describe = (field) => {
    if (field.complex) return null
    const parts = field.code.map((part) => (typeof part === 'string' ? part : describe(part)))
    return parts.includes(null) ? null : readCode(parts)
  }

  const offset = found.length || 0
  found.length = offset + xml.length
  /** Notes the names a value needs; what stands first in the document gives the name and format to show. */
  const count = (value, node) => {
    if (value.type === 'next') found.notes.add('next')
    for (const name of fieldNames(value)) {
      const key = nameKey(name)
      const at = offset + node.start
      if (!(found.fields.get(key)?.at <= at)) found.fields.set(key, { key, name, at, format: value.type === 'field' ? value : null })
    }
  }

  const fillField = (field) => {
    const value = describe(field)
    if (!value) {
      const keyword = /^\s*(\w+|=)/.exec(typeof field.code[0] === 'string' ? field.code[0] : '')?.[1]?.toUpperCase()
      if (keyword === 'ADDRESSBLOCK' || keyword === 'GREETINGLINE') found.notes.add('block')
      const inCode = field.code.filter((part) => typeof part !== 'string')
      const filled = new Set()
      inCode.forEach((part) => {
        const inner = describe(part)
        // A value may be a word in this code, such as the address in HYPERLINK, never the kind of field itself.
        if (!inner || inner.type === 'next' || !keyword) return
        filled.add(part)
        count(inner, part.begin || part.simple)
        empty(part)
        mark(part.begin || part.simple, { value: inner, code: true })
      })
      if (filled.size && keyword !== 'HYPERLINK') found.notes.add('calculated')
      for (const inner of field.fields) if (!filled.has(inner)) fillField(inner)
      return
    }
    count(value, field.begin || field.simple)
    const shown = field.items.find((part) => part.kind === 't' && part.zone === 'result')
    const code = field.items.find((part) => part.kind === 'code' && /\S/.test(textOf(part.node)))
    const place = (value.codeFormat && code) || shown
    empty(field)
    if (field.simple) mark(field.simple, place ? { unwrap: true } : { value, run: true })
    if (place) mark(place.node, { value })
    else if (!field.simple) mark(field.begin, { value })
  }

  const empty = (field) => {
    for (const part of field.items) mark(part.node, part.kind === 'simple' ? { unwrap: true } : { nothing: true })
  }

  /** {{Name}} and «Name» in the text of one paragraph, whatever runs it is in. */
  const fillPlaceholders = (items) => {
    let text = ''
    const texts = []
    for (const { node, text: own } of items) {
      // Anything that is not text ends a placeholder.
      if (own === null || edits.has(node)) { text += '\n'; continue }
      texts.push({ node, own, start: text.length })
      text += own.replace(/\n/g, ' ')
    }
    if (!/[{«]/.test(text)) return
    const matches = [...text.matchAll(PLACEHOLDER)]
      .map((match) => ({ start: match.index, end: match.index + match[0].length, name: (match[1] ?? match[2]).replace(/\s+/g, ' ').trim() }))
      .filter((match) => match.name)
    for (const match of matches) {
      match.value = { type: 'field', name: match.name }
      count(match.value, texts.findLast(({ start }) => start <= match.start).node)
    }
    for (const { node, own, start } of texts) {
      const end = start + own.length
      const parts = []
      let at = start
      let changed = false
      for (const match of matches) {
        if (match.end <= start || match.start >= end) continue
        changed = true
        if (match.start > at) parts.push(own.slice(at - start, match.start - start))
        if (match.start >= start) parts.push(match.value)
        at = Math.min(match.end, end)
      }
      if (!changed) continue
      if (at < end) parts.push(own.slice(at - start))
      mark(node, parts.length ? { parts } : { nothing: true })
    }
  }

  readStory(tree)
  if (!edits.size) return null

  const output = []
  const add = (part) => {
    if (typeof part === 'string' && typeof output.at(-1) === 'string') output[output.length - 1] += part
    else if (part !== '') output.push(part)
  }
  const place = (value, prefix, code) => add({ value, prefix, code: Boolean(code) })
  const write = (node) => {
    const edit = edits.get(node)
    const { prefix } = node
    if (edit?.nothing) return
    if (edit?.parts) {
      for (const part of edit.parts) {
        if (typeof part === 'string') add(`<${prefix}t xml:space="preserve">${escapeXml(part)}</${prefix}t>`)
        else place(part, prefix)
      }
      return
    }
    if (edit?.value) {
      if (edit.run || node.word === 'fldSimple') { add(`<${prefix}r>`); place(edit.value, prefix, edit.code); add(`</${prefix}r>`) } else place(edit.value, prefix, edit.code)
      return
    }
    if (edit?.unwrap) {
      for (const child of node.children) if (child.word !== 'fldData') write(child)
      return
    }
    if (!node.changed) { add(xml.slice(node.start, node.end)); return }
    // A run whose whole content was the rest of a field goes with it.
    if (node.word === 'r') {
      const content = node.children.filter((child) => child.word !== 'rPr')
      if (content.length && content.every((child) => edits.get(child)?.nothing)) return
    }
    add(xml.slice(node.start, node.open))
    let at = node.open
    for (const child of node.children) {
      add(xml.slice(at, child.start))
      write(child)
      at = child.end
    }
    add(xml.slice(at, node.end))
  }
  let at = 0
  for (const child of tree.children) { add(xml.slice(at, child.start)); write(child); at = child.end }
  add(xml.slice(at))
  return output
}

/** A value as the content of a run. */
function runXml(text, prefix) {
  return text.split(/(\r\n?|\n|\v|\t)/).map((part) => {
    if (!part) return ''
    if (part === '\t') return `<${prefix}tab/>`
    if (/^[\r\n\v]/.test(part)) return `<${prefix}br/>`
    return `<${prefix}t xml:space="preserve">${escapeXml(part)}</${prefix}t>`
  }).join('')
}

/** A value as part of another field's code: always one text, whatever it holds. */
function codeXml(text, prefix) {
  return `<${prefix}instrText xml:space="preserve">${escapeXml(text.replace(/\s+/g, ' ').replace(/["\\“”]/g, (character) => (/["\\]/.test(character) ? `\\${character}` : "'")))}</${prefix}instrText>`
}

// ---------------------------------------------------------------------------
// The package
// ---------------------------------------------------------------------------

const NOTES = {
  next: 'This template is made for labels (it uses “Next Record”). Simple puts one record in each document, so every label gets the same one.',
  block: 'Address Block and Greeting Line stay as they are. Use single fields such as {{Name}} and {{City}} instead.',
  calculated: 'A field in this template calculates with your data. It is worked out when you update it in Word (Ctrl+A, then F9).',
}

/** Word's link to the data the document was last merged with. */
function dataSourceChanges(parts) {
  const changes = new Map()
  const settings = parts.names.find((name) => /^word\/settings\.xml$/i.test(name))
  if (!settings) return changes
  const xml = parts.text(settings)
  const remove = (text, nodes) => nodes.reduceRight((result, node) => result.slice(0, node.start) + result.slice(node.end), text)
  const nodes = (parseXml(xml).children.at(-1)?.children || []).filter((node) => node.word === 'mailMerge')
  if (nodes.length) changes.set(settings, remove(xml, nodes))
  const links = parts.names.find((name) => name.toLowerCase() === 'word/_rels/settings.xml.rels')
  if (!links) return changes
  const text = parts.text(links)
  const sources = (parseXml(text).children.at(-1)?.children || []).filter((node) => DATA_SOURCE_LINK.test(attribute(text.slice(node.start, node.open), 'Type') || ''))
  if (!sources.length) return changes
  changes.set(links, remove(text, sources))
  const types = parts.text('[Content_Types].xml')
  const gone = new Set()
  for (const node of sources) {
    const tag = text.slice(node.start, node.open)
    if (/external/i.test(attribute(tag, 'TargetMode') || '')) continue
    const target = attribute(tag, 'Target') || ''
    const name = parts.names.find((part) => part.toLowerCase() === (target.startsWith('/') ? target.slice(1) : `word/${target}`).toLowerCase())
    if (name) { changes.set(name, null); gone.add(`/${name}`.toLowerCase()) }
  }
  if (gone.size) {
    const listed = (parseXml(types).children.at(-1)?.children || []).filter((node) => gone.has((attribute(types.slice(node.start, node.open), 'PartName') || '').toLowerCase()))
    changes.set('[Content_Types].xml', remove(types, listed))
  }
  return changes
}

/**
 * Reads a Word template.
 * @param {Uint8Array} bytes an unencrypted .docx
 * @returns {{fields: Array<{key: string, name: string, format: object|null}>, notes: string[], language: string,
 *   fill: (record: object) => Buffer}} fill: the document for one record (see recordReader in merge-text.cjs)
 * @throws {CombineError} DAMAGED
 */
function readTemplate(bytes) {
  const parts = openPackage(bytes)
  const types = parts.text('[Content_Types].xml')
  if (!types) throw damaged('[Content_Types].xml is missing.')
  const names = (parseXml(types).children.at(-1)?.children || [])
    .map((node) => types.slice(node.start, node.open))
    .filter((tag) => FILLED_PART.test(attribute(tag, 'ContentType') || ''))
    .map((tag) => (attribute(tag, 'PartName') || '').replace(/^\//, '').toLowerCase())
  const filled = parts.names.filter((name) => names.includes(name.toLowerCase()) || name === 'word/document.xml')
  if (!filled.length) throw damaged('There is no document in this file.')
  // The text itself first, so its fields are listed first.
  filled.sort((a, b) => Number(/document/i.test(b)) - Number(/document/i.test(a)))
  const found = { fields: new Map(), notes: new Set() }
  const programs = new Map()
  for (const name of filled) {
    const program = readPart(parts.text(name), found)
    if (program) programs.set(name, program)
  }
  const always = dataSourceChanges(parts)
  const styles = parts.names.find((name) => /^word\/styles\.xml$/i.test(name))
  const language = (styles && /<w:docDefaults>[^]*?<w:lang\b[^>]*\sw:val="([A-Za-z]{2,3}(?:-[A-Za-z0-9]+)*)"/.exec(parts.text(styles))?.[1]) || 'en-US'
  return {
    fields: [...found.fields.values()].sort((a, b) => a.at - b.at).map(({ at, ...field }) => field),
    notes: [...found.notes].map((note) => NOTES[note]),
    language,
    fill: (record) => {
      const changes = new Map(always)
      for (const [name, program] of programs) {
        changes.set(name, program.map((part) => {
          if (typeof part === 'string') return part
          const text = fieldText(part.value, record)
          return part.code ? codeXml(text, part.prefix) : runXml(text, part.prefix)
        }).join(''))
      }
      return parts.with(changes)
    },
  }
}

module.exports = { attribute, parseXml, readPart, readTemplate }
