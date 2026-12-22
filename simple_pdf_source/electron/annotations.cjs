'use strict'

const { PDFArray, PDFDict, PDFHexString, PDFName, PDFNumber, PDFRef, PDFString, StandardFontEmbedder } = require('pdf-lib')

/**
 * Markup is written as real PDF annotations (highlight, underline, strikeout,
 * drawing, rectangle, note, stamp, measurement, redaction mark), each with an
 * appearance stream, so other readers list, move and delete it, and Simple can
 * change it after the file is reopened.
 */
const NOTE_SIZE = 20
const COMMENT_STATES = ['Accepted', 'Rejected', 'Cancelled', 'Completed', 'None']
const PRINT = 4
const NOTE_FLAGS = 4 | 8 | 16 // Print, NoZoom, NoRotate
const REPLY_FLAGS = NOTE_FLAGS | 2 // Hidden: listed with its parent, never drawn

const name = (value) => PDFName.of(value)
const clampNumber = (value, minimum, maximum, fallback) => {
  const number = Number(value)
  return Number.isFinite(number) ? Math.max(minimum, Math.min(maximum, number)) : fallback
}
const fixed = (value) => String(Math.round(Number(value) * 1000) / 1000)

function colorOf(value, fallback) {
  return Array.isArray(value) && value.length === 3 && value.every((channel) => Number.isFinite(Number(channel)))
    ? value.map((channel) => Math.max(0, Math.min(1, Number(channel))))
    : fallback
}

function pdfDate(value) {
  const date = new Date(Number.isFinite(value) ? value : Date.now())
  const pad = (number) => String(number).padStart(2, '0')
  return PDFString.of(`D:${date.getUTCFullYear()}${pad(date.getUTCMonth() + 1)}${pad(date.getUTCDate())}${pad(date.getUTCHours())}${pad(date.getUTCMinutes())}${pad(date.getUTCSeconds())}Z`)
}

function finiteRect(rect) {
  return rect && [rect.x, rect.y, rect.width, rect.height].every(Number.isFinite) ? rect : null
}

function unionRect(rects) {
  const x = Math.min(...rects.map((rect) => rect.x))
  const y = Math.min(...rects.map((rect) => rect.y))
  return {
    x, y,
    width: Math.max(...rects.map((rect) => rect.x + rect.width)) - x,
    height: Math.max(...rects.map((rect) => rect.y + rect.height)) - y,
  }
}

const quarterTurn = (value) => (((Math.round((Number(value) || 0) / 90) * 90) % 360) + 360) % 360

/** The corners of a line of text as it reads on screen: top left, top right, bottom left, bottom right. */
function readingCorners(rect, displayRotation) {
  const [x0, y0, x1, y1] = [rect.x, rect.y, rect.x + rect.width, rect.y + rect.height]
  switch (quarterTurn(displayRotation)) {
    case 90: return [[x0, y0], [x0, y1], [x1, y0], [x1, y1]]
    case 180: return [[x1, y0], [x0, y0], [x1, y1], [x0, y1]]
    case 270: return [[x1, y1], [x1, y0], [x0, y1], [x0, y0]]
    default: return [[x0, y1], [x1, y1], [x0, y0], [x1, y0]]
  }
}

/** A string for a Helvetica (WinAnsi) appearance. */
function winAnsiString(text) {
  let output = ''
  for (const character of String(text)) {
    const code = character.codePointAt(0)
    if (character === '(' || character === ')' || character === '\\') output += `\\${character}`
    else if (code >= 0x20 && code <= 0x7e) output += character
    else if (code >= 0xa0 && code <= 0xff) output += `\\${code.toString(8).padStart(3, '0')}`
    else output += '?'
  }
  return output
}

let labelFont = null
function helveticaWidth(text, size) {
  labelFont ||= StandardFontEmbedder.for('Helvetica-Bold')
  return labelFont.widthOfTextAtSize(String(text).replace(/[^\x20-\x7e\xa0-\xff]/g, '?'), size)
}

function appearance(context, { content, rect, matrix, bbox, opacity = 1, multiply = false, font = null }) {
  const resources = {
    ExtGState: { G0: { Type: 'ExtGState', ca: opacity, CA: opacity, ...(multiply ? { BM: 'Multiply' } : {}) } },
  }
  if (font) resources.Font = { F0: { Type: 'Font', Subtype: 'Type1', BaseFont: font, Encoding: 'WinAnsiEncoding' } }
  const stream = context.flateStream(`q /G0 gs\n${content}\nQ`, {
    Type: 'XObject',
    Subtype: 'Form',
    FormType: 1,
    BBox: bbox || [rect.x, rect.y, rect.x + rect.width, rect.y + rect.height],
    ...(matrix ? { Matrix: matrix } : {}),
    Resources: resources,
    // A blended form needs its own transparency group to blend with the page.
    Group: { Type: 'Group', S: 'Transparency' },
  })
  return context.register(stream)
}

function strokePath(points) {
  return points.map((point, index) => `${fixed(point.x)} ${fixed(point.y)} ${index ? 'l' : 'm'}`).join('\n')
}

function finitePoints(points) {
  return (Array.isArray(points) ? points : []).filter((point) => point && Number.isFinite(point.x) && Number.isFinite(point.y))
}

function boundsOf(points, margin) {
  const rect = unionRect(points.map((point) => ({ x: point.x, y: point.y, width: 0, height: 0 })))
  return { x: rect.x - margin, y: rect.y - margin, width: rect.width + margin * 2, height: rect.height + margin * 2 }
}

/** A text frame turned the way the page is shown, as a form matrix. */
function readingMatrix(displayRotation) {
  switch (quarterTurn(displayRotation)) {
    case 90: return [0, 1, -1, 0, 0, 0]
    case 180: return [-1, 0, 0, -1, 0, 0]
    case 270: return [0, -1, 1, 0, 0, 0]
    default: return null
  }
}

/**
 * What an overlay looks like as an annotation: its dictionary entries and its
 * appearance. Returns null for overlays that are page content (text, images).
 */
function markupAnnotation(context, overlay) {
  if (overlay.type === 'highlight' || (overlay.type === 'markup' && overlay.style !== 'rectangle')) {
    const highlight = overlay.type === 'highlight'
    const lines = (Array.isArray(overlay.quads) && overlay.quads.length ? overlay.quads : [overlay.rect]).filter(finiteRect)
    if (!lines.length) return null
    const [r, g, b] = colorOf(overlay.color, highlight ? [1, 0.88, 0.22] : [0.86, 0.15, 0.15])
    const opacity = clampNumber(overlay.opacity, 0.05, 1, highlight ? 0.34 : 0.95)
    const thickness = clampNumber(overlay.thickness, 0.5, 12, 1.35)
    const rect = unionRect(lines)
    const quads = lines.flatMap((line) => readingCorners(line, overlay.displayRotation).flat())
    let content
    if (highlight) {
      content = `${fixed(r)} ${fixed(g)} ${fixed(b)} rg\n${lines.map((line) => `${fixed(line.x)} ${fixed(line.y)} ${fixed(line.width)} ${fixed(line.height)} re f`).join('\n')}`
    } else {
      // Under (or through) the text as it reads on the page as it was shown.
      const share = overlay.style === 'strikeout' ? 0.48 : null
      content = `${fixed(r)} ${fixed(g)} ${fixed(b)} RG ${fixed(thickness)} w 1 J\n${lines.map((line) => {
        const [topLeft, topRight, bottomLeft, bottomRight] = readingCorners(line, overlay.displayRotation)
        const height = Math.hypot(topLeft[0] - bottomLeft[0], topLeft[1] - bottomLeft[1]) || 1
        const at = share ?? Math.max(0.8, height * 0.04) / height
        const along = (from, to) => [from[0] + (to[0] - from[0]) * at, from[1] + (to[1] - from[1]) * at]
        const start = along(bottomLeft, topLeft)
        const end = along(bottomRight, topRight)
        return `${fixed(start[0])} ${fixed(start[1])} m ${fixed(end[0])} ${fixed(end[1])} l S`
      }).join('\n')}`
    }
    const margin = highlight ? 0 : thickness
    const outer = { x: rect.x - margin, y: rect.y - margin, width: rect.width + margin * 2, height: rect.height + margin * 2 }
    return {
      subtype: highlight ? 'Highlight' : overlay.style === 'strikeout' ? 'StrikeOut' : 'Underline',
      rect: outer,
      entries: { QuadPoints: quads, C: [r, g, b], CA: opacity },
      appearance: appearance(context, { content, rect: outer, opacity, multiply: highlight }),
    }
  }

  if (overlay.type === 'markup') {
    const rect = finiteRect(overlay.rect)
    if (!rect) return null
    const [r, g, b] = colorOf(overlay.color, [0.86, 0.15, 0.15])
    const thickness = clampNumber(overlay.thickness, 0.5, 12, 1.5)
    const opacity = clampNumber(overlay.opacity, 0.05, 1, 0.95)
    const half = thickness / 2
    const outer = { x: rect.x - half, y: rect.y - half, width: rect.width + thickness, height: rect.height + thickness }
    return {
      subtype: 'Square',
      rect: outer,
      entries: { C: [r, g, b], CA: opacity, BS: { W: thickness, S: 'S' }, RD: [half, half, half, half] },
      appearance: appearance(context, {
        content: `${fixed(r)} ${fixed(g)} ${fixed(b)} RG ${fixed(thickness)} w\n${fixed(rect.x)} ${fixed(rect.y)} ${fixed(rect.width)} ${fixed(rect.height)} re S`,
        rect: outer, opacity,
      }),
    }
  }

  if (overlay.type === 'ink') {
    const points = finitePoints(overlay.points)
    if (points.length < 2) return null
    const [r, g, b] = colorOf(overlay.color, [0.86, 0.15, 0.15])
    const thickness = clampNumber(overlay.thickness, 0.5, 12, 1.8)
    const opacity = clampNumber(overlay.opacity, 0.05, 1, 0.95)
    const rect = boundsOf(points, thickness)
    return {
      subtype: 'Ink',
      rect,
      entries: { InkList: [points.flatMap((point) => [Math.round(point.x * 100) / 100, Math.round(point.y * 100) / 100])], C: [r, g, b], CA: opacity, BS: { W: thickness, S: 'S' } },
      // One path for the whole stroke: no darker dots where segments meet.
      appearance: appearance(context, {
        content: `${fixed(r)} ${fixed(g)} ${fixed(b)} RG ${fixed(thickness)} w 1 J 1 j\n${strokePath(points)}\nS`,
        rect, opacity,
      }),
    }
  }

  if (overlay.type === 'note') {
    const rect = finiteRect(overlay.rect)
    if (!rect) return null
    const [r, g, b] = colorOf(overlay.color, [1, 0.86, 0.16])
    const box = { x: rect.x, y: rect.y, width: NOTE_SIZE, height: NOTE_SIZE }
    return {
      subtype: 'Text',
      flags: NOTE_FLAGS,
      rect: box,
      entries: { C: [r, g, b], Name: 'Comment', Open: false },
      appearance: appearance(context, {
        bbox: [0, 0, NOTE_SIZE, NOTE_SIZE],
        content: `${fixed(r)} ${fixed(g)} ${fixed(b)} rg 0.15 0.15 0.15 RG 1 w 1 j\n2 5.5 16 12.5 re B\n6 5.5 m 6 1.5 l 10.5 5.5 l B\n5 14.5 m 15 14.5 l 5 11.5 m 15 11.5 l 5 8.5 m 11 8.5 l S`,
      }),
    }
  }

  if (overlay.type === 'stamp') {
    const rect = finiteRect(overlay.rect)
    const label = String(overlay.label || '').trim().slice(0, 80)
    if (!rect || !label) return null
    const [r, g, b] = colorOf(overlay.color, [0.7, 0.11, 0.11])
    const opacity = clampNumber(overlay.opacity, 0.05, 1, 0.9)
    const sideways = quarterTurn(overlay.displayRotation) % 180 === 90
    const width = sideways ? rect.height : rect.width
    const height = sideways ? rect.width : rect.height
    const border = Math.max(1, height * 0.06)
    const size = Math.min(height * 0.52, (width - border * 6) / Math.max(1, helveticaWidth(label, 1)))
    const rgb = `${fixed(r)} ${fixed(g)} ${fixed(b)}`
    return {
      subtype: 'Stamp',
      rect,
      entries: { C: [r, g, b], CA: opacity, Name: label.replace(/[^A-Za-z0-9]/g, '') || 'Stamp' },
      contents: label,
      appearance: appearance(context, {
        bbox: [0, 0, width, height],
        matrix: readingMatrix(overlay.displayRotation),
        font: 'Helvetica-Bold',
        opacity,
        content: `${rgb} RG ${rgb} rg ${fixed(border)} w 1 j\n${fixed(border)} ${fixed(border)} ${fixed(width - border * 2)} ${fixed(height - border * 2)} re S\nBT /F0 ${fixed(size)} Tf ${fixed((width - helveticaWidth(label, size)) / 2)} ${fixed((height - size * 0.7) / 2)} Td (${winAnsiString(label)}) Tj ET`,
      }),
    }
  }

  if (overlay.type === 'measure') {
    const points = finitePoints(overlay.points)
    const area = overlay.mode === 'area'
    if (points.length < (area ? 3 : 2)) return null
    const [r, g, b] = colorOf(overlay.color, [0.1, 0.35, 0.75])
    const label = String(overlay.label || '')
    const rgb = `${fixed(r)} ${fixed(g)} ${fixed(b)}`
    const size = 9
    const labelWidth = helveticaWidth(label, size) + 6
    const center = area
      ? { x: points.reduce((sum, point) => sum + point.x, 0) / points.length, y: points.reduce((sum, point) => sum + point.y, 0) / points.length }
      : { x: (points[0].x + points[1].x) / 2, y: (points[0].y + points[1].y) / 2 }
    const matrix = readingMatrix(overlay.displayRotation) || [1, 0, 0, 1, 0, 0]
    const rect = boundsOf([...points, { x: center.x - labelWidth / 2, y: center.y - labelWidth / 2 }, { x: center.x + labelWidth / 2, y: center.y + labelWidth / 2 }], 8)
    const ticks = area ? '' : [points[0], points[1]].map((point) => {
      const angle = Math.atan2(points[1].y - points[0].y, points[1].x - points[0].x) + Math.PI / 2
      const [dx, dy] = [Math.cos(angle) * 4, Math.sin(angle) * 4]
      return `${fixed(point.x - dx)} ${fixed(point.y - dy)} m ${fixed(point.x + dx)} ${fixed(point.y + dy)} l S`
    }).join('\n')
    const tag = `q ${matrix.slice(0, 4).join(' ')} ${fixed(center.x)} ${fixed(center.y)} cm 1 1 1 rg ${fixed(-labelWidth / 2)} -6.5 ${fixed(labelWidth)} 13 re f ${rgb} rg BT /F0 ${size} Tf ${fixed(-labelWidth / 2 + 3)} -3.2 Td (${winAnsiString(label)}) Tj ET Q`
    return {
      subtype: area ? 'Polygon' : 'Line',
      rect,
      entries: {
        C: [r, g, b],
        BS: { W: 1, S: 'S' },
        IT: area ? 'PolygonDimension' : 'LineDimension',
        ...(area ? { Vertices: points.flatMap((point) => [point.x, point.y]) } : { L: [points[0].x, points[0].y, points[1].x, points[1].y], LE: ['Butt', 'Butt'], Cap: true }),
      },
      contents: label,
      appearance: appearance(context, {
        rect,
        font: 'Helvetica',
        content: `${rgb} RG 1 w 1 j\n${strokePath(points)}\n${area ? 's' : 'S'}\n${ticks}\n${label ? tag : ''}`,
      }),
    }
  }

  if (overlay.type === 'redact') {
    const rect = finiteRect(overlay.rect)
    if (!rect) return null
    return {
      subtype: 'Redact',
      rect,
      entries: { QuadPoints: readingCorners(rect, 0).flat(), C: [0.8, 0.1, 0.1], IC: [0, 0, 0] },
      appearance: appearance(context, {
        rect,
        content: `0.8 0.1 0.1 RG 1 w ${fixed(rect.x + 0.5)} ${fixed(rect.y + 0.5)} ${fixed(Math.max(0, rect.width - 1))} ${fixed(Math.max(0, rect.height - 1))} re S`,
      }),
    }
  }
  return null
}

function annotationArray(page) {
  let list = page.node.lookupMaybe(name('Annots'), PDFArray)
  if (!list) {
    list = page.doc.context.obj([])
    page.node.set(name('Annots'), list)
  }
  return list
}

function pushAnnotation(page, entries) {
  const { context } = page.doc
  const dict = context.obj({ Type: 'Annot', ...entries })
  dict.set(name('P'), page.ref)
  const ref = context.register(dict)
  annotationArray(page).push(ref)
  return ref
}

function commentEntries({ id, author, text, created, modified }) {
  return {
    ...(id ? { NM: PDFString.of(String(id).replace(/[()\\]/g, '')) } : {}),
    T: PDFHexString.fromText(String(author || 'Me').slice(0, 200)),
    Contents: PDFHexString.fromText(String(text || '').slice(0, 20000)),
    CreationDate: pdfDate(created),
    M: pdfDate(modified ?? created),
  }
}

/** A reply, or a review status, attached to the annotation `parent`. */
function addReply(page, parent, reply) {
  const parentDict = page.doc.context.lookup(parent, PDFDict)
  const state = COMMENT_STATES.includes(reply.state) ? reply.state : null
  const rect = parentDict.lookupMaybe(name('Rect'), PDFArray)
  return pushAnnotation(page, {
    Subtype: 'Text',
    Rect: rect ? rect.clone(page.doc.context) : [0, 0, NOTE_SIZE, NOTE_SIZE],
    F: REPLY_FLAGS,
    IRT: parent,
    RT: 'R',
    ...commentEntries({ ...reply, text: state ? `${state} set by ${reply.author || 'Me'}` : reply.text }),
    ...(state ? { State: PDFString.of(state), StateModel: PDFString.of('Review') } : {}),
  })
}

/** Write an overlay as an annotation. False when the overlay is page content instead. */
function addOverlayAnnotation(page, overlay) {
  const { context } = page.doc
  const markup = markupAnnotation(context, overlay)
  if (!markup) return overlay.type !== 'text' && overlay.type !== 'object'
  const { rect } = markup
  const ref = pushAnnotation(page, {
    Subtype: markup.subtype,
    Rect: [rect.x, rect.y, rect.x + rect.width, rect.y + rect.height],
    F: markup.flags ?? PRINT,
    ...commentEntries({
      id: overlay.id,
      author: overlay.author,
      text: [markup.contents, overlay.comment].filter(Boolean).join('\n'),
      created: overlay.created,
      modified: overlay.modified,
    }),
    ...markup.entries,
    AP: { N: markup.appearance },
  })
  for (const reply of Array.isArray(overlay.replies) ? overlay.replies : []) addReply(page, ref, reply)
  if (COMMENT_STATES.includes(overlay.status)) addReply(page, ref, { author: overlay.author, created: overlay.modified, state: overlay.status })
  return true
}

function parseRef(value) {
  const match = /^(\d+)R(\d*)$/.exec(String(value || ''))
  return match ? PDFRef.of(Number(match[1]), Number(match[2]) || 0) : null
}

function numbersOf(dict, key) {
  const array = dict.lookupMaybe(name(key), PDFArray)
  if (!array) return null
  const values = Array.from({ length: array.size() }, (_, index) => array.lookup(index))
  return values.every((value) => value instanceof PDFNumber) ? values.map((value) => value.asNumber()) : null
}

/** An annotation in the file described the way Simple describes its own, or null for kinds it does not draw. */
function overlayFromAnnotation(dict) {
  const subtype = dict.lookupMaybe(name('Subtype'), PDFName)?.decodeText()
  const box = numbersOf(dict, 'Rect')
  if (!box || box.length !== 4) return null
  const rect = { x: Math.min(box[0], box[2]), y: Math.min(box[1], box[3]), width: Math.abs(box[2] - box[0]), height: Math.abs(box[3] - box[1]) }
  const color = numbersOf(dict, 'C')
  const opacity = dict.lookupMaybe(name('CA'), PDFNumber)?.asNumber()
  const thickness = dict.lookupMaybe(name('BS'), PDFDict)?.lookupMaybe(name('W'), PDFNumber)?.asNumber()
  const base = { rect, ...(color?.length === 3 ? { color } : {}), ...(opacity === undefined ? {} : { opacity }), ...(thickness ? { thickness } : {}) }
  if (subtype === 'Highlight' || subtype === 'Underline' || subtype === 'StrikeOut') {
    const points = numbersOf(dict, 'QuadPoints')
    if (!points || points.length < 8) return null
    const quads = []
    for (let at = 0; at + 7 < points.length; at += 8) {
      const xs = [0, 2, 4, 6].map((offset) => points[at + offset])
      const ys = [1, 3, 5, 7].map((offset) => points[at + offset])
      const [x, y] = [Math.min(...xs), Math.min(...ys)]
      quads.push({ x, y, width: Math.max(...xs) - x, height: Math.max(...ys) - y })
    }
    // Which way the first line reads: from its top left to its top right corner.
    const [dx, dy] = [points[2] - points[0], points[3] - points[1]]
    const displayRotation = Math.abs(dx) >= Math.abs(dy) ? (dx >= 0 ? 0 : 180) : (dy >= 0 ? 90 : 270)
    return { ...base, quads, displayRotation, ...(subtype === 'Highlight' ? { type: 'highlight' } : { type: 'markup', style: subtype === 'StrikeOut' ? 'strikeout' : 'underline' }) }
  }
  if (subtype === 'Square') {
    const inset = numbersOf(dict, 'RD') || [0, 0, 0, 0]
    return { ...base, type: 'markup', style: 'rectangle', rect: { x: rect.x + inset[0], y: rect.y + inset[1], width: rect.width - inset[0] - inset[2], height: rect.height - inset[1] - inset[3] } }
  }
  if (subtype === 'Ink') {
    const strokes = dict.lookupMaybe(name('InkList'), PDFArray)
    if (strokes?.size() !== 1) return null
    const values = strokes.lookup(0)
    if (!(values instanceof PDFArray)) return null
    const points = []
    for (let index = 0; index + 1 < values.size(); index += 2) points.push({ x: values.lookup(index, PDFNumber).asNumber(), y: values.lookup(index + 1, PDFNumber).asNumber() })
    return { ...base, type: 'ink', points }
  }
  if (subtype === 'Text') return { ...base, type: 'note' }
  return null
}

/** Remove an annotation, its replies and its pop-up. */
function removeAnnotation(page, target) {
  const { context } = page.doc
  const list = annotationArray(page)
  const removed = new Set([target.tag])
  for (let grew = true; grew;) {
    grew = false
    for (let index = 0; index < list.size(); index += 1) {
      const ref = list.get(index)
      if (!(ref instanceof PDFRef) || removed.has(ref.tag)) continue
      const dict = context.lookup(ref)
      if (!(dict instanceof PDFDict)) continue
      const parents = [dict.get(name('IRT')), dict.lookupMaybe(name('Subtype'), PDFName)?.decodeText() === 'Popup' ? dict.get(name('Parent')) : undefined]
      if (parents.some((parent) => parent instanceof PDFRef && removed.has(parent.tag))) { removed.add(ref.tag); grew = true }
    }
  }
  for (let index = list.size() - 1; index >= 0; index -= 1) {
    const ref = list.get(index)
    if (ref instanceof PDFRef && removed.has(ref.tag)) { list.remove(index); context.delete(ref) }
  }
  return removed.size
}

/**
 * Change comments that are already in the file.
 * @param {{ action: 'edit' | 'reply' | 'status' | 'color' | 'delete', ref: string, pageIndex: number }} change
 */
function applyCommentChange(pdfDoc, change) {
  const page = pdfDoc.getPage(change.pageIndex)
  const ref = parseRef(change.ref)
  const dict = ref && pdfDoc.context.lookup(ref)
  if (!(dict instanceof PDFDict)) throw new Error('This comment is no longer in the document.')
  const now = Date.now()
  switch (change.action) {
    case 'edit':
      dict.set(name('Contents'), PDFHexString.fromText(String(change.text || '').slice(0, 20000)))
      // The formatted copy of the old text would win in other readers.
      dict.delete(name('RC'))
      dict.set(name('M'), pdfDate(now))
      break
    case 'reply':
      addReply(page, ref, { id: change.id, author: change.author, text: change.text, created: now })
      break
    case 'status':
      if (!COMMENT_STATES.includes(change.status)) throw new Error('Unknown review status.')
      addReply(page, ref, { id: change.id, author: change.author, created: now, state: change.status })
      break
    case 'color': {
      const overlay = overlayFromAnnotation(dict)
      if (!overlay) throw new Error('The colour of this kind of comment cannot be changed.')
      const markup = markupAnnotation(pdfDoc.context, { ...overlay, color: colorOf(change.color, [1, 0.86, 0.16]) })
      if (!markup) throw new Error('The colour of this comment could not be changed.')
      dict.set(name('C'), pdfDoc.context.obj(markup.entries.C))
      dict.set(name('AP'), pdfDoc.context.obj({ N: markup.appearance }))
      dict.set(name('M'), pdfDate(now))
      break
    }
    case 'delete':
      removeAnnotation(page, ref)
      break
    default:
      throw new Error(`Unknown comment change: ${change.action}`)
  }
}

module.exports = { COMMENT_STATES, NOTE_SIZE, addOverlayAnnotation, applyCommentChange, parseRef, removeAnnotation }
