'use strict'

const { PDFArray, PDFDict, PDFName, PDFRef, PDFString } = require('pdf-lib')

/** Headers, footers, page numbers, Bates numbers and watermarks, plus links and page crops. */
const MARK_KEY = PDFName.of('SimpleMark')
const MARKS = { headerFooter: 'HeaderFooter', watermark: 'Watermark' }
const SLOTS = ['headerLeft', 'headerCenter', 'headerRight', 'footerLeft', 'footerCenter', 'footerRight']

const bounded = (value, minimum, maximum, fallback) => {
  const number = Number(value)
  return Number.isFinite(number) ? Math.max(minimum, Math.min(maximum, number)) : fallback
}

function pageIndices(pdfDoc, pages) {
  const count = pdfDoc.getPageCount()
  const list = Array.isArray(pages) ? pages : Array.from({ length: count }, (_, index) => index)
  const valid = [...new Set(list)].filter((index) => Number.isInteger(index) && index >= 0 && index < count).sort((a, b) => a - b)
  if (!valid.length) throw new Error('Choose at least one page.')
  return valid
}

/**
 * The page as it is shown: its size, and where a point measured from the top
 * left corner of the screen lies in PDF space.
 */
function displayFrame(page, extraRotation = 0) {
  const box = page.getCropBox()
  const rotation = ((((page.getRotation().angle || 0) + (Number(extraRotation) || 0)) % 360) + 360) % 360
  const [x0, y0, x1, y1] = [box.x, box.y, box.x + box.width, box.y + box.height]
  const sideways = rotation === 90 || rotation === 270
  const at = rotation === 90 ? (u, v) => ({ x: x0 + v, y: y0 + u })
    : rotation === 180 ? (u, v) => ({ x: x1 - u, y: y0 + v })
      : rotation === 270 ? (u, v) => ({ x: x1 - v, y: y1 - u })
        : (u, v) => ({ x: x0 + u, y: y1 - v })
  return { width: sideways ? box.height : box.width, height: sideways ? box.width : box.height, angle: rotation * Math.PI / 180, at }
}

/** Remove the marks of one kind that Simple added earlier (each has its own content stream). */
function removeMarks(pdfDoc, kind) {
  let removed = 0
  for (const page of pdfDoc.getPages()) {
    const contents = page.node.Contents()
    if (!(contents instanceof PDFArray)) continue
    for (let index = contents.size() - 1; index >= 0; index -= 1) {
      const ref = contents.get(index)
      const stream = pdfDoc.context.lookup(ref)
      const mark = stream?.dict?.get(MARK_KEY)
      if (!(mark instanceof PDFName) || mark.decodeText() !== MARKS[kind]) continue
      contents.remove(index)
      if (ref instanceof PDFRef) pdfDoc.context.delete(ref)
      removed += 1
    }
  }
  return removed
}

/** Run `draw` with a content stream of its own, so the marks can be taken off again. */
function drawInOwnStream(page, kind, behind, draw) {
  page.node.normalize()
  page.contentStream = undefined
  const stream = page.getContentStream(false)
  stream.dict.set(MARK_KEY, PDFName.of(MARKS[kind]))
  draw()
  page.contentStream = undefined
  page.contentStreamRef = undefined
  if (!behind) return
  const contents = page.node.Contents()
  const last = contents.get(contents.size() - 1)
  contents.remove(contents.size() - 1)
  contents.insert(0, last)
}

function filledTokens(template, values) {
  return String(template || '').replace(/\{(page|pages|bates|date|file)\}/g, (_match, key) => values[key])
}

/**
 * @param {{ headerLeft?: string, headerCenter?: string, headerRight?: string, footerLeft?: string,
 *   footerCenter?: string, footerRight?: string, pages?: number[], rotations?: Record<number, number>,
 *   fontSize?: number, color?: number[], margin?: number, startNumber?: number, date?: string, file?: string,
 *   bates?: { prefix?: string, suffix?: string, digits?: number, start?: number } }} options
 */
async function addHeaderFooter(pdfDoc, options, { fontFor, drawLine, widthOf }) {
  const indices = pageIndices(pdfDoc, options.pages)
  if (!SLOTS.some((slot) => String(options[slot] || '').trim())) throw new Error('Type a header, a footer or a number first.')
  removeMarks(pdfDoc, 'headerFooter')
  const size = bounded(options.fontSize, 5, 48, 9)
  const margin = bounded(options.margin, 6, 144, 28)
  const color = Array.isArray(options.color) && options.color.length === 3 ? options.color.map((channel) => bounded(channel, 0, 1, 0)) : [0, 0, 0]
  const first = Math.round(bounded(options.startNumber, 0, 1e7, 1))
  const bates = options.bates || {}
  const digits = Math.round(bounded(bates.digits, 1, 15, 6))
  const batesStart = Math.round(bounded(bates.start, 0, 1e12, 1))
  for (const [position, index] of indices.entries()) {
    const page = pdfDoc.getPage(index)
    const frame = displayFrame(page, options.rotations?.[index])
    const values = {
      page: String(first + position),
      pages: String(first + indices.length - 1),
      bates: `${bates.prefix || ''}${String(batesStart + position).padStart(digits, '0')}${bates.suffix || ''}`,
      date: String(options.date || ''),
      file: String(options.file || ''),
    }
    const lines = []
    for (const slot of SLOTS) {
      const text = filledTokens(options[slot], values).replace(/\s+/g, ' ').trim()
      if (!text) continue
      const font = await fontFor(text)
      const width = widthOf(font, text, size)
      const u = /Left$/.test(slot) ? margin : /Right$/.test(slot) ? frame.width - margin - width : (frame.width - width) / 2
      const v = slot.startsWith('header') ? margin + size * 0.75 : frame.height - margin
      lines.push({ font, text, origin: frame.at(u, v) })
    }
    drawInOwnStream(page, 'headerFooter', false, () => {
      for (const line of lines) drawLine(page, line.font, line.text, { x: line.origin.x, y: line.origin.y, size, color, angle: frame.angle, scaleX: 1, letterSpacing: 0 })
    })
  }
  return indices.length
}

/** A line of text across each page, over or behind its content. */
async function addWatermark(pdfDoc, options, { fontFor, drawLine, widthOf }) {
  const { popGraphicsState, pushGraphicsState, setGraphicsState } = require('pdf-lib')
  const indices = pageIndices(pdfDoc, options.pages)
  const text = String(options.text || '').replace(/\s+/g, ' ').trim()
  if (!text) throw new Error('Type the watermark text first.')
  removeMarks(pdfDoc, 'watermark')
  const opacity = bounded(options.opacity, 0.03, 1, 0.2)
  const turn = bounded(options.angle, -90, 90, 45) * Math.PI / 180
  const color = Array.isArray(options.color) && options.color.length === 3 ? options.color.map((channel) => bounded(channel, 0, 1, 0)) : [0.4, 0.4, 0.4]
  const font = await fontFor(text)
  const unit = widthOf(font, text, 1)
  const state = pdfDoc.context.register(pdfDoc.context.obj({ Type: 'ExtGState', ca: opacity, CA: opacity }))
  for (const index of indices) {
    const page = pdfDoc.getPage(index)
    const frame = displayFrame(page, options.rotations?.[index])
    // As large as asked, but never past the page along its own direction.
    const room = Math.min(frame.width / Math.max(0.01, Math.abs(Math.cos(turn))), frame.height / Math.max(0.01, Math.abs(Math.sin(turn)))) * 0.86
    const size = Math.min(bounded(options.fontSize, 8, 300, 72), room / unit)
    const along = { u: Math.cos(turn), v: -Math.sin(turn) }
    const up = { u: -Math.sin(turn), v: -Math.cos(turn) }
    const half = unit * size / 2
    const origin = frame.at(
      frame.width / 2 - along.u * half - up.u * size * 0.35,
      frame.height / 2 - along.v * half - up.v * size * 0.35,
    )
    drawInOwnStream(page, 'watermark', options.behind === true, () => {
      page.pushOperators(pushGraphicsState(), setGraphicsState(page.node.newExtGState('GSw', state)))
      drawLine(page, font, text, { x: origin.x, y: origin.y, size, color, angle: frame.angle + turn, scaleX: 1, letterSpacing: 0 })
      page.pushOperators(popGraphicsState())
    })
  }
  return indices.length
}

/** Crop pages by margins measured on the page as shown, or back to the full page. */
function cropPages(pdfDoc, { pages, margins, rotations, reset }) {
  for (const index of pageIndices(pdfDoc, pages)) {
    const page = pdfDoc.getPage(index)
    if (reset) {
      const box = page.getMediaBox()
      page.setCropBox(box.x, box.y, box.width, box.height)
      continue
    }
    const frame = displayFrame(page, rotations?.[index])
    const { top = 0, right = 0, bottom = 0, left = 0 } = margins || {}
    const a = frame.at(Math.max(0, Number(left) || 0), Math.max(0, Number(top) || 0))
    const b = frame.at(frame.width - Math.max(0, Number(right) || 0), frame.height - Math.max(0, Number(bottom) || 0))
    const width = frame.width - (Number(left) || 0) - (Number(right) || 0)
    const height = frame.height - (Number(top) || 0) - (Number(bottom) || 0)
    if (width < 8 || height < 8) throw new Error(`These margins leave nothing of page ${index + 1}.`)
    page.setCropBox(Math.min(a.x, b.x), Math.min(a.y, b.y), Math.abs(b.x - a.x), Math.abs(b.y - a.y))
  }
}

function safeLinkUrl(value) {
  let url
  try { url = new URL(/^[a-z][a-z0-9+.-]*:/i.test(value) ? value : `https://${value}`) } catch { throw new Error('This web address is not valid.') }
  if (!['http:', 'https:', 'mailto:'].includes(url.protocol)) throw new Error('Links can open web pages and e-mail addresses only.')
  return url.href
}

/** Add a link over `rect`, or change or remove an existing one (`ref`). */
function changeLink(pdfDoc, { action, pageIndex, rect, ref, url, targetPage }) {
  const { context } = pdfDoc
  const page = pdfDoc.getPage(pageIndex)
  const list = page.node.lookupMaybe(PDFName.of('Annots'), PDFArray) || context.obj([])
  if (action === 'delete') {
    for (let index = list.size() - 1; index >= 0; index -= 1) {
      if (list.get(index) !== ref) continue
      list.remove(index)
      context.delete(ref)
      return
    }
    throw new Error('This link is no longer in the document.')
  }
  const target = Number.isInteger(targetPage)
    ? { Dest: [pdfDoc.getPage(Math.max(0, Math.min(targetPage, pdfDoc.getPageCount() - 1))).ref, 'Fit'] }
    : { A: { Type: 'Action', S: 'URI', URI: PDFString.of(safeLinkUrl(String(url || '').trim())) } }
  if (action === 'edit') {
    const dict = context.lookup(ref, PDFDict)
    dict.delete(PDFName.of('Dest'))
    dict.delete(PDFName.of('A'))
    for (const [key, value] of Object.entries(target)) dict.set(PDFName.of(key), context.obj(value))
    return
  }
  if (!rect || ![rect.x, rect.y, rect.width, rect.height].every(Number.isFinite) || rect.width < 3 || rect.height < 3) throw new Error('Draw a larger area for the link.')
  const link = context.obj({ Type: 'Annot', Subtype: 'Link', Rect: [rect.x, rect.y, rect.x + rect.width, rect.y + rect.height], Border: [0, 0, 0], F: 4, ...target })
  list.push(context.register(link))
  page.node.set(PDFName.of('Annots'), list)
}

module.exports = { addHeaderFooter, addWatermark, changeLink, cropPages, displayFrame, removeMarks }
