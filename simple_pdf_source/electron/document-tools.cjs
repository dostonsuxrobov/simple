'use strict'

const { PDFArray, PDFDict, PDFDocument, PDFName, PDFNumber, PDFRef } = require('pdf-lib')
const { loadMupdf } = require('./mupdf-loader.cjs')
const { removeAnnotationsAndFields, compactUnreachable } = require('./pdf-compact.cjs')

const name = (value) => PDFName.of(value)
/** Lets the window repaint and answer between heavy steps. */
const breathe = () => new Promise((resolve) => setImmediate(resolve))

function finiteArea(area) {
  const rect = area?.rect
  return rect && Number.isInteger(area.pageIndex) && [rect.x, rect.y, rect.width, rect.height].every(Number.isFinite) && rect.width > 0 && rect.height > 0
}

function rectOf(dict) {
  const values = dict.lookupMaybe(name('Rect'), PDFArray)
  if (values?.size() !== 4) return null
  const [a, b, c, d] = [0, 1, 2, 3].map((index) => values.lookupMaybe(index, PDFNumber)?.asNumber())
  if (![a, b, c, d].every(Number.isFinite)) return null
  return { x: Math.min(a, c), y: Math.min(b, d), width: Math.abs(c - a), height: Math.abs(d - b) }
}

const overlaps = (a, b) => a.x < b.x + b.width && b.x < a.x + a.width && a.y < b.y + b.height && b.y < a.y + a.height

const REPLACEMENT_KEYS = new Set(['/ActualText', '/Alt', '/E'])
const SPACE = /[\0\t\n\f\r ]/
const DELIMITER = /[\0\t\n\f\r ()<>[\]{}/%]/

/**
 * Take the replacement texts (/ActualText, /Alt, /E) out of a content stream:
 * they repeat, in plain words, what the page shows.
 * @param {string} source latin1
 */
function withoutReplacementText(source) {
  let out = ''
  let kept = 0
  let position = 0
  let key = -1
  let inlineImage = false
  const skipString = (start) => {
    if (source[start] === '<') { const end = source.indexOf('>', start); return end < 0 ? source.length : end + 1 }
    let depth = 0
    for (let index = start; index < source.length; index += 1) {
      if (source[index] === '\\') index += 1
      else if (source[index] === '(') depth += 1
      else if (source[index] === ')' && (depth -= 1) === 0) return index + 1
    }
    return source.length
  }
  while (position < source.length) {
    const character = source[position]
    if (SPACE.test(character)) { position += 1; continue }
    if (character === '%') { while (position < source.length && !/[\r\n]/.test(source[position])) position += 1; continue }
    if (character === '(' || (character === '<' && source[position + 1] !== '<')) {
      position = skipString(position)
      if (key >= 0) { out += source.slice(kept, key); kept = position }
      key = -1
      continue
    }
    key = -1
    const start = position
    position += character === '<' || (character === '>' && source[position + 1] === '>') ? 2 : 1
    if (character === '/' || !DELIMITER.test(character)) while (position < source.length && !DELIMITER.test(source[position])) position += 1
    const token = source.slice(start, position)
    if (REPLACEMENT_KEYS.has(token)) key = start
    else if (token === 'BI') inlineImage = true
    else if (token === 'ID' && inlineImage) {
      // Picture bytes can look like anything, so step over them.
      inlineImage = false
      const end = /[\0\t\n\f\r ]EI(?=[\0\t\n\f\r ]|$)/g
      end.lastIndex = position
      const match = end.exec(source)
      position = match ? match.index + 3 : source.length
    }
  }
  return kept ? out + source.slice(kept) : source
}

/** The same for everything a page draws: its own content, the forms it uses and its named property lists. */
function removeReplacementText(pageObject) {
  const seen = new Set()
  const clean = (stream) => {
    const source = Buffer.from(stream.readStream().asUint8Array()).toString('latin1')
    const result = withoutReplacementText(source)
    if (result !== source) stream.writeStream(Buffer.from(result, 'latin1'))
  }
  const each = (dictionary, visit) => { if (dictionary.isDictionary()) dictionary.forEach((value) => visit(value)) }
  const visitResources = (resources) => {
    if (!resources.isDictionary()) return
    each(resources.get('Properties'), (list) => { if (list.isDictionary()) for (const key of ['ActualText', 'Alt', 'E']) list.delete(key) })
    for (const kind of ['XObject', 'Pattern']) {
      each(resources.get(kind), (value) => {
        if (!value.isStream() || (value.isIndirect() && seen.has(value.asIndirect()))) return
        if (value.isIndirect()) seen.add(value.asIndirect())
        const subtype = value.get('Subtype')
        if (kind === 'XObject' && !(subtype.isName() && subtype.asName() === 'Form')) return
        clean(value)
        visitResources(value.get('Resources'))
      })
    }
  }
  const contents = pageObject.get('Contents')
  if (contents.isStream()) clean(contents)
  else if (contents.isArray()) contents.forEach((value) => { if (value.isStream()) clean(value) })
  visitResources(pageObject.getInheritable('Resources'))
}

/** Add the replies and pop-up windows of removed comments; they quote or discuss what was removed. */
function addDependentAnnotations(pdfDoc, removed) {
  const lists = pdfDoc.getPages().map((page) => page.node.lookupMaybe(name('Annots'), PDFArray)).filter(Boolean)
  for (let found = true; found;) {
    found = false
    for (const list of lists) {
      for (let position = list.size() - 1; position >= 0; position -= 1) {
        const value = list.get(position)
        const dict = pdfDoc.context.lookup(value)
        if (!(dict instanceof PDFDict)) continue
        const popup = dict.lookupMaybe(name('Subtype'), PDFName)?.decodeText() === 'Popup'
        const target = dict.get(name(popup ? 'Parent' : 'IRT'))
        if (!(target instanceof PDFRef) || !removed.has(target.tag)) continue
        if (value instanceof PDFRef && !removed.has(value.tag)) { removed.add(value.tag); found = true }
        list.remove(position)
      }
    }
  }
}

/**
 * Remove everything under the marked areas: the text itself (also recognised
 * text behind a scan), picture pixels, drawings, comments, links and form
 * fields, then paint the areas black. The file is rewritten, so the removed
 * content is not kept in an older revision either.
 * @param {{ pageIndex: number, rect: { x: number, y: number, width: number, height: number } }[]} areas PDF space
 */
async function redact(data, areas, { drawings = 'touched' } = {}) {
  const valid = (Array.isArray(areas) ? areas : []).filter(finiteArea)
  if (!valid.length) throw new Error('Mark at least one area to redact first.')
  const byPage = Map.groupBy ? Map.groupBy(valid, (area) => area.pageIndex) : valid.reduce((map, area) => map.set(area.pageIndex, [...(map.get(area.pageIndex) || []), area]), new Map())

  // First what lies on top of the page: comments, links and form fields. Their
  // values live outside the page content.
  const pdfDoc = await PDFDocument.load(data, { updateMetadata: false, throwOnInvalidObject: false })
  const removed = new Set()
  const redactedPages = new Set()
  for (const [index, list] of byPage) {
    if (index < 0 || index >= pdfDoc.getPageCount()) throw new Error(`Page ${index + 1} does not exist.`)
    const page = pdfDoc.getPage(index)
    redactedPages.add(page.ref.tag)
    // A small picture of the page, and private data of the program that made it.
    for (const key of ['Thumb', 'PieceInfo', 'Metadata']) page.node.delete(name(key))
    const annotations = page.node.lookupMaybe(name('Annots'), PDFArray)
    if (!annotations) continue
    for (let position = annotations.size() - 1; position >= 0; position -= 1) {
      const value = annotations.get(position)
      const dict = pdfDoc.context.lookup(value)
      if (!(dict instanceof PDFDict)) continue
      const rect = rectOf(dict)
      if (!rect || !list.some((area) => overlaps(rect, area.rect))) continue
      if (value instanceof PDFRef) removed.add(value.tag)
      annotations.remove(position)
    }
  }
  addDependentAnnotations(pdfDoc, removed)
  // Descriptions of the page for screen readers repeat its text.
  for (const [, object] of pdfDoc.context.enumerateIndirectObjects()) {
    if (!(object instanceof PDFDict) || !object.has(name('S'))) continue
    const page = object.get(name('Pg'))
    if (page instanceof PDFRef && !redactedPages.has(page.tag)) continue
    if (!(page instanceof PDFRef) && !object.has(name('K'))) continue
    for (const key of ['ActualText', 'Alt', 'E']) object.delete(name(key))
  }
  removeAnnotationsAndFields(pdfDoc, removed)
  const cleaned = await pdfDoc.save({ useObjectStreams: true, updateFieldAppearances: false })

  const mupdf = await loadMupdf()
  const document = mupdf.Document.openDocument(cleaned, 'application/pdf')
  try {
    for (const [index, list] of byPage) {
      const page = document.loadPage(index)
      const toPage = page.getTransform()
      for (const { rect } of list) {
        const corners = [[rect.x, rect.y], [rect.x + rect.width, rect.y + rect.height]].map(([x, y]) => [toPage[0] * x + toPage[2] * y + toPage[4], toPage[1] * x + toPage[3] * y + toPage[5]])
        const annotation = page.createAnnotation('Redact')
        annotation.setRect([Math.min(corners[0][0], corners[1][0]), Math.min(corners[0][1], corners[1][1]), Math.max(corners[0][0], corners[1][0]), Math.max(corners[0][1], corners[1][1])])
      }
      page.applyRedactions(true, mupdf.PDFPage.REDACT_IMAGE_PIXELS, drawings === 'covered' ? mupdf.PDFPage.REDACT_LINE_ART_REMOVE_IF_COVERED : mupdf.PDFPage.REDACT_LINE_ART_REMOVE_IF_TOUCHED, mupdf.PDFPage.REDACT_TEXT_REMOVE)
      removeReplacementText(page.getObject())
      page.destroy()
      await breathe()
    }
    return new Uint8Array(document.saveToBuffer('garbage=compact,compress=yes').asUint8Array())
  } finally {
    document.destroy()
  }
}

/** Remove what a reader does not see: properties, attachments, scripts and private application data. */
async function removeHiddenInformation(pdfDoc) {
  const { catalog, context } = pdfDoc
  const found = []
  if (context.trailerInfo.Info) { found.push('document properties'); context.trailerInfo.Info = undefined }
  if (catalog.has(name('Metadata'))) { found.push('metadata'); catalog.delete(name('Metadata')) }
  const names = catalog.lookupMaybe(name('Names'), PDFDict)
  if (names?.has(name('EmbeddedFiles'))) { found.push('attachments'); names.delete(name('EmbeddedFiles')) }
  if (names?.has(name('JavaScript'))) { found.push('scripts'); names.delete(name('JavaScript')) }
  for (const key of ['AF', 'PieceInfo', 'AA']) catalog.delete(name(key))
  const action = catalog.lookup(name('OpenAction'))
  if (action instanceof PDFDict && action.lookupMaybe(name('S'), PDFName)?.decodeText() === 'JavaScript') { found.push('scripts'); catalog.delete(name('OpenAction')) }
  for (const page of pdfDoc.getPages()) {
    for (const key of ['PieceInfo', 'Metadata', 'Thumb', 'AA', 'LastModified']) page.node.delete(name(key))
    const annotations = page.node.lookupMaybe(name('Annots'), PDFArray)
    for (let index = (annotations?.size() ?? 0) - 1; index >= 0; index -= 1) {
      const dict = annotations.lookup(index)
      if (dict instanceof PDFDict && dict.lookupMaybe(name('Subtype'), PDFName)?.decodeText() === 'FileAttachment') { found.push('attachments'); annotations.remove(index) }
    }
  }
  for (const [, object] of context.enumerateIndirectObjects()) {
    const dict = object instanceof PDFDict ? object : object?.dict
    if (dict instanceof PDFDict) { dict.delete(name('Metadata')); dict.delete(name('PieceInfo')) }
  }
  compactUnreachable(pdfDoc)
  return [...new Set(found)]
}

const PERMISSIONS = { print: 4 | 2048, edit: 8 | 1024, copy: 16 | 512, comment: 32, form: 256 }

/**
 * A password-protected copy (AES-256).
 * @param {{ openPassword?: string, ownerPassword?: string, allow?: Partial<Record<keyof typeof PERMISSIONS, boolean>> }} options
 */
async function protect(data, { openPassword = '', ownerPassword = '', allow = {} } = {}) {
  const passwords = [openPassword, ownerPassword]
  if (!passwords.some(Boolean)) throw new Error('Enter a password first.')
  for (const password of passwords) {
    if (password.includes('\0')) throw new Error('A PDF password cannot contain this character. Choose another one.')
    if (Buffer.byteLength(password, 'utf8') > 127) throw new Error('This password is too long. Use at most 127 characters.')
  }
  const restricted = Object.keys(PERMISSIONS).filter((key) => allow[key] === false)
  if (restricted.length && !ownerPassword) throw new Error('Restrictions need their own permissions password.')
  if (restricted.length && ownerPassword === openPassword) throw new Error('Use different passwords for opening and for permissions.')
  let permissions = -4 // every permission, reserved bits as the standard asks
  for (const key of restricted) permissions &= ~PERMISSIONS[key]
  const mupdf = await loadMupdf()
  const document = mupdf.Document.openDocument(data, 'application/pdf')
  try {
    // MuPDF separates its options with commas; in quotes a password may have them too.
    const quoted = (password) => `"${password.replaceAll('"', '""')}"`
    return new Uint8Array(document.saveToBuffer([
      'garbage=1',
      'encrypt=aes-256',
      ...(openPassword ? [`user-password=${quoted(openPassword)}`] : []),
      // Without one, anybody could open the file as its owner with an empty password.
      `owner-password=${quoted(ownerPassword || openPassword)}`,
      `permissions=${permissions}`,
    ].join(',')).asUint8Array())
  } finally {
    document.destroy()
  }
}

const filterNames = (stream) => {
  const value = stream.get('Filter')
  if (value.isName()) return [value.asName()]
  return value.isArray() ? Array.from({ length: value.length }, (_, index) => value.get(index).asName()) : []
}

/** 1, 3 or 4 when samples are plain grey, RGB or CMYK amounts that may be averaged; 0 for anything else. */
function plainComponents(space) {
  if (space.isName()) return { DeviceGray: 1, DeviceRGB: 3, DeviceCMYK: 4 }[space.asName()] || 0
  if (!space.isArray()) return 0
  const kind = space.get(0).asName()
  if (kind === 'CalGray') return 1
  if (kind === 'CalRGB') return 3
  const count = kind === 'ICCBased' ? space.get(1).get('N') : null
  return count?.isNumber() && [1, 3, 4].includes(count.asNumber()) ? count.asNumber() : 0
}

/**
 * Make the file smaller: pictures stored at a higher resolution than they are
 * shown at are resampled to `dpi`, pictures are stored as JPEG when that is
 * smaller, and unused or repeated objects are dropped. Text, drawings and
 * black-and-white scans are not changed, nor are pictures with a palette, spot
 * colours or Lab colours, whose numbers JPEG would turn into other colours.
 */
async function compress(data, { dpi = 150, quality = 70, onProgress } = {}) {
  const mupdf = await loadMupdf()
  const document = mupdf.Document.openDocument(data, 'application/pdf')
  const report = { before: data.byteLength, after: data.byteLength, images: 0 }
  try {
    // How large each picture is shown at most, by its pixel size.
    const shown = new Map()
    const pageCount = document.countPages()
    for (let index = 0; index < pageCount; index += 1) {
      const page = document.loadPage(index)
      const device = new mupdf.Device({
        fillImage(image, matrix) {
          const key = `${image.getWidth()}x${image.getHeight()}`
          const size = Math.max(Math.hypot(matrix[0], matrix[1]) / image.getWidth(), Math.hypot(matrix[2], matrix[3]) / image.getHeight())
          shown.set(key, Math.max(shown.get(key) || 0, size))
        },
      })
      try { page.run(device, mupdf.Matrix.identity) } catch { /* a page that cannot be drawn keeps its pictures */ }
      device.close()
      device.destroy()
      page.destroy()
      if (index % 20 === 19) await breathe()
    }
    const count = document.countObjects()
    // Transparency masks are pictures too. One made for its picture's exact
    // pixels (/Matte) ties the two together, so both stay as they are.
    const masks = new Set()
    const tied = new Set()
    const pictures = []
    for (let number = 1; number < count; number += 1) {
      // Never resolve() these: an object held that way loses its stream when
      // the file is saved with its duplicates removed, and the picture with it.
      const object = document.newIndirect(number)
      let picture = false
      try { picture = object.isStream() && object.get('Subtype').isName() && object.get('Subtype').asName() === 'Image' } catch { continue }
      if (!picture) continue
      pictures.push({ number, object })
      const mask = object.get('SMask')
      if (!mask.isIndirect()) continue
      masks.add(mask.asIndirect())
      if (!mask.get('Matte').isNull()) { tied.add(number); tied.add(mask.asIndirect()) }
    }
    for (const { number, object } of pictures) {
      if (tied.has(number)) continue
      if (!object.get('ImageMask').isNull() && object.get('ImageMask').asBoolean()) continue
      const [width, height] = [object.get('Width').asNumber(), object.get('Height').asNumber()]
      const bits = object.get('BitsPerComponent')
      // Colour-key masks name exact colours, which JPEG would change.
      if ((bits.isNumber() && bits.asNumber() === 1) || object.get('Mask').isArray() || width * height < 10000) continue
      const filters = filterNames(object)
      if (filters.some((filter) => filter === 'JBIG2Decode' || filter === 'CCITTFaxDecode')) continue
      if (object.get('SMaskInData').isNumber() && object.get('SMaskInData').asNumber()) continue
      const isMask = masks.has(number)
      const components = plainComponents(object.get('ColorSpace'))
      if (!components || (isMask && components !== 1)) continue
      const pointsPerPixel = shown.get(`${width}x${height}`)
      if (!pointsPerPixel) continue
      const currentDpi = 72 / pointsPerPixel
      const scale = currentDpi > dpi * 1.2 ? dpi / currentDpi : 1
      const originalLength = object.readRawStream().getLength()
      if (scale === 1 && (isMask || filters.includes('DCTDecode'))) continue
      let image
      let pixmap
      let small
      try {
        image = document.loadImage(object)
        // The numbers keep their meaning: resampled in the picture's own colour
        // space, which stays, so that every reader shows the same colours.
        const space = image.getColorSpace()
        if (!space || space.getNumberOfComponents() !== components) continue
        const size = [Math.max(1, Math.round(width * scale)), Math.max(1, Math.round(height * scale))]
        small = new mupdf.Pixmap(space, [0, 0, ...size], false)
        small.clear(255)
        const plain = new mupdf.Image(pixmap = image.toPixmap())
        const device = new mupdf.DrawDevice(mupdf.Matrix.identity, small)
        device.fillImage(plain, [size[0], 0, 0, size[1], 0, 0], 1)
        device.close()
        device.destroy()
        plain.destroy()
        const update = (filter) => {
          if (filter) object.put('Filter', document.newName(filter))
          object.put('BitsPerComponent', 8)
          object.put('Width', size[0])
          object.put('Height', size[1])
          for (const key of ['DecodeParms', 'Decode', 'Interpolate']) object.delete(key)
          report.images += 1
        }
        if (isMask) {
          // JPEG would leave specks around soft edges.
          object.writeStream(small.getPixels())
          update(null)
          continue
        }
        const jpeg = small.asJPEG(quality, false)
        if (jpeg.byteLength < originalLength * 0.9) {
          object.writeRawStream(jpeg)
          update('DCTDecode')
        }
      } catch {
        // A picture that cannot be read stays as it is.
      } finally {
        for (const item of [small, pixmap, image]) item?.destroy()
      }
      onProgress?.(number, count)
      await breathe()
    }
    const output = new Uint8Array(document.saveToBuffer('garbage=deduplicate,compress=yes,compress-fonts=yes,objstms=yes').asUint8Array())
    // Never hand back a larger file than the one that came in.
    if (output.byteLength >= data.byteLength) return { data, report: { ...report, images: 0 } }
    return { data: output, report: { ...report, after: output.byteLength } }
  } finally {
    document.destroy()
  }
}

module.exports = { PERMISSIONS, compress, protect, redact, removeHiddenInformation }
