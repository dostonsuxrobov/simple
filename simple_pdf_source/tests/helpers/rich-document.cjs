'use strict'

const { PDFDocument, PDFHexString, PDFName, PDFString, StandardFonts, degrees } = require('pdf-lib')

const text = (value) => PDFHexString.fromText(value)

function setOutline(doc, items) {
  const { context } = doc
  const root = context.nextRef()
  const build = (entries, parent) => {
    const refs = entries.map(() => context.nextRef())
    entries.forEach((entry, index) => {
      const map = { Title: text(entry.title), Parent: parent }
      if (index) map.Prev = refs[index - 1]
      if (index + 1 < refs.length) map.Next = refs[index + 1]
      if (entry.page !== undefined) map.Dest = [doc.getPage(entry.page).ref, 'XYZ', 10, 300, null]
      if (entry.children) {
        const children = build(entry.children, refs[index])
        Object.assign(map, { First: children[0], Last: children.at(-1), Count: children.length })
      }
      context.assign(refs[index], context.obj(map))
    })
    return refs
  }
  const refs = build(items, root)
  context.assign(root, context.obj({ Type: 'Outlines', First: refs[0], Last: refs.at(-1), Count: items.length }))
  doc.catalog.set(PDFName.of('Outlines'), root)
}

/**
 * Five pages with everything a page operation can lose: comments with a reply,
 * a status and a pop-up, links to a page, to a named place and to the web,
 * nested bookmarks, a turned page, and (by default) form fields, one of them
 * shown on two pages.
 */
async function richDocument({ forms = true } = {}) {
  const doc = await PDFDocument.create()
  const { context } = doc
  const font = await doc.embedFont(StandardFonts.Helvetica)
  for (let number = 1; number <= 5; number += 1) doc.addPage([400, 500]).drawText(`PAGE${number}`, { x: 40, y: 440, size: 16, font })
  const page = (index) => doc.getPage(index)
  page(2).setRotation(degrees(90))
  const annotate = (index, entries) => {
    const ref = context.register(context.obj({ Type: 'Annot', F: 4, P: page(index).ref, ...entries }))
    page(index).node.addAnnot(ref)
    return ref
  }
  const comment = annotate(0, { Subtype: 'Highlight', Rect: [40, 436, 140, 456], QuadPoints: [40, 456, 140, 456, 40, 436, 140, 436], C: [1, 0.9, 0.2], Contents: text('first comment'), T: text('Ann') })
  context.lookup(comment).set(PDFName.of('Popup'), annotate(0, { Subtype: 'Popup', Rect: [200, 400, 300, 450], Parent: comment }))
  annotate(0, { Subtype: 'Text', Rect: [40, 436, 58, 454], Contents: text('first reply'), T: text('Bob'), IRT: comment })
  const note = annotate(3, { Subtype: 'Text', Rect: [300, 300, 320, 320], Contents: text('second comment'), T: text('Ann') })
  annotate(3, { Subtype: 'Text', Rect: [300, 300, 320, 320], Contents: text('Completed'), T: text('Bob'), IRT: note, State: text('Completed'), StateModel: text('Review') })
  annotate(0, { Subtype: 'Link', Rect: [40, 380, 140, 400], Border: [0, 0, 0], Dest: [page(3).ref, 'Fit'] })
  annotate(0, { Subtype: 'Link', Rect: [40, 350, 140, 370], Border: [0, 0, 0], A: { S: 'URI', URI: PDFString.of('https://example.com/a') } })
  annotate(1, { Subtype: 'Link', Rect: [40, 350, 140, 370], Border: [0, 0, 0], Dest: PDFString.of('chapter') })
  doc.catalog.set(PDFName.of('Names'), context.obj({ Dests: { Names: [PDFString.of('chapter'), [page(3).ref, 'Fit']] } }))
  if (forms) {
    const form = doc.getForm()
    const person = form.createTextField('person.name')
    person.setText('Kim')
    for (const index of [1, 3]) person.addToPage(page(index), { x: 40, y: 200, width: 150, height: 20 })
    const agree = form.createCheckBox('agree')
    agree.addToPage(page(1), { x: 40, y: 160, width: 14, height: 14 })
    agree.check()
    const country = form.createDropdown('country')
    country.addOptions(['UZ', 'US'])
    country.select('US')
    country.addToPage(page(4), { x: 40, y: 200, width: 90, height: 20 })
  }
  setOutline(doc, [{ title: 'Start', page: 0 }, { title: 'Middle', page: 2, children: [{ title: 'Inner', page: 3 }] }, { title: 'End', page: 4 }])
  return doc.save()
}

/**
 * What a reader finds, in short: for each page its text, rotation, comments
 * ("text<answered comment"), links (">2", ">https://…") and fields ("name=value"),
 * then the bookmarks ("-Inner>4") and the fields of the form.
 */
async function describeDocument(bytes, password) {
  const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const pdf = await getDocument({ data: new Uint8Array(bytes), password, verbosity: 0, isEvalSupported: false }).promise
  try {
    const place = async (destination) => {
      const target = typeof destination === 'string' ? await pdf.getDestination(destination) : destination
      if (!target) return '>nowhere'
      const index = await pdf.getPageIndex(target[0]).catch(() => null)
      return index === null || index >= pdf.numPages ? '>nowhere' : `>${index + 1}`
    }
    const pages = []
    for (let number = 1; number <= pdf.numPages; number += 1) {
      const page = await pdf.getPage(number)
      const annotations = await page.getAnnotations({ intent: 'any' })
      const contents = new Map(annotations.map((item) => [item.id, item.contentsObj?.str]))
      const parts = [(await page.getTextContent()).items.map((item) => item.str).join('')]
      if (page.rotate) parts.push(`turned ${page.rotate}`)
      for (const item of annotations) {
        if (item.subtype === 'Link') parts.push(item.url ? `>${item.url}` : await place(item.dest))
        else if (item.subtype === 'Widget') parts.push(`${item.fieldName}=${item.fieldValue}`)
        else if (item.subtype !== 'Popup') parts.push(`${item.contentsObj?.str}${item.inReplyTo ? `<${contents.get(item.inReplyTo)}` : ''}`)
      }
      pages.push(parts.join(' '))
    }
    const bookmarks = []
    const walk = async (items, depth) => {
      for (const item of items || []) {
        bookmarks.push(`${'-'.repeat(depth)}${item.title}${item.dest ? await place(item.dest) : ''}`)
        await walk(item.items, depth + 1)
      }
    }
    await walk(await pdf.getOutline(), 0)
    const fields = Object.entries(await pdf.getFieldObjects() || {})
      .map(([key, widgets]) => [key, widgets.filter((widget) => widget.rect)])
      .filter(([, widgets]) => widgets.length)
      .map(([key, widgets]) => `${key}@${widgets.map((widget) => widget.page + 1).join(',')}`)
      .sort()
    return { pages, bookmarks, fields }
  } finally {
    await pdf.destroy()
  }
}

module.exports = { describeDocument, richDocument }
