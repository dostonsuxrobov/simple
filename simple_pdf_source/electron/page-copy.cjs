'use strict'

/**
 * What has to travel with pages that are copied, duplicated or taken out of a
 * PDF besides the pages themselves: their form fields, the layers their
 * content belongs to and the places named links point to. Those live in the
 * document catalog, so a plain page copy loses them.
 */
const {
  PDFArray,
  PDFBool,
  PDFDict,
  PDFHexString,
  PDFName,
  PDFObjectCopier,
  PDFPage,
  PDFRef,
  PDFStream,
  PDFString,
} = require('pdf-lib')

const name = (value) => PDFName.of(value)
/** Attributes a widget may take from the fields above it. */
const FIELD_KEYS = ['FT', 'Ff', 'V', 'DV', 'DA', 'Q', 'MaxLen', 'Opt', 'I', 'TI', 'TU', 'TM', 'DS', 'RV', 'Lock', 'SV']
/** Those that belong to the field once it is separate from its widget. */
const FIELD_ONLY_KEYS = FIELD_KEYS.filter((key) => key !== 'DA' && key !== 'Q')

const textOf = (value) => (value instanceof PDFString || value instanceof PDFHexString ? value.decodeText() : undefined)

function annotationRefs(pageNode) {
  const list = pageNode.lookupMaybe(name('Annots'), PDFArray)
  return list ? list.asArray().filter((value) => value instanceof PDFRef) : []
}

/** The field a widget shows, its ancestors first to last, and its full name. */
function fieldChain(context, ref) {
  const chain = []
  const seen = new Set()
  let current = ref
  while (chain.length < 64) {
    const dict = context.lookup(current)
    if (!(dict instanceof PDFDict) || seen.has(dict)) break
    seen.add(dict)
    chain.push({ ref: current instanceof PDFRef ? current : undefined, dict })
    current = dict.get(name('Parent'))
    if (current === undefined) break
  }
  return chain
}

/** The form fields shown on the given pages, each with its widgets there. */
function fieldsOnPages(pdfDoc, pageNodes) {
  const { context } = pdfDoc
  const acroForm = pdfDoc.catalog.lookupMaybe(name('AcroForm'), PDFDict)
  const fields = new Map()
  const ancestors = new Set()
  for (const node of pageNodes) {
    for (const ref of annotationRefs(node)) {
      const widget = context.lookup(ref)
      if (!(widget instanceof PDFDict) || widget.get(name('Subtype')) !== name('Widget')) continue
      const chain = fieldChain(context, ref)
      for (const item of chain.slice(1)) if (item.ref) ancestors.add(item.ref)
      const own = Math.max(0, chain.findIndex((item) => item.dict.has(name('T'))))
      const key = chain[own].dict
      let field = fields.get(key)
      if (!field) {
        const attributes = new Map()
        for (const attribute of FIELD_KEYS) {
          const holder = chain.slice(own).find((item) => item.dict.has(name(attribute)))
          const value = holder?.dict.get(name(attribute)) ?? (attribute === 'DA' || attribute === 'Q' ? acroForm?.get(name(attribute)) : undefined)
          if (value !== undefined) attributes.set(attribute, value)
        }
        // The type can also stand on the widget below a named field.
        if (!attributes.has('FT') && widget.has(name('FT'))) attributes.set('FT', widget.get(name('FT')))
        field = {
          path: chain.slice(own).map((item) => textOf(item.dict.lookup(name('T')))).filter((part) => part !== undefined).reverse(),
          ref: chain[own].ref,
          actions: chain[own].dict.get(name('AA')),
          attributes,
          widgets: [],
        }
        fields.set(key, field)
      }
      field.widgets.push(ref)
    }
  }
  return { fields: [...fields.values()], ancestors: [...ancestors] }
}

function ensureForm(pdfDoc) {
  const existing = pdfDoc.catalog.lookupMaybe(name('AcroForm'), PDFDict)
  const form = existing || pdfDoc.context.obj({})
  if (!existing) pdfDoc.catalog.set(name('AcroForm'), pdfDoc.context.register(form))
  if (!form.lookupMaybe(name('Fields'), PDFArray)) form.set(name('Fields'), pdfDoc.context.obj([]))
  // An XFA layer describes the form as it was; readers prefer it to these fields.
  form.delete(name('XFA'))
  return form
}

/** Take over fonts and other form resources that the form does not have yet. */
function mergeResources(form, resources, copy) {
  if (!resources) return
  let target = form.lookupMaybe(name('DR'), PDFDict)
  if (!target) form.set(name('DR'), target = form.context.obj({}))
  for (const [kind, value] of resources.entries()) {
    const from = resources.context.lookup(value)
    const into = target.lookup(kind)
    if (into === undefined) target.set(kind, copy(value))
    else if (from instanceof PDFDict && into instanceof PDFDict) for (const [key, item] of from.entries()) if (!into.has(key)) into.set(key, copy(item))
  }
}

/**
 * Give copied widgets their fields. A name that the document already uses gets
 * a number ("Name_2"), so that two forms never share, or overwrite, a value.
 * @param {(value: any) => any} copy copies a value of the source document
 * @returns {number} how many fields had to be renamed
 */
function attachFields(pdfDoc, { fields, sourceForm, copy, widgetRef }) {
  if (!fields.length) return 0
  const { context } = pdfDoc
  const form = ensureForm(pdfDoc)
  const roots = form.lookup(name('Fields'), PDFArray)
  const taken = new Set(roots.asArray().map((value) => context.lookup(value)).filter((dict) => dict instanceof PDFDict).map((dict) => textOf(dict.lookup(name('T')))))
  const renamed = new Map()
  const rootName = (wanted) => {
    if (!renamed.has(wanted)) {
      let candidate = wanted
      for (let number = 2; taken.has(candidate); number += 1) candidate = `${wanted}_${number}`
      taken.add(candidate)
      renamed.set(wanted, candidate)
    }
    return renamed.get(wanted)
  }
  const groups = new Map()
  const listFor = (path) => {
    let list = roots
    let parent
    path.forEach((part, depth) => {
      const key = JSON.stringify(path.slice(0, depth + 1))
      if (!groups.has(key)) {
        const dict = context.obj({ T: PDFHexString.fromText(part), Kids: [], ...(parent ? { Parent: parent } : {}) })
        const ref = context.register(dict)
        list.push(ref)
        groups.set(key, { ref, kids: dict.lookup(name('Kids')) })
      }
      const group = groups.get(key)
      list = group.kids
      parent = group.ref
    })
    return { list, parent }
  }
  const created = new Map()
  let changedNames = 0
  for (const field of fields) {
    const path = field.path.length ? [...field.path] : ['Field']
    const first = path[0]
    path[0] = rootName(first)
    if (path[0] !== first) changedNames += 1
    const { list, parent } = listFor(path.slice(0, -1))
    const dict = context.obj({ T: PDFHexString.fromText(path.at(-1)), Kids: [], ...(parent ? { Parent: parent } : {}) })
    const signature = context.lookup(field.attributes.get('FT')) === name('Sig')
    for (const [key, value] of field.attributes) {
      // A signature covers the bytes of the original file, never a copy.
      if (signature && (key === 'V' || key === 'Lock' || key === 'SV')) continue
      dict.set(name(key), copy(value))
    }
    if (field.actions !== undefined) dict.set(name('AA'), copy(field.actions))
    const ref = context.register(dict)
    const kids = dict.lookup(name('Kids'))
    for (const source of field.widgets) {
      const target = widgetRef(source)
      const widget = target && context.lookup(target)
      if (!(widget instanceof PDFDict)) continue
      for (const key of ['T', 'Kids', ...FIELD_ONLY_KEYS]) widget.delete(name(key))
      widget.set(name('Parent'), ref)
      kids.push(target)
    }
    list.push(ref)
    if (field.ref) created.set(field.ref.tag, ref)
  }
  if (sourceForm && sourceForm !== form) {
    mergeResources(form, sourceForm.lookupMaybe(name('DR'), PDFDict), copy)
    if (sourceForm.lookup(name('NeedAppearances')) === PDFBool.True) form.set(name('NeedAppearances'), PDFBool.True)
  }
  // Fields that are calculated from others keep their order of calculation.
  const order = sourceForm?.lookupMaybe(name('CO'), PDFArray)?.asArray().map((value) => value instanceof PDFRef && created.get(value.tag)).filter(Boolean)
  if (order?.length) {
    const list = form.lookupMaybe(name('CO'), PDFArray) || context.obj([])
    order.forEach((ref) => list.push(ref))
    form.set(name('CO'), list)
  }
  return changedNames
}

/** Layers: without their settings a reader would show the hidden ones too. */
function copyLayers(destDoc, srcDoc, copy) {
  const source = srcDoc.catalog.lookupMaybe(name('OCProperties'), PDFDict)
  if (!source) return
  const target = destDoc.catalog.lookupMaybe(name('OCProperties'), PDFDict)
  if (!target) {
    destDoc.catalog.set(name('OCProperties'), copy(source))
    return
  }
  const append = (from, into, key) => {
    const list = from?.lookupMaybe(name(key), PDFArray)
    if (!list || !into) return
    const copied = copy(list)
    const existing = into.lookupMaybe(name(key), PDFArray)
    if (existing) copied.asArray().forEach((value) => existing.push(value))
    else into.set(name(key), copied)
  }
  append(source, target, 'OCGs')
  const [from, into] = [source, target].map((dict) => dict.lookupMaybe(name('D'), PDFDict))
  for (const key of ['ON', 'OFF', 'Order', 'Locked', 'RBGroups', 'AS']) append(from, into, key)
  // Everything off unless named: then the visible layers have to be named here.
  if (from && into && from.get(name('BaseState')) === name('OFF') && into.get(name('BaseState')) !== name('OFF')) {
    const on = new Set((from.lookupMaybe(name('ON'), PDFArray)?.asArray() || []).map(String))
    const off = into.lookupMaybe(name('OFF'), PDFArray) || into.context.obj([])
    for (const group of source.lookupMaybe(name('OCGs'), PDFArray)?.asArray() || []) if (!on.has(String(group))) off.push(copy(group))
    into.set(name('OFF'), off)
  }
}

/** Every indirect object that can be reached from `value`. */
function reachableRefs(context, value) {
  const found = new Map()
  const stack = [value]
  while (stack.length) {
    const item = stack.pop()
    if (item instanceof PDFRef) {
      if (found.has(item.tag)) continue
      found.set(item.tag, item)
      stack.push(context.lookup(item))
    } else if (item instanceof PDFArray) stack.push(...item.asArray())
    else if (item instanceof PDFDict) stack.push(...item.values())
    else if (item instanceof PDFStream) stack.push(...item.dict.values())
  }
  return [...found.values()]
}

/**
 * A copy of a page right after it. Fonts and pictures are shared with the
 * original instead of being stored twice, links keep pointing where they did,
 * and fillable fields become independent ones.
 */
function duplicatePage(pdfDoc, index, leaves) {
  const { context } = pdfDoc
  const { ref, node } = leaves[index]
  const copier = PDFObjectCopier.for(context, context)
  const keep = (value) => copier.traversedObjects.set(value, value)
  const copyRef = context.nextRef()
  const { fields, ancestors } = fieldsOnPages(pdfDoc, [node])
  for (const shared of reachableRefs(context, node.Resources())) keep(shared)
  for (const leaf of leaves) if (leaf.ref !== ref) keep(leaf.ref)
  for (const ancestor of ancestors) keep(ancestor)
  copier.traversedObjects.set(ref, copyRef)
  const copied = copier.copy(node)
  context.assign(copyRef, copied)
  // The tags of the original describe the original only.
  copied.delete(name('StructParents'))
  for (const value of annotationRefs(copied)) context.lookup(value)?.delete?.(name('StructParent'))
  const page = PDFPage.of(copied, copyRef, pdfDoc)
  pdfDoc.insertPage(index + 1, page)
  attachFields(pdfDoc, {
    fields,
    sourceForm: pdfDoc.catalog.lookupMaybe(name('AcroForm'), PDFDict),
    copy: (value) => copier.copy(value),
    widgetRef: (source) => copier.traversedObjects.get(source),
  })
  return page
}

module.exports = { annotationRefs, attachFields, copyLayers, duplicatePage, fieldsOnPages }
