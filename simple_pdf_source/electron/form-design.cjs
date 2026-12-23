'use strict'

/**
 * Add, change, move and remove form fields. Appearances are drawn by form-fill.cjs, so a field looks the same
 * before and after it is filled in.
 */
const { PDFArray, PDFCheckBox, PDFDict, PDFDropdown, PDFHexString, PDFName, PDFOptionList, PDFRadioGroup, PDFTextField, TextAlignment, degrees, rgb } = require('pdf-lib')
const { buildFieldIndex, refreshFieldAppearance } = require('./form-fill.cjs')

const N = PDFName.of
const OFF = N('Off')
const MIN_SIDE = 6

function openForm(pdfDoc) {
  const dict = pdfDoc.catalog.lookupMaybe(N('AcroForm'), PDFDict)
  if (dict?.has(N('XFA'))) throw new Error('This form was made with Adobe LiveCycle. Its fields can be filled in, but not changed.')
  return pdfDoc.getForm()
}

function cleanRect(rect, pdfDoc, pageIndex) {
  const { x, y, width, height } = rect || {}
  if (![x, y, width, height].every(Number.isFinite) || width < MIN_SIDE || height < MIN_SIDE) throw new Error('Draw a larger area for the field.')
  if (!Number.isInteger(pageIndex) || pageIndex < 0 || pageIndex >= pdfDoc.getPageCount()) throw new Error('This page is no longer in the document.')
  return { x, y, width, height }
}

function cleanName(value) {
  const name = String(value ?? '').trim().replace(/\s+/g, ' ')
  if (!name) throw new Error('Give the field a name.')
  if (name.length > 200) throw new Error('This name is too long.')
  if (name.split('.').some((part) => !part.trim())) throw new Error('A field name cannot begin or end with a dot.')
  return name
}

function cleanOptions(value) {
  const options = [...new Set((Array.isArray(value) ? value : []).map((one) => String(one).trim()).filter(Boolean))]
  if (!options.length) throw new Error('Add at least one choice.')
  return options
}

function taken(name) {
  return new Error(`There is already a field called “${name}”. Choose another name.`)
}

function defaultSize(field, rect) {
  if (field instanceof PDFTextField && field.isMultiline()) return 11
  if (field instanceof PDFOptionList) return 11
  return Math.max(5, Math.min(12, Math.round(rect.height * 0.62 * 2) / 2))
}

/** What the dialog sets, for new and existing fields alike. Keys left out stay as they are. */
function applyProperties(field, op) {
  const { dict } = field.acroField
  if (typeof op.required === 'boolean') op.required ? field.enableRequired() : field.disableRequired()
  if (typeof op.tooltip === 'string') {
    // On the boxes as well: pdf.js looks for it only there.
    for (const target of [dict, ...field.acroField.getWidgets().map((widget) => widget.dict)]) {
      if (op.tooltip.trim()) target.set(N('TU'), PDFHexString.fromText(op.tooltip.trim()))
      else target.delete(N('TU'))
    }
  }
  if (field instanceof PDFTextField) {
    if (typeof op.multiline === 'boolean') op.multiline ? field.enableMultiline() : field.disableMultiline()
    if ('maxLength' in op) {
      const limit = Number(op.maxLength)
      if (Number.isInteger(limit) && limit > 0) {
        if ((field.getText() ?? '').length > limit) throw new Error(`The field already holds more than ${limit} characters.`)
        field.setMaxLength(limit)
      } else field.removeMaxLength()
    }
    if (op.align in TextAlignment) field.setAlignment(TextAlignment[op.align])
  }
  if ((field instanceof PDFDropdown || field instanceof PDFOptionList) && 'options' in op) {
    const options = cleanOptions(op.options)
    const chosen = field.getSelected()
    // Written directly: pdf-lib keeps the old selection even when its choice is gone.
    field.acroField.setOptions(options.map((option) => ({ value: PDFHexString.fromText(option) })))
    if (chosen.some((one) => !options.includes(one))) for (const key of ['V', 'I']) dict.delete(N(key))
    if (field instanceof PDFDropdown && typeof op.editable === 'boolean') op.editable ? field.enableEditing() : field.disableEditing()
    if (field instanceof PDFOptionList && typeof op.multiselect === 'boolean') op.multiselect ? field.enableMultiselect() : field.disableMultiselect()
  }
}

/** A radio button's on-state must differ from the others' of its group; pdf-lib numbers them by position. */
function uniqueState(field) {
  const widgets = field.acroField.getWidgets()
  const added = widgets.at(-1)
  const used = new Set(widgets.slice(0, -1).map((widget) => widget.getOnValue()?.decodeText()))
  const old = added.getOnValue()
  if (!old || !used.has(old.decodeText())) return
  let number = widgets.length
  while (used.has(String(number))) number += 1
  const state = N(String(number))
  const appearances = added.dict.lookup(N('AP'), PDFDict)
  for (const key of ['N', 'D']) {
    const states = appearances.lookupMaybe(N(key), PDFDict)
    if (!states?.has(old)) continue
    states.set(state, states.get(old))
    states.delete(old)
  }
  added.setAppearanceState(OFF)
}

async function addField(pdfDoc, op) {
  const rect = cleanRect(op.rect, pdfDoc, op.pageIndex)
  const name = cleanName(op.name)
  const form = openForm(pdfDoc)
  const page = pdfDoc.getPage(op.pageIndex)
  const existing = form.getFieldMaybe(name)
  const joinsGroup = op.kind === 'radio' && existing instanceof PDFRadioGroup
  if (existing && !joinsGroup) throw taken(name)
  // "Address" cannot be a field and hold "Address.Street" at once.
  if (form.getFields().some((field) => { const other = field.getName(); return other.startsWith(`${name}.`) || name.startsWith(`${other}.`) })) throw taken(name)
  const turn = ((Number(op.rotation) || 0) % 360 + 360) % 360
  const look = {
    ...rect,
    rotate: degrees(turn),
    textColor: rgb(0, 0, 0),
    backgroundColor: undefined,
    borderColor: rgb(0.35, 0.35, 0.35),
    borderWidth: op.border === false ? 0 : 1,
  }
  let field
  switch (op.kind) {
    case 'text': field = form.createTextField(name); break
    case 'checkbox': field = form.createCheckBox(name); break
    case 'dropdown': field = form.createDropdown(name); break
    case 'list': field = form.createOptionList(name); break
    case 'radio': {
      const option = String(op.value ?? '').trim()
      if (!option) throw new Error('Name this choice.')
      field = joinsGroup ? existing : form.createRadioGroup(name)
      if (joinsGroup && field.getOptions().includes(option)) throw new Error(`“${name}” already has the choice “${option}”.`)
      field.addOptionToPage(option, page, look)
      uniqueState(field)
      break
    }
    default: throw new Error('This kind of field is not known.')
  }
  if (op.kind !== 'radio') field.addToPage(page, look)
  // With a turn, pdf-lib shifts the box; the area drawn on the page is the one that counts.
  field.acroField.getWidgets().at(-1).setRectangle(rect)
  applyProperties(field, op)
  if (field instanceof PDFTextField || field instanceof PDFDropdown || field instanceof PDFOptionList) field.setFontSize(defaultSize(field, rect))
  await refreshFieldAppearance(pdfDoc, field)
}

function findWidget(pdfDoc, ref) {
  const form = openForm(pdfDoc)
  const info = buildFieldIndex(pdfDoc, form).byWidget.get(String(ref))
  const at = info?.widgetIds.indexOf(String(ref)) ?? -1
  if (at < 0) throw new Error('This field is no longer in the document.')
  return { form, info, field: info.field, at, widget: info.field.acroField.getWidgets()[at] }
}

async function editField(pdfDoc, op) {
  const { form, info, field } = findWidget(pdfDoc, op.ref)
  const name = 'name' in op ? cleanName(op.name) : info.name
  if (name !== info.name) {
    const parts = info.name.split('.')
    const group = parts.slice(0, -1).join('.')
    const last = group ? name.slice(group.length + 1) : name
    if ((group && !name.startsWith(`${group}.`)) || !last || last.includes('.')) {
      throw new Error(group ? `This field is part of “${group}”; its name must begin with “${group}.”.` : 'A new name cannot contain a dot.')
    }
    if (form.getFields().some((other) => { const known = other.getName(); return known === name || known.startsWith(`${name}.`) })) throw taken(name)
    field.acroField.dict.set(N('T'), PDFHexString.fromText(last))
  }
  applyProperties(field, op)
  await refreshFieldAppearance(pdfDoc, field)
}

async function moveField(pdfDoc, op) {
  const { field, widget } = findWidget(pdfDoc, op.ref)
  widget.setRectangle(cleanRect(op.rect, pdfDoc, op.pageIndex))
  await refreshFieldAppearance(pdfDoc, field)
}

function removeWidget(pdfDoc, op) {
  const { form, field, at, widget } = findWidget(pdfDoc, op.ref)
  const { context } = pdfDoc
  const { dict } = field.acroField
  const kids = dict.lookupMaybe(N('Kids'), PDFArray)
  const ref = kids ? kids.get(at) : field.ref
  for (const page of pdfDoc.getPages()) {
    const annots = page.node.lookupMaybe(N('Annots'), PDFArray)
    for (let index = (annots?.size() ?? 0) - 1; index >= 0; index -= 1) if (annots.get(index) === ref) annots.remove(index)
  }
  if (kids && kids.size() > 1) {
    const state = widget.getOnValue()
    kids.remove(at)
    const options = dict.lookupMaybe(N('Opt'), PDFArray)
    if (!(field instanceof PDFDropdown || field instanceof PDFOptionList) && options && options.size() > at) options.remove(at)
    // The button that was chosen is gone: nothing is chosen.
    const chosen = context.lookup(dict.get(N('V')))
    if ((field instanceof PDFRadioGroup || field instanceof PDFCheckBox) && state && chosen === state
      && !field.acroField.getWidgets().some((other) => other.getOnValue() === state)) dict.set(N('V'), OFF)
  } else {
    form.acroForm.removeField(field.acroField)
    if (kids) context.delete(field.ref)
  }
  context.delete(ref)
}

/** @param {{ action: 'add'|'edit'|'move'|'delete' }} op see addField, editField, moveField */
async function changeField(pdfDoc, op) {
  switch (op.action) {
    case 'add': return addField(pdfDoc, op)
    case 'edit': return editField(pdfDoc, op)
    case 'move': return moveField(pdfDoc, op)
    case 'delete': return removeWidget(pdfDoc, op)
    default: throw new Error('Unknown change to a form field.')
  }
}

module.exports = { changeField }
