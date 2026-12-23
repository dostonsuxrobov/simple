'use strict'

// PDF forms as Mail merge templates, and one PDF from many. Runs in the merge worker.

const { PDFCheckBox, PDFDocument, PDFDropdown, PDFForm, PDFName, PDFOptionList, PDFRadioGroup, PDFSignature, PDFTextField } = require('../../simple_pdf_source/node_modules/pdf-lib')
const { applyFormValues, buildFieldIndex } = require('../../simple_pdf_source/electron/form-fill.cjs')
const { loadMupdf } = require('../../simple_pdf_source/electron/mupdf-loader.cjs')
const { copyPagesKeepingLinks } = require('./combine-service.cjs')
const { CombineError } = require('./combine-policy.cjs')

/** Records joined before their shared fonts and pictures are put together again. */
const JOIN_AT_ONCE = 40

const load = (bytes, options) => PDFDocument.load(bytes, { updateMetadata: false, throwOnInvalidObject: false, ...options })

async function isEncryptedPdf(bytes) {
  try {
    const pdf = await load(bytes, { ignoreEncryption: true })
    pdf.getPageCount()
    return pdf.isEncrypted
  } catch { throw new CombineError('DAMAGED', "Simple couldn't read this PDF. It may be damaged.") }
}

const optionText = (value) => { try { return value?.decodeText?.() ?? '' } catch { return '' } }

function describeField(name, { field }) {
  if (field instanceof PDFTextField) return { key: name, name, kind: 'text' }
  if (field instanceof PDFCheckBox || field instanceof PDFRadioGroup) {
    const widgets = field.acroField.getWidgets()
    let shown = []
    try { shown = (field.acroField.getExportValues() || []).map(optionText) } catch { /* No other names. */ }
    const choices = new Map()
    widgets.forEach((widget, index) => {
      const on = optionText(widget.getOnValue())
      if (on && !choices.has(on)) choices.set(on, { value: on, label: shown[index] || on })
    })
    return { key: name, name, kind: field instanceof PDFCheckBox ? 'check' : 'radio', choices: [...choices.values()] }
  }
  if (field instanceof PDFDropdown || field instanceof PDFOptionList) {
    return {
      key: name, name, kind: 'choice', many: field.isMultiselect(), free: field instanceof PDFDropdown && field.isEditable(),
      choices: field.acroField.getOptions().map((option) => ({ value: optionText(option.value), label: optionText(option.display || option.value) })),
    }
  }
  return null
}

/**
 * The fields of a PDF form that can be filled.
 * @param {Uint8Array} bytes an unencrypted PDF
 * @returns {Promise<{fields: object[], notes: string[]}>}
 */
async function readForm(bytes) {
  const pdf = await load(bytes)
  const acroForm = pdf.catalog.getAcroForm()
  const { byName } = buildFieldIndex(pdf, acroForm ? PDFForm.of(acroForm, pdf) : null)
  const fields = []
  let signed = false
  for (const [name, infos] of byName) {
    if (infos.some(({ field }) => field instanceof PDFSignature && field.acroField.dict.has(PDFName.of('V')))) signed = true
    const field = name && describeField(name, infos[0])
    if (field) fields.push(field)
  }
  if (!fields.length) {
    throw new CombineError('NO_FIELDS', acroForm?.dict.has(PDFName.of('XFA'))
      ? "This PDF is an Adobe XFA form, which Simple can't fill."
      : 'This PDF has no form fields to fill. Open it in Simple, add form fields, save it, then choose it again.')
  }
  return { fields, notes: signed ? ['This PDF is signed. The merged files are changed, so they do not keep the signature.'] : [] }
}

/**
 * @param {Uint8Array} bytes the form
 * @param {Array<{name: string, value: any}>} values
 * @returns {Promise<{bytes: Uint8Array, problems: string[]}>} problems: values that did not fit
 */
async function fillForm(bytes, values) {
  const pdf = await load(bytes)
  const report = await applyFormValues(pdf, values)
  const problems = [...report.failures, ...report.warnings.filter(({ code }) => code === 'FORM_VALUE_TRUNCATED' || code === 'FORM_APPEARANCE_FALLBACK')]
  return { bytes: await pdf.save({ useObjectStreams: true, updateFieldAppearances: false }), problems: problems.map(({ message }) => message) }
}

async function withMupdf(bytes, change, options) {
  const mupdf = await loadMupdf()
  const document = mupdf.Document.openDocument(bytes, 'application/pdf')
  try {
    change?.(document)
    return document.saveToBuffer(options).asUint8Array().slice()
  } finally { document.destroy?.() }
}

/** Turns form fields into plain page content: fields of the same name can't live in one PDF with different values. */
const flatten = (bytes) => withMupdf(bytes, (document) => document.bake(false, true), 'compress')

/** Joins PDFs one after the other into one. */
function pdfJoiner(title) {
  let current = null
  let count = 0
  const finished = []
  const compact = async (document) => withMupdf(await document.save({ useObjectStreams: false, updateFieldAppearances: false }), null, 'garbage=deduplicate,compress')
  const append = async (target, bytes) => {
    const source = await load(bytes)
    for (const page of await copyPagesKeepingLinks(target, source, source.getPageIndices())) target.addPage(page)
  }
  return {
    add: async (bytes) => {
      current ??= await PDFDocument.create()
      await append(current, bytes)
      count += 1
      if (count < JOIN_AT_ONCE) return
      finished.push(await compact(current))
      current = null
      count = 0
    },
    finish: async () => {
      const output = await PDFDocument.create()
      if (current) finished.push(await compact(current))
      for (const part of finished) await append(output, part)
      output.setTitle(title)
      output.setCreator('simple')
      output.setProducer('simple')
      return { bytes: await compact(output), pages: output.getPageCount() }
    },
  }
}

module.exports = { fillForm, flatten, isEncryptedPdf, pdfJoiner, readForm }
