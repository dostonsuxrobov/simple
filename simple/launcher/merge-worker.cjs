'use strict'

// Mail merge, off the main thread: reads the template and the data, and makes the files one
// record after the other. The main process asks for passwords, prints and saves (merge-main.cjs).

const { EXCEL_DEFAULT_PASSWORD, officeOpener } = require('../../simple_pdf_source/electron/office-unlock.cjs')
const { CombineError } = require('./combine-policy.cjs')
const { sniffContainer } = require('./combine-native.cjs')
const { readTemplate } = require('./merge-docx.cjs')
const { fillForm, flatten, isEncryptedPdf, pdfJoiner, readForm } = require('./merge-pdf.cjs')
const { documentPrintJob } = require('./merge-print.cjs')
const { readTable } = require('./merge-table.cjs')
const { fileName, formValue, readPattern, recordLabel, recordReader } = require('./merge-text.cjs')
const { serve } = require('./tool-worker.cjs')

const PASSWORD_NOTE = 'Enter its password to use it here. The merged files have no password.'
/** Printing waits for the page to load; the next record is prepared in that time. */
const PRINTS_AT_ONCE = 2
const MAX_LISTED = 50

/** @returns {Promise<Buffer|null>} the decrypted file, null when it is not encrypted */
async function unlocked(bytes, name, call) {
  let open
  if (sniffContainer(bytes) === 'pdf') {
    if (!(await isEncryptedPdf(bytes))) return null
    open = (password) => call('unlockPdf', bytes, password).catch((error) => { if (error.code === 'PASSWORD_REQUIRED') return null; throw error })
    // Many PDFs only restrict what others may do with them, and open without a password.
    const plain = await open('')
    if (plain) return Buffer.from(plain)
  } else {
    open = await officeOpener(bytes)
    if (!open) return null
    const plain = await open(EXCEL_DEFAULT_PASSWORD)
    if (plain) return plain
  }
  for (let wrong = false; ; wrong = true) {
    const password = await call('askPassword', name, wrong, PASSWORD_NOTE)
    if (password === null) throw new CombineError('PASSWORD_REQUIRED', `“${name}” is password-protected and no password was entered.`)
    const plain = password ? await open(password) : null
    if (plain) return Buffer.from(plain)
  }
}

async function readTemplateFile({ bytes, name, extension }, call) {
  const plain = await unlocked(Buffer.from(bytes), name, call)
  const source = plain || Buffer.from(bytes)
  const pdf = sniffContainer(source) === 'pdf'
  if (pdf !== (extension === '.pdf')) throw new CombineError('DAMAGED', `“${name}” is not really a ${extension} file.`)
  if (pdf) return { plain, kind: 'pdf', ...(await readForm(source)) }
  const { fields, notes, language } = readTemplate(source)
  return { plain, kind: 'word', fields, notes, language }
}

async function readDataFile({ bytes, name, extension, sheet }, call) {
  const plain = await unlocked(Buffer.from(bytes), name, call)
  return { plain, ...readTable(plain || Buffer.from(bytes), { extension, sheet }) }
}

/**
 * @param {{template: Uint8Array, kind: 'word'|'pdf', fields: object[], columns: string[], rows: object[], records: number[],
 *   matches: Record<string, number>, output: 'word'|'pdf'|'one', pattern: string, title: string}} job
 */
async function make(job, { call, progress }) {
  const bytes = Buffer.from(job.template)
  const word = job.kind === 'word' ? readTemplate(bytes) : null
  const extension = job.output === 'word' ? '.docx' : '.pdf'
  const names = job.output === 'one' ? null : readPattern(job.pattern, job.columns)
  const joiner = job.output === 'one' ? pdfJoiner(job.title) : null

  const produce = async (index, sequence) => {
    const row = job.rows[index]
    const number = job.records[index] + 1
    const problems = []
    let data
    if (word) {
      data = word.fill(recordReader(row, job.matches, { record: number, sequence, language: word.language }))
      if (job.output !== 'word') {
        const { html, options } = await documentPrintJob(data, names ? fileName(names, row.cells, number) : job.title)
        data = await call('printHtml', html, options)
      }
    } else {
      const values = []
      for (const field of job.fields) {
        const column = job.matches[field.key]
        if (!(column >= 0)) continue
        const { value, fits } = formValue(field, row.cells[column] ?? '')
        if (fits) values.push({ name: field.name, value })
        else problems.push(`“${row.cells[column]}” is not a choice of the field “${field.name}”, so that field stays as it is.`)
      }
      const filled = await fillForm(bytes, values)
      problems.push(...filled.problems)
      data = joiner ? await flatten(filled.bytes) : filled.bytes
    }
    return { data, problems }
  }

  const failed = []
  const notes = []
  let made = 0
  let failures = 0
  let warned = 0
  const total = job.rows.length
  const ahead = word && job.output !== 'word' ? PRINTS_AT_ONCE : 1
  const waiting = []
  const start = (index) => { const work = produce(index, index + 1); work.catch(() => {}); waiting.push(work) }
  let shown = 0
  for (let index = 0; index < total; index += 1) {
    while (waiting.length < ahead && index + waiting.length < total) start(index + waiting.length)
    const row = job.rows[index]
    const number = job.records[index] + 1
    const label = recordLabel(row, number)
    if (Date.now() - shown > 80) { shown = Date.now(); progress({ done: index, total, label }) }
    try {
      const { data, problems } = await waiting.shift()
      if (joiner) await joiner.add(data)
      else await call('save', fileName(names, row.cells, number), extension, data)
      made += 1
      if (problems.length) { warned += 1; if (notes.length < MAX_LISTED) notes.push(`${label}: ${problems.join(' ')}`) }
    } catch (error) {
      // Nothing more can be saved there, so the other records would only fail too.
      if (error.code === 'FOLDER') return { made, failures, failed, warned, notes, halted: error.message }
      failures += 1
      if (failed.length < MAX_LISTED) failed.push(`${label}: ${error.message}`)
    }
  }
  const result = { made, failures, failed, warned, notes }
  if (joiner && made) {
    progress({ done: total, total, label: 'Putting the pages together' })
    const { bytes: pdf, pages } = await joiner.finish()
    await call('saveOne', pdf)
    result.pages = pages
  }
  return result
}

serve((job, tools) => {
  if (job.task === 'template') return readTemplateFile(job, tools.call)
  if (job.task === 'data') return readDataFile(job, tools.call)
  return make(job, tools)
})
