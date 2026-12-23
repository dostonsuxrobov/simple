'use strict'

// Mail merge in the main process: chooses and reads files, keeps the template and the records
// while the home screen is open, and saves what the worker makes. A merge never replaces a file:
// a name that is taken gets " (2)".

const crypto = require('node:crypto')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const { assertTargetIsNotASource } = require('./combine-paths.cjs')
const { atomicWrite, unlockPdfBytes } = require('./combine-host.cjs')
const { CombineError, sourceFileError } = require('./combine-policy.cjs')
const { fieldText, fileName, formValue, matchFields, readPattern, recordRange, recordReader, safeName, suggestPattern } = require('./merge-text.cjs')
const { runTool } = require('./tool-host.cjs')
const { printHtmlToPdf } = require('../shared/electron/html-to-pdf.cjs')

const TEMPLATE_TYPES = ['docx', 'pdf']
const DATA_TYPES = ['xlsx', 'xlsm', 'xls', 'ods', 'csv', 'tsv']
const MAX_FILE_BYTES = 256 * 1024 * 1024
const OUTPUTS = ['word', 'pdf', 'one']
const PREVIEW_PREFIX = 'simple-merge-preview-'

/** The template and the records in use; gone with the home screen's window. */
let template = null
let data = null
let lastFolder = null
let lastResult = null

const extensionOf = (file) => path.extname(String(file || '')).toLowerCase()

function keepUntilClosed(owner) {
  if (!owner || keepUntilClosed.owner === owner) return
  keepUntilClosed.owner = owner
  owner.once('closed', () => { template = data = lastResult = null; keepUntilClosed.owner = null })
}

async function readSource(file, types, wording) {
  if (typeof file !== 'string' || !path.isAbsolute(file) || !types.includes(extensionOf(file).slice(1))) throw new CombineError('UNSUPPORTED', wording)
  let bytes
  try {
    const stat = await fs.promises.stat(file)
    if (!stat.isFile() || !stat.size || stat.size > MAX_FILE_BYTES) throw new CombineError('TOO_LARGE', `${path.basename(file)} must be a nonempty file smaller than 256 MB.`)
    bytes = await fs.promises.readFile(file)
  } catch (error) {
    if (error instanceof CombineError) throw error
    throw sourceFileError(file, error)
  }
  return { path: file, name: path.basename(file), extension: extensionOf(file), bytes }
}

async function pick(owner, title, name, extensions) {
  const { dialog } = require('electron')
  const result = await dialog.showOpenDialog(owner, { title, properties: ['openFile'], filters: [{ name, extensions }] })
  return result.canceled ? null : result.filePaths[0]
}

const services = (context) => ({
  askPassword: (name, wrong, note) => context.askPassword(name, wrong, note),
  unlockPdf: (bytes, password) => unlockPdfBytes(bytes, password),
  printHtml: (html, options) => printHtmlToPdf(html, options),
  progress: context.progress,
})

/** What the window shows about the files in use. */
function overview() {
  const fields = template?.fields || []
  const columns = data?.columns || []
  return {
    template: template && { name: template.name, kind: template.kind, notes: template.notes, fields: fields.map(({ key, name, kind }) => ({ key, name, kind })) },
    data: data && { name: data.name, columns, count: data.rows.length, headerRow: data.headerRow, sheet: data.sheet, sheets: data.sheets },
    matches: template && data ? matchFields(fields, columns) : {},
    pattern: template && data ? suggestPattern(columns, template.name) : '',
  }
}

async function chooseTemplate(payload, context) {
  keepUntilClosed(context.owner)
  const file = payload?.path || await pick(context.owner, 'Choose a template', 'Word document or PDF form', TEMPLATE_TYPES)
  if (!file) return { canceled: true }
  const source = await readSource(file, TEMPLATE_TYPES, 'Choose a Word document (.docx) or a PDF with form fields as the template.')
  const { plain, ...read } = await runTool('merge', { task: 'template', ...source }, services(context))
  template = { ...source, bytes: plain || source.bytes, ...read }
  return overview()
}

async function chooseData(payload, context) {
  keepUntilClosed(context.owner)
  const sheet = Number.isInteger(payload?.sheet) && data ? payload.sheet : undefined
  const file = payload?.path || (sheet === undefined && await pick(context.owner, 'Choose the data', 'Spreadsheet', DATA_TYPES))
  if (!file && sheet === undefined) return { canceled: true }
  const source = file ? await readSource(file, DATA_TYPES, 'Choose an Excel, OpenDocument, CSV or TSV file as the data.') : data
  const { path: from, name, extension, bytes } = source
  const { plain, ...read } = await runTool('merge', { task: 'data', name, extension, bytes, sheet }, services(context))
  data = { path: from, name, extension, bytes: plain || bytes, ...read }
  return overview()
}

function ready() {
  if (!template) throw new CombineError('INVALID', 'Choose a template first.')
  if (!data?.rows.length) throw new CombineError('INVALID', 'Choose data with at least one record.')
}

/** Only the matches the window may ask for: fields of this template to columns of this data. */
function usedMatches(value) {
  const matches = Object.create(null)
  for (const { key } of template.fields) {
    const column = Object.hasOwn(Object(value), key) ? Number(value[key]) : -1
    matches[key] = Number.isInteger(column) && column >= 0 && column < data.columns.length ? column : -1
  }
  return matches
}

/** The values one record gives, and its file name. */
async function showRecord(payload) {
  ready()
  const index = Math.min(Math.max(Math.trunc(Number(payload?.index)) || 0, 0), data.rows.length - 1)
  const row = data.rows[index]
  const matches = usedMatches(payload?.matches)
  const reader = recordReader(row, matches, { record: index + 1, sequence: index + 1, language: template.language })
  const values = {}
  for (const field of template.fields) {
    const text = matches[field.key] < 0 ? '' : row.cells[matches[field.key]]
    if (template.kind === 'word') values[field.key] = { text: field.format ? fieldText(field.format, reader) : text }
    else values[field.key] = { text, misfit: matches[field.key] >= 0 && !formValue(field, text).fits }
  }
  let name = null
  let problem = null
  try { name = fileName(readPattern(payload?.pattern, data.columns), row.cells, index + 1) } catch (error) { problem = error.message }
  return { index, count: data.rows.length, row: row.row, values, name, problem }
}

function makeJob(payload, records, output) {
  return {
    task: 'make', template: template.bytes, kind: template.kind, fields: template.fields.map(({ format, ...field }) => field),
    columns: data.columns, records, rows: records.map((index) => data.rows[index]), matches: usedMatches(payload?.matches),
    output, pattern: String(payload?.pattern ?? ''), title: path.basename(template.name, path.extname(template.name)),
  }
}

// ---------------------------------------------------------------------------
// Saving
// ---------------------------------------------------------------------------

const FOLDER_PROBLEMS = {
  ENOENT: 'The folder is not there any more.', ENOTDIR: 'The folder is not there any more.', ENOSPC: 'The disk is full.', EDQUOT: 'The disk is full.',
  EACCES: 'Simple is not allowed to save in this folder.', EPERM: 'Simple is not allowed to save in this folder.', EROFS: 'This folder is read-only.', EIO: 'The disk did not answer.',
}

/**
 * Saves files under names that are free. Each is written beside its place first and then given
 * its name, which fails when a file has it, so nothing is replaced and no half file is left.
 */
function folderWriter(folder) {
  const next = new Map()
  const temporary = path.join(folder, `.simple-merge-${crypto.randomUUID()}.tmp`)
  const place = async (target) => {
    try { await fs.promises.link(temporary, target); return true } catch (error) {
      if (error.code === 'EEXIST') return false
      if (['ENOENT', 'ENOSPC', 'EACCES', 'EROFS', 'EIO'].includes(error.code)) throw error
    }
    // Drives without links (FAT, some network folders).
    try { await fs.promises.copyFile(temporary, target, fs.constants.COPYFILE_EXCL); return true } catch (error) {
      if (error.code === 'EEXIST') return false
      await fs.promises.rm(target, { force: true }).catch(() => {})
      throw error
    }
  }
  return async (name, extension, bytes) => {
    try {
      await fs.promises.writeFile(temporary, bytes)
      const key = name.toLowerCase()
      for (let number = next.get(key) || 1; ; number += 1) {
        const target = path.join(folder, `${name}${number > 1 ? ` (${number})` : ''}${extension}`)
        if (await place(target)) { next.set(key, number + 1); return target }
      }
    } catch (error) {
      const reason = FOLDER_PROBLEMS[error.code]
      throw new CombineError(reason ? 'FOLDER' : 'SAVE_FAILED', reason || "Simple couldn't save this file.", { technical: error.message })
    } finally { await fs.promises.rm(temporary, { force: true }).catch(() => {}) }
  }
}

async function run(payload, context) {
  ready()
  const output = OUTPUTS.includes(payload?.output) && !(payload.output === 'word' && template.kind === 'pdf') ? payload.output : 'pdf'
  const records = recordRange(payload?.records, data.rows.length)
  if (output !== 'one') readPattern(payload?.pattern, data.columns)
  const { dialog } = require('electron')
  const job = makeJob(payload, records, output)
  const sources = [template, data]
  const start = lastFolder || path.dirname(data.path)
  let target
  if (output === 'one') {
    const chosen = await dialog.showSaveDialog(context.owner, {
      title: 'Save all records as one PDF', defaultPath: path.join(start, `${safeName(job.title)} merged.pdf`),
      filters: [{ name: 'PDF document', extensions: ['pdf'] }], properties: ['showOverwriteConfirmation'],
    })
    if (chosen.canceled || !chosen.filePath) return { canceled: true }
    target = extensionOf(chosen.filePath) === '.pdf' ? chosen.filePath : `${chosen.filePath}.pdf`
    // The dialog only asked about the name as it was typed.
    if (target !== chosen.filePath && fs.existsSync(target)) throw new CombineError('INVALID_NAME', `“${path.basename(target)}” already exists. Choose another name.`)
    await assertTargetIsNotASource(sources, target)
  } else {
    const chosen = await dialog.showOpenDialog(context.owner, { title: 'Choose a folder for the merged files', defaultPath: start, properties: ['openDirectory', 'createDirectory'], buttonLabel: 'Merge here' })
    if (chosen.canceled || !chosen.filePaths[0]) return { canceled: true }
    target = chosen.filePaths[0]
  }
  lastFolder = output === 'one' ? path.dirname(target) : target
  lastResult = null

  let saved = 0
  let saving = Promise.resolve()
  const write = output === 'one' ? null : folderWriter(target)
  let result
  try {
    result = await runTool('merge', job, {
      ...services(context),
      save: (name, extension, bytes) => (saving = write(name, extension, bytes).then(() => { saved += 1; return true })),
      saveOne: (bytes) => (saving = atomicWrite(target, bytes).then(() => { saved += 1; return true })),
    }, { signal: context.signal })
  } catch (error) {
    // A file that was being saved is finished before this says how many there are.
    await saving.catch(() => {})
    if (error.code !== 'CANCELED') throw error
    result = { made: saved, failures: 0, failed: [], warned: 0, notes: [], stopped: true }
  }
  if (saved) lastResult = { output, target }
  return { ...result, output, saved, total: records.length, place: path.basename(target) || target }
}

// ---------------------------------------------------------------------------
// Looking at one record, and at the result
// ---------------------------------------------------------------------------

let previews = null

/** A private folder for documents that are only looked at; it goes when Simple quits. */
function previewFolder() {
  if (previews && fs.existsSync(previews)) return previews
  const { app } = require('electron')
  // One that a crash left behind, after a day.
  for (const name of fs.readdirSync(os.tmpdir())) {
    if (!name.startsWith(PREVIEW_PREFIX)) continue
    const folder = path.join(os.tmpdir(), name)
    try { if (Date.now() - fs.statSync(folder).mtimeMs > 86_400_000) fs.rmSync(folder, { recursive: true, force: true }) } catch { /* Not ours. */ }
  }
  const folder = fs.mkdtempSync(path.join(os.tmpdir(), PREVIEW_PREFIX))
  previews = folder
  app.once('quit', () => { try { fs.rmSync(folder, { recursive: true, force: true }) } catch { /* The next start removes it. */ } })
  return folder
}

async function preview(payload, context) {
  ready()
  const index = Math.trunc(Number(payload?.index))
  if (!(index >= 0 && index < data.rows.length)) throw new CombineError('INVALID', 'There is no such record.')
  const output = template.kind === 'pdf' || payload?.output !== 'word' ? 'pdf' : 'word'
  const write = folderWriter(previewFolder())
  let file = null
  const result = await runTool('merge', { ...makeJob(payload, [index], output), pattern: `Preview of record ${index + 1}` }, {
    ...services(context),
    progress: undefined,
    save: async (name, extension, bytes) => { file = await write(name, extension, bytes); return true },
  })
  if (!file) throw new CombineError('FAILED', result.halted || result.failed[0] || "Simple couldn't make this document.")
  await context.open([file])
  return { notes: result.notes }
}

async function openResult(_payload, context) {
  if (!lastResult) return {}
  if (lastResult.output === 'one') await context.open([lastResult.target])
  else {
    const problem = await require('electron').shell.openPath(lastResult.target)
    if (problem) throw new CombineError('FAILED', "Simple couldn't open the folder.", { technical: problem })
  }
  return {}
}

module.exports = {
  actions: { state: async () => overview(), template: chooseTemplate, data: chooseData, record: showRecord, preview, run, openResult },
  folderWriter,
}
