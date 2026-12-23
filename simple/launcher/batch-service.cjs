'use strict'

// "Change many files": one file after the other, each result written as a new
// file. Runs in batch-worker.cjs. A file that fails is reported and the rest go on.

const fs = require('node:fs/promises')
const path = require('node:path')
const { PDFDocument } = require('../../simple_pdf_source/node_modules/pdf-lib')
const { compress, protect } = require('../../simple_pdf_source/electron/document-tools.cjs')
const { hasFullRights, readProtection, seal } = require('../../simple_pdf_source/electron/pdf-protection.cjs')
const { hasEncryptionDictionary } = require('../../simple_pdf_source/electron/pdf-unlock.cjs')
const { detectSignatures } = require('../../simple_pdf_source/electron/pdf-signatures.cjs')
const { readProtected } = require('../../simple_pdf_source/electron/protected-import.cjs')
const { EXCEL_DEFAULT_PASSWORD, officeOpener } = require('../../simple_pdf_source/electron/office-unlock.cjs')
const { loadMupdf } = require('../../simple_pdf_source/electron/mupdf-loader.cjs')
const { imageToPdfBytes, sniffImageType } = require('../../simple_pdf_source/electron/image-to-pdf.cjs')
const { decodeText, markdownToHtml, odtToHtml, plainTextToHtml, rtfToHtml, spreadsheetToHtml } = require('../../simple_pdf_source/electron/office-import.cjs')
const { encryptPackage } = require('../../simple_doc_source/electron/docx-password.cjs')
const { getOfficeEngineStatus, convertOfficeBytes } = require('../shared/electron/office-engine.cjs')
const { sourcePdf } = require('./combine-service.cjs')
const { CombineError, readError } = require('./combine-policy.cjs')
const { MAX_FILE_BYTES, PICTURE_FORMATS, SHEETS, WORD, extensionOf, isPicture } = require('./batch-policy.cjs')

const skip = (message) => Object.assign(new CombineError('SKIPPED', message), { skipped: true })
const isPdf = (extension) => extension === '.pdf'

/**
 * Writes a new file and never replaces one: "name.pdf", then "name (2).pdf" and so on.
 * The bytes go to `part` first, so a stopped or failed write leaves no half file under a real name.
 */
async function writeNew(folder, name, bytes, part) {
  const temporary = path.join(folder, part)
  const extension = path.extname(name)
  const stem = name.slice(0, name.length - extension.length)
  try {
    await fs.writeFile(temporary, bytes)
    for (let number = 1; number < 10_000; number += 1) {
      const target = path.join(folder, number === 1 ? name : `${stem} (${number})${extension}`)
      try {
        await fs.link(temporary, target)
        return target
      } catch (error) {
        if (error.code === 'EEXIST') continue
        // Drives without hard links (USB sticks, some network folders): an exclusive copy.
        try { await fs.copyFile(temporary, target, fs.constants.COPYFILE_EXCL); return target } catch (failure) { if (failure.code !== 'EEXIST') throw failure }
      }
    }
    throw new CombineError('INVALID_NAME', 'There are too many files with this name in the folder.')
  } finally {
    await fs.rm(temporary, { force: true })
  }
}

/** Tries the passwords typed before, then asks; remembers what worked for the next files. */
function passwordAsker(tools, known, note) {
  const queue = [...known]
  let typed = false
  const ask = async (name) => {
    if (queue.length) { ask.last = queue.shift(); return ask.last }
    const password = await tools.call('askPassword', name, typed, note)
    typed = true
    ask.last = password
    return password
  }
  ask.last = null
  ask.worked = () => { if (ask.last && !known.includes(ask.last)) known.unshift(ask.last) }
  return ask
}

async function readable(file, run, note) {
  const ask = passwordAsker(run.tools, run.passwords, note)
  const result = await readProtected(file.bytes, file.name, ask)
  if (result.unlocked) ask.worked()
  return { ...result, password: result.unlocked ? ask.last || '' : null }
}

const refuseSigned = (bytes, what) => {
  if (detectSignatures(bytes).signed) throw skip(`This PDF is signed, and ${what} would break its signature.`)
}

/** Pictures the HTML names, put into it, because the page is printed in another process. */
function inlineFiles(html, files) {
  let result = html
  for (const [name, bytes] of files || []) {
    const type = { '.png': 'image/png', '.gif': 'image/gif', '.svg': 'image/svg+xml', '.webp': 'image/webp', '.bmp': 'image/bmp' }[extensionOf(name)] || 'image/jpeg'
    result = result.replaceAll(`"${name}"`, () => `"data:${type};base64,${Buffer.from(bytes).toString('base64')}"`)
  }
  return result
}

const ACTIONS = {
  async pdf(file, run) {
    const { data, unlocked } = await readable(file, run, 'The PDF will have no password.')
    const bytes = Buffer.from(data.buffer, data.byteOffset, data.byteLength)
    const title = file.stem
    const print = (html, options = {}) => run.tools.call('printHtml', html, options)
    let pdf
    if (isPicture(file.extension)) {
      const type = sniffImageType(bytes)
      if (['png', 'jpeg', 'tiff'].includes(type)) pdf = await imageToPdfBytes(bytes, `.${type}`, title)
      else {
        const { bytes: picture } = await run.tools.call('picture', { bytes, extension: file.extension, format: 'png' })
        pdf = await imageToPdfBytes(Buffer.from(picture), '.png', title)
      }
    } else if (['.txt', '.md', '.rtf', '.odt', '.tsv'].includes(file.extension)) {
      if (file.extension === '.txt') pdf = await print(plainTextToHtml(decodeText(bytes).text, { title }), { generateDocumentOutline: false })
      else if (file.extension === '.md') pdf = await print(markdownToHtml(decodeText(bytes).text, { title }))
      else if (file.extension === '.rtf') pdf = await print(rtfToHtml(bytes, { title }).html)
      else if (file.extension === '.tsv') pdf = await print(spreadsheetToHtml(bytes, { title, extension: 'tsv' }).html, { generateDocumentOutline: false })
      else { const { html, files } = await odtToHtml(bytes, { title }); pdf = await print(inlineFiles(html, files)) }
    } else {
      const extension = WORD.includes(file.extension) ? '.docx' : SHEETS.includes(file.extension) ? '.xlsx' : file.extension
      // What had a password is laid out here and never handed to another program.
      const engine = unlocked || extension === '.csv' ? { available: false } : { available: Boolean((await getOfficeEngineStatus())?.available), convert: convertOfficeBytes }
      const document = (await sourcePdf({ path: file.path }, extension, bytes, engine, { printHtml: print })).pdf
      document.setTitle(title)
      document.setCreator('simple')
      document.setProducer('simple')
      pdf = await document.save()
    }
    return { outputs: [await run.write(`${file.stem}.pdf`, pdf)] }
  },

  async pictures(file, run) {
    const { format, quality, maxSide, dpi } = run.options
    const extension = PICTURE_FORMATS[format]
    const outputs = []
    if (!isPdf(file.extension)) {
      for (let page = 0, pages = 1; page < pages; page += 1) {
        const result = await run.tools.call('picture', { bytes: file.bytes, extension: file.extension, format, quality, maxSide, page })
        pages = result.pages || 1
        const name = pages > 1 ? `${file.stem} - page ${String(page + 1).padStart(3, '0')}` : file.stem
        outputs.push(await run.write(`${name}${extension}`, result.bytes))
      }
      return { outputs }
    }
    const { data } = await readable(file, run, 'The pictures will have no password.')
    const mupdf = await loadMupdf()
    const document = mupdf.Document.openDocument(data, 'application/pdf')
    try {
      const count = document.countPages()
      for (let index = 0; index < count; index += 1) {
        const page = document.loadPage(index)
        let pixmap
        try {
          const [left, top, right, bottom] = page.getBounds()
          const longest = Math.max(right - left, bottom - top) || 1
          const scale = Math.min((dpi || 150) / 72, maxSide ? maxSide / longest : Infinity, 14_000 / longest)
          pixmap = page.toPixmap(mupdf.Matrix.scale(scale, scale), mupdf.ColorSpace.DeviceRGB, false, true)
          let bytes = format === 'jpeg' ? pixmap.asJPEG(quality, false) : pixmap.asPNG()
          if (format === 'webp') bytes = (await run.tools.call('picture', { bytes, extension: '.png', format, quality })).bytes
          outputs.push(await run.write(`${file.stem} - page ${String(index + 1).padStart(Math.max(3, String(count).length), '0')}${extension}`, bytes))
        } finally {
          pixmap?.destroy()
          page.destroy()
        }
        run.tools.progress({ index: file.index, page: index + 1, pages: count })
      }
    } finally {
      document.destroy()
    }
    return { outputs }
  },

  async text(file, run) {
    const { data } = await readable(file, run, 'The text file will have no password.')
    const mupdf = await loadMupdf()
    const document = mupdf.Document.openDocument(data, 'application/pdf')
    const pages = []
    try {
      const count = document.countPages()
      for (let index = 0; index < count; index += 1) {
        const page = document.loadPage(index)
        const text = page.toStructuredText('preserve-whitespace')
        pages.push(text.asText().trimEnd())
        text.destroy()
        page.destroy()
      }
    } finally {
      document.destroy()
    }
    if (!pages.some((page) => page.trim())) throw skip('There is no text in this PDF; it is probably a scan. Open it in PDF and use Scan & OCR first.')
    return { outputs: [await run.write(`${file.stem}.txt`, Buffer.from(`${pages.join('\n\n')}\n`, 'utf8'))] }
  },

  async smaller(file, run) {
    const { data, unlocked, password } = await readable(file, run, 'The smaller PDF keeps it.')
    refuseSigned(data, 'making it smaller')
    const { data: small, report } = await compress(data, { dpi: run.options.dpi || 150, quality: run.options.quality || 70 })
    let output = small
    if (unlocked) {
      const protection = await readProtection(file.bytes, password)
      output = await seal(small, { envelope: protection.envelope, password })
    }
    if (report.after >= report.before || output.byteLength >= file.bytes.length * 0.98) throw skip('Already about as small as it gets, so no new file was made.')
    return { outputs: [await run.write(`${file.stem}.pdf`, output, ' (smaller)')], before: file.bytes.length, after: output.byteLength }
  },

  async protect(file, run) {
    const { password } = run.options
    if (typeof password !== 'string' || !password) throw new CombineError('INVALID', 'Enter a password first.')
    let output
    if (isPdf(file.extension)) {
      if (hasEncryptionDictionary(file.bytes)) throw skip('Already protected.')
      refuseSigned(file.bytes, 'adding a password')
      output = await protect(file.bytes, { openPassword: password })
    } else {
      if (await officeOpener(file.bytes)) throw skip('Already protected.')
      if (file.bytes.subarray(0, 2).toString('latin1') !== 'PK') throw new CombineError('UNREADABLE', 'This is not a Word or Excel file that can have a password.')
      output = encryptPackage(file.bytes, password)
    }
    return { outputs: [await run.write(file.name, output, ' (protected)')] }
  },

  async unprotect(file, run) {
    let output = null
    if (isPdf(file.extension)) {
      if (!hasEncryptionDictionary(file.bytes)) throw skip('Has no password.')
      const { data, password } = await readable(file, run, 'The new file will have no password.')
      refuseSigned(data, 'removing the password')
      const protection = await readProtection(file.bytes, password)
      if (protection.locked) {
        // Restrictions belong to whoever set them: taking them out needs their password.
        const owner = passwordAsker(run.tools, run.passwords, 'It has restrictions; enter the password that may remove them.')
        for (;;) {
          const answer = await owner(file.name)
          if (answer === null) throw new CombineError('PASSWORD_REQUIRED', 'Its restrictions were kept, because their password was not entered.')
          if (answer && await hasFullRights(protection, answer)) { owner.worked(); break }
        }
      }
      output = data
    } else {
      const open = await officeOpener(file.bytes)
      if (!open) throw skip('Has no password.')
      const ask = passwordAsker(run.tools, run.passwords, 'The new file will have no password.')
      output = await open(EXCEL_DEFAULT_PASSWORD)
      while (!output) {
        const answer = await ask(file.name)
        if (answer === null) throw new CombineError('PASSWORD_REQUIRED', 'No password was entered.')
        output = answer ? await open(answer) : null
      }
      ask.worked()
    }
    return { outputs: [await run.write(file.name, output, ' (no password)')] }
  },
}

/** File-system errors while writing, in plain words. */
function writeError(error) {
  const messages = { ENOSPC: 'There is no room left in this folder.', EROFS: 'This folder is read-only.', EACCES: "Simple may not read this file or write in this folder.", EPERM: "Simple may not read this file or write in this folder." }
  return messages[error.code] ? new CombineError(error.code, messages[error.code]) : readError(error) || new CombineError('UNKNOWN', "Simple couldn't write the new file.")
}

/**
 * @param {{action: string, paths: string[], folder: string|null, options: object, part: string}} job
 *   folder null: each result goes next to its source file
 * @param {{call: Function, progress: Function}} tools
 */
async function runBatch({ action, paths, folder, options = {}, part }, tools) {
  if (!Object.hasOwn(ACTIONS, action)) throw new CombineError('INVALID', 'Choose what to do first.')
  const passwords = []
  const totals = { made: 0, skipped: 0, failed: 0, before: 0, after: 0 }
  for (let index = 0; index < paths.length; index += 1) {
    const filePath = paths[index]
    const name = path.basename(filePath)
    tools.progress({ index, total: paths.length, name })
    const done = { index }
    try {
      const stat = await fs.stat(filePath)
      if (!stat.isFile() || !stat.size) throw new CombineError('EMPTY', 'This file is empty.')
      if (stat.size > MAX_FILE_BYTES) throw new CombineError('TOO_LARGE', 'This file is larger than 512 MB.')
      const extension = path.extname(name)
      const file = { index, path: filePath, name, stem: name.slice(0, name.length - extension.length), extension: extension.toLowerCase(), bytes: await fs.readFile(filePath) }
      const target = folder || path.dirname(filePath)
      const beside = path.resolve(target) === path.resolve(path.dirname(filePath))
      // A result with its source's own name says what was done to it when both are in one folder.
      const write = async (wanted, bytes, suffix = '') => {
        const ending = path.extname(wanted)
        const written = await writeNew(target, beside && suffix ? `${wanted.slice(0, wanted.length - ending.length)}${suffix}${ending}` : wanted, bytes, part)
        // Said at once, so a stopped run still knows what it made.
        tools.progress({ index, output: written })
        return written
      }
      const result = await ACTIONS[action](file, { options, tools, passwords, write })
      totals.made += result.outputs.length
      totals.before += result.before || 0
      totals.after += result.after || 0
      Object.assign(done, { state: 'done', outputs: result.outputs, before: result.before, after: result.after })
    } catch (caught) {
      const error = typeof caught?.syscall === 'string' ? writeError(caught) : caught
      totals[error?.skipped ? 'skipped' : 'failed'] += 1
      // Library errors have no code and no words for the user, except about the password that was chosen.
      const known = error?.code || action === 'protect'
      const message = known && error?.message ? String(error.message).replace(`${name}: `, '') : 'This file is damaged, or it is not the kind of file its name says.'
      Object.assign(done, { state: error?.skipped ? 'skipped' : 'failed', message })
    }
    tools.progress({ done })
  }
  return totals
}

module.exports = { runBatch, writeNew }
