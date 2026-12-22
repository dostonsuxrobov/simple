'use strict'

const { execFile } = require('node:child_process')

const NO_PRINTERS_MESSAGE = 'No printers are installed. Add a printer in the system settings and try again.'
const NO_DEFAULT_PRINTER_MESSAGE = 'The default printer could not be used. Choose a printer in the print dialog, or set a default printer in the system settings, and try again.'
const MAX_PRINT_COPIES = 999
const MAX_LISTED_PRINTERS = 200

/** The explicitly chosen printer queue of a print job, or '' for the default printer. */
function jobDeviceName(job) {
  const name = job && typeof job === 'object' && typeof job.deviceName === 'string' ? job.deviceName.trim() : ''
  return name && name.length <= 256 && !/[\u0000-\u001f\u007f]/.test(name) ? name : ''
}

/**
 * The name of the default printer, '' when the system has none, or null when it cannot tell.
 * PrinterInfo no longer marks the default. CUPS (Linux, macOS) says it through lpstat; Windows
 * always has one unless there is no printer at all, so it is not asked.
 */
function systemDefaultPrinter({ platform = process.platform, run = execFile } = {}) {
  if (platform === 'win32') return Promise.resolve(null)
  return new Promise((resolve) => {
    try {
      run('lpstat', ['-d'], { timeout: 3000, env: { ...process.env, LC_ALL: 'C' } }, (error, stdout) => {
        const output = String(stdout || '')
        const named = /^system default destination: (\S+)/m.exec(output)
        if (named) resolve(named[1])
        else resolve(/^no system default destination/m.test(output) ? '' : null)
      })
    } catch {
      resolve(null)
    }
  })
}

/** The printer to use when the system has no default: the first that is not stopped. */
function fallbackPrinter(printers) {
  const named = printers.filter((printer) => printer && typeof printer.name === 'string' && printer.name.trim())
  return named.find((printer) => {
    const options = printer.options || {}
    return String(options['printer-state'] || '') !== '5' && String(options['printer-is-accepting-jobs'] || '') !== 'false'
  }) || named[0] || null
}

/**
 * The installed printers for the print dialog: name (the queue the OS knows), displayName
 * and description. `isDefault` marks the default printer where the system names it; when it
 * has none, `suggested` marks the one the dialog selects instead.
 */
async function listPrinters(webContents, { defaultPrinter = systemDefaultPrinter } = {}) {
  if (!webContents || typeof webContents.getPrintersAsync !== 'function') return []
  const [printers, defaultName] = await Promise.all([webContents.getPrintersAsync(), defaultPrinter()])
  const suggested = defaultName === '' && Array.isArray(printers) ? fallbackPrinter(printers) : null
  const seen = new Set()
  const result = []
  for (const printer of Array.isArray(printers) ? printers : []) {
    const name = printer && typeof printer.name === 'string' ? printer.name.trim() : ''
    if (!name || name.length > 256 || seen.has(name)) continue
    seen.add(name)
    const displayName = typeof printer.displayName === 'string' && printer.displayName.trim() ? printer.displayName.trim().slice(0, 256) : name
    const description = typeof printer.description === 'string' ? printer.description.trim().slice(0, 256) : ''
    result.push({
      name,
      displayName,
      description,
      ...(defaultName && name === defaultName ? { isDefault: true } : {}),
      ...(suggested && suggested.name.trim() === name ? { suggested: true } : {}),
    })
    if (result.length >= MAX_LISTED_PRINTERS) break
  }
  return result.sort((first, second) => first.displayName.localeCompare(second.displayName))
}

/**
 * Checks that a job has a printer to go to, and returns the job to print. Chromium chooses the
 * default printer when a silent print omits deviceName; without a default, an available printer
 * is named here, so that the result can say where the pages went.
 */
async function ensurePrinterInstalled(webContents, job = null, { defaultPrinter = systemDefaultPrinter } = {}) {
  if (!webContents || typeof webContents.getPrintersAsync !== 'function') return job
  let printers
  try {
    printers = await webContents.getPrintersAsync()
  } catch {
    // Let the actual print request report spooler/driver failures. Enumeration
    // can fail independently even when Chromium can still queue the document.
    return job
  }
  if (Array.isArray(printers) && printers.length === 0) throw new Error(NO_PRINTERS_MESSAGE)
  // A chosen printer that was removed since the dialog listed it must not silently
  // become another queue.
  const deviceName = jobDeviceName(job)
  if (deviceName && Array.isArray(printers) && !printers.some((printer) => printer && printer.name === deviceName)) {
    throw new Error(`The printer "${deviceName}" is no longer available. Choose another printer and try again.`)
  }
  if (deviceName || !Array.isArray(printers) || (await defaultPrinter()) !== '') return job
  const fallback = fallbackPrinter(printers)
  return fallback ? { ...(job || {}), deviceName: fallback.name } : job
}

/**
 * Options for a silent webContents.print. Without a job (or without job.deviceName) the
 * document goes to the default printer; a job adds the chosen printer, copies and
 * collation. Layout settings (scale, margins, page range) are already in the document.
 */
function directPrintOptions(options = {}, job = null) {
  const result = { ...options, silent: true }
  // Supplying any deviceName changes Electron from the default printer to an
  // explicitly named queue. Only a validated job choice may set it.
  delete result.deviceName
  if (job && typeof job === 'object') {
    const deviceName = jobDeviceName(job)
    if (deviceName) result.deviceName = deviceName
    const copies = Math.trunc(Number(job.copies))
    if (Number.isFinite(copies) && copies >= 1) result.copies = Math.min(MAX_PRINT_COPIES, copies)
    if (typeof job.collate === 'boolean') result.collate = job.collate
  }
  return result
}

/** webContents.print options for a document from createSpreadsheetPrintDocument. */
function printOptionsForDocument(printDocument) {
  const options = (printDocument && printDocument.options) || {}
  return directPrintOptions({
    printBackground: true,
    color: true,
    landscape: options.orientation === 'landscape',
    margins: { marginType: 'none' },
    pageSize: options.paperSize === 'a4' ? 'A4' : options.paperSize === 'legal' ? 'Legal' : 'Letter',
    scaleFactor: 100,
    pagesPerSheet: 1,
    collate: true,
  }, printDocument && printDocument.printJob)
}

function printFailureMessage(reason, job = null) {
  const detail = String(reason || '').trim()
  const deviceName = jobDeviceName(job)
  if (deviceName) {
    if (!detail || /invalid printer settings|no printer|printer.*not (?:found|available)/i.test(detail)) {
      return `The printer "${deviceName}" could not be used. Check that it is installed and online, or choose another printer.`
    }
    if (/offline|unavailable|spool|driver/i.test(detail)) {
      return `The printer "${deviceName}" is unavailable. Check that it is online and that the print service is running, then try again. (${detail})`
    }
    return `The print job could not be started on "${deviceName}": ${detail}`
  }
  if (!detail || /invalid printer settings|default printer|no printer|printer.*not (?:found|available)/i.test(detail)) {
    return NO_DEFAULT_PRINTER_MESSAGE
  }
  if (/offline|unavailable|spool|driver/i.test(detail)) {
    return `The default printer is unavailable. Check that it is online and that the print service is running, then try again. (${detail})`
  }
  return `The print job could not be started on the default printer: ${detail}`
}

/**
 * Printer IPC for the main process: `workbook:list-printers` answers the print dialog's
 * printer list (preload: simpleCalc.listPrinters). Call once from registerIpc with the
 * same sender check the other handlers use.
 */
function registerPrinterHandlers(ipcMain, { assertTrustedSender, defaultPrinter } = {}) {
  ipcMain.handle('workbook:list-printers', async (event) => {
    if (typeof assertTrustedSender === 'function') assertTrustedSender(event)
    return listPrinters(event && event.sender, { defaultPrinter })
  })
}

module.exports = {
  MAX_PRINT_COPIES,
  NO_DEFAULT_PRINTER_MESSAGE,
  NO_PRINTERS_MESSAGE,
  directPrintOptions,
  ensurePrinterInstalled,
  listPrinters,
  printFailureMessage,
  printOptionsForDocument,
  registerPrinterHandlers,
  systemDefaultPrinter,
}
