'use strict'
const { execFile } = require('node:child_process')

const DEFAULT_PRINTER_TIMEOUT_MS = 3_000
// Bits of the CUPS printer-type option (cups/cups.h).
const CUPS_COLOR = 0x0008
const CUPS_DUPLEX = 0x0010
const CUPS_STATE_STOPPED = '5'

function printerCapabilityHints(options = {}) {
  // CUPS states both facts in one number and never mentions two-sided printing elsewhere.
  const type = Number.parseInt(options['printer-type'], 10)
  if (Number.isFinite(type)) return { supportsDuplex: (type & CUPS_DUPLEX) !== 0, supportsColor: (type & CUPS_COLOR) !== 0 }
  const flattened = Object.entries(options)
    .map(([key, value]) => `${key}=${String(value)}`)
    .join(' ')
    .toLowerCase()
  return {
    supportsDuplex: /duplex|two[-_ ]?sided|sides[-_]supported/.test(flattened),
    supportsColor: /(^|\W)colou?r/.test(flattened) || !/monochrome|black[-_ ]?and[-_ ]?white/.test(flattened),
  }
}

/** False for a printer that is paused or refuses jobs, as far as the system says. */
function printerIsReady(printer) {
  const options = printer?.options ?? {}
  return String(options['printer-state'] ?? '') !== CUPS_STATE_STOPPED && String(options['printer-is-accepting-jobs'] ?? '') !== 'false'
}

/**
 * The system's default printer: its name, '' when the system has none, or null when that
 * is unknown. Electron no longer reports it (PrinterInfo.isDefault), so CUPS is asked with
 * lpstat. Windows is left as unknown: a job without a printer name goes to its default.
 */
function defaultPrinterName({ platform = process.platform, run = execFile } = {}) {
  if (platform === 'win32') return Promise.resolve(null)
  return new Promise((resolve) => {
    // The C locale keeps the sentence in English.
    run('lpstat', ['-d'], { timeout: DEFAULT_PRINTER_TIMEOUT_MS, env: { ...process.env, LC_ALL: 'C', LANGUAGE: 'C' } }, (error, stdout) => {
      const text = String(stdout ?? '')
      const name = /system default destination:\s*(\S+)/i.exec(text)?.[1]
      if (name) resolve(name.split('/')[0])
      else resolve(!error && /no system default destination/i.test(text) ? '' : null)
    })
  })
}

/**
 * The printer to use when none was chosen: the system default, else the first one ready for
 * work, else the first. Null when only the system knows its default.
 */
function preferredPrinter(printers, defaultName) {
  if (defaultName === null || defaultName === undefined) return null
  return printers.find((printer) => defaultName && printer.name === defaultName) ?? printers.find(printerIsReady) ?? printers[0] ?? null
}

/** The printers for the print dialog; `preferred` marks the one to select, if known. */
function printerSummaries(printers, defaultName) {
  const preferred = preferredPrinter(printers, defaultName)
  return printers.map((printer) => ({
    name: printer.name,
    displayName: printer.displayName || printer.name,
    isDefault: Boolean(defaultName) && printer.name === defaultName,
    preferred: printer === preferred,
    ready: printerIsReady(printer),
    ...printerCapabilityHints(printer.options),
  }))
}

module.exports = { defaultPrinterName, preferredPrinter, printerCapabilityHints, printerIsReady, printerSummaries }
