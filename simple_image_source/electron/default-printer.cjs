'use strict'

const { execFile } = require('node:child_process')

const NO_PRINTERS_MESSAGE = 'No printers are installed. Add a printer in the system settings and try again.'
const NO_DEFAULT_PRINTER_MESSAGE = 'No default printer is set. Choose a printer in the print window and try again.'

function run(command, args) {
  return new Promise((resolve) => {
    execFile(command, args, { timeout: 2000, windowsHide: true, env: { ...process.env, LC_ALL: 'C' } }, (error, stdout) => resolve(error ? '' : String(stdout)))
  })
}

/** The system's default printer, or '' when none is set or it can't be told. Electron no longer reports it. */
async function systemDefaultPrinter({ platform = process.platform, execute = run } = {}) {
  if (platform === 'win32') {
    const output = await execute('reg', ['query', 'HKCU\\Software\\Microsoft\\Windows NT\\CurrentVersion\\Windows', '/v', 'Device'])
    return (/REG_SZ\s+(.+?),[^,]*,[^,]*\s*$/m.exec(output)?.[1] || '').trim()
  }
  return (/^system default destination:\s*(\S+)/m.exec(await execute('lpstat', ['-d']))?.[1] || '')
}

/** A stopped queue, or one that refuses jobs, would swallow the print without an error. */
function isReady(printer) {
  const options = printer.options || {}
  return String(options['printer-is-accepting-jobs']) !== 'false' && String(options['printer-state']) !== '5'
}

/** CUPS queue names spell spaces as underscores and add "@host" to shared printers. */
function printerLabel(printer) {
  const name = String(printer.displayName || printer.name)
  return name.replace(/_+/g, ' ').replace('@', ' on ').trim() || printer.name
}

function namedPrinters(printers) {
  return Array.isArray(printers) ? printers.filter((printer) => printer && typeof printer.name === 'string' && printer.name) : []
}

/**
 * What the print window offers: every printer, and the one to start with (the system default, else the last one
 * used, else any that takes jobs).
 */
function printerChoices(printers, defaultName = '', lastUsed = '') {
  const choices = namedPrinters(printers).map((printer) => ({
    name: printer.name,
    label: printerLabel(printer),
    ready: isReady(printer),
    isDefault: printer.name === defaultName,
  }))
  const ready = (name) => choices.find((choice) => choice.name === name && choice.ready)
  const selected = ready(defaultName) || ready(lastUsed) || choices.find((choice) => choice.ready) || choices.find((choice) => choice.isDefault) || choices[0]
  return { printers: choices, selected: selected?.name || '' }
}

/** The queue a job goes to, checked again right before it is sent; '' leaves the choice to the system default. */
async function resolvePrinter(webContents, requested = '', findDefault = systemDefaultPrinter) {
  let printers
  try {
    printers = namedPrinters(await webContents.getPrintersAsync())
  } catch {
    // Listing can fail on its own while Chromium can still queue the document.
    return String(requested || '')
  }
  if (!printers.length) throw new Error(NO_PRINTERS_MESSAGE)
  if (requested) {
    if (!printers.some((printer) => printer.name === requested)) throw new Error('The chosen printer is no longer available. Choose another printer and try again.')
    return String(requested)
  }
  const { selected } = printerChoices(printers, await findDefault())
  return selected
}

function directPrintOptions(options = {}, deviceName = '') {
  const result = { ...options, silent: true }
  // An empty name would be read as a printer without a name; leaving it out means the system default.
  if (deviceName) result.deviceName = String(deviceName)
  else delete result.deviceName
  return result
}

function printFailureMessage(reason, printer = '') {
  const detail = String(reason || '').trim()
  const target = printer ? `"${printer}"` : 'the default printer'
  if (!printer && (!detail || /invalid printer settings|default printer|no printer|printer.*not (?:found|available)/i.test(detail))) {
    return NO_DEFAULT_PRINTER_MESSAGE
  }
  if (!detail || /offline|unavailable|spool|driver/i.test(detail)) {
    return `The print job could not be sent to ${target}. Check that the printer is on and connected, then try again.${detail ? ` (${detail})` : ''}`
  }
  return `The print job could not be started on ${target}: ${detail}`
}

function submitPrintJob(webContents, options, { timeoutMs = 120_000 } = {}) {
  return new Promise((resolve, reject) => {
    let settled = false
    let timer
    const finish = (error) => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      webContents?.removeListener?.('destroyed', onClosed)
      webContents?.removeListener?.('render-process-gone', onClosed)
      if (error) reject(error)
      else resolve(true)
    }
    const onClosed = () => finish(new Error('The print renderer stopped before the system confirmed the job. Check the print queue before trying again.'))
    if (!webContents || webContents.isDestroyed?.()) { onClosed(); return }
    webContents.once?.('destroyed', onClosed)
    webContents.once?.('render-process-gone', onClosed)
    timer = setTimeout(() => finish(new Error('The system did not confirm the print job within two minutes. Check the print queue before trying again to avoid a duplicate copy.')), Math.max(1, timeoutMs))
    try {
      webContents.print(options, (success, reason) => finish(success ? null : new Error(printFailureMessage(reason, options?.deviceName))))
    } catch (error) { finish(error) }
  })
}

module.exports = {
  NO_DEFAULT_PRINTER_MESSAGE,
  NO_PRINTERS_MESSAGE,
  directPrintOptions,
  printFailureMessage,
  printerChoices,
  resolvePrinter,
  submitPrintJob,
  systemDefaultPrinter,
}
