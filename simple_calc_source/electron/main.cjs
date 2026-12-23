const workbookWorker = require('./workbook-worker.cjs')
// The bundled backend is one file, which is also what the workbook worker runs: nothing below
// is for that thread.
if (workbookWorker.isWorkbookWorker) return

const { app, BrowserWindow, dialog, ipcMain, nativeImage, session, shell } = require('electron')
const { registerClipboardHandlers } = require('./clipboard-bridge.cjs')
const { registerProtectionHandlers, passwordHashOf } = require('./protection.cjs')
const crypto = require('node:crypto')
const fs = require('node:fs/promises')
const os = require('node:os')
const path = require('node:path')
const { SUPPORTED_EXTENSIONS, delimitedDialectFor, supportedOrExtensionless } = require('./workbook-formats.cjs')
const { DEFAULT_PASSWORD } = require('./workbook-password.cjs')
const { importWorkbookPath, importWorkbookBytes, serializeWorkbook, encryptWorkbook, decryptWorkbook, verifyEncryptedWorkbook, createSpreadsheetPrintDocument } = workbookWorker
const { createSpreadsheetExport, exportFilter, normalizeExportFormat, exportLosses } = require('./spreadsheet-export.cjs')
const { ensurePrinterInstalled, printFailureMessage, printOptionsForDocument, registerPrinterHandlers } = require('./default-printer.cjs')
const { saveFilters, hasOriginalBytes, unchangedSourceBytes, assertSourceUnchanged, saveDocument } = require('./workbook-save.cjs')
const { officeEngineAvailable } = require('./office-converter.cjs')
const { registerSharedIo, bridgeArguments } = require('./simple-io/io-ipc.cjs')
const { stampFile, sweep } = require('./simple-io/io-core.cjs')
const { safeWriteFile } = require('./simple-io/safe-write.cjs')
const guard = require('./simple-io/document-guard.cjs')
const stores = require('./simple-io/stores.cjs')
const { recoveryStoresWithBase } = require('./recovery-base.cjs')
const { createDragTemp, sweepStale } = require('./drag-temp.cjs')
const officeEngine = require('./simple-io/office-engine.cjs')

const IO_MODULE = 'calc'

app.setName('simple_calc')

const MAX_OPEN_BYTES = 512 * 1024 * 1024
const documentsByWebContents = new Map()
const recordOf = (documentId) => {
  for (const store of documentsByWebContents.values()) if (store.has(documentId)) return store.get(documentId)
  return null
}
/** The password that keeps others out; Excel's built-in one does not. */
const secretPassword = (record) => (record && record.password && record.password !== DEFAULT_PASSWORD ? record.password : null)
const recoveryBases = recoveryStoresWithBase(stores, (documentId) => recordOf(documentId)?.mergeBase || null, {
  passwordOf: (documentId) => secretPassword(recordOf(documentId)),
})
/** The protected file each window is asking the password of: { token, name, open(password) }. */
const pendingUnlocks = new Map()
const dragTemp = createDragTemp()
/** The PDF each window can drag out: { token, name, bytes }. It becomes a file only when a drag leaves the window. */
const preparedDrags = new Map()
let dragIcon = null
let isQuitting = false

function callingWindow(event) {
  const browserWindow = BrowserWindow.fromWebContents(event.sender)
  return browserWindow && !browserWindow.isDestroyed() ? browserWindow : null
}

function assertTrustedSender(event) {
  const frame = event.senderFrame
  if (!frame || frame !== event.sender.mainFrame) throw new Error('Untrusted request.')
  const url = new URL(frame.url)
  if (process.env.VITE_DEV_SERVER_URL) {
    const allowed = new URL(process.env.VITE_DEV_SERVER_URL)
    if (url.origin !== allowed.origin) throw new Error('Untrusted request origin.')
  } else if (url.protocol !== 'file:') {
    throw new Error('Untrusted request origin.')
  }
}

function extensionOf(filePath) {
  return path.extname(String(filePath || '')).toLowerCase()
}

function assertSupportedPath(filePath) {
  if (typeof filePath !== 'string' || !filePath.trim()) throw new Error('A workbook path is required.')
  // Files without an extension are opened by content (CSV exports often have none).
  if (!supportedOrExtensionless(filePath)) throw new Error('This spreadsheet format is not supported.')
  return path.resolve(filePath)
}

function workbookFilters() {
  return [
    { name: 'Spreadsheet files', extensions: ['xlsx', 'xlsm', 'xlsb', 'xls', 'xltx', 'xltm', 'xlt', 'xlam', 'xla', 'xml', 'ods', 'fods', 'numbers', 'csv', 'tsv', 'tab', 'txt', 'slk', 'sylk', 'dif', 'dbf', 'prn', 'wk1', 'wk2', 'wk3', 'wk4', 'wks', 'wq1', 'wq2', 'wb1', 'wb2', 'wb3', '123', 'qpw', 'html', 'htm'] },
    { name: 'Modern Excel workbooks', extensions: ['xlsx', 'xlsm', 'xlsb'] },
    { name: 'OpenDocument spreadsheets', extensions: ['ods', 'fods'] },
    { name: 'Delimited text', extensions: ['csv', 'tsv', 'txt'] },
    { name: 'All files', extensions: ['*'] },
  ]
}

function safeSuggestedName(value, format = 'xlsx') {
  const base = path.basename(String(value || 'Untitled'), path.extname(String(value || '')))
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim() || 'Untitled'
  return `${base}.${format}`
}

function documentStore(event) {
  const id = event.sender.id
  let store = documentsByWebContents.get(id)
  if (!store) {
    store = new Map()
    documentsByWebContents.set(id, store)
  }
  return store
}

/**
 * A window shows one document at a time. When it opens or creates another one, the source
 * bytes held by the previous records (merge base, dropped-file bytes) are released so memory
 * does not grow with every file opened; the records themselves stay valid.
 */
function releaseReplacedDocuments(event) {
  for (const [documentId, record] of documentStore(event)) {
    if (record.saving) continue
    guard.forgetDocument(documentId)
    record.mergeBase = null
    if (record.sourceSnapshot && Buffer.isBuffer(record.sourceSnapshot.bytes) && record.path) delete record.sourceSnapshot.bytes
  }
}

/**
 * Register an opened document. `mergeBase` is the OOXML package the model was imported from;
 * it stays the base of every XLSX save of this document (see workbook-save.cjs), so imported
 * charts, pictures and worksheets are always copied from their own original parts.
 */
function rememberDocument(event, payload, sourcePath = null, sourceSnapshot = null, extras = {}) {
  const documentId = crypto.randomUUID()
  const metadata = payload.workbook && payload.workbook.metadata
  releaseReplacedDocuments(event)
  documentStore(event).set(documentId, {
    path: sourcePath,
    sourceFormat: payload.sourceFormat,
    originalName: payload.name,
    sourceSnapshot,
    mergeBase: Buffer.isBuffer(extras.mergeBase) ? extras.mergeBase : null,
    // In memory only. The first protects the workbook, the second opens its original bytes.
    password: extras.password || null,
    sourcePassword: extras.password || null,
    dialect: metadata && metadata.dialect && typeof metadata.dialect === 'object' ? metadata.dialect : null,
  })
  // Recovery copies name the file they belong to through the shared registry.
  guard.registerDocument({ webContents: event.sender, docId: documentId, path: sourcePath, name: payload.name, format: payload.sourceFormat })
  return { ...payload, documentId, path: sourcePath }
}

/**
 * Opens a workbook, or answers { passwordRequired, token, name } when the page has to ask for its
 * password first and send it with workbook:unlock. The errors of IPC calls carry no codes.
 */
async function openOrAsk(event, name, open, password) {
  const id = event.sender.id
  pendingUnlocks.delete(id)
  try {
    return await open(password)
  } catch (error) {
    if (!error || !['PASSWORD_REQUIRED', 'WRONG_PASSWORD'].includes(error.code)) throw error
    const token = crypto.randomUUID()
    pendingUnlocks.set(id, { token, name, open })
    return { passwordRequired: true, token, name, wrongPassword: error.code === 'WRONG_PASSWORD' }
  }
}

function openWorkbookPath(event, requestedPath) {
  return openOrAsk(event, path.basename(String(requestedPath || '')), (password) => readWorkbookPath(event, requestedPath, password))
}

async function readWorkbookPath(event, requestedPath, password) {
  const filePath = assertSupportedPath(requestedPath)
  const info = await fs.stat(filePath)
  if (!info.isFile()) throw new Error('The selected item is not a file.')
  if (info.size > MAX_OPEN_BYTES) throw new Error('This workbook is larger than the 512 MB safety limit.')
  const imported = await importWorkbookPath(filePath, { password })
  return rememberDocument(event, imported.payload, filePath, {
    path: filePath,
    size: imported.stat.size,
    modified: imported.stat.mtimeMs,
  }, { mergeBase: imported.mergeBase, password: imported.password })
}

// Every user-visible write goes through the shared verified write: temp file in the
// same folder, flush, read-back check, then replace with retries while another
// program (Excel, a backup tool, an antivirus scan) holds the file.
async function atomicWrite(targetPath, data, options = {}) {
  const bytes = data && data.data && !Buffer.isBuffer(data) ? data.data : data
  await safeWriteFile(targetPath, bytes, options)
}

// Print pages are served from memory: their content is never written to the disk.
const PRINT_PARTITION = 'simple-calc-print'
const PRINT_ORIGIN = 'https://print.simple-calc.invalid/'
const printPages = new Map()
let printSession = null

async function loadPrintPage(printWindow, html) {
  if (!printSession) {
    printSession = session.fromPartition(PRINT_PARTITION)
    // Spreadsheets can be closed and started again within one run of the suite.
    if (printSession.protocol.isProtocolHandled('https')) printSession.protocol.unhandle('https')
    printSession.protocol.handle('https', (request) => {
      const page = printPages.get(request.url)
      return new Response(page || '', { status: page ? 200 : 404, headers: { 'content-type': 'text/html; charset=utf-8', 'cache-control': 'no-store' } })
    })
  }
  const url = `${PRINT_ORIGIN}${crypto.randomUUID()}`
  printPages.set(url, html)
  try {
    await printWindow.loadURL(url)
  } finally {
    printPages.delete(url)
  }
}

async function renderPrintDocumentToPdf(printDocument) {
  let generatorWindow = null
  try {
    generatorWindow = new BrowserWindow({
      show: false,
      backgroundColor: '#ffffff',
      webPreferences: { nodeIntegration: false, contextIsolation: true, sandbox: true, devTools: false, partition: PRINT_PARTITION },
    })
    generatorWindow.removeMenu()
    await loadPrintPage(generatorWindow, printDocument.html)
    return await generatorWindow.webContents.printToPDF({
      printBackground: true,
      landscape: printDocument.options.orientation === 'landscape',
      preferCSSPageSize: true,
      generateTaggedPDF: true,
      generateDocumentOutline: true,
    })
  } finally {
    if (generatorWindow && !generatorWindow.isDestroyed()) generatorWindow.destroy()
  }
}

/** Linux does not start a drag without a picture. */
function dragPicture() {
  for (const folder of dragIcon ? [] : ['dist', 'public']) {
    const image = nativeImage.createFromPath(path.join(__dirname, '..', folder, 'brand-icon.png'))
    if (!image.isEmpty()) { dragIcon = image.resize({ width: 48 }); break }
  }
  if (!dragIcon) throw new Error('The drag image is missing, so the workbook cannot be dragged out.')
  return dragIcon
}

function printPreviewResult(printDocument) {
  return {
    html: printDocument.html,
    title: printDocument.title,
    sheets: printDocument.sheetCount,
    cells: printDocument.printedCells,
    pages: printDocument.pageCount,
    pageBreaks: printDocument.pageBreaks,
    minimumScale: printDocument.minimumScale,
    oversizedDimensions: printDocument.oversizedDimensions,
    paper: printDocument.paper,
    options: printDocument.options,
    warnings: printDocument.warnings || [],
  }
}

async function printSpreadsheet(input, owner) {
  const printDocument = await createSpreadsheetPrintDocument(input)
  if (printDocument.mixedPaperSizes) throw new Error('This workbook uses different paper sizes. Print each sheet separately so the printer keeps its saved page layout.')
  let printWindow = null
  try {
    printWindow = new BrowserWindow({
      ...(owner && !owner.isDestroyed() ? { parent: owner } : {}),
      show: false,
      title: `Printing — ${printDocument.title}`,
      backgroundColor: '#ffffff',
      webPreferences: { nodeIntegration: false, contextIsolation: true, sandbox: true, devTools: false, partition: PRINT_PARTITION },
    })
    printWindow.removeMenu()
    await loadPrintPage(printWindow, printDocument.html)
    // The printer, copies and collation chosen in the print dialog (printDocument.printJob);
    // without a choice the job goes to the default printer, or to one that is available.
    printDocument.printJob = await ensurePrinterInstalled(printWindow.webContents, printDocument.printJob)
    const outcome = await new Promise((resolve, reject) => {
      printWindow.webContents.print(printOptionsForDocument(printDocument), (success, failureReason) => {
        if (success) {
          resolve({ printed: true, canceled: false })
          return
        }
        reject(new Error(printFailureMessage(failureReason, printDocument.printJob)))
      })
    })
    return {
      ...outcome,
      sheets: printDocument.sheetCount,
      cells: printDocument.printedCells,
      pages: printDocument.pageCount,
      printer: (printDocument.printJob && printDocument.printJob.deviceName) || '',
    }
  } finally {
    if (printWindow && !printWindow.isDestroyed()) printWindow.destroy()
  }
}

/** Earlier versions printed through files in the temp folder; a crash could leave one there. */
async function cleanupStalePrintDirectories() {
  let entries = []
  try { entries = await fs.readdir(os.tmpdir(), { withFileTypes: true }) } catch { return }
  const cutoff = Date.now() - 24 * 60 * 60 * 1_000
  await Promise.all(entries
    .filter((entry) => entry.isDirectory() && /^simple-calc-(?:print|export)-/.test(entry.name))
    .map(async (entry) => {
      const target = path.join(os.tmpdir(), entry.name)
      try {
        const stat = await fs.stat(target)
        if (stat.mtimeMs < cutoff) await fs.rm(target, { recursive: true, force: true })
      } catch {}
    }))
}

function createWindow(openPath = null) {
  const browserWindow = new BrowserWindow({
    icon: path.join(__dirname, '..', 'build', 'icon.ico'),
    width: 1440,
    height: 900,
    minWidth: 900,
    minHeight: 620,
    show: false,
    frame: false,
    backgroundColor: '#ffffff',
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      devTools: !app.isPackaged,
      additionalArguments: bridgeArguments(IO_MODULE),
    },
  })
  // Save / Don't Save / Cancel on every close path, never closing during a save,
  // and crash/hang/sign-out handling.
  guard.installWindowGuard(browserWindow)

  browserWindow.removeMenu()
  browserWindow.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
  browserWindow.webContents.on('will-navigate', (event, targetUrl) => {
    const current = new URL(browserWindow.webContents.getURL())
    const target = new URL(targetUrl)
    if (target.origin !== current.origin || target.protocol !== current.protocol) event.preventDefault()
  })
  if (process.env.VITE_DEV_SERVER_URL) browserWindow.loadURL(process.env.VITE_DEV_SERVER_URL)
  else browserWindow.loadFile(path.join(__dirname, '..', 'dist', 'index.html'))

  // A reloaded page starts over: what the page before it had not saved is offered to it.
  browserWindow.webContents.on('did-navigate', () => {
    const left = guard.documentsForWindow(browserWindow).map((doc) => doc.docId)
    if (!left.length) return
    left.forEach((documentId) => guard.forgetDocument(documentId))
    documentsByWebContents.delete(browserWindow.webContents.id)
    pendingUnlocks.delete(browserWindow.webContents.id)
    preparedDrags.delete(browserWindow.webContents.id)
    void stores.recoveryStore().markOrphaned(left)
  })
  browserWindow.once('ready-to-show', () => browserWindow.show())
  browserWindow.webContents.once('did-finish-load', () => {
    if (openPath) browserWindow.webContents.send('file:open-external', openPath)
  })
  browserWindow.on('maximize', () => browserWindow.webContents.send('window:maximized', true))
  browserWindow.on('unmaximize', () => browserWindow.webContents.send('window:maximized', false))
  const contentsId = browserWindow.webContents.id
  browserWindow.webContents.on('destroyed', () => { for (const map of [documentsByWebContents, pendingUnlocks, preparedDrags]) map.delete(contentsId) })
  return browserWindow
}

function supportedPaths(argv) {
  return [...new Set(argv.filter((argument) => typeof argument === 'string' && SUPPORTED_EXTENSIONS.has(extensionOf(argument))))]
}

function registerIpc() {
  // Rich clipboard (HTML plus Excel's XML Spreadsheet flavour, which carries formulas).
  registerClipboardHandlers(ipcMain, { assertTrustedSender })
  registerProtectionHandlers(ipcMain, { assertTrustedSender, hash: workbookWorker.hashProtection, verify: workbookWorker.verifyProtection })
  // The print dialog's printer list (workbook:list-printers).
  registerPrinterHandlers(ipcMain, { assertTrustedSender })
  ipcMain.handle('workbook:create', (event) => {
    assertTrustedSender(event)
    const documentId = crypto.randomUUID()
    releaseReplacedDocuments(event)
    documentStore(event).set(documentId, { path: null, sourceFormat: 'xlsx', originalName: 'Untitled.xlsx' })
    return { documentId }
  })

  ipcMain.handle('workbook:new-window', async (event, requestedPath = null) => {
    assertTrustedSender(event)
    let selectedPath = requestedPath
    // A path sent by the page comes from a link in a workbook: network shares are never opened
    // that way (reading one connects to another machine and can send it the Windows sign-in).
    if (typeof selectedPath === 'string' && /^[\\/]{2}/.test(selectedPath.trim()) && !/^[\\/]{2}[?.][\\/][a-z]:[\\/]/i.test(selectedPath.trim())) {
      throw new Error('Links to network locations are not opened. Use File > Open to open that file.')
    }
    if (!selectedPath) {
      const result = await dialog.showOpenDialog(callingWindow(event), {
        title: 'Open a spreadsheet', properties: ['openFile'], filters: workbookFilters(),
      })
      if (result.canceled || !result.filePaths[0]) return false
      selectedPath = result.filePaths[0]
    }
    createWindow(assertSupportedPath(selectedPath))
    return true
  })

  ipcMain.handle('workbook:open-dialog', async (event) => {
    assertTrustedSender(event)
    const result = await dialog.showOpenDialog(callingWindow(event), {
      title: 'Open a spreadsheet', properties: ['openFile'], filters: workbookFilters(),
    })
    if (result.canceled || !result.filePaths[0]) return null
    return openWorkbookPath(event, result.filePaths[0])
  })

  ipcMain.handle('workbook:open-path', async (event, requestedPath) => {
    assertTrustedSender(event)
    return openWorkbookPath(event, requestedPath)
  })

  ipcMain.handle('workbook:unlock', async (event, input) => {
    assertTrustedSender(event)
    const pending = pendingUnlocks.get(event.sender.id)
    if (!pending || !input || pending.token !== input.token || typeof input.password !== 'string') throw new Error('Open the workbook again to enter its password.')
    return openOrAsk(event, pending.name, pending.open, input.password || undefined)
  })

  // The user did not enter the password: the file's bytes are not kept.
  ipcMain.handle('workbook:cancel-unlock', (event) => {
    assertTrustedSender(event)
    pendingUnlocks.delete(event.sender.id)
  })

  ipcMain.handle('workbook:unlock-recovery', async (event, input) => {
    assertTrustedSender(event)
    if (!input || typeof input.id !== 'string') throw new Error('Invalid recovery request.')
    return recoveryBases.unlock(input.id, typeof input.password === 'string' ? input.password : null)
  })

  // Which of these file names (dropped on the window) can be opened.
  ipcMain.handle('workbook:supported', (event, names) => {
    assertTrustedSender(event)
    return (Array.isArray(names) ? names : []).map((name) => typeof name === 'string' && Boolean(name) && supportedOrExtensionless(name))
  })

  ipcMain.handle('workbook:open-bytes', async (event, input) => {
    assertTrustedSender(event)
    if (!input || typeof input.name !== 'string' || !input.data) throw new Error('Invalid dropped workbook.')
    const bytes = Buffer.from(input.data)
    if (bytes.byteLength > MAX_OPEN_BYTES) throw new Error('This workbook is larger than the 512 MB safety limit.')
    if (!supportedOrExtensionless(input.name)) throw new Error('This spreadsheet format is not supported.')
    return openOrAsk(event, path.basename(input.name), async (password) => {
      const imported = await importWorkbookBytes(input.name, bytes, { password })
      // The dropped bytes are the original (for an unchanged copy). The merge base is not
      // always the same thing: for an .ods read through the office engine it is a converted
      // XLSX, which must never be written out under the .ods name.
      return rememberDocument(event, imported.payload, null, { bytes, size: bytes.length }, { mergeBase: imported.mergeBase, password: imported.password })
    })
  })

  // A recovery copy the page rebuilt and took over (io:recovery-adopt): attach it to this
  // window, so it saves over its own file (unless that file changed since) or as a new one.
  ipcMain.handle('workbook:restore', async (event, input) => {
    assertTrustedSender(event)
    if (!input || typeof input.documentId !== 'string' || typeof input.name !== 'string') throw new Error('Invalid recovery request.')
    const doc = guard.getDocument(input.documentId)
    if (doc && doc.webContentsId !== event.sender.id) throw new Error('This workbook is open in another window.')
    let filePath = doc && doc.path && doc.stamp ? doc.path : null
    let modified = null
    if (filePath) {
      const now = await stampFile(filePath).catch(() => null)
      // Same content under a new date (a copied or restored folder) is still the same file.
      // Other content never counts as unchanged, also when its size and date are the same.
      if (now) modified = now.sha256 === doc.stamp.sha256 ? now.mtimeMs : null
      else {
        filePath = null
        guard.bindDocument(input.documentId, { path: null, name: input.name })
      }
    }
    const mergeBase = recoveryBases.takeBase(input.documentId)
    const packageLost = recoveryBases.lostBase(input.documentId)
    const password = recoveryBases.passwordFor(input.documentId)
    releaseReplacedDocuments(event)
    documentStore(event).set(input.documentId, {
      path: filePath,
      sourceFormat: String(input.sourceFormat || 'xlsx'),
      originalName: input.name,
      sourceSnapshot: filePath ? { path: filePath, size: doc.stamp.size, modified } : null,
      mergeBase,
      password,
      sourcePassword: filePath ? password : null,
      dialect: input.dialect && typeof input.dialect === 'object' ? input.dialect : null,
    })
    return { documentId: input.documentId, path: filePath, passwordProtected: Boolean(password), ...(packageLost ? { packageLost } : {}) }
  })

  // What this machine can write: without the local document engine, XLS/ODS saves of edited
  // files go to an .xlsx next to the original, and XLS/ODS exports use the basic writers.
  ipcMain.handle('workbook:capabilities', async (event) => {
    assertTrustedSender(event)
    return { officeEngine: await officeEngineAvailable() }
  })

  // Features a basic XLS/ODS export would lose (empty when nothing is lost or the engine is present).
  ipcMain.handle('workbook:export-check', async (event, input) => {
    assertTrustedSender(event)
    if (!input || !input.workbook) throw new Error('Invalid export request.')
    const format = normalizeExportFormat(input.format)
    const officeEngine = await officeEngineAvailable()
    return { format, officeEngine, losses: exportLosses(input.workbook, format, { officeEngine }), confirmationRequired: format === 'xls' && !officeEngine }
  })

  ipcMain.handle('workbook:save', async (event, input) => {
    assertTrustedSender(event)
    if (!input || typeof input.documentId !== 'string' || !input.workbook) throw new Error('Invalid save request.')
    const store = documentStore(event)
    const record = store.get(input.documentId)
    if (!record) throw new Error('This workbook is no longer attached to this window.')

    if (record.saving) throw new Error('This workbook is already saving. Please wait for it to finish.')
    record.saving = true
    const previousPassword = secretPassword(record)
    try {
      const officeEngine = await officeEngineAvailable()
      const saved = await saveDocument(record, input, {
        officeEngine,
        serialize: serializeWorkbook,
        writeFile: atomicWrite,
        encrypt: encryptWorkbook,
        decrypt: decryptWorkbook,
        verifyEncrypted: verifyEncryptedWorkbook,
        verifyProtection: workbookWorker.verifyProtection,
        dialectFor: delimitedDialectFor,
        backupDirectory: path.join(app.getPath('userData'), 'workbook-backups'),
        chooseSavePath: async ({ format, suggestedName, directory, saveAs }) => {
          const result = await dialog.showSaveDialog(callingWindow(event), {
            title: saveAs ? 'Save spreadsheet as' : 'Save spreadsheet',
            defaultPath: directory ? path.join(directory, safeSuggestedName(suggestedName, format)) : safeSuggestedName(suggestedName, format),
            // An XLS or ODS copy cannot have a password, so none is offered for a protected workbook.
            filters: saveFilters(format, { officeEngine: officeEngine && !(input.password === undefined ? secretPassword(record) : input.password) }),
          })
          return result.canceled || !result.filePath ? null : result.filePath
        },
      })
      if (!saved || saved.unprotectedCopy || saved.modifyPasswordRequired) return saved
      guard.bindDocument(input.documentId, { path: saved.path, name: saved.name, format: saved.format })
      const password = secretPassword(record)
      if (password !== previousPassword) {
        // Copies made before still have the old protection, or none.
        recoveryBases.forget(input.documentId)
        await stores.recoveryStore().discard(input.documentId).catch(() => {})
      }
      return { ...saved, passwordProtected: Boolean(password) }
    } finally {
      record.saving = false
    }
  })

  ipcMain.handle('workbook:export', async (event, input) => {
    assertTrustedSender(event)
    if (!input || typeof input.documentId !== 'string' || !input.workbook) throw new Error('Invalid export request.')
    const record = documentStore(event).get(input.documentId)
    if (!record) throw new Error('This workbook is no longer attached to this window.')
    const requestedFormat = normalizeExportFormat(input.format)
    const officeEngine = ['xls', 'ods'].includes(requestedFormat) ? await officeEngineAvailable() : true
    const acceptLoss = input.acceptLoss === true || input.valuesOnly === true
    // Ask before the file name is chosen: a values-only XLS needs the user's consent.
    if (requestedFormat === 'xls' && !officeEngine && !acceptLoss) {
      const losses = exportLosses(input.workbook, 'xls', { officeEngine })
      throw new Error(`Excel 97-2003 export without the document engine keeps values only${losses.length ? ` and would lose: ${losses.join('; ')}` : ''}. Export as XLSX to keep everything.`)
    }
    const result = await dialog.showSaveDialog(callingWindow(event), {
      title: `Export spreadsheet as ${requestedFormat.toUpperCase()}`,
      defaultPath: record.path ? path.join(path.dirname(record.path), safeSuggestedName(input.suggestedName || record.originalName, requestedFormat)) : safeSuggestedName(input.suggestedName || record.originalName, requestedFormat),
      filters: exportFilter(requestedFormat),
    })
    if (result.canceled || !result.filePath) return null
    const targetPath = path.resolve(result.filePath.toLowerCase().endsWith(`.${requestedFormat}`)
      ? result.filePath
      : `${result.filePath}.${requestedFormat}`)
    const overwritesSource = Boolean(record.path) && targetPath.toLowerCase() === path.resolve(record.path).toLowerCase()
    // Exporting over the document's own file must not discard changes made outside Simple
    // (a file that no longer exists has nothing to lose).
    if (overwritesSource && !record.modifyUnlocked && passwordHashOf(input.workbook.metadata?.fileSharing)) throw new Error('This file has a password to modify. Choose another name for the export, or use Save.')
    if (overwritesSource) await assertSourceUnchanged(record).catch((error) => { if (error && error.code !== 'ENOENT') throw error })
    // An unedited XLSX is exported as the current file; otherwise the model is written over the
    // package it was imported from (never over a file a previous save produced).
    const unchangedBytes = requestedFormat === 'xlsx' && record.sourceFormat === 'xlsx' && input.sourceUnmodified === true && hasOriginalBytes(record) && (record.password || null) === (record.sourcePassword || null)
      ? await unchangedSourceBytes(record).catch(() => null)
      : null
    const notes = []
    const generated = unchangedBytes
      ? { format: requestedFormat, printDocument: null, bytes: unchangedBytes }
      : await createSpreadsheetExport(input, requestedFormat, {
          baseBytes: requestedFormat === 'xlsx' ? record.mergeBase : null,
          sourceFormat: record.sourceFormat,
          officeEngine,
          acceptLoss,
          warnings: notes,
        }, workbookWorker)
    let bytes = requestedFormat === 'pdf' ? await renderPrintDocumentToPdf(generated.printDocument) : generated.bytes
    if (!bytes) throw new Error(`Could not create the ${requestedFormat.toUpperCase()} export.`)
    // Of the export formats only XLSX can have the workbook's password.
    let validate
    if (requestedFormat === 'xlsx' && record.password && !unchangedBytes) {
      const encrypted = await encryptWorkbook(bytes, record.password)
      bytes = encrypted.bytes
      validate = (written) => verifyEncryptedWorkbook(written, record.password, encrypted.sha256)
    }
    await atomicWrite(targetPath, bytes, validate ? { validate } : {})
    if (overwritesSource) {
      record.sourcePassword = requestedFormat === 'xlsx' ? record.password : null
      // The document's own file was replaced: refresh the snapshot so the next save does not
      // report a change made outside Simple.
      const info = await fs.stat(targetPath)
      record.sourceSnapshot = { path: record.path, size: info.size, modified: info.mtimeMs }
    }
    return {
      path: targetPath,
      name: path.basename(targetPath),
      format: requestedFormat,
      sheets: generated.printDocument?.sheetCount,
      cells: generated.printDocument?.printedCells,
      ...(secretPassword(record) && requestedFormat !== 'xlsx' ? { unprotected: true } : {}),
      ...(notes.length ? { notes: [...new Set(notes)] } : {}),
    }
  })

  ipcMain.handle('workbook:print-preview', async (event, input) => {
    assertTrustedSender(event)
    if (!input || typeof input.documentId !== 'string' || !input.workbook) throw new Error('Invalid print request.')
    if (!documentStore(event).has(input.documentId)) throw new Error('This workbook is no longer attached to this window.')
    return printPreviewResult(await createSpreadsheetPrintDocument(input))
  })

  ipcMain.handle('workbook:print', async (event, input) => {
    assertTrustedSender(event)
    if (!input || typeof input.documentId !== 'string' || !input.workbook) throw new Error('Invalid print request.')
    if (!documentStore(event).has(input.documentId)) throw new Error('This workbook is no longer attached to this window.')
    return printSpreadsheet(input, callingWindow(event))
  })

  // The workbook as a PDF, for dragging its name out of the window.
  ipcMain.handle('workbook:prepare-drag', async (event, input) => {
    assertTrustedSender(event)
    if (!input || typeof input.documentId !== 'string' || !input.workbook) throw new Error('Invalid print request.')
    const record = documentStore(event).get(input.documentId)
    if (!record) throw new Error('This workbook is no longer attached to this window.')
    const bytes = await renderPrintDocumentToPdf(await createSpreadsheetPrintDocument(input))
    const token = crypto.randomUUID()
    if (!event.sender.isDestroyed()) preparedDrags.set(event.sender.id, { token, name: safeSuggestedName(record.originalName, 'pdf'), bytes })
    return token
  })

  // Answers when the drag is over; until then the system has this process.
  ipcMain.handle('workbook:start-drag', (event, token) => {
    assertTrustedSender(event)
    const prepared = preparedDrags.get(event.sender.id)
    if (!prepared || prepared.token !== token) throw new Error('The PDF is not ready to be dragged. Try again.')
    event.sender.startDrag({ file: dragTemp.write(prepared.name, prepared.bytes), icon: dragPicture() })
  })

  ipcMain.handle('shell:show-item', (event, filePath) => {
    assertTrustedSender(event)
    if (typeof filePath !== 'string') throw new Error('Invalid path.')
    shell.showItemInFolder(path.resolve(filePath))
  })
  ipcMain.handle('shell:open-external', async (event, target) => {
    assertTrustedSender(event)
    if (typeof target !== 'string' || !target.trim() || target.length > 8_192) throw new Error('This link is empty or too long to open.')
    // Places in the workbook ("#Sheet2!A1") are followed by the window itself; anything that is
    // not a web or email address is refused with a message instead of a URL TypeError.
    if (target.trim().startsWith('#')) throw new Error('This link points to a place in the workbook, not a web page.')
    let url
    try {
      url = new URL(target.trim())
    } catch {
      throw new Error(`This link isn’t a valid web address: ${target.trim().slice(0, 200)}`)
    }
    if (!['http:', 'https:', 'mailto:'].includes(url.protocol)) throw new Error('Only web and email links can be opened.')
    await shell.openExternal(url.toString())
  })
  ipcMain.handle('app:get-version', (event) => { assertTrustedSender(event); return app.getVersion() })
  ipcMain.on('window:minimize', (event) => { assertTrustedSender(event); callingWindow(event)?.minimize() })
  ipcMain.on('window:toggle-maximize', (event) => {
    assertTrustedSender(event)
    const browserWindow = callingWindow(event)
    if (!browserWindow) return
    if (browserWindow.isMaximized()) browserWindow.unmaximize()
    else browserWindow.maximize()
  })
  ipcMain.on('window:confirm-close', (event) => {
    assertTrustedSender(event)
    const browserWindow = callingWindow(event)
    if (!browserWindow) return
    // The window guard asks the page again; after Save or Discard it reports no changes.
    browserWindow.close()
  })
}

const gotLock = app.requestSingleInstanceLock()
if (!gotLock) app.quit()
else {
  app.on('second-instance', (_event, argv) => {
    const incoming = supportedPaths(argv)
    if (incoming.length) {
      incoming.forEach((filePath) => createWindow(filePath))
      return
    }
    // The start screen's New asks for a new empty window, not for the one already open.
    if (argv.includes('--simple-new')) { createWindow(); return }
    const browserWindow = BrowserWindow.getFocusedWindow() || BrowserWindow.getAllWindows()[0]
    if (browserWindow) {
      if (browserWindow.isMinimized()) browserWindow.restore()
      browserWindow.focus()
    }
  })

  app.whenReady().then(async () => {
    await cleanupStalePrintDirectories()
    void sweepStale()
    registerIpc()
    registerSharedIo({
      ipcMain,
      module: IO_MODULE,
      guard,
      stores: recoveryBases.stores,
      officeEngine,
      openInWindow: (filePath) => { createWindow(filePath); return true },
    })
    // Finish or undo any save a crash interrupted before workbooks open.
    await sweep().catch((error) => console.error('[simple-io] sweep failed', error))
    const incoming = supportedPaths(process.argv)
    if (incoming.length) incoming.forEach((filePath) => createWindow(filePath))
    else createWindow()
    app.on('activate', () => { if (BrowserWindow.getAllWindows().length === 0) createWindow() })
  })
}

app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit() })
app.on('before-quit', () => { isQuitting = true })
app.on('will-quit', () => dragTemp.removeAll())
