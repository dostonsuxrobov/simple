const { app, BrowserWindow, clipboard, dialog, ipcMain, nativeImage } = require('electron')
const crypto = require('node:crypto')
const fs = require('node:fs/promises')
const path = require('node:path')
const { pathToFileURL } = require('node:url')
const {
  DECODED_FORMATS,
  MAX_IMAGE_BYTES,
  MAX_IMAGE_PIXELS,
  SUPPORTED_EXTENSIONS,
  detectAnimation,
  ensureOutputExtension,
  extensionOf,
  formatOfExtension,
  inspectImageBytes,
  isCompatibleOutputExtension,
  isSupportedExtension,
  nameWithFormat,
  outputExtension,
  safeStem,
  toBytes,
  validateImageBytes,
  validateImageDimensions,
} = require('./image-files.cjs')
const { decodeForWindow } = require('./decoded-image.cjs')
const { createDragTemp, sweepStale } = require('./drag-temp.cjs')
const { droppedWarnings, extractMetadata, fidelityWarnings, metadataSize, spliceMetadata } = require('./image-metadata.cjs')
const { ensurePdfExtension, imageToPdfBytes } = require('./pdf-export.cjs')
const { buildPrintHtml, computePrintLayout, electronPrintOptions } = require('./print-layout.cjs')
const { cleanupStalePrintDirectories, createOwnedPrintDirectory, removePrintDirectory } = require('./print-temp.cjs')
const { directPrintOptions, printerChoices, resolvePrinter, submitPrintJob, systemDefaultPrinter } = require('./default-printer.cjs')
const { preparePrintableImage } = require('./print-image.cjs')
const { registerSharedIo, bridgeArguments } = require('./simple-io/io-ipc.cjs')
const { sweep } = require('./simple-io/io-core.cjs')
const { safeWriteFile } = require('./simple-io/safe-write.cjs')
const guard = require('./simple-io/document-guard.cjs')
const dialogs = require('./simple-io/io-dialogs.cjs')
const { compareStamp } = require('./simple-io/io-core.cjs')
const stores = require('./simple-io/stores.cjs')

const IO_MODULE = 'image'

// Every saved or exported image goes through the shared verified write: temp file in
// the same folder, flush, read-back check, then replace with retries while another
// program (a viewer, a backup tool, an antivirus scan) holds the file.
async function atomicWrite(targetPath, value, options) {
  return safeWriteFile(targetPath, toBytes(value), options)
}

const closeApprovedWindows = new WeakSet()
const dragTemp = createDragTemp()

/** Linux refuses to start a drag without a picture for the pointer. */
let cachedDragIcon = null
function dragIcon() {
  cachedDragIcon ||= nativeImage.createFromPath(path.join(__dirname, '..', 'dist', 'brand-icon.png')).resize({ width: 48 })
  return cachedDragIcon
}
const productionRendererUrl = pathToFileURL(path.join(__dirname, '..', 'dist', 'index.html')).href

function developmentRendererUrl() {
  if (app.isPackaged || !process.env.VITE_DEV_SERVER_URL) return null
  const parsed = new URL(process.env.VITE_DEV_SERVER_URL)
  if (parsed.protocol !== 'http:' || !['127.0.0.1', 'localhost', '[::1]'].includes(parsed.hostname)) {
    throw new Error('The image development server must use local HTTP.')
  }
  return parsed.href
}

function isTrustedRenderer(event) {
  const senderUrl = event.senderFrame?.url || event.sender.getURL()
  if (senderUrl === productionRendererUrl) return true
  const developmentUrl = developmentRendererUrl()
  if (!developmentUrl) return false
  try { return new URL(senderUrl).origin === new URL(developmentUrl).origin } catch { return false }
}

function callingWindow(event) {
  if (!isTrustedRenderer(event)) return null
  const owner = BrowserWindow.fromWebContents(event.sender)
  return owner && !owner.isDestroyed() ? owner : null
}

function requireCallingWindow(event) {
  const owner = callingWindow(event)
  if (!owner) throw new Error('This request did not come from the image workspace.')
  return owner
}

function showOpenDialogFor(event, options) {
  return dialog.showOpenDialog(requireCallingWindow(event), options)
}

function showSaveDialogFor(event, options) {
  return dialog.showSaveDialog(requireCallingWindow(event), options)
}

function fileFilters() {
  return [
    { name: 'All supported images', extensions: SUPPORTED_EXTENSIONS.map((extension) => extension.slice(1)) },
    { name: 'PNG image', extensions: ['png', 'apng'] },
    { name: 'JPEG image', extensions: ['jpg', 'jpeg', 'jfif', 'jpe', 'jif'] },
    { name: 'WebP image', extensions: ['webp'] },
    { name: 'GIF image', extensions: ['gif'] },
    { name: 'Bitmap image', extensions: ['bmp'] },
    { name: 'SVG image', extensions: ['svg', 'svgz'] },
    { name: 'AVIF image', extensions: ['avif'] },
    { name: 'HEIC photo', extensions: ['heic', 'heif', 'hif'] },
    { name: 'TIFF image', extensions: ['tif', 'tiff'] },
    { name: 'Icon', extensions: ['ico'] },
    { name: 'Photoshop document', extensions: ['psd'] },
  ]
}

// #region opened sources (metadata carried into edited saves)
// Each open remembers what an edited save needs from the original file (its EXIF/XMP/ICC/... blocks, bit
// depth, animation, folder) under a random token that the payload returns as `sourceToken`. The renderer
// sends the token back with file:save. Only a few recent sources per window keep their metadata, and all are
// released when the window's renderer goes away.
// `disks` are the files this document was opened from or saved to, each with the stamp (size, time, SHA-256) it
// had then. A save in place asks first when the file no longer matches, so another program's changes are
// never replaced silently.
const SOURCES_PER_WINDOW = 6
const STAMPS_PER_WINDOW = 200
const MAX_REMEMBERED_METADATA_BYTES = 32 * 1024 * 1024
const openedSources = new Map()

/** SHA-256 off the main thread, so a large photo never stalls the window. */
async function digestOf(bytes) {
  return Buffer.from(await crypto.webcrypto.subtle.digest('SHA-256', bytes)).toString('hex')
}

/** The bytes for the reply, without a copy unless they share their memory with others (IPC would send all of it). */
function ownBytes(bytes) {
  return bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength ? new Uint8Array(bytes.buffer) : new Uint8Array(bytes)
}

function rememberSource(sender, entry) {
  if (!sender || typeof sender.id !== 'number') return null
  let sources = openedSources.get(sender.id)
  if (!sources) {
    sources = new Map()
    openedSources.set(sender.id, sources)
    const id = sender.id
    sender.once?.('destroyed', () => openedSources.delete(id))
  }
  const token = crypto.randomUUID()
  sources.set(token, entry)
  while (sources.size > STAMPS_PER_WINDOW) sources.delete(sources.keys().next().value)
  // Older sources keep only their stamp: the document on screen may have been opened long ago.
  const heavy = [...sources.values()].filter((source) => source.metadata)
  for (const source of heavy.slice(0, Math.max(0, heavy.length - SOURCES_PER_WINDOW))) source.metadata = null
  return token
}

function knownDisk(source, filePath) {
  return source?.disks.find((disk) => dialogs.samePath(disk.path, filePath)) || null
}

/** A freshly opened file's hash may still be on its way. */
async function stampOf(disk, source) {
  return disk.stamp.sha256 ? disk.stamp : { ...disk.stamp, sha256: await source.digest }
}

function rememberDisk(source, filePath, stamp) {
  source.disks = [...source.disks.filter((disk) => !dialogs.samePath(disk.path, filePath)), { path: filePath, stamp: { ...stamp } }].slice(-8)
}

function rememberedSource(sender, token) {
  if (!sender || typeof token !== 'string') return null
  return openedSources.get(sender.id)?.get(token) || null
}

function metadataFormat(format) {
  return ['jpeg', 'png', 'webp', 'avif', 'psd', ...DECODED_FORMATS].includes(format)
}

/** The metadata of a file that is read again for a save. */
async function metadataAgain(bytes, source) {
  if (!DECODED_FORMATS.includes(source.format)) return extractMetadata(bytes)
  return (await decodeForWindow(source.format, bytes, { page: source.page })).metadata
}

// Holding Next asks for many images and shows only the last one: the reads that were overtaken stop early.
// Only requests marked `latest` (the picture to show next) take part; layers and read-ahead always finish.
const newestOpen = new Map()

/** The AbortSignal of this request, or undefined when it always finishes. */
function openTurn(sender, latest) {
  if (!latest || typeof sender?.id !== 'number') return undefined
  const { id } = sender
  if (!newestOpen.has(id)) sender.once?.('destroyed', () => { newestOpen.get(id)?.abort(); newestOpen.delete(id) })
  newestOpen.get(id)?.abort(new Error('Another image was opened instead.'))
  const turn = new AbortController()
  newestOpen.set(id, turn)
  return turn.signal
}

// #region folder listings (Next and Previous)
const FOLDER_CACHE_SIZE = 8
/** A folder changed this recently may change again within the same clock tick: list it anew. */
const FOLDER_SETTLED_MS = 2000
const byName = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' })
const folderListings = new Map()

/** The images of a folder in Next/Previous order, read again only after the folder changed. */
async function listImages(directory) {
  const { mtimeMs } = await fs.stat(directory)
  const known = folderListings.get(directory)
  folderListings.delete(directory)
  if (known && known.mtimeMs === mtimeMs) {
    folderListings.set(directory, known)
    return known.paths
  }
  const entries = await fs.readdir(directory, { withFileTypes: true })
  // Images only: Next and Previous never step onto a PDF (a PDF is shown here only when it is dropped in).
  const names = entries
    .filter((entry) => entry.isFile() && !entry.name.startsWith('.') && isSupportedExtension(entry.name))
    .map((entry) => entry.name)
    // Names that differ only by case keep a fixed order.
    .sort((a, b) => byName.compare(a, b) || (a < b ? -1 : a > b ? 1 : 0))
  const paths = names.map((name) => path.join(directory, name))
  if (Date.now() - mtimeMs > FOLDER_SETTLED_MS) {
    folderListings.set(directory, { mtimeMs, paths })
    if (folderListings.size > FOLDER_CACHE_SIZE) folderListings.delete(folderListings.keys().next().value)
  }
  return paths
}
// #endregion folder listings

/**
 * Asks when `targetPath` is no longer the file this document was opened from or last saved to.
 * Resolves to { action: 'write', stamp } (the version that may be replaced), 'save-as' or 'cancel'.
 */
async function checkDiskConflict(event, source, targetPath) {
  const disk = knownDisk(source, targetPath)
  if (!disk) return { action: 'write' }
  const comparison = await compareStamp(targetPath, await stampOf(disk, source))
  if (comparison.state === 'missing') return { action: 'write' }
  if (comparison.state !== 'changed') return { action: 'write', stamp: comparison.stamp }
  const answer = await dialogs.showPrompt('saveFailed.CHANGED_ON_DISK', { name: path.basename(targetPath) }, { window: requireCallingWindow(event), sender: event.sender, module: IO_MODULE })
  // Replace means the version the question was about: the write checks this stamp once more.
  if (answer === 'replace') return { action: 'write', stamp: comparison.stamp }
  return { action: answer === 'save-as' ? 'save-as' : 'cancel' }
}

/**
 * Gives a picture made from the editor's pixels the notes of the file it came from (camera, date, resolution).
 * `replaced`: the bytes of the file it goes over, if any.
 */
async function carryMetadata(value, contentFormat, source, input, replaced = null) {
  let bytes = value
  const warnings = []
  let metadata = { kept: [], dropped: [] }
  const extension = outputExtension(contentFormat)
  if (contentFormat !== 'psd') {
    // A PSD's own blocks describe the layered file, not the flattened picture saved from it.
    let original = (source?.format !== 'psd' && source?.metadata) || null
    // Several other images were opened since: read the blocks again if the file is still the one that was opened.
    if (!original && source && !source.metadata && source.path && metadataFormat(source.format) && source.format !== 'psd') {
      const again = await readExistingImage(source.path)
      if (again && source.digest && await digestOf(again) === await source.digest) original = await metadataAgain(again, source)
    }
    if (!original && replaced) original = extractMetadata(replaced)
    if (!original && !source && typeof input?.sourcePath === 'string' && input.sourcePath.length <= 32_768) {
      const sourceBytes = await readExistingImage(input.sourcePath)
      if (sourceBytes) original = extractMetadata(sourceBytes)
    }
    // An unchanged save writes the original bytes, which already carry everything.
    const unchanged = (replaced && replaced.equals(bytes)) || (source?.digest && await source.digest === await digestOf(bytes))
    if (original?.format && !unchanged) {
      warnings.push(...fidelityWarnings(original, contentFormat))
      if (input?.preserveMetadata !== false) {
        const spliced = spliceMetadata(bytes, original, { colorProfile: input?.colorProfile })
        metadata = { kept: spliced.kept, dropped: spliced.dropped }
        warnings.push(...droppedWarnings(original, spliced.dropped))
        if (spliced.bytes !== bytes) {
          try {
            validateImageBytes(spliced.bytes, extension)
            validateImageDimensions(spliced.bytes, extension)
            bytes = spliced.bytes
          } catch {
            metadata = { kept: [], dropped: ['All metadata (the result failed validation)'] }
          }
        }
      }
    }
  }
  return { bytes, metadata, warnings }
}

/** The page of a TIFF belongs in the name of a picture saved from it, once. */
function pageSuffix(source, name) {
  return source?.page > 1 && !/\(page \d+\)$/i.test(safeStem(name)) ? ` (page ${source.page})` : ''
}

/** `decoded`: the picture of a format Chromium cannot show (decoded-image.cjs), else null. */
function openPayload(inspected, original, location, sender, decoded = null) {
  const metadata = decoded ? decoded.metadata : metadataFormat(inspected.format) ? extractMetadata(original) : null
  const orientation = metadata?.orientation ?? null
  // JPEG and WebP headers use sensor axes; report the upright size the renderer will draw.
  const swap = ['jpeg', 'webp'].includes(inspected.format) && orientation >= 5 && orientation <= 8
  // Only a later save needs the hash, so opening does not wait for it.
  const digest = digestOf(original)
  digest.catch(() => {})
  const sourceToken = rememberSource(sender, {
    path: location.path,
    name: location.name,
    format: inspected.format,
    animated: inspected.animated,
    page: decoded?.page ?? 1,
    digest,
    disks: location.path && location.stat ? [{ path: location.path, stamp: { size: original.byteLength, mtimeMs: location.stat.mtimeMs } }] : [],
    metadata: metadata && metadataSize(metadata) <= MAX_REMEMBERED_METADATA_BYTES ? metadata : null,
  })
  return {
    data: ownBytes(decoded ? decoded.data : inspected.bytes),
    name: location.name,
    path: location.path,
    size: original.byteLength,
    /** With size, tells whether a picture kept ready is still the file on disk (file:is-current). */
    mtimeMs: location.stat?.mtimeMs ?? null,
    format: inspected.payloadFormat,
    mime: decoded ? 'image/bmp' : inspected.mime,
    directSave: Boolean(location.path) && inspected.canSaveInPlace,
    /** Extension of the file name without the dot ('' when there is none). */
    extension: inspected.extension.slice(1),
    /** The content is a different format than the extension says (e.g. a WebP named photo.jpg). */
    formatMismatch: inspected.mismatch,
    animated: inspected.animated,
    /** Frames in the source animation (1 for a still image, null when unknown). */
    frameCount: inspected.frameCount,
    /** Size the renderer should decode/draw at (SVG: the raster size; JPEG: after EXIF orientation). */
    width: decoded ? decoded.width : swap ? inspected.height : inspected.width,
    height: decoded ? decoded.height : swap ? inspected.width : inspected.height,
    /** SVG only: the drawing's own size in CSS pixels before rasterizing. */
    intrinsicSize: inspected.intrinsic,
    bitDepth: metadata?.bitDepth ?? 8,
    colorModel: metadata?.colorModel ?? 'rgb',
    orientation,
    /** User-facing notes about how this file opened (format mismatch, animation, SVG raster size). */
    notices: decoded ? [...inspected.notices, ...decoded.notices] : inspected.notices,
    /** Known without looking at the pixels: nothing in the picture is transparent. */
    opaque: decoded?.opaque ?? false,
    /** TIFF: the page shown (from 1) and how many the file has. */
    page: decoded?.page ?? 1,
    pageCount: decoded?.pageCount ?? 1,
    /** File name Save As should propose when the file cannot be saved in place, else null. */
    suggestedName: inspected.suggestedName,
    sourceToken,
  }
}

async function decodeInspected(inspected, original, options, hasPath = false) {
  if (!DECODED_FORMATS.includes(inspected.format)) return null
  const decoded = await decodeForWindow(inspected.format, original, options)
  if (decoded.pageCount > 1 && !options?.page) decoded.notices.unshift(`Page ${decoded.page} of ${decoded.pageCount}. ${hasPath ? 'Choose another page at the bottom of the window.' : 'Open the file itself to see the others.'}`)
  return decoded
}

async function filePayload(filePath, sender = null, { latest = false, page, maxPixels } = {}) {
  if (typeof filePath !== 'string' || !filePath || filePath.length > 32_768) throw new Error('The image path is invalid.')
  const resolved = path.resolve(filePath)
  const signal = openTurn(sender, latest)
  const stat = await fs.stat(resolved)
  signal?.throwIfAborted()
  if (!stat.isFile()) throw new Error('Choose an image file.')
  if (!stat.size || stat.size > MAX_IMAGE_BYTES) throw new Error('This image is empty or larger than the 512 MB safety limit.')
  const original = await fs.readFile(resolved)
  signal?.throwIfAborted()
  // The content decides the format: a WebP saved as .jpg opens as WebP (and is not overwritten in place).
  const inspected = inspectImageBytes(original, resolved)
  const decoded = await decodeInspected(inspected, original, { page, maxPixels, signal }, true)
  return openPayload(inspected, original, { name: path.basename(resolved), path: resolved, stat }, sender, decoded)
}

async function bytesPayload(input, sender = null) {
  const name = path.basename(String(input?.name || 'Dropped image'))
  const original = toBytes(input?.data)
  const inspected = inspectImageBytes(original, name)
  return openPayload(inspected, original, { name, path: null }, sender, await decodeInspected(inspected, original))
}

async function readExistingImage(filePath) {
  try {
    const stat = await fs.stat(filePath)
    if (!stat.isFile() || !stat.size || stat.size > MAX_IMAGE_BYTES) return null
    return await fs.readFile(filePath)
  } catch {
    return null
  }
}

async function existingDirectory(directory) {
  try { return (await fs.stat(directory)).isDirectory() } catch { return false }
}
// #endregion opened sources

// #region clipboard image (paste)
function clipboardHasImage() {
  let formats = []
  try { formats = clipboard.availableFormats() } catch { return false }
  return Array.isArray(formats) && formats.some((format) => typeof format === 'string' && format.toLowerCase().startsWith('image/'))
}

/** The clipboard image as PNG bytes checked like any opened image (signature, 50 MP / 20,000 px), or null. */
function readClipboardPng() {
  const image = clipboard.readImage()
  if (!image || image.isEmpty()) return null
  const png = image.toPNG()
  if (!png || !png.length) return null
  validateImageBytes(png, '.png')
  validateImageDimensions(png, '.png')
  // A copy: a small Buffer can be a slice of a shared pool, and IPC would carry the whole pool.
  return new Uint8Array(png)
}
// #endregion clipboard image

async function printImage(input, owner) {
  const { bytes, extension, dimensions } = preparePrintableImage(input)
  const layout = computePrintLayout(dimensions.width, dimensions.height, input?.settings)
  const directory = await createOwnedPrintDirectory()
  const imagePath = path.join(directory, `${safeStem(input?.name)}${extension}`)
  const htmlPath = path.join(directory, 'print.html')
  let printWindow = null
  const cleanup = async () => {
    if (printWindow && !printWindow.isDestroyed()) printWindow.destroy()
    await removePrintDirectory(directory).catch(() => {})
  }
  try {
    await fs.writeFile(imagePath, bytes)
    const html = buildPrintHtml(pathToFileURL(imagePath).href, dimensions.width, dimensions.height, layout.settings, safeStem(input?.name))
    await fs.writeFile(htmlPath, html, 'utf8')
    printWindow = new BrowserWindow({
      ...(owner ? { parent: owner } : {}),
      width: 800,
      height: 700,
      show: false,
      title: `Print — ${safeStem(input?.name)}`,
      webPreferences: {
        nodeIntegration: false,
        contextIsolation: true,
        sandbox: true,
        // The page contains no scripts, but JavaScript must remain enabled so the
        // main process can await img.decode() before handing the page to Chromium.
        javascript: true,
        devTools: false,
      },
    })
    closeApprovedWindows.add(printWindow)
    printWindow.removeMenu()
    printWindow.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
    printWindow.webContents.on('will-navigate', (event, url) => {
      if (url !== pathToFileURL(htmlPath).href) event.preventDefault()
    })
    await printWindow.loadFile(htmlPath)
    const decoded = await printWindow.webContents.executeJavaScript(`(() => {
      const image = document.querySelector('img')
      if (!image) throw new Error('The printable image is missing.')
      return image.decode().then(() => ({ width: image.naturalWidth, height: image.naturalHeight }))
    })()`)
    if (decoded?.width !== dimensions.width || decoded?.height !== dimensions.height) {
      throw new Error('The printable image did not decode at the expected size.')
    }
    const deviceName = await resolvePrinter(printWindow.webContents, typeof input?.deviceName === 'string' ? input.deviceName : '')
    return await submitPrintJob(printWindow.webContents, directPrintOptions(electronPrintOptions(layout.settings), deviceName))
  } finally {
    await cleanup()
  }
}

function createWindow(openPath = null) {
  const developmentUrl = developmentRendererUrl()
  const rendererUrl = developmentUrl || productionRendererUrl
  const window = new BrowserWindow({
    icon: path.join(__dirname, '..', 'build', 'icon.ico'),
    width: 1480,
    height: 940,
    minWidth: 860,
    minHeight: 600,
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
  // Save / Don't Save / Cancel on Alt+F4, taskbar close, quit and Windows sign-out,
  // never closing during a save, and crash/hang handling.
  guard.installWindowGuard(window)
  window.removeMenu()
  window.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
  window.webContents.on('will-navigate', (event, url) => {
    if (url !== rendererUrl) event.preventDefault()
  })
  if (developmentUrl) window.loadURL(developmentUrl)
  else window.loadFile(path.join(__dirname, '..', 'dist', 'index.html'))
  window.once('ready-to-show', () => window.show())
  window.webContents.once('did-finish-load', () => {
    if (openPath) window.webContents.send('file:open-external', openPath)
  })
  window.on('maximize', () => window.webContents.send('window:maximized', true))
  window.on('unmaximize', () => window.webContents.send('window:maximized', false))
  return window
}

function supportedPaths(argv) {
  return [...new Set(argv.filter((argument) => typeof argument === 'string' && isSupportedExtension(argument)))]
}

function registerIpc() {
  ipcMain.handle('file:open-dialog', async (event) => {
    const result = await showOpenDialogFor(event, {
      title: 'Open an image',
      properties: ['openFile'],
      filters: fileFilters(),
    })
    if (result.canceled || !result.filePaths[0]) return null
    return filePayload(result.filePaths[0], event.sender)
  })
  ipcMain.handle('file:open-path', (event, filePath, options) => {
    requireCallingWindow(event)
    return filePayload(filePath, event.sender, {
      latest: options?.latest === true,
      page: Number.isInteger(options?.page) && options.page > 0 ? options.page : undefined,
      maxPixels: Number.isFinite(options?.maxPixels) ? Math.min(MAX_IMAGE_PIXELS, Math.max(1, options.maxPixels)) : undefined,
    })
  })
  // Whether a picture that was read ahead is still what the file holds.
  ipcMain.handle('file:is-current', async (event, filePath, size, mtimeMs) => {
    requireCallingWindow(event)
    if (typeof filePath !== 'string' || !filePath || filePath.length > 32_768) return false
    try {
      const stat = await fs.stat(path.resolve(filePath))
      return stat.isFile() && stat.size === size && stat.mtimeMs === mtimeMs
    } catch { return false }
  })
  ipcMain.handle('file:list-siblings', async (event, filePath) => {
    requireCallingWindow(event)
    if (typeof filePath !== 'string' || !filePath || filePath.length > 32_768) return []
    try { return await listImages(path.dirname(path.resolve(filePath))) } catch { return [] }
  })
  // A PDF's bytes for the window to draw as a picture (a layer in Advanced, a preview in the viewer).
  ipcMain.handle('file:read-pdf', async (event, filePath) => {
    requireCallingWindow(event)
    if (typeof filePath !== 'string' || !filePath || filePath.length > 32_768 || !/\.pdf$/i.test(filePath)) throw new Error('Choose a PDF file.')
    const resolved = path.resolve(filePath)
    const stat = await fs.stat(resolved)
    if (!stat.isFile()) throw new Error('Choose a PDF file.')
    if (!stat.size || stat.size > MAX_IMAGE_BYTES) throw new Error('This PDF is empty or larger than the 512 MB safety limit.')
    const bytes = await fs.readFile(resolved)
    if (bytes.subarray(0, 1024).indexOf('%PDF-') < 0) throw new Error('This file is not a PDF.')
    return { data: new Uint8Array(bytes), name: path.basename(resolved), path: resolved, size: stat.size }
  })
  ipcMain.handle('file:open-bytes', (event, input) => {
    requireCallingWindow(event)
    return bytesPayload(input, event.sender)
  })
  ipcMain.handle('file:open-in-new-window', async (event, requestedPath = null) => {
    requireCallingWindow(event)
    let selectedPath = requestedPath
    if (!selectedPath) {
      const result = await showOpenDialogFor(event, { title: 'Open an image', properties: ['openFile'], filters: fileFilters() })
      if (result.canceled || !result.filePaths[0]) return false
      selectedPath = result.filePaths[0]
    }
    if (!isSupportedExtension(selectedPath)) throw new Error('This image format is not supported.')
    createWindow(selectedPath)
    return true
  })
  ipcMain.handle('file:save', async (event, input) => {
    requireCallingWindow(event)
    const format = String(input?.format || '').toLowerCase()
    const extension = outputExtension(format)
    const contentFormat = formatOfExtension(extension)
    let bytes = validateImageBytes(input?.data, extension)
    validateImageDimensions(bytes, extension)
    const source = rememberedSource(event.sender, input?.sourceToken)
    let targetPath = input?.forceDialog ? null : input?.path
    if (targetPath && (typeof targetPath !== 'string' || targetPath.length > 32_768 || !isCompatibleOutputExtension(extensionOf(targetPath), format))) {
      targetPath = null
    }
    // The file being replaced in place: its bytes tell whether this save is unchanged, whether it would
    // flatten an animation, and (without a sourceToken) where the metadata to keep comes from.
    let replaced = targetPath && contentFormat !== 'psd' ? await readExistingImage(targetPath) : null
    let stillOfAnimation = Boolean(source?.animated) && !detectAnimation(bytes, contentFormat).animated
    if (replaced && contentFormat !== 'psd' && detectAnimation(replaced).animated && !detectAnimation(bytes, contentFormat).animated) {
      // Never overwrite an animated PNG/WebP/GIF with one frame: ask where the still copy goes instead.
      stillOfAnimation = true
      targetPath = null
      replaced = null
    }
    let expectedStamp
    let editedCopy = null
    if (targetPath) {
      const conflict = await checkDiskConflict(event, source, targetPath)
      if (conflict.action === 'cancel') return null
      if (conflict.action === 'save-as') {
        editedCopy = await dialogs.editedCopyPath(targetPath)
        targetPath = null
        replaced = null
      } else expectedStamp = conflict.stamp
    }
    if (!targetPath) {
      const label = contentFormat === 'jpeg' ? 'JPEG' : contentFormat === 'psd' ? 'Photoshop' : format.toUpperCase()
      const exporting = input?.purpose === 'export'
      const fromPath = (typeof input?.path === 'string' && input.path) || source?.path
        || (typeof input?.sourcePath === 'string' && input.sourcePath) || null
      const baseName = input?.name || (fromPath && path.basename(fromPath))
      const frameSuffix = stillOfAnimation && !/\(frame 1\)$/i.test(safeStem(baseName)) ? ' (frame 1)' : pageSuffix(source, baseName)
      const fileName = nameWithFormat(baseName, contentFormat, frameSuffix)
      const folder = fromPath && await existingDirectory(path.dirname(fromPath)) ? path.dirname(fromPath) : null
      const result = await showSaveDialogFor(event, {
        title: exporting ? `Export image as ${label}` : stillOfAnimation ? 'Save a still copy' : input?.forceDialog || editedCopy ? 'Save image as' : 'Save image',
        defaultPath: editedCopy ? editedCopy : folder ? path.join(folder, fileName) : fileName,
        filters: [{
          name: contentFormat === 'psd' ? 'Photoshop document' : `${label} image`,
          extensions: extension === '.jpg' ? ['jpg', 'jpeg'] : [extension.slice(1)],
        }],
      })
      if (result.canceled || !result.filePath) return null
      targetPath = ensureOutputExtension(result.filePath, format)
    }

    const carried = await carryMetadata(bytes, contentFormat, source, input, replaced)
    const { metadata, warnings } = carried
    bytes = carried.bytes
    const written = await atomicWrite(targetPath, bytes, { expectedStamp })
    // What is on disk now is what the next save of this document may replace. An export leaves the document on
    // its own file (but if it went over that very file, the document knows that version too).
    let sourceToken = typeof input?.sourceToken === 'string' ? input.sourceToken : null
    if (source) {
      if (input?.purpose !== 'export' || knownDisk(source, targetPath)) rememberDisk(source, targetPath, written.stamp)
    } else if (input?.purpose !== 'export') {
      const saved = { path: targetPath, name: path.basename(targetPath), format: contentFormat, animated: false, digest: null, metadata: null, disks: [] }
      rememberDisk(saved, targetPath, written.stamp)
      sourceToken = rememberSource(event.sender, saved)
    }
    return {
      path: targetPath,
      name: path.basename(targetPath),
      size: bytes.byteLength,
      format: extensionOf(targetPath).slice(1),
      /** Send this back with the next save: it stands for the file as it was just written. */
      sourceToken,
      /** User-facing fidelity notes, e.g. a 16-bit source saved with 8 bits per channel. */
      warnings,
      /** Metadata blocks copied from the original (kept) and those that could not be (dropped). */
      metadata,
      /** True when the source was animated and this save wrote a single-frame still. */
      stillOfAnimation,
    }
  })
  // Dragging the picture out by its name: the file is made while the pointer leaves the window, and the system's
  // drag starts the moment it is out. Without `data` the file on disk is the picture: a copy of it, or null when
  // it is no longer the file this document knows.
  ipcMain.handle('file:prepare-drag', async (event, input) => {
    requireCallingWindow(event)
    const source = rememberedSource(event.sender, input?.sourceToken)
    let fileName
    let bytes
    if (input?.data) {
      const contentFormat = input.format === 'jpeg' ? 'jpeg' : 'png'
      const extension = outputExtension(contentFormat)
      bytes = validateImageBytes(input.data, extension)
      validateImageDimensions(bytes, extension)
      bytes = (await carryMetadata(bytes, contentFormat, source, input)).bytes
      fileName = nameWithFormat(input.name, contentFormat, pageSuffix(source, input.name))
    } else {
      // A picture that cannot be saved in place (HEIC, GIF, an animation) has no path of its own.
      const disk = knownDisk(source, typeof input?.path === 'string' ? input.path : source?.path)
      bytes = disk && await readExistingImage(disk.path)
      if (!bytes || await digestOf(bytes) !== (await stampOf(disk, source)).sha256) return null
      fileName = path.basename(disk.path)
    }
    const targetPath = path.join(dragTemp.next(), fileName)
    await atomicWrite(targetPath, bytes)
    return targetPath
  })
  // Answers when the drag is over.
  ipcMain.handle('file:start-drag', (event, filePath) => {
    requireCallingWindow(event)
    if (!dragTemp.holds(filePath)) throw new Error('This picture is not ready to be dragged.')
    event.sender.startDrag({ file: filePath, icon: dragIcon() })
  })
  ipcMain.handle('image:convert-to-pdf', async (event, input) => {
    requireCallingWindow(event)
    const png = validateImageBytes(input?.data, '.png')
    validateImageDimensions(png, '.png')
    const result = await showSaveDialogFor(event, {
      title: 'Export image as PDF',
      defaultPath: `${safeStem(input?.name)}.pdf`,
      filters: [{ name: 'PDF document', extensions: ['pdf'] }],
    })
    if (result.canceled || !result.filePath) return null
    const targetPath = ensurePdfExtension(result.filePath)
    const pdf = await imageToPdfBytes(png, safeStem(input?.name))
    await atomicWrite(targetPath, pdf)
    return {
      path: targetPath,
      name: path.basename(targetPath),
      size: pdf.byteLength,
    }
  })
  ipcMain.handle('print:list-printers', async (event, lastUsed) => {
    const owner = requireCallingWindow(event)
    const [printers, defaultName] = await Promise.all([owner.webContents.getPrintersAsync(), systemDefaultPrinter()])
    return printerChoices(printers, defaultName, typeof lastUsed === 'string' ? lastUsed : '')
  })
  ipcMain.handle('image:print', (event, input) => printImage(input, requireCallingWindow(event)))
  ipcMain.handle('clipboard:write-png', (event, input) => {
    requireCallingWindow(event)
    const bytes = validateImageBytes(input, '.png')
    const dimensions = validateImageDimensions(bytes, '.png')
    const image = nativeImage.createFromBuffer(bytes)
    if (image.isEmpty()) throw new Error('The copied image could not be decoded.')
    clipboard.writeImage(image)
    return dimensions
  })
  // Paste: the system clipboard image as validated PNG bytes (Windows offers bitmaps, which Chromium's
  // own clipboard API cannot always read), or null when the clipboard holds no image.
  ipcMain.handle('clipboard:read-image', (event) => {
    requireCallingWindow(event)
    return readClipboardPng()
  })
  ipcMain.handle('clipboard:has-image', (event) => {
    requireCallingWindow(event)
    return clipboardHasImage()
  })
  ipcMain.handle('app:new-window', (event) => { requireCallingWindow(event); createWindow(); return true })
  ipcMain.handle('app:get-version', (event) => { requireCallingWindow(event); return app.getVersion() })
  ipcMain.on('window:set-title', (event, title) => {
    const window = callingWindow(event)
    if (window) window.setTitle(`${String(title || 'Untitled image')} — simple`)
  })
  ipcMain.on('window:minimize', (event) => callingWindow(event)?.minimize())
  ipcMain.on('window:toggle-maximize', (event) => {
    const window = callingWindow(event)
    if (!window) return
    if (window.isMaximized()) window.unmaximize()
    else window.maximize()
  })
  ipcMain.on('window:confirm-close', (event) => {
    const window = callingWindow(event)
    if (!window) return
    // The window guard asks the page again; after the in-app question it reports no changes.
    window.close()
  })
}

const gotLock = app.requestSingleInstanceLock()
if (!gotLock) {
  app.quit()
} else {
  app.on('second-instance', (_event, argv) => {
    const incoming = supportedPaths(argv)
    if (incoming.length) {
      for (const filePath of incoming) createWindow(filePath)
      return
    }
    const window = BrowserWindow.getFocusedWindow() || BrowserWindow.getAllWindows()[0]
    if (window) {
      if (window.isMinimized()) window.restore()
      window.focus()
    }
  })
  app.whenReady().then(async () => {
    void sweepStale()
    registerIpc()
    registerSharedIo({
      ipcMain,
      module: IO_MODULE,
      guard,
      stores,
      openInWindow: (filePath) => { createWindow(filePath); return true },
    })
    // Finish or undo any save a crash interrupted before images open.
    await sweep().catch((error) => console.error('[simple-io] sweep failed', error))
    await cleanupStalePrintDirectories()
    const incoming = supportedPaths(process.argv)
    if (incoming.length) for (const filePath of incoming) createWindow(filePath)
    else createWindow()
    app.on('activate', () => {
      if (!BrowserWindow.getAllWindows().length) createWindow()
    })
  })
}

app.on('will-quit', () => dragTemp.removeAll())

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit()
})

// Quitting is guarded by the shared app guard (installed with the first window guard):
// it waits for pending writes and asks each window about unsaved work.
