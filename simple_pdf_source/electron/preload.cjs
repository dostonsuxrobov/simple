const { contextBridge, ipcRenderer, webUtils } = require('electron')

const PDF_SIGNATURE_FIELD = Buffer.from('/Type /Sig')
const pendingExternalOpenPaths = []
let externalOpenCallback = null

// Capture shell-open events as soon as the preload starts. The main process can
// now dispatch immediately after navigation without racing React's effect.
ipcRenderer.on('file:open-external', (_event, filePath) => {
  if (externalOpenCallback) externalOpenCallback(filePath)
  else pendingExternalOpenPaths.push(filePath)
})

function openBytes(name, data) {
  // A dropped PDF is already in the renderer. Sending the complete file to the
  // main process only to send the same bytes straight back made large drops pay
  // for two extra IPC serializations. Conversions still go through the trusted
  // main-process handler.
  if (/\.pdf$/i.test(String(name || ''))) {
    const bytes = data instanceof Uint8Array ? data : new Uint8Array(data)
    const bufferView = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength)
    return Promise.resolve({
      data: bytes,
      name,
      path: null,
      sourcePath: null,
      converted: false,
      signatureDetected: bufferView.includes(PDF_SIGNATURE_FIELD),
    })
  }
  return ipcRenderer.invoke('file:open-bytes', { name, data })
}

// A dropped file that lives on disk opens by its path, exactly like Open:
// Save then writes back to it, it joins Recent files, and the main process
// checks it for signatures and encryption. Files without a path (dragged
// out of a browser or an archive) return '' and still open from their bytes.
function getPathForFile(file) {
  try {
    return webUtils?.getPathForFile(file) || ''
  } catch {
    return ''
  }
}

contextBridge.exposeInMainWorld('simple', {
  openFile: () => ipcRenderer.invoke('file:open-dialog'),
  openInNewWindow: (filePath) => ipcRenderer.invoke('file:open-in-new-window', filePath),
  openPath: (filePath) => ipcRenderer.invoke('file:open-path', filePath),
  setCurrentDocument: (filePath, docId) => ipcRenderer.send('file:current-document', filePath, docId),
  openBytes,
  getPathForFile,
  unlockPdf: (data, password) => ipcRenderer.invoke('pdf:unlock', data, password),
  keepProtection: (id) => ipcRenderer.send('pdf:protection', id),
  changeProtection: (id, options, permissionsPassword) => ipcRenderer.invoke('pdf:change-protection', id, options, permissionsPassword),
  sealRecovery: (id, parts) => ipcRenderer.invoke('pdf:seal-recovery', id, parts),
  openRecovery: (envelope, parts, password) => ipcRenderer.invoke('pdf:open-recovery', envelope, parts, password),
  onPasswordWanted: (ask) => {
    const listener = (_event, { id, name, wrong }) => {
      Promise.resolve(ask(name, wrong)).catch(() => null).then((password) => ipcRenderer.send('pdf:password-answer', id, password))
    }
    ipcRenderer.on('pdf:password-wanted', listener)
    return () => ipcRenderer.removeListener('pdf:password-wanted', listener)
  },
  mutatePdf: (data, operation) => ipcRenderer.invoke('pdf:mutate', data, operation),
  textBackground: (data, pageIndex, edits, revision) => ipcRenderer.invoke('pdf:text-background', data, pageIndex, edits, revision),
  flattenOverlays: (data, overlays, formValues, documentEdits) => ipcRenderer.invoke('pdf:flatten-overlays', data, overlays, formValues, documentEdits),
  insertFiles: (data, insertIndex) => ipcRenderer.invoke('pdf:insert-files', data, insertIndex),
  insertDroppedFiles: (data, insertIndex, files) => ipcRenderer.invoke('pdf:insert-dropped-files', data, insertIndex, files),
  pickImage: () => ipcRenderer.invoke('file:pick-image'),
  exportAsPdf: (input) => ipcRenderer.invoke('pdf:export-as-pdf', input),
  exportTextDocument: (input) => ipcRenderer.invoke('pdf:export-text-document', input),
  beginImageExport: (input) => ipcRenderer.invoke('pdf:begin-image-export', input),
  writeImageExportPage: (input) => ipcRenderer.invoke('pdf:write-image-export-page', input),
  finishImageExport: (id) => ipcRenderer.invoke('pdf:finish-image-export', id),
  cancelImageExport: (id) => ipcRenderer.invoke('pdf:cancel-image-export', id),
  exportPages: (data, indices, suggestedName) => ipcRenderer.invoke('pdf:export-pages', data, indices, suggestedName),
  saveProtected: (data, suggestedName, options) => ipcRenderer.invoke('pdf:save-protected', data, suggestedName, options),
  certificateFile: (pick) => ipcRenderer.invoke('pdf:certificate-file', pick),
  createCertificate: (options) => ipcRenderer.invoke('pdf:create-certificate', options),
  saveCertified: (data, suggestedName, options) => ipcRenderer.invoke('pdf:save-certified', data, suggestedName, options),
  saveCompressed: (data, suggestedName, options) => ipcRenderer.invoke('pdf:save-compressed', data, suggestedName, options),
  splitPdf: (data, parts, suggestedName) => ipcRenderer.invoke('pdf:split', data, parts, suggestedName),
  pickForCompare: () => ipcRenderer.invoke('pdf:pick-for-compare'),
  preparePageDrag: (data, indices, suggestedName) => ipcRenderer.invoke('pdf:prepare-page-drag', data, indices, suggestedName),
  startPageDrag: (filePath) => ipcRenderer.invoke('pdf:start-page-drag', filePath),
  combineDropped: (files) => ipcRenderer.invoke('file:combine-dropped', files),
  listPrinters: () => ipcRenderer.invoke('print:list-printers'),
  printPdfDirect: (data, documentName, options) => ipcRenderer.invoke('pdf:print-direct', data, documentName, options),
  savePdf: (input) => ipcRenderer.invoke('pdf:save', input),
  showItem: (filePath) => ipcRenderer.invoke('shell:show-item', filePath),
  openExternal: (url) => ipcRenderer.invoke('shell:open-external', url),
  getVersion: () => ipcRenderer.invoke('app:get-version'),
  minimize: () => ipcRenderer.send('window:minimize'),
  toggleMaximize: () => ipcRenderer.send('window:toggle-maximize'),
  close: () => ipcRenderer.send('window:confirm-close'),
  onMaximized: (callback) => {
    const listener = (_event, maximized) => callback(maximized)
    ipcRenderer.on('window:maximized', listener)
    return () => ipcRenderer.removeListener('window:maximized', listener)
  },
  onOpenExternal: (callback) => {
    externalOpenCallback = callback
    while (pendingExternalOpenPaths.length) callback(pendingExternalOpenPaths.shift())
    return () => {
      if (externalOpenCallback === callback) externalOpenCallback = null
    }
  },
  onCloseRequested: (callback) => {
    const listener = () => callback()
    ipcRenderer.on('window:close-requested', listener)
    return () => ipcRenderer.removeListener('window:close-requested', listener)
  },
})

// <simple-io-bridge v1>
// Vendored from simple/shared/preload/io-bridge.cjs by simple/scripts/sync-shared.cjs. Do not edit here.
// Exposes window.simpleIO, the shared Save / Open / Export bridge (design §8.1).
// This block is copied verbatim between the simple-io-bridge markers of every
// workspace preload, which runs sandboxed and cannot require other files, so it
// is self-contained. The leading semicolon keeps it safe after a preceding
// expression without one; the function scope keeps its names private.
;(() => {
  'use strict'
  const { contextBridge, ipcRenderer, webUtils } = require('electron')
  const REQUEST_TYPES = ['close-query', 'save-now', 'discard', 'recovery-flush']
  const moduleArgument = (Array.isArray(process.argv) ? process.argv : []).find((value) => typeof value === 'string' && value.startsWith('--simple-io-module='))
  const environment = process.env && typeof process.env === 'object' ? process.env : {}
  const moduleName = moduleArgument ? moduleArgument.slice('--simple-io-module='.length) : (environment.SIMPLE_IO_MODULE || null)
  const requestHandlers = new Map()
  const capabilityListeners = new Set()

  // Main asks the page (close-query, save-now, discard, recovery-flush) and
  // waits for the answer. A page without a handler answers at once.
  ipcRenderer.on('io:request', (_event, message) => {
    if (!message || typeof message.id !== 'string') return
    const { id, type, payload } = message
    const handler = requestHandlers.get(type)
    if (!handler) {
      ipcRenderer.send('io:response', { id, ok: false, unhandled: true })
      return
    }
    Promise.resolve()
      .then(() => handler(payload))
      .then(
        (value) => ipcRenderer.send('io:response', { id, ok: true, value: value === undefined ? null : value }),
        (error) => ipcRenderer.send('io:response', { id, ok: false, error: String((error && error.message) || error || 'failed') }),
      )
  })

  ipcRenderer.on('io:capabilities-changed', () => {
    for (const listener of [...capabilityListeners]) {
      try { listener() } catch {}
    }
  })

  const invoke = (channel, ...args) => ipcRenderer.invoke(channel, ...args)

  contextBridge.exposeInMainWorld('simpleIO', {
    version: 1,
    module: moduleName,
    capabilities: () => invoke('io:capabilities'),
    onCapabilitiesChanged: (callback) => {
      if (typeof callback !== 'function') return () => {}
      const listener = () => callback()
      capabilityListeners.add(listener)
      return () => { capabilityListeners.delete(listener) }
    },
    pathForFile: (file) => {
      try { return webUtils.getPathForFile(file) || null } catch { return null }
    },
    chooseSavePath: (request) => invoke('io:choose-save-path', request),
    chooseOpenPaths: (request) => invoke('io:choose-open-paths', request),
    prompt: (key, vars) => invoke('io:prompt', key, vars || {}),
    recovery: {
      write: (snapshot) => invoke('io:recovery-write', snapshot),
      list: () => invoke('io:recovery-list'),
      read: (id) => invoke('io:recovery-read', id),
      adopt: (id) => invoke('io:recovery-adopt', id),
      discard: (id, upToRevision) => invoke('io:recovery-discard', id, upToRevision),
    },
    versions: {
      list: (filePath) => invoke('io:versions-list', filePath),
      open: (id) => invoke('io:versions-open', id),
    },
    clipboard: {
      read: () => invoke('io:clipboard-read'),
    },
    shell: {
      showItem: (filePath) => invoke('io:shell-show-item', filePath),
      // Opens the file inside Simple, never in another app.
      openPath: (filePath) => invoke('io:open-in-simple', filePath),
    },
    prefs: {
      get: (key) => invoke('io:prefs-get', key),
      set: (key, value) => invoke('io:prefs-set', key, value),
    },
    officeEngine: {
      status: () => invoke('io:engine-status'),
    },
    openInSimple: (filePath) => invoke('io:open-in-simple', filePath),
    onRequest: (type, handler) => {
      if (!REQUEST_TYPES.includes(type) || typeof handler !== 'function') return () => {}
      requestHandlers.set(type, handler)
      return () => {
        if (requestHandlers.get(type) === handler) requestHandlers.delete(type)
      }
    },
  })
})()
// </simple-io-bridge>
