'use strict'

// Reading, writing and laying out workbooks takes seconds for a large file. It runs on a worker
// thread, so windows, menus and the other apps in this process stay responsive, and ExcelJS and
// SheetJS are only loaded (and their memory only used) while files are being read or written.
//
// This file is both sides. The packaged backend is one bundle, so the worker is started from
// `__filename`, whichever file that is; main.cjs therefore requires this module first and stops
// there when `isWorkbookWorker` is true.

const { Worker, isMainThread, parentPort, workerData } = require('node:worker_threads')

const IDLE_MS = 30_000
const HEAP_MB = 4_096
const isWorkbookWorker = !isMainThread && Boolean(workerData && workerData.simpleCalcWorkbookWorker)

/** Bytes cross threads as Uint8Array; the workbook code expects Buffers. */
const asBuffer = (value) => (value instanceof Uint8Array && !Buffer.isBuffer(value) ? Buffer.from(value.buffer, value.byteOffset, value.byteLength) : value)

// Loaded on first use, in whichever thread runs the task.
const TASKS = {
  async importPath(filePath, options) {
    const { payload, mergeBase, password, stat } = await require('./workbooks.cjs').importWorkbookPath(filePath, options)
    return { payload, mergeBase, password, stat: { size: stat.size, mtimeMs: stat.mtimeMs } }
  },
  importBytes: (name, bytes, options) => require('./workbooks.cjs').importWorkbookBytes(name, asBuffer(bytes), options),
  async serialize(workbook, format, options = {}) {
    const warnings = []
    const bytes = await require('./workbooks.cjs').serializeWorkbook(workbook, format, { ...options, baseBytes: asBuffer(options.baseBytes), warnings })
    return { bytes, warnings }
  },
  encrypt(bytes, password) {
    const { encryptWorkbook, sha256 } = require('./workbook-password.cjs')
    return { bytes: encryptWorkbook(asBuffer(bytes), password), sha256: sha256(bytes) }
  },
  decrypt: async (bytes, password) => (await require('./workbook-password.cjs').decryptWorkbook(asBuffer(bytes), password)).bytes,
  verifyEncrypted: (bytes, password, sha256) => require('./workbook-password.cjs').verifyEncryptedWorkbook(asBuffer(bytes), password, sha256),
  hashProtection: (password) => require('./protection.cjs').hashPassword(password),
  verifyProtection: (protection, password) => require('./protection.cjs').verifyPassword(protection, password),
  printDocument: (input) => require('./spreadsheet-print.cjs').createSpreadsheetPrintDocument(input),
}

function serve() {
  parentPort.on('message', async ({ id, task, args }) => {
    try {
      parentPort.postMessage({ id, result: await TASKS[task](...args) })
    } catch (error) {
      const { message, name, code, losses } = error instanceof Error ? error : new Error(String(error))
      parentPort.postMessage({ id, error: { message, name, code, losses } })
    }
  })
  parentPort.postMessage({ ready: true })
}

let current = null

function startWorker() {
  const worker = new Worker(__filename, { workerData: { simpleCalcWorkbookWorker: true }, resourceLimits: { maxOldGenerationSizeMb: HEAP_MB } })
  const state = { worker, ready: false, idle: null, nextId: 1, jobs: new Map() }
  const fail = (error) => {
    if (current === state) current = null
    clearTimeout(state.idle)
    for (const job of state.jobs.values()) job.stopped(error, state.ready)
    state.jobs.clear()
  }
  worker.on('message', (message) => {
    if (message.ready) { state.ready = true; return }
    const job = state.jobs.get(message.id)
    if (!job) return
    state.jobs.delete(message.id)
    if (!state.jobs.size) {
      // An idle worker never keeps the app running.
      worker.unref()
      state.idle = setTimeout(() => { if (current === state) current = null; worker.terminate() }, IDLE_MS)
      state.idle.unref()
    }
    if (message.error) job.reject(Object.assign(new Error(message.error.message), message.error))
    else job.resolve(message.result)
  })
  worker.on('error', (error) => fail(error && error.code === 'ERR_WORKER_OUT_OF_MEMORY'
    ? new Error('This workbook needs more memory than is available. Close other files and try again.')
    : error))
  worker.on('exit', () => fail(new Error('Reading or writing the workbook stopped unexpectedly. Try again.')))
  return state
}

function run(task, ...args) {
  return new Promise((resolve, reject) => {
    // Where a worker cannot start, the work still gets done here.
    const here = () => { Promise.resolve().then(() => TASKS[task](...args)).then(resolve, reject) }
    let state
    try {
      state = current || startWorker()
      current = state
      clearTimeout(state.idle)
      const id = state.nextId
      state.nextId += 1
      state.worker.ref()
      state.jobs.set(id, { resolve, reject, stopped: (error, wasReady) => { if (wasReady) reject(error); else here() } })
      state.worker.postMessage({ id, task, args })
    } catch (error) {
      if (!state) { here(); return }
      state.jobs.delete(state.nextId - 1)
      reject(error)
    }
  })
}

async function importWorkbookPath(filePath, options) {
  const imported = await run('importPath', filePath, options)
  return { ...imported, mergeBase: asBuffer(imported.mergeBase) }
}

async function importWorkbookBytes(name, bytes, options) {
  const imported = await run('importBytes', name, bytes, options)
  return { ...imported, mergeBase: asBuffer(imported.mergeBase) }
}

/** serializeWorkbook (workbooks.cjs); notes for the user are added to `options.warnings`. */
async function serializeWorkbook(workbook, format, options = {}) {
  const { warnings, ...rest } = options || {}
  const result = await run('serialize', workbook, format, rest)
  if (Array.isArray(warnings)) warnings.push(...result.warnings)
  return asBuffer(result.bytes)
}

/** Password protection (workbook-password.cjs). `sha256` is of the bytes before encryption. */
async function encryptWorkbook(bytes, password) {
  const result = await run('encrypt', bytes, password)
  return { ...result, bytes: asBuffer(result.bytes) }
}
const decryptWorkbook = async (bytes, password) => asBuffer(await run('decrypt', bytes, password))
const verifyEncryptedWorkbook = (bytes, password, sha256) => run('verifyEncrypted', bytes, password, sha256)

/** Passwords of protected sheets and workbooks (protection.cjs). */
const hashProtection = (password) => run('hashProtection', password)
const verifyProtection = (protection, password) => run('verifyProtection', protection, password)

const createSpreadsheetPrintDocument = (input) => run('printDocument', input)

/** Ends an idle or stuck worker now (tests). */
async function stopWorkbookWorker() {
  if (current) await current.worker.terminate()
}

if (isWorkbookWorker) serve()

module.exports = { isWorkbookWorker, importWorkbookPath, importWorkbookBytes, serializeWorkbook, encryptWorkbook, decryptWorkbook, verifyEncryptedWorkbook, hashProtection, verifyProtection, createSpreadsheetPrintDocument, stopWorkbookWorker }
