'use strict'

// Runs one of the home screen's tools (Change many files, Mail merge) in a worker
// thread. What only the main process can do is asked for by message: print one of
// Simple's own page layouts, turn a picture into another format, ask for a password.

const fs = require('node:fs')
const path = require('node:path')
const { pathToFileURL } = require('node:url')
const { Worker } = require('node:worker_threads')
const { CombineError, serializeError } = require('./combine-policy.cjs')
const { mupdfPath } = require('./combine-host.cjs')

/** Worker threads can't read inside app.asar; these files are unpacked beside it (package.json, asarUnpack). */
const unpacked = (file) => file && file.replace(/app\.asar(?=[\\/])/, 'app.asar.unpacked')

function workerPath(name) {
  const bundled = unpacked(path.join(__dirname, '..', 'modules', 'shared', `${name}-worker.cjs`))
  return fs.existsSync(bundled) ? bundled : path.join(__dirname, `${name}-worker.cjs`)
}

/**
 * @param {'batch'|'merge'} name
 * @param {object} job plain data for the worker
 * @param {object} services functions the worker may call by name, each (…args) => Promise
 * @param {(progress: object) => void} [services.progress] called without an answer
 * @param {{signal?: AbortSignal, workerPath?: string}} [options]
 * @returns {Promise<any>} what the worker's handler returned
 */
function runTool(name, job, services = {}, { signal, workerPath: script = workerPath(name) } = {}) {
  const engine = mupdfPath()
  const worker = new Worker(script, { workerData: { job, mupdf: engine ? pathToFileURL(unpacked(engine)).href : null } })
  return new Promise((resolve, reject) => {
    let settled = false
    const finish = (error, result) => {
      if (settled) return
      settled = true
      signal?.removeEventListener('abort', stop)
      void worker.terminate()
      if (error) reject(error)
      else resolve(result)
    }
    const stop = () => finish(new CombineError('CANCELED', 'Stopped.'))
    if (signal?.aborted) { stop(); return }
    signal?.addEventListener('abort', stop, { once: true })
    worker.on('message', async (message) => {
      if (message.progress) { services.progress?.(message.progress); return }
      if (message.error) { finish(new CombineError(message.error.code, message.error.message)); return }
      if ('result' in message) { finish(null, message.result); return }
      const { id, call, args } = message
      let reply
      try {
        if (typeof services[call] !== 'function') throw new CombineError('UNAVAILABLE', "Simple can't do this here.")
        reply = { id, value: await services[call](...args) }
      } catch (error) { reply = { id, error: serializeError(error) } }
      if (!settled) worker.postMessage(reply)
    })
    worker.once('error', (error) => finish(error))
    worker.once('exit', (code) => finish(new CombineError('UNKNOWN', `The work stopped unexpectedly (${code}). Try again.`)))
  })
}

module.exports = { runTool, workerPath }
