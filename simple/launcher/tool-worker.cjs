'use strict'

// The worker's side of tool-host.cjs.

const { parentPort, workerData } = require('node:worker_threads')
const { serializeError } = require('./combine-policy.cjs')

const waiting = new Map()
let last = 0

/** Asks the main process for one of its services and waits for the answer. */
function call(name, ...args) {
  return new Promise((resolve, reject) => {
    const id = last += 1
    waiting.set(id, { resolve, reject })
    parentPort.postMessage({ id, call: name, args })
  })
}

/**
 * Runs the job this worker was started for.
 * @param {(job: object, tools: {call: typeof call, progress: (value: object) => void}) => Promise<any>} handler
 */
function serve(handler) {
  parentPort.on('message', ({ id, value, error }) => {
    const request = waiting.get(id)
    if (!request) return
    waiting.delete(id)
    if (error) request.reject(Object.assign(new Error(error.message), { code: error.code }))
    else request.resolve(value)
  })
  Promise.resolve().then(() => handler(workerData.job, { call, progress: (progress) => parentPort.postMessage({ progress }) })).then(
    (result) => parentPort.postMessage({ result }),
    (error) => parentPort.postMessage({ error: serializeError(error) }),
  )
}

module.exports = { serve }
