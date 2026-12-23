'use strict'

// Stands in for the PDF workspace's mupdf-loader.cjs in the bundled tool workers
// (scripts/sync-build.cjs): the host says where MuPDF is.

const { workerData } = require('node:worker_threads')

let mupdf = null
function loadMupdf() {
  if (!workerData?.mupdf) return Promise.reject(Object.assign(new Error("Simple can't work on PDFs here."), { code: 'UNAVAILABLE' }))
  mupdf ??= import(workerData.mupdf).catch((error) => { mupdf = null; throw error })
  return mupdf
}

module.exports = { loadMupdf }
