'use strict'

const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')

const PREFIX = 'simple-calc-drag-'
const STALE_AFTER_MS = 24 * 60 * 60 * 1000

/**
 * The folder of the PDFs that were dragged to another program. The file manager copies a file
 * some time after the drop, so they stay until the app quits; what a crash leaves behind is
 * removed by sweepStale() on a later start.
 */
function createDragTemp({ root = os.tmpdir() } = {}) {
  let directory = null
  return {
    /** Writes a file for one drag and answers its path. */
    write(name, bytes) {
      if (!directory) directory = fs.mkdtempSync(path.join(root, PREFIX))
      const target = path.join(fs.mkdtempSync(path.join(directory, 'drag-')), name)
      fs.writeFileSync(target, bytes, { mode: 0o600 })
      return target
    },
    /** Synchronous: the process ends before an asynchronous removal would run. */
    removeAll() {
      if (!directory) return
      try { fs.rmSync(directory, { recursive: true, force: true }) } catch { /* swept on a later start */ }
      directory = null
    },
  }
}

/** Removes the folders of this user that a crash left behind more than a day ago. */
async function sweepStale({ root = os.tmpdir(), now = Date.now(), uid = process.getuid?.() } = {}) {
  const entries = await fs.promises.readdir(root, { withFileTypes: true }).catch(() => [])
  for (const entry of entries) {
    if (!entry.isDirectory() || !entry.name.startsWith(PREFIX)) continue
    const directory = path.join(root, entry.name)
    try {
      const stat = await fs.promises.lstat(directory)
      if (!stat.isDirectory() || (uid !== undefined && stat.uid !== uid) || now - stat.mtimeMs < STALE_AFTER_MS) continue
      await fs.promises.rm(directory, { recursive: true, force: true })
    } catch { /* in use or not ours: left alone */ }
  }
}

module.exports = { createDragTemp, sweepStale }
