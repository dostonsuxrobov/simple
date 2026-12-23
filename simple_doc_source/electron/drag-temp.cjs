'use strict'

const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')

const PREFIX = 'simple-doc-drag-'
const STALE_AFTER_MS = 24 * 60 * 60 * 1000

/**
 * The folder that holds PDF copies while they are dragged to another program. The
 * file manager copies them some time after the drop, so they stay until the
 * app quits; a crash leaves them behind, and sweepStale() removes those later.
 */
function createDragTemp({ root = os.tmpdir() } = {}) {
  let directory = null

  /** A new empty folder for one drag. */
  function next() {
    if (!directory) directory = fs.mkdtempSync(path.join(root, PREFIX))
    return fs.mkdtempSync(path.join(directory, 'drag-'))
  }

  /** True for a file made for a drag in this session. */
  function holds(filePath) {
    return Boolean(directory && typeof filePath === 'string' && path.resolve(filePath).startsWith(directory + path.sep))
  }

  /** Synchronous: the process ends before an asynchronous removal would run. */
  function removeAll() {
    if (!directory) return
    try { fs.rmSync(directory, { recursive: true, force: true }) } catch { /* swept on a later start */ }
    directory = null
  }

  return { next, holds, removeAll }
}

/** Removes drag folders of this user that a crash left behind more than a day ago. */
async function sweepStale({ root = os.tmpdir(), now = Date.now(), uid = process.getuid?.() } = {}) {
  const removed = []
  const entries = await fs.promises.readdir(root, { withFileTypes: true }).catch(() => [])
  for (const entry of entries) {
    if (!entry.isDirectory() || !entry.name.startsWith(PREFIX)) continue
    const directory = path.join(root, entry.name)
    try {
      const stat = await fs.promises.lstat(directory)
      if (!stat.isDirectory() || (uid !== undefined && stat.uid !== uid) || now - stat.mtimeMs < STALE_AFTER_MS) continue
      await fs.promises.rm(directory, { recursive: true, force: true })
      removed.push(entry.name)
    } catch { /* in use or not ours: left alone */ }
  }
  return removed
}

module.exports = { createDragTemp, sweepStale }
