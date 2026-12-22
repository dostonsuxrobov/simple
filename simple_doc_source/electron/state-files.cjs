'use strict'
/**
 * The small JSON lists Simple Docs keeps in userData: recent files and recovery copies.
 *
 * Every window runs through one main process and may update a list at the same moment, so
 * each read-modify-write runs to its end before the next one starts. The recovery folder
 * is the truth for recovery copies: a copy without an entry is listed again, an entry
 * without a copy is dropped, and a copy pushed out by the limit is deleted.
 */
const fs = require('node:fs/promises')
const path = require('node:path')

const RECENT_LIMIT = 12
const RECOVERY_LIMIT = 10

/** Runs tasks one after another; a failing task never stops the next one. */
function createQueue() {
  let tail = Promise.resolve()
  return (task) => {
    const result = tail.then(task, task)
    tail = result.catch(() => {})
    return result
  }
}

const list = (value) => (Array.isArray(value) ? value.filter((item) => item && typeof item === 'object') : [])

// Windows and macOS file names ignore case; on Linux Report.docx and report.docx are two files.
function pathKey(filePath, platform = process.platform) {
  const value = String(filePath ?? '')
  return platform === 'win32' || platform === 'darwin' ? value.toLowerCase() : value
}

function createRecentFiles({ read, write, limit = RECENT_LIMIT }) {
  const run = createQueue()
  return {
    add: (filePath) => run(async () => {
      const normalized = path.resolve(filePath)
      const others = list(await read()).filter((item) => pathKey(item.path) !== pathKey(normalized))
      await write([{ path: normalized, name: path.basename(normalized), openedAt: Date.now() }, ...others].slice(0, limit))
    }),
    list: () => run(async () => {
      const recents = list(await read())
      const present = await Promise.all(recents.map((item) => fs.access(item.path).then(() => true, () => false)))
      const valid = recents.filter((_item, index) => present[index])
      if (valid.length !== recents.length) await write(valid)
      return valid
    }),
    remove: (filePath) => run(async () => write(list(await read()).filter((item) => pathKey(item.path) !== pathKey(filePath)))),
  }
}

function safeRecoveryId(id) {
  return String(id ?? '').replace(/[^a-zA-Z0-9-]/g, '')
}

function createRecoveryStore({ read, write, directory, writeFile, limit = RECOVERY_LIMIT }) {
  const run = createQueue()
  const fileFor = (id) => path.join(directory(), `${id}.docx`)

  /** The list as the folder has it, newest first. */
  const reconcile = async () => {
    const stored = list(await read())
    let names
    try { names = await fs.readdir(directory()) } catch (error) {
      if (error.code !== 'ENOENT') throw error
      names = []
    }
    const onDisk = new Set(names.map((name) => /^([a-zA-Z0-9-]+)\.docx$/.exec(name)?.[1]).filter(Boolean))
    const entries = []
    const seen = new Set()
    for (const item of stored) {
      if (!onDisk.has(item.id) || seen.has(item.id)) continue
      seen.add(item.id)
      entries.push(item)
    }
    let changed = entries.length !== stored.length
    for (const id of onDisk) {
      if (seen.has(id)) continue
      const stat = await fs.stat(fileFor(id)).catch(() => null)
      if (!stat?.isFile()) continue
      entries.push({ id, title: 'Recovered document', sourcePath: null, updatedAt: Math.round(stat.mtimeMs) })
      changed = true
    }
    entries.sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0))
    return { entries, changed }
  }

  return {
    save: (input) => run(async () => {
      const id = safeRecoveryId(input?.id)
      if (!id) throw new Error('Invalid recovery id.')
      await fs.mkdir(directory(), { recursive: true })
      await writeFile(fileFor(id), input.data)
      const { entries } = await reconcile()
      const next = [
        { id, title: input.title, sourcePath: input.sourcePath || null, updatedAt: Date.now() },
        ...entries.filter((item) => item.id !== id),
      ]
      await write(next.slice(0, limit))
      await Promise.all(next.slice(limit).map((item) => fs.rm(fileFor(item.id), { force: true }).catch(() => {})))
    }),
    list: () => run(async () => {
      const { entries, changed } = await reconcile()
      if (changed) await write(entries)
      return entries
    }),
    load: (requested) => run(async () => {
      const id = safeRecoveryId(requested)
      const metadata = (await reconcile()).entries.find((item) => item.id === id)
      if (!metadata) throw new Error('Recovery copy not found.')
      return { metadata, bytes: await fs.readFile(fileFor(id)) }
    }),
    clear: (requested) => run(async () => {
      const id = safeRecoveryId(requested)
      if (!id) return
      await fs.rm(fileFor(id), { force: true }).catch(() => {})
      await write(list(await read()).filter((item) => item.id !== id))
    }),
  }
}

module.exports = { RECENT_LIMIT, RECOVERY_LIMIT, createQueue, createRecentFiles, createRecoveryStore, safeRecoveryId }
