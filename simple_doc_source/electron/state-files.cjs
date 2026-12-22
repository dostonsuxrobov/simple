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
const RECOVERY_LIMIT = 50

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
      // A file that cannot be reached now (an unplugged drive, a network folder) is not
      // shown but stays on the list, so it is there again when the drive is.
      const present = await Promise.all(recents.map((item) => fs.access(item.path).then(() => true, (error) => !['ENOENT', 'ENOTDIR'].includes(error.code))))
      return recents.filter((_item, index) => present[index])
    }),
    remove: (filePath) => run(async () => write(list(await read()).filter((item) => pathKey(item.path) !== pathKey(filePath)))),
  }
}

function safeRecoveryId(id) {
  return String(id ?? '').replace(/[^a-zA-Z0-9-]/g, '')
}

function createRecoveryStore({ read, write, directory, writeFile, limit = RECOVERY_LIMIT, isOpen = () => false }) {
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
        { id, title: input.title, sourcePath: input.sourcePath || null, updatedAt: input.updatedAt || Date.now() },
        ...entries.filter((item) => item.id !== id),
      ].sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0))
      // The work of an open window is never pushed out, whatever the limit.
      const kept = next.filter((item, index) => index < limit || isOpen(item.id))
      const dropped = next.filter((item) => !kept.includes(item))
      await write(kept)
      await Promise.all(dropped.map((item) => fs.rm(fileFor(item.id), { force: true }).catch(() => {})))
    }),
    list: () => run(async () => {
      const { entries, changed } = await reconcile()
      if (changed) await write(entries)
      // What another window is still editing is not lost work: restoring it here would
      // take over that window's only copy.
      return entries.filter((item) => !isOpen(item.id))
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

/**
 * Takes back the recovery copies earlier versions lost sight of: at every start the shared
 * layer moved them into its own journal (recovery/<id>/), which the start screen of this
 * workspace never lists. Each copy leaves the journal only once it is back in this list.
 */
async function reclaimRecoveries({ journal, store, stem = (title) => title, warn = () => {} }) {
  let reclaimed = 0
  for (const entry of await journal.list({ includeLive: true, markOffered: false })) {
    if (entry.module !== 'docs' || !entry.migratedFrom) continue
    try {
      const found = await journal.read(entry.id)
      const data = found.ok && found.parts.find((part) => part.name === 'document.docx')?.data
      if (!data) continue
      await store.save({ id: entry.id, title: stem(entry.title || 'Recovered document'), sourcePath: entry.suggestedPath, updatedAt: Date.parse(entry.updatedAt) || undefined, data })
      await journal.discard(entry.id)
      reclaimed += 1
    } catch (error) { warn(error) }
  }
  return reclaimed
}

module.exports = { RECENT_LIMIT, RECOVERY_LIMIT, createQueue, createRecentFiles, createRecoveryStore, reclaimRecoveries, safeRecoveryId }
