'use strict'

const crypto = require('node:crypto')
const fs = require('node:fs/promises')
const path = require('node:path')

const RECENT_LIMIT = 12

/** What makes two paths the same file: Windows ignores case, Linux and macOS lists keep it. */
function recentIdentity(filePath, platform = process.platform) {
  const resolved = path.resolve(filePath)
  return platform === 'win32' ? resolved.toLowerCase() : resolved
}

function validRecent(item) {
  return item
    && typeof item.path === 'string'
    && item.path.length > 0
    && typeof item.name === 'string'
    && Number.isFinite(item.openedAt)
}

function sanitizeRecents(value, platform = process.platform) {
  if (!Array.isArray(value)) return []
  const seen = new Set()
  const result = []
  for (const item of value) {
    if (!validRecent(item)) continue
    const resolved = path.resolve(item.path)
    const identity = recentIdentity(resolved, platform)
    if (seen.has(identity)) continue
    seen.add(identity)
    result.push({ path: resolved, name: path.basename(resolved), openedAt: item.openedAt })
    if (result.length === RECENT_LIMIT) break
  }
  return result
}

function mergeRecent(recents, filePath, openedAt = Date.now(), platform = process.platform) {
  const resolved = path.resolve(filePath)
  const remaining = removeRecent(recents, resolved, platform)
  return [{ path: resolved, name: path.basename(resolved), openedAt }, ...remaining].slice(0, RECENT_LIMIT)
}

function removeRecent(recents, filePath, platform = process.platform) {
  const identity = recentIdentity(filePath, platform)
  return sanitizeRecents(recents, platform).filter((item) => recentIdentity(item.path, platform) !== identity)
}

/**
 * The recent-video list on disk. Every change is read, applied and written in
 * turn, so two windows opening files at once cannot drop each other's entry.
 * @param {() => string} statePath where the list lives (asked for on every use)
 */
function createRecentStore(statePath) {
  let queue = Promise.resolve()

  async function read() {
    let text
    try {
      text = await fs.readFile(statePath(), 'utf8')
    } catch (error) {
      // An unreadable list is not an empty one: writing over it would lose it.
      if (error.code === 'ENOENT') return []
      throw error
    }
    try { return sanitizeRecents(JSON.parse(text)) } catch { return [] }
  }

  async function write(recents) {
    const target = statePath()
    const temporary = `${target}.${crypto.randomUUID()}.tmp`
    await fs.mkdir(path.dirname(target), { recursive: true })
    try {
      await fs.writeFile(temporary, JSON.stringify(recents, null, 2), 'utf8')
      await fs.rename(temporary, target)
    } catch (error) {
      await fs.rm(temporary, { force: true }).catch(() => {})
      throw error
    }
  }

  function mutate(updater) {
    const mutation = queue.then(async () => {
      const next = sanitizeRecents(updater(await read()))
      await write(next)
      return next
    })
    queue = mutation.then(() => undefined, () => undefined)
    return mutation
  }

  return {
    async list() {
      await queue
      return read().catch(() => [])
    },
    add: (filePath) => mutate((current) => mergeRecent(current, filePath)),
    remove: (filePath) => mutate((current) => removeRecent(current, filePath)),
    clear: () => mutate(() => []),
    /** Resolves once everything asked for so far is on disk (or has failed). */
    idle: () => queue,
  }
}

module.exports = { RECENT_LIMIT, createRecentStore, mergeRecent, recentIdentity, removeRecent, sanitizeRecents }
