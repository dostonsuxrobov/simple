'use strict'

const fs = require('node:fs/promises')
const path = require('node:path')
const { hashBytes, stampFile } = require('./simple-io/io-core.cjs')
const { safeWriteFile } = require('./simple-io/safe-write.cjs')

/**
 * Crash recovery keeps the page's workbook model (src/lib/workbook-recovery.ts). An XLSX save
 * also needs the package that model was imported from: it carries what the model does not
 * (macros, themes, the original chart and picture parts). Only this process has those bytes,
 * so they join each recovery copy here and are taken out again before a copy goes to the page.
 */
const BASE_PART = 'merge-base.xlsx'
/**
 * The store hashes every part each time a copy is written, which holds up the app for a large
 * package. A larger one is written once, next to the copy, and the copy refers to that file.
 */
const MAX_PART_BYTES = 128 * 1024 * 1024

/**
 * @param {object} stores simple-io/stores.cjs
 * @param {(documentId: string) => Buffer|null} mergeBaseOf
 * @param {{maxPartBytes?: number}} [options]
 */
function recoveryStoresWithBase(stores, mergeBaseOf, { maxPartBytes = MAX_PART_BYTES } = {}) {
  const bases = new Map()
  /** Copies read without the package they were written with. */
  const incomplete = new Set()
  /** The large package on disk for each document: { base, file, stamp }. */
  const kept = new Map()

  /** Puts a large package next to the document's copy, unless it is there already. */
  async function keepLargeBase(store, docId, base) {
    const file = path.join(store.entryFolder(docId), BASE_PART)
    const known = kept.get(docId)
    if (known && known.base === base && known.file === file) {
      const now = await fs.stat(file).catch(() => null)
      if (now && now.size === known.stamp.size && now.mtimeMs === known.stamp.mtimeMs) return known
    }
    await fs.mkdir(path.dirname(file), { recursive: true })
    await safeWriteFile(file, base)
    const entry = { base, file, stamp: await stampFile(file) }
    kept.set(docId, entry)
    return entry
  }

  async function writeWithBase(store, snapshot, base) {
    const parts = snapshot.parts.filter((part) => part.name !== BASE_PART)
    if (!Buffer.isBuffer(base)) return store.write({ ...snapshot, parts })
    if (base.length <= maxPartBytes) return store.write({ ...snapshot, parts: [...parts, { name: BASE_PART, data: base }] })
    for (let attempt = 0; ; attempt += 1) {
      let entry = null
      try {
        entry = await keepLargeBase(store, snapshot.docId, base)
      } catch (error) {
        console.warn(`The original package of ${snapshot.title || snapshot.docId} could not be kept for recovery: ${error.message}`)
      }
      // Without the file the copy is still written; reading it back reports what is missing.
      const file = entry ? entry.file : path.join(store.entryFolder(snapshot.docId), BASE_PART)
      const stamp = entry ? entry.stamp : { size: base.length, mtimeMs: 0, sha256: hashBytes(base) }
      const result = await store.write({ ...snapshot, parts: [...parts, { name: BASE_PART, ref: { path: file, stamp } }] })
      if (!result.ok && result.dropped === 'discarded') {
        // The document was saved or discarded meanwhile; its folder must not come back for the package.
        kept.delete(snapshot.docId)
        await fs.rm(file, { force: true }).catch(() => {})
        await fs.rmdir(path.dirname(file)).catch(() => {})
        return result
      }
      // A discard of older edits can take the package away just before this copy was written.
      if (!result.ok || !entry || attempt || await fs.stat(file).then(() => true, () => false)) return result
    }
  }
  let wrapped = null
  let wrappedStore = null
  const recoveryStore = () => {
    const store = stores.recoveryStore()
    if (store === wrappedStore) return wrapped
    wrappedStore = store
    wrapped = {
      ...store,
      write: (snapshot) => writeWithBase(store, snapshot, mergeBaseOf(snapshot.docId)),
      async read(docId) {
        const result = await store.read(docId)
        if (!result.ok) return result
        const base = result.parts.find((part) => part.name === BASE_PART)
        // One window restores one copy at a time; an abandoned read must not pile up.
        bases.clear()
        incomplete.clear()
        if (base && base.data) bases.set(result.entry.docId, Buffer.from(base.data))
        else if (base && base.ref) {
          const bytes = await fs.readFile(base.ref.path).catch(() => null)
          if (bytes && base.ref.stamp && hashBytes(bytes) === base.ref.stamp.sha256) bases.set(result.entry.docId, bytes)
          else incomplete.add(result.entry.docId)
        }
        return { ...result, parts: result.parts.filter((part) => part !== base) }
      },
    }
    return wrapped
  }
  return {
    stores: { ...stores, recoveryStore },
    /** The package of a copy that was just read (once), or null. */
    takeBase(docId) {
      const base = bases.get(docId) || null
      bases.delete(docId)
      return base
    },
    /** Whether the copy that was just read came without its original package (once). */
    lostBase: (docId) => incomplete.delete(docId),
  }
}

module.exports = { BASE_PART, recoveryStoresWithBase }
