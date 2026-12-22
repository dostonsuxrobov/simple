'use strict'

/**
 * Crash recovery keeps the page's workbook model (src/lib/workbook-recovery.ts). An XLSX save
 * also needs the package that model was imported from: it carries what the model does not
 * (macros, themes, the original chart and picture parts). Only this process has those bytes,
 * so they join each recovery copy here and are taken out again before a copy goes to the page.
 */
const BASE_PART = 'merge-base.xlsx'
/** A larger package is left out: the copy still restores, but saves as a newly built XLSX. */
const MAX_BASE_BYTES = 128 * 1024 * 1024

/**
 * @param {object} stores simple-io/stores.cjs
 * @param {(documentId: string) => Buffer|null} mergeBaseOf
 */
function recoveryStoresWithBase(stores, mergeBaseOf) {
  const bases = new Map()
  let wrapped = null
  let wrappedStore = null
  const recoveryStore = () => {
    const store = stores.recoveryStore()
    if (store === wrappedStore) return wrapped
    wrappedStore = store
    wrapped = {
      ...store,
      write(snapshot) {
        const base = mergeBaseOf(snapshot.docId)
        const usable = Buffer.isBuffer(base) && base.length <= MAX_BASE_BYTES
        const parts = snapshot.parts.filter((part) => part.name !== BASE_PART)
        return store.write({ ...snapshot, parts: usable ? [...parts, { name: BASE_PART, data: base }] : parts })
      },
      async read(docId) {
        const result = await store.read(docId)
        if (!result.ok) return result
        const base = result.parts.find((part) => part.name === BASE_PART)
        // One window restores one copy at a time; an abandoned read must not pile up.
        bases.clear()
        if (base && base.data) bases.set(result.entry.docId, Buffer.from(base.data))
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
  }
}

module.exports = { BASE_PART, recoveryStoresWithBase }
