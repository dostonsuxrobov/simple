'use strict'

const crypto = require('node:crypto')
const fs = require('node:fs/promises')
const path = require('node:path')
const { promisify } = require('node:util')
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
 * The copies of a password-protected workbook are encrypted with a key made from its password:
 * every part, and in this one the salt, which parts are text and the details of the copy.
 */
const PROTECTION_PART = 'protection.json'
const deriveKey = promisify(crypto.scrypt)

async function createKeys(password, salt = crypto.randomBytes(16)) {
  const bytes = await deriveKey(password, salt, 64, { N: 32768, r: 8, p: 1, maxmem: 64 * 1024 * 1024 })
  return { password, salt, key: bytes.subarray(0, 32), nonceKey: bytes.subarray(32) }
}

/** The nonce comes from the content, so a part that did not change is not written again. */
function seal(keys, name, data) {
  const nonce = crypto.createHmac('sha256', keys.nonceKey).update(`${name}\0`).update(data).digest().subarray(0, 12)
  const cipher = crypto.createCipheriv('aes-256-gcm', keys.key, nonce).setAAD(Buffer.from(name))
  const body = [cipher.update(data), cipher.final()]
  return Buffer.concat([nonce, cipher.getAuthTag(), ...body])
}

function unseal(keys, name, sealed) {
  const decipher = crypto.createDecipheriv('aes-256-gcm', keys.key, sealed.subarray(0, 12)).setAAD(Buffer.from(name)).setAuthTag(sealed.subarray(12, 28))
  return Buffer.concat([decipher.update(sealed.subarray(28)), decipher.final()])
}

/**
 * @param {object} stores simple-io/stores.cjs
 * @param {(documentId: string) => Buffer|null} mergeBaseOf
 * @param {{maxPartBytes?: number, passwordOf?: (documentId: string) => string|null}} [options]
 */
function recoveryStoresWithBase(stores, mergeBaseOf, { maxPartBytes = MAX_PART_BYTES, passwordOf = () => null } = {}) {
  const bases = new Map()
  /** Copies read without the package they were written with. */
  const incomplete = new Set()
  /** The large package on disk for each document: { base, file, stamp }. */
  const kept = new Map()

  /** Keys of the protected documents of this window or of copies that were unlocked. */
  const keyring = new Map()
  const sealedBases = new WeakMap()

  async function sealSnapshot(snapshot, base, password) {
    let keys = keyring.get(snapshot.docId)
    if (!keys || keys.password !== password) {
      keys = await createKeys(password)
      keyring.set(snapshot.docId, keys)
    }
    const extra = snapshot.extra ?? snapshot.meta ?? null
    const texts = snapshot.parts.filter((part) => typeof part.data === 'string').map((part) => part.name)
    const parts = snapshot.parts.filter((part) => part.data !== undefined).map((part) => ({ name: part.name, data: seal(keys, part.name, Buffer.from(part.data)) }))
    parts.push({ name: PROTECTION_PART, data: JSON.stringify({ version: 1, salt: keys.salt.toString('base64'), details: seal(keys, PROTECTION_PART, Buffer.from(JSON.stringify({ texts, extra }))).toString('base64') }) })
    if (Buffer.isBuffer(base)) {
      let sealed = sealedBases.get(base)
      if (!sealed || sealed.keys !== keys) {
        sealed = { keys, bytes: seal(keys, BASE_PART, base) }
        sealedBases.set(base, sealed)
      }
      base = sealed.bytes
    }
    return { snapshot: { ...snapshot, parts, meta: undefined, extra: null }, base }
  }

  /** What the protection part holds, or null when the copy has another password. */
  function openDetails(keys, protection) {
    try {
      return JSON.parse(unseal(keys, PROTECTION_PART, Buffer.from(protection.details, 'base64')).toString('utf8'))
    } catch {
      return null
    }
  }

  const protectionOf = (result) => {
    const part = result.parts.find((item) => item.name === PROTECTION_PART)
    return part && part.data ? JSON.parse(String(part.data)) : null
  }

  /** The copy as it was before sealSnapshot. */
  function unsealResult(result, protection) {
    const keys = keyring.get(result.entry.docId)
    const details = keys && keys.salt.equals(Buffer.from(protection.salt, 'base64')) ? openDetails(keys, protection) : null
    if (!details) return { ok: false, code: 'LOCKED', message: 'This recovery copy is password-protected.' }
    try {
      const parts = result.parts.filter((part) => part.name !== PROTECTION_PART).map((part) => {
        if (!part.data) return part
        const data = unseal(keys, part.name, Buffer.from(part.data))
        return { ...part, data: details.texts.includes(part.name) ? data.toString('utf8') : data }
      })
      return { ...result, parts, extra: details.extra }
    } catch {
      return { ok: false, code: 'DAMAGED', reason: 'the encrypted content does not match its checksum' }
    }
  }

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
    const password = passwordOf(snapshot.docId)
    if (password) ({ snapshot, base } = await sealSnapshot(snapshot, base, password))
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
        let result = await store.read(docId)
        if (!result.ok) return result
        const protection = protectionOf(result)
        if (protection) result = unsealResult(result, protection)
        if (!result.ok) return result
        const base = result.parts.find((part) => part.name === BASE_PART)
        // One window restores one copy at a time; an abandoned read must not pile up.
        bases.clear()
        incomplete.clear()
        if (base && base.data) bases.set(result.entry.docId, Buffer.from(base.data))
        else if (base && base.ref) {
          let bytes = await fs.readFile(base.ref.path).catch(() => null)
          if (bytes && base.ref.stamp && hashBytes(bytes) !== base.ref.stamp.sha256) bytes = null
          if (bytes && protection) {
            try { bytes = unseal(keyring.get(result.entry.docId), BASE_PART, bytes) } catch { bytes = null }
          }
          if (bytes) bases.set(result.entry.docId, bytes)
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
    /**
     * Tries a password on a copy: 'open' (it has none), 'unlocked' (it can be read now),
     * 'locked' (no password given) or 'wrong'.
     */
    async unlock(docId, password) {
      const result = await stores.recoveryStore().read(docId)
      const protection = result.ok ? protectionOf(result) : null
      if (!protection) return 'open'
      if (!password) return 'locked'
      const keys = await createKeys(password, Buffer.from(protection.salt, 'base64'))
      if (!openDetails(keys, protection)) return 'wrong'
      keyring.set(docId, keys)
      return 'unlocked'
    },
    /** The password of a protected copy that was unlocked, or null. */
    passwordFor: (docId) => keyring.get(docId)?.password || null,
    forget: (docId) => keyring.delete(docId),
    /** Whether the copy that was just read came without its original package (once). */
    lostBase: (docId) => incomplete.delete(docId),
  }
}

module.exports = { BASE_PART, recoveryStoresWithBase }
