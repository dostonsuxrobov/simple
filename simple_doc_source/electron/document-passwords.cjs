'use strict'

const crypto = require('node:crypto')
const { sniffDocumentBytes } = require('./docx-files.cjs')

// Loaded with the first file that needs one of them.
const docxPassword = () => require('./docx-password.cjs')
const docPassword = () => require('./doc-password.cjs')
const odfPassword = () => require('./simple-io/odf-password.cjs')

const sha256 = (bytes) => crypto.createHash('sha256').update(bytes).digest('hex')

/**
 * Null for a file without a password; what is inside one with a password ('word', 'doc' or
 * 'odt'); or that the (right) password is still needed.
 */
async function unlockDocument(bytes, password) {
  let kind = null
  let decrypt
  if (bytes[0] === 0xd0) {
    if (docxPassword().isProtectedPackage(bytes)) [kind, decrypt] = ['word', docxPassword().decryptPackage]
    else if (docPassword().isProtectedDoc(bytes)) [kind, decrypt] = ['doc', docPassword().decryptDoc]
  } else if (['odt', 'odf'].includes(sniffDocumentBytes(bytes)) && await odfPassword().isEncryptedOdf(bytes)) [kind, decrypt] = ['odt', odfPassword().decryptOdf]
  if (!kind) return null
  if (typeof password !== 'string') return { locked: true }
  try {
    return { kind, data: await decrypt(bytes, password) }
  } catch (error) {
    if (error.code === 'WRONG_PASSWORD') return { locked: true, wrongPassword: true }
    throw error
  }
}

/**
 * The passwords of the protected documents that are open, in memory only. A page holds
 * just the id of its document's entry and hands it over with every save, so a save can
 * never use another document's password or lose the protection unnoticed.
 */
function createDocumentPasswords(loadCipher = docxPassword) {
  const entries = new Map()

  function get(owner, id) {
    if (!id) return null
    const entry = entries.get(id)
    if (!entry || entry.owner !== owner) throw new Error('Simple no longer has the password of this document, so nothing was written. Export it as a Word document or PDF, or open it again.')
    return entry
  }

  function add(entry) {
    const id = crypto.randomUUID()
    entries.set(id, entry)
    return id
  }

  return {
    get,
    /** A document that was opened with its password. */
    opened: (owner, password, plain) => add({ password, owner, plainHash: sha256(plain), pending: false }),
    /** A new password. Until it is saved the file has the old one, so even an unchanged document is written again. */
    replace(owner, password, previousId = null) {
      const { MAX_PASSWORD_LENGTH } = loadCipher()
      if (typeof password !== 'string' || !password || password.length > MAX_PASSWORD_LENGTH) throw new Error(`A password has 1 to ${MAX_PASSWORD_LENGTH} characters.`)
      return add({ password, owner, plainHash: get(owner, previousId)?.plainHash ?? null, pending: true })
    },
    saved(entry, plain) {
      entry.plainHash = sha256(plain)
      entry.pending = false
    },
    /** Forgets the passwords of a window's earlier documents (all of them without an id). */
    forget(owner, keepId = null) {
      for (const [id, entry] of entries) if (entry.owner === owner && id !== keepId) entries.delete(id)
    },
    /** The encrypted file for a document, opened once more to be sure that its password works. */
    async seal(data, entry) {
      try {
        const { encryptPackage, decryptPackage } = loadCipher()
        const sealed = encryptPackage(Buffer.from(data), entry.password)
        if (sha256(await decryptPackage(sealed, entry.password)) !== sha256(data)) throw new Error('The encrypted copy differs.')
        return sealed
      } catch (error) {
        throw Object.assign(new Error('The document could not be protected with its password, so nothing was written.', { cause: error }), { code: 'PROTECTION_FAILED' })
      }
    },
  }
}

module.exports = { createDocumentPasswords, unlockDocument }
