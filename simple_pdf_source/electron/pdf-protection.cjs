'use strict'

// Keeps the protection of a PDF while it is edited. pdf-lib works on an unencrypted copy in
// memory; what is kept beside it is an "envelope": the original with its pages taken out, so
// only its encryption is left. Saving puts the edited document into the envelope. Both
// passwords, the restrictions and the kind of encryption stay as they were, also when only the
// password to open is known. The envelope also holds the key of the recovery copies, so any
// password of the document opens them and nothing is written to disk in the clear.

const crypto = require('node:crypto')
const { codedError } = require('./pdf-problems.cjs')
const { PERMISSIONS, protect } = require('./document-tools.cjs')
const { hasEncryptionDictionary, loadMupdf } = require('./pdf-unlock.cjs')

const EVERY_PERMISSION = Object.values(PERMISSIONS).reduce((all, bits) => all | bits, 0)
/** The permission bit for changing the content; the other one of "edit" is about moving pages. */
const MODIFY = 8
const OWNER = 4
const RECOVERY_KEY = 'SimpleRecoveryKey'

const bytesOf = (buffer) => new Uint8Array(buffer.asUint8Array())

/** Opens an encrypted PDF; null when the password is wrong. `owner`: it was opened with full rights. */
async function authenticated(data, password) {
  const mupdf = await loadMupdf()
  const document = mupdf.Document.openDocument(data, 'application/pdf')
  // Asked first: MuPDF answers by trying an empty password, which would replace the key.
  const needsPassword = document.needsPassword()
  const level = document.authenticatePassword(String(password || ''))
  if (!level) { document.destroy(); return null }
  return { mupdf, document, needsPassword, owner: Boolean(level & OWNER) }
}

/** Puts `root` (and `info`) in place of what the document held; saving drops the rest. */
function replaceContent(document, root, info) {
  const trailer = document.getTrailer()
  trailer.put('Root', root)
  if (info) trailer.put('Info', info)
  else trailer.delete('Info')
}

function describe({ document, needsPassword, owner }) {
  const permissions = document.getTrailer().get('Encrypt').get('P').asNumber()
  return {
    needsPassword,
    owner,
    mayEdit: owner || (permissions & MODIFY) !== 0,
    // Somebody set restrictions, and this password is not the one that may change them.
    locked: !owner && (permissions & EVERY_PERMISSION) !== EVERY_PERMISSION,
  }
}

/**
 * What is needed to protect a later version of this PDF in the same way.
 * @returns {Promise<{ envelope: Uint8Array, recoveryKey: Buffer, needsPassword: boolean, owner: boolean, mayEdit: boolean, locked: boolean } | null>}
 */
async function readProtection(data, password = '') {
  const opened = await authenticated(data, password)
  if (!opened) return null
  const { document } = opened
  try {
    const about = describe(opened)
    const recoveryKey = crypto.randomBytes(32)
    const pages = document.newDictionary()
    pages.put('Type', document.newName('Pages'))
    pages.put('Kids', document.newArray())
    pages.put('Count', 0)
    const root = document.newDictionary()
    root.put('Type', document.newName('Catalog'))
    root.put('Pages', document.addObject(pages))
    root.put(RECOVERY_KEY, document.addStream(recoveryKey, {}))
    replaceContent(document, document.addObject(root), null)
    return { envelope: bytesOf(document.saveToBuffer('garbage=2,encrypt=keep')), recoveryKey, ...about }
  } finally {
    document.destroy()
  }
}

/** The protection of an envelope that a recovery copy kept; null when the password is wrong. */
async function openEnvelope(envelope, password = '') {
  const opened = await authenticated(envelope, password)
  if (!opened) return null
  try {
    const key = opened.document.getTrailer().get('Root').get(RECOVERY_KEY)
    if (!key.isStream()) throw codedError('RECOVERY_DAMAGED', 'The recovery copy is not complete.')
    return { envelope: new Uint8Array(envelope), recoveryKey: Buffer.from(bytesOf(key.readStream())), ...describe(opened) }
  } finally {
    opened.document.destroy()
  }
}

/** Whether this password may change what the document allows. */
async function hasFullRights({ envelope }, password) {
  const opened = await authenticated(envelope, password)
  opened?.document.destroy()
  return Boolean(opened?.owner)
}

/** The protection for new passwords and restrictions (see protect() in document-tools.cjs). */
async function newProtection(options = {}) {
  const mupdf = await loadMupdf()
  const document = new mupdf.PDFDocument()
  let empty
  try {
    document.insertPage(-1, document.addPage([0, 0, 10, 10], 0, document.newDictionary(), ''))
    empty = bytesOf(document.saveToBuffer(''))
  } finally {
    document.destroy()
  }
  const password = options.ownerPassword || options.openPassword
  return { protection: await readProtection(await protect(empty, options), password), password }
}

/** The document, encrypted as the envelope says, and opened once more to be sure that it is readable. */
async function seal(data, { envelope, password }) {
  let cause
  try {
    const opened = await authenticated(envelope, password)
    if (opened) {
      const { mupdf, document } = opened
      const source = mupdf.Document.openDocument(data, 'application/pdf')
      try {
        const pages = source.countPages()
        const trailer = source.getTrailer()
        const map = document.newGraftMap()
        const info = trailer.get('Info')
        replaceContent(document, map.graftObject(trailer.get('Root')), info.isNull() ? null : map.graftObject(info))
        const output = bytesOf(document.saveToBuffer('garbage=1,encrypt=keep'))
        const check = await authenticated(output, password)
        const readable = check && hasEncryptionDictionary(output) && check.document.countPages() === pages
        check?.document.destroy()
        if (readable) return output
      } finally {
        source.destroy()
        document.destroy()
      }
    }
  } catch (error) {
    cause = error
  }
  throw Object.assign(codedError('PROTECTION_FAILED', 'The PDF could not be protected with its password, so nothing was written.'), { cause })
}

/** Encrypts one part of a recovery copy. */
function sealRecovery(data, { recoveryKey }) {
  // Made from the content, so an unchanged part gives the same bytes and is not written to disk again.
  const vector = crypto.createHmac('sha256', recoveryKey).update(data).digest().subarray(0, 12)
  const cipher = crypto.createCipheriv('aes-256-gcm', recoveryKey, vector)
  return Buffer.concat([vector, cipher.update(data), cipher.final(), cipher.getAuthTag()])
}

function openRecovery(data, { recoveryKey }) {
  try {
    const cipher = crypto.createDecipheriv('aes-256-gcm', recoveryKey, data.subarray(0, 12))
    cipher.setAuthTag(data.subarray(-16))
    return Buffer.concat([cipher.update(data.subarray(12, -16)), cipher.final()])
  } catch {
    throw codedError('RECOVERY_DAMAGED', 'The recovery copy is not complete.')
  }
}

module.exports = { hasFullRights, newProtection, openEnvelope, openRecovery, readProtection, seal, sealRecovery }
