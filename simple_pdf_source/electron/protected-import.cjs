'use strict'

// Files with a password that are added to a PDF, compared with one or turned into one:
// decrypted in memory with the password the user types. A wrong password asks again.

const { codedError } = require('./pdf-problems.cjs')
const { encryptedDocumentError, hasEncryptionDictionary, unlockPdf } = require('./pdf-unlock.cjs')

const OLE_MAGIC = 'd0cf11e0a1b11ae1'
const ENCRYPTED_PACKAGE = Buffer.from('EncryptedPackage', 'utf16le')
const MAX_PASSWORD_LENGTH = 255
/** Excel's own password for workbooks that are encrypted without asking for one. */
const EXCEL_DEFAULT_PASSWORD = 'VelvetSweatshop'

/** One attempt: the plain bytes, or null when the password does not fit. */
async function opener(bytes) {
  if (hasEncryptionDictionary(bytes)) {
    return async (password) => (await unlockPdf(bytes, password)).data || null
  }
  if (bytes.subarray(0, 4).toString('hex') === '504b0304') {
    const { decryptOdf, isEncryptedOdf } = require('./simple-io/odf-password.cjs')
    if (!(await isEncryptedOdf(bytes))) return null
    return (password) => decryptOdf(bytes, password).catch((error) => {
      if (error.code === 'WRONG_PASSWORD') return null
      throw error
    })
  }
  if (bytes.subarray(0, 8).toString('hex') !== OLE_MAGIC) return null
  const office = require('officecrypto-tool')
  let encrypted = false
  try { encrypted = office.isEncrypted(bytes) } catch { /* Not a file it knows. */ }
  if (!encrypted) return null
  return async (password) => {
    if (password.length > MAX_PASSWORD_LENGTH) return null
    try {
      return Buffer.from(await office.decrypt(bytes, { password }))
    } catch (error) {
      if (/password is incorrect|password error|incorrect password/i.test(String(error?.message))) return null
      throw codedError('PROTECTED_UNSUPPORTED', bytes.includes(ENCRYPTED_PACKAGE)
        ? 'This file is encrypted in a way Simple can’t open, for example with an organisation’s rights management.'
        : 'This protected file is damaged or encrypted in a way Simple can’t open.')
    }
  }
}

/**
 * @param {Buffer} bytes
 * @param {string} name
 * @param {(name: string, wrong: boolean) => Promise<string | null>} [ask] null: the user cancelled
 * @returns {Promise<{ data: Buffer | Uint8Array, unlocked: boolean }>}
 */
async function readProtected(bytes, name, ask) {
  const open = await opener(bytes)
  if (!open) return { data: bytes, unlocked: false }
  // Restrictions alone do not keep a PDF from being read.
  const isPdf = hasEncryptionDictionary(bytes)
  const free = await open(isPdf ? '' : EXCEL_DEFAULT_PASSWORD)
  if (free) return { data: free, unlocked: true }
  if (!ask && isPdf) throw await encryptedDocumentError(bytes, name)
  if (!ask) throw codedError('PASSWORD_REQUIRED', 'This file is password-protected. Open it and enter its password first.')
  for (let wrong = false; ; wrong = true) {
    const password = await ask(name, wrong)
    if (password === null) throw codedError('PASSWORD_REQUIRED', 'This file is password-protected, and no password was entered.')
    const data = password ? await open(password) : null
    if (data) return { data, unlocked: true }
  }
}

module.exports = { readProtected }
