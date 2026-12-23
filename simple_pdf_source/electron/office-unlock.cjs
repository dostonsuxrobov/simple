'use strict'

// Word, Excel and OpenDocument files with a password, decrypted in memory. Also used by Combine
// in ../../simple/launcher.

const { codedError } = require('./pdf-problems.cjs')

const OLE_MAGIC = 'd0cf11e0a1b11ae1'
const ENCRYPTED_PACKAGE = Buffer.from('EncryptedPackage', 'utf16le')
const MAX_PASSWORD_LENGTH = 255
/** Excel's own password for workbooks that are encrypted without asking for one. */
const EXCEL_DEFAULT_PASSWORD = 'VelvetSweatshop'

/**
 * @param {Buffer} bytes
 * @returns {Promise<((password: string) => Promise<Buffer | null>) | null>} one attempt with a password, null
 *   from it when the password does not fit; null when the file is not encrypted
 */
async function officeOpener(bytes) {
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
      if (/password is incorrect/i.test(String(error?.message))) return null
      throw codedError('PROTECTED_UNSUPPORTED', bytes.includes(ENCRYPTED_PACKAGE)
        ? 'This file is damaged or encrypted in a way Simple can’t open, for example by an organisation’s rights management.'
        : 'This protected file is damaged or encrypted in a way Simple can’t open.')
    }
  }
}

module.exports = { EXCEL_DEFAULT_PASSWORD, officeOpener }
