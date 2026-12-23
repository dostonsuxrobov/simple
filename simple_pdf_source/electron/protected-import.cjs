'use strict'

// Files with a password that are added to a PDF, compared with one or turned into one:
// decrypted in memory with the password the user types. A wrong password asks again.

const { codedError } = require('./pdf-problems.cjs')
const { EXCEL_DEFAULT_PASSWORD, officeOpener } = require('./office-unlock.cjs')
const { encryptedDocumentError, hasEncryptionDictionary, unlockPdf } = require('./pdf-unlock.cjs')

/**
 * @param {Buffer} bytes
 * @param {string} name
 * @param {(name: string, wrong: boolean) => Promise<string | null>} [ask] null: the user cancelled
 * @returns {Promise<{ data: Buffer | Uint8Array, unlocked: boolean }>}
 */
async function readProtected(bytes, name, ask) {
  const isPdf = hasEncryptionDictionary(bytes)
  const open = isPdf ? async (password) => (await unlockPdf(bytes, password)).data || null : await officeOpener(bytes)
  if (!open) return { data: bytes, unlocked: false }
  // Restrictions alone do not keep a PDF from being read.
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
