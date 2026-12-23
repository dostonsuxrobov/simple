'use strict'

// Passwords that only stop changes: of a protected sheet, of the workbook's structure and of the
// file itself (password to modify). Nothing is encrypted; the file holds a hash to compare with.
// Excel's is salted and spun (algorithmName / hashValue / saltValue / spinCount). It is slow on
// purpose, so it runs in the workbook worker.

const crypto = require('node:crypto')
const Encryptor = require('exceljs/lib/utils/encryptor')

const ALGORITHMS = { 'SHA-512': 'sha512', 'SHA-384': 'sha384', 'SHA-256': 'sha256', 'SHA-1': 'sha1', MD5: 'md5', MD4: 'md4', 'RIPEMD-160': 'ripemd160' }
const DEFAULT_SPIN_COUNT = 100000
const MAX_SPIN_COUNT = 10_000_000

function hashPassword(password) {
  const saltValue = crypto.randomBytes(16).toString('base64')
  const hashValue = Encryptor.convertPasswordToHash(String(password), 'sha512', saltValue, DEFAULT_SPIN_COUNT)
  return { algorithmName: 'SHA-512', hashValue, saltValue, spinCount: DEFAULT_SPIN_COUNT }
}

/**
 * Excel's legacy 16-bit sheet password hash (the `password="CC3D"` attribute written by Excel
 * 2007/2010, XlsxWriter, openpyxl and LibreOffice). Weak by design, but a file protected this
 * way must still ask for its password and keep it on save.
 */
function legacyPasswordHash(password) {
  const text = String(password)
  let hash = 0
  for (let index = 0; index < text.length; index += 1) {
    const value = text.charCodeAt(index) << (index + 1)
    hash ^= (value & 0x7fff) | (value >> 15)
  }
  hash ^= text.length
  hash ^= 0xce4b
  return (hash & 0xffff).toString(16).toUpperCase().padStart(4, '0')
}

/** The password part of <sheetProtection>, <workbookProtection> or <fileSharing>, under the names of the first. */
function passwordHashOf(protection) {
  if (!protection || typeof protection !== 'object') return null
  const of = (sheetName, workbookName) => protection[sheetName] ?? protection[workbookName]
  const hash = {
    algorithmName: String(of('algorithmName', 'workbookAlgorithmName') || ''),
    hashValue: String(of('hashValue', 'workbookHashValue') || ''),
    saltValue: String(of('saltValue', 'workbookSaltValue') || ''),
    spinCount: Math.trunc(Number(of('spinCount', 'workbookSpinCount')) || 0),
    legacy: String(protection.password ?? protection.workbookPassword ?? protection.reservationPassword ?? '').trim(),
    openDocument: protection.openDocumentPassword || null,
  }
  // A legacy hash of 0 means that there is no password.
  if (/^0+$/.test(hash.legacy)) hash.legacy = ''
  return hash.hashValue || hash.legacy || hash.openDocument ? hash : null
}

const unknownHash = (name) => Object.assign(new Error(`This password cannot be checked here${name ? `: it is stored as "${String(name).slice(0, 40)}", which is not supported` : ''}. Remove the protection in the program that made the file.`), { code: 'UNKNOWN_HASH' })

/** An OpenDocument protection key: a plain digest of the password (SHA-1, also of its older UTF-16 form, or SHA-256). */
function matchesOpenDocumentKey({ key, digest, secondDigest }, password) {
  const sum = (name, bytes) => crypto.createHash(name).update(bytes).digest()
  const [utf8, utf16] = ['utf8', 'utf16le'].map((encoding) => Buffer.from(password, encoding))
  const expected = Buffer.from(String(key), 'base64')
  const isSha1 = (uri) => /#sha1$/i.test(uri)
  let candidates
  if (/legacy-hash-excel$/i.test(digest) && (!secondDigest || isSha1(secondDigest))) {
    const legacy = Buffer.from(legacyPasswordHash(password), 'hex')
    candidates = [secondDigest ? sum('sha1', legacy) : legacy]
  } else if (secondDigest) throw unknownHash(secondDigest)
  else if (!digest || isSha1(digest)) candidates = [sum('sha1', utf16), sum('sha1', utf8)]
  else if (/#sha256$/i.test(digest)) candidates = [sum('sha256', utf8)]
  else throw unknownHash(digest)
  return candidates.some((candidate) => candidate.equals(expected))
}

/**
 * Whether `password` removes this protection (always when it has no password). Throws with the
 * code UNKNOWN_HASH when the file stores the password in a way that cannot be compared.
 */
function verifyPassword(protection, password) {
  const stored = passwordHashOf(protection)
  if (!stored) return true
  const text = String(password)
  if (!stored.hashValue) {
    if (stored.openDocument) return matchesOpenDocumentKey(stored.openDocument, text)
    if (!/^[0-9a-f]{1,4}$/i.test(stored.legacy)) throw unknownHash()
    const legacy = stored.legacy.toUpperCase().padStart(4, '0')
    // Excel 97-2003 used the first 15 letters.
    return [text, text.slice(0, 15)].some((candidate) => legacyPasswordHash(candidate) === legacy)
  }
  const algorithm = ALGORITHMS[stored.algorithmName.toUpperCase()]
  if (!algorithm || !crypto.getHashes().includes(algorithm)) throw unknownHash(stored.algorithmName || 'an unnamed hash')
  if (stored.spinCount < 0 || stored.spinCount > MAX_SPIN_COUNT) throw unknownHash(`${stored.algorithmName}, ${stored.spinCount} rounds`)
  const computed = Buffer.from(Encryptor.convertPasswordToHash(text, algorithm, stored.saltValue, stored.spinCount), 'base64')
  const expected = Buffer.from(stored.hashValue, 'base64')
  return computed.length === expected.length && crypto.timingSafeEqual(computed, expected)
}

function registerProtectionHandlers(ipcMain, options = {}) {
  const { assertTrustedSender = () => {}, hash = hashPassword, verify = verifyPassword } = options
  ipcMain.handle('protection:hash', (event, password) => {
    assertTrustedSender(event)
    if (typeof password !== 'string' || !password || password.length > 255) throw new Error('Passwords can be 1 to 255 characters.')
    return hash(password)
  })
  ipcMain.handle('protection:verify', (event, input) => {
    assertTrustedSender(event)
    return verify(input && input.protection, input && typeof input.password === 'string' ? input.password : '')
  })
}

let protectionPatched = false

/**
 * ExcelJS 4.4 reads only the modern hash attributes of <sheetProtection>; the legacy
 * `password` attribute was dropped on open, so any password unprotected the sheet and the
 * saved file lost it. Keep it on read and write it back while no modern hash replaces it.
 * It also reads only "1" and "0", so sheet="true" (valid, and written by some programs) opened
 * the sheet without its protection.
 */
function installProtectionPatches() {
  if (protectionPatched) return
  protectionPatched = true
  const SheetProtectionXform = require('exceljs/lib/xlsx/xform/sheet/sheet-protection-xform')
  const proto = SheetProtectionXform.prototype
  const originalParseOpen = proto.parseOpen
  const withDigits = (node) => ({ ...node, attributes: Object.fromEntries(Object.entries(node.attributes || {}).map(([key, value]) => [key, value === 'true' ? '1' : value === 'false' ? '0' : value])) })
  const cellProto = require('exceljs/lib/xlsx/xform/style/protection-xform').prototype
  const originalCellParseOpen = cellProto.parseOpen
  cellProto.parseOpen = function parseOpen(node) { return originalCellParseOpen.call(this, withDigits(node)) }
  proto.parseOpen = function parseOpen(node) {
    const handled = originalParseOpen.call(this, node && node.name === this.tag ? withDigits(node) : node)
    if (handled && this.model && Number.isNaN(this.model.spinCount)) this.model.spinCount = 0
    if (handled && node && node.name === this.tag && this.model && !this.model.hashValue) {
      const legacy = node.attributes && node.attributes.password
      if (typeof legacy === 'string' && legacy.trim()) this.model.password = legacy.trim().toUpperCase().slice(0, 100)
      if (node.attributes.hashValue) this.model.hashValue = node.attributes.hashValue
    }
    return handled
  }
  const originalRender = proto.render
  proto.render = function render(xmlStream, model) {
    const legacy = model && model.sheet && !model.hashValue && typeof model.password === 'string' && model.password
      ? model.password
      : null
    if (!legacy) return originalRender.call(this, xmlStream, model)
    const stream = Object.create(xmlStream)
    stream.leafNode = (tag, attributes, text) => xmlStream.leafNode(tag, { password: legacy, ...(attributes || {}) }, text)
    return originalRender.call(this, stream, model)
  }
}

module.exports = { registerProtectionHandlers, passwordHashOf, hashPassword, verifyPassword, legacyPasswordHash, installProtectionPatches }
