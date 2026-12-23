'use strict'

// Workbook encryption (MS-OFFCRYPTO): password-protected .xlsx/.xlsm/.xlsb packages and old
// .xls files; .ods files are read by simple-io/odf-password.cjs. The formats come from officecrypto-tool. Around it, this file tells a wrong
// password from a damaged file, checks that the data is complete, and keeps the parts of an
// .xls (macros) that the library leaves out. Runs in the workbook worker.

const crypto = require('node:crypto')

/** Excel's built-in password: files that use it open without a question. */
const DEFAULT_PASSWORD = 'VelvetSweatshop'
const MAX_PASSWORD_LENGTH = 255
// The largest count the format allows; more would only keep the app busy.
const MAX_SPIN_COUNT = 10_000_000
const CFB_SIGNATURE = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
const PACKAGE_MARKERS = ['EncryptedPackage', 'EncryptionInfo'].map((name) => Buffer.from(name, 'utf16le'))
const BLOCK_KEYS = {
  verifierInput: Buffer.from('fea7d2763b4b9e79', 'hex'),
  verifierValue: Buffer.from('d7aa0f6d3061344e', 'hex'),
  packageKey: Buffer.from('146e0be7abacd0d6', 'hex'),
  hmacKey: Buffer.from('5fb2ad010cb9e1f6', 'hex'),
  hmacValue: Buffer.from('a0677f02b22c8433', 'hex'),
}
const BIFF = { BOF: 0x809, EOF: 0x0a, FILE_PASS: 0x2f, WRITE_PROTECT: 0x86, BOUND_SHEET: 0x85 }
// Records that stay readable in an encrypted .xls: BOF, FilePass, UsrExcl, FileLock,
// InterfaceHdr, RRDInfo and RRDHead.
const BIFF_CLEAR = new Set([BIFF.BOF, BIFF.FILE_PASS, 404, 405, 225, 406, 312])

const failure = (code, message) => Object.assign(new Error(message), { code })
const wrongPassword = () => failure('WRONG_PASSWORD', 'The password is not correct.')
const damaged = () => failure('ENCRYPTED_DAMAGED', 'The password-protected file is damaged or incomplete.')
const unsupported = () => failure('ENCRYPTED_UNSUPPORTED', 'This workbook is encrypted in a way that is not supported.')
const hash = (algorithm, ...parts) => crypto.hash(algorithm, Buffer.concat(parts), 'buffer')
const sha256 = (bytes) => crypto.hash('sha256', bytes, 'hex')

function readContainer(buffer) {
  return require('xlsx').CFB.read(buffer, { type: 'buffer' })
}

function streamOf(container, ...names) {
  for (const name of names) {
    const entry = require('xlsx').CFB.find(container, name)
    if (entry && entry.type === 2) return entry
  }
  return null
}

/** The FilePass record of an .xls workbook stream: where its data starts, or null. */
function findFilePass(stream) {
  let offset = 0
  while (offset + 4 <= stream.length) {
    const type = stream.readUInt16LE(offset)
    const size = stream.readUInt16LE(offset + 2)
    if (type === BIFF.FILE_PASS) return { offset: offset + 4, size }
    // It directly follows the first record, or the write-protection mark after that.
    if (offset > 0 && type !== BIFF.WRITE_PROTECT) return null
    offset += 4 + size
  }
  return null
}

const workbookStream = (container) => streamOf(container, '/Workbook', '/Book')

function isEncrypted(buffer) {
  if (buffer.length < 8 || !buffer.subarray(0, 8).equals(CFB_SIGNATURE)) return false
  const marked = PACKAGE_MARKERS.some((marker) => buffer.includes(marker))
  try {
    const container = readContainer(buffer)
    if (marked && streamOf(container, '/EncryptionInfo', '/EncryptedPackage')) return true
    const workbook = workbookStream(container)
    return Boolean(workbook && findFilePass(Buffer.from(workbook.content)))
  } catch {
    return marked
  }
}

/** Runs the password through the slow hash once; each key of the file is then one more step. */
function agilePasswordKeys({ hashAlgorithm, saltValue, spinCount, keyBits }, password) {
  let value = hash(hashAlgorithm, saltValue, Buffer.from(password, 'utf16le'))
  const round = Buffer.alloc(4 + value.length)
  for (let index = 0; index < spinCount; index += 1) {
    round.writeUInt32LE(index, 0)
    value.copy(round, 4)
    value = crypto.hash(hashAlgorithm, round, 'buffer')
  }
  return (blockKey) => {
    const key = Buffer.alloc(keyBits / 8, 0x36)
    hash(hashAlgorithm, value, blockKey).copy(key)
    return key
  }
}

async function decryptAgile(info, encrypted, password) {
  const agile = require('officecrypto-tool/src/crypto/ecma376_agile')
  // A file can also be readable with certificates; the library expects the password entry alone.
  const xml = info.subarray(8).toString('utf8').replace(/<keyEncryptor\b[^>]*keyEncryptor\/certificate"[\s\S]*?<\/keyEncryptor>/g, '')
  let parsed
  try {
    parsed = await agile.parseEncryptionInfo(Buffer.concat([info.subarray(0, 8), Buffer.from(xml, 'utf8')]))
  } catch {
    throw damaged()
  }
  const { key, package: data } = parsed
  if (!(key.spinCount >= 0 && key.spinCount <= MAX_SPIN_COUNT)) throw unsupported()
  if (![key, data].every((part) => part.cipherAlgorithm === 'AES' && part.cipherChaining === 'ChainingModeCBC' && crypto.getHashes().includes(String(part.hashAlgorithm).toLowerCase()))) throw unsupported()
  const keyFor = agilePasswordKeys(key, password)
  const open = (blockKey, value) => agile.crypt(false, key.cipherAlgorithm, key.cipherChaining, keyFor(blockKey), key.saltValue, value)
  const expected = hash(key.hashAlgorithm, open(BLOCK_KEYS.verifierInput, key.encryptedVerifierHashInput))
  if (!open(BLOCK_KEYS.verifierValue, key.encryptedVerifierHashValue).subarray(0, expected.length).equals(expected)) throw wrongPassword()

  if (encrypted.length < 8 || Number(encrypted.readBigUInt64LE(0)) > encrypted.length - 8) throw damaged()
  const packageKey = open(BLOCK_KEYS.packageKey, key.encryptedKeyValue)
  let intact = true
  const [hmacKey, hmacValue] = ['encryptedHmacKey', 'encryptedHmacValue'].map((name) => new RegExp(`\\b${name}="([^"]+)"`).exec(xml)?.[1])
  if (hmacKey && hmacValue) {
    const unwrap = (value, blockKey) => agile.crypt(false, data.cipherAlgorithm, data.cipherChaining, packageKey, agile.createIV(data.hashAlgorithm, data.saltValue, data.blockSize, blockKey), Buffer.from(value, 'base64'))
    const actual = agile.hmac(data.hashAlgorithm, unwrap(hmacKey, BLOCK_KEYS.hmacKey).subarray(0, hash(data.hashAlgorithm, Buffer.alloc(0)).length), encrypted)
    intact = unwrap(hmacValue, BLOCK_KEYS.hmacValue).subarray(0, actual.length).equals(actual)
  }
  const bytes = agile.cryptPackage(false, data.cipherAlgorithm, data.cipherChaining, data.hashAlgorithm, data.blockSize, data.saltValue, packageKey, encrypted)
  return { bytes, intact }
}

function decryptStandard(info, encrypted, password) {
  // Version and flags, the header with its length in front, then the verifier.
  const bits = { 0x660e: 128, 0x660f: 192, 0x6610: 256 }[info.readUInt32LE(20)]
  if (!bits) throw unsupported()
  const verifier = info.subarray(12 + info.readUInt32LE(8) + 4)
  const salt = verifier.subarray(0, 16)
  // The library reads AES-128 only, so just its password step is used.
  const key = require('officecrypto-tool/src/crypto/ecma376_standard').convertPasswordToKey(password, null, null, null, bits, 16, salt)
  const open = (value) => {
    const cipher = crypto.createDecipheriv(`aes-${bits}-ecb`, key, null).setAutoPadding(false)
    return Buffer.concat([cipher.update(value), cipher.final()])
  }
  const expected = hash('sha1', open(verifier.subarray(16, 32)))
  if (!open(verifier.subarray(36, 68)).subarray(0, 20).equals(expected)) throw wrongPassword()
  const length = encrypted.length < 8 ? Infinity : Number(encrypted.readBigUInt64LE(0))
  if (length > encrypted.length - 8) throw damaged()
  const body = encrypted.subarray(8)
  return { bytes: open(body.subarray(0, body.length - body.length % 16)).subarray(0, length), intact: true }
}

/** XOR obfuscation. The library's own loop copies the whole file for every byte. */
function decryptXor(stream, password) {
  const xor = require('officecrypto-tool/src/crypto/xor_obfuscation')
  // The password of this format is one byte per letter, and only its first 15 letters count
  // (MS-OFFCRYPTO 2.3.7: "Passwords are truncated to 15 characters").
  const letters = [...Array(Math.min(password.length, 15)).keys()].map((index) => password.charCodeAt(index)).map((code) => String.fromCharCode(code & 0xff || code >> 8)).join('')
  const filePass = findFilePass(stream)
  const verifier = stream.readUInt16LE(filePass.offset + filePass.size - 2)
  if (!xor.verifyPassword(letters, verifier)) throw wrongPassword()
  const rotate = (value, bits) => ((value << bits) | (value >> (8 - bits))) & 0xff
  const keys = [...xor.decrypt(letters, Buffer.alloc(16), Array(16).fill(-1))].map((value) => rotate(value, 5))
  const output = Buffer.from(stream)
  for (let offset = 0; offset + 4 <= stream.length;) {
    const type = stream.readUInt16LE(offset)
    const size = stream.readUInt16LE(offset + 2)
    const start = offset + 4
    if (type === 0 && size === 0) break
    if (!BIFF_CLEAR.has(type)) {
      const end = Math.min(size, stream.length - start)
      for (let index = type === BIFF.BOUND_SHEET ? 4 : 0; index < end; index += 1) output[start + index] = rotate(stream[start + index] ^ keys[(start + size + index) % 16], 3)
    }
    offset = start + size
  }
  // The mark that the file is encrypted; its length stays, because other records hold offsets.
  output.fill(0, filePass.offset - 4, filePass.offset - 2)
  output.fill(0, filePass.offset, filePass.offset + filePass.size)
  return output
}

async function decryptBinary(buffer, container, password) {
  const entry = workbookStream(container)
  const stream = Buffer.from(entry.content)
  const filePass = findFilePass(stream)
  const oldFormat = stream.readUInt16LE(4) !== 0x600
  const type = oldFormat ? 0 : stream.readUInt16LE(filePass.offset)
  let decrypted
  if (type === 0) decrypted = decryptXor(stream, password)
  else {
    try {
      const output = await require('officecrypto-tool').decrypt(buffer, { password })
      decrypted = Buffer.from(streamOf(readContainer(output), '/Workbook').content)
    } catch (error) {
      if (/password is incorrect/i.test(error.message)) throw wrongPassword()
      throw /unsupported/i.test(error.message) ? unsupported() : damaged()
    }
  }
  // The library's file holds the cells only. The other streams (macros) are not encrypted.
  entry.content = decrypted
  entry.size = decrypted.length
  return { bytes: Buffer.from(require('xlsx').CFB.write(container, { type: 'buffer' })), intact: true }
}

const isZip = (buffer) => buffer.length > 4 && buffer.readUInt32LE(0) === 0x04034b50

/** An .ods whose parts are encrypted. The other formats are recognized by isEncrypted. */
function isEncryptedOpenDocument(buffer) {
  return isZip(buffer) && require('./simple-io/odf-password.cjs').isEncryptedOdf(buffer)
}

/** Whether a password can open this encrypted .ods at all; the alternative is a certificate. */
async function openDocumentTakesPassword(buffer) {
  const manifest = await (await require('jszip').loadAsync(buffer)).file('META-INF/manifest.xml').async('string')
  return /key-derivation-name\s*=\s*["'][^"']*(?:pbkdf2|argon2id)/i.test(manifest)
}

async function decryptOpenDocument(buffer, password) {
  try {
    return { bytes: await require('./simple-io/odf-password.cjs').decryptOdf(buffer, password), intact: true }
  } catch (error) {
    if (error.code === 'PROTECTED_UNSUPPORTED') throw failure('ENCRYPTED_UNSUPPORTED', error.message)
    throw error.code === 'WRONG_PASSWORD' ? wrongPassword() : damaged()
  }
}

/**
 * The plain file inside a password-protected one. Errors have a `code`: WRONG_PASSWORD,
 * ENCRYPTED_DAMAGED or ENCRYPTED_UNSUPPORTED. `intact` is false when the file's own
 * integrity check does not match its content.
 */
async function decryptWorkbook(buffer, password) {
  if (typeof password !== 'string' || !password) throw wrongPassword()
  if (isZip(buffer)) return decryptOpenDocument(buffer, password)
  try {
    const container = readContainer(buffer)
    const info = streamOf(container, '/EncryptionInfo')
    const encrypted = streamOf(container, '/EncryptedPackage')
    if (!info && !encrypted && workbookStream(container)) return await decryptBinary(buffer, container, password)
    if (!info || !encrypted || info.content.length < 8) throw damaged()
    const infoBytes = Buffer.from(info.content)
    const [major, minor] = [infoBytes.readUInt16LE(0), infoBytes.readUInt16LE(2)]
    if (major === 4 && minor === 4) return await decryptAgile(infoBytes, Buffer.from(encrypted.content), password)
    if ([2, 3, 4].includes(major) && minor === 2) return decryptStandard(infoBytes, Buffer.from(encrypted.content), password)
    throw unsupported()
  } catch (error) {
    throw error && error.code && /^(WRONG_PASSWORD|ENCRYPTED_)/.test(error.code) ? error : damaged()
  }
}

/** Encrypts an Excel package the way current Excel does (AES-256, SHA-512). */
function encryptWorkbook(bytes, password) {
  if (typeof password !== 'string' || !password || password.length > MAX_PASSWORD_LENGTH) throw new Error(`A password has 1 to ${MAX_PASSWORD_LENGTH} characters.`)
  return require('officecrypto-tool').encrypt(bytes, { password })
}

/** Throws unless `encrypted` opens with `password` and holds exactly the expected bytes. */
async function verifyEncryptedWorkbook(encrypted, password, expectedSha256) {
  const { bytes, intact } = await decryptWorkbook(encrypted, password)
  if (!intact || sha256(bytes) !== expectedSha256) throw new Error('The password-protected copy could not be read back. The file was not changed.')
}

module.exports = { DEFAULT_PASSWORD, MAX_PASSWORD_LENGTH, isEncrypted, isEncryptedOpenDocument, openDocumentTakesPassword, decryptWorkbook, encryptWorkbook, verifyEncryptedWorkbook, sha256 }
