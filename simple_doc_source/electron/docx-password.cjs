'use strict'

// Password-protected Word files (MS-OFFCRYPTO): an OLE container with the encrypted DOCX
// inside. The ciphers come from officecrypto-tool; this file tells a wrong password from a
// damaged file, bounds the work a file can ask for, and adds the container parts Word
// writes. Nothing here touches the disk or keeps a password.

const crypto = require('node:crypto')
const CFB = require('cfb')
const agile = require('officecrypto-tool/src/crypto/ecma376_agile')
const standard = require('officecrypto-tool/src/crypto/ecma376_standard')

const MAX_PASSWORD_LENGTH = 255
// The largest count the format allows; more would only keep the app busy.
const MAX_SPIN_COUNT = 10_000_000
const OLE_SIGNATURE = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
const PACKAGE_STREAM = Buffer.from('EncryptedPackage', 'utf16le')

const failure = (code, message) => Object.assign(new Error(message), { code })
const wrongPassword = () => failure('WRONG_PASSWORD', 'The password is not correct.')
const damaged = () => failure('PROTECTED_DAMAGED', 'This password-protected document is damaged or incomplete.')
const unsupported = () => failure('PROTECTED_UNSUPPORTED', 'This document is protected in a way Simple can’t open. Open it in Word, save it with a password or without protection, and try again.')

const hash = (algorithm, ...parts) => crypto.createHash(algorithm).update(Buffer.concat(parts)).digest()

/** Whether these bytes are an encrypted Office package (not a Word 97-2003 file). */
function isProtectedPackage(bytes) {
  return bytes.length > 512 && bytes.subarray(0, 8).equals(OLE_SIGNATURE) && bytes.includes(PACKAGE_STREAM)
}

/**
 * The library's cipher code with the slow password hash run once per salt; it would
 * otherwise repeat the same 100,000 rounds for each of the three keys of a file.
 */
function passwordCipher() {
  const spun = new Map()
  return Object.assign(Object.create(agile), {
    convertPasswordToKey(password, algorithm, salt, spinCount, keyBits, blockKey) {
      const id = salt.toString('hex')
      let value = spun.get(id)
      if (!value) {
        value = hash(algorithm, salt, Buffer.from(password, 'utf16le'))
        const round = Buffer.alloc(4 + value.length)
        for (let index = 0; index < spinCount; index += 1) {
          round.writeUInt32LE(index, 0)
          value.copy(round, 4)
          value = crypto.createHash(algorithm).update(round).digest()
        }
        spun.set(id, value)
      }
      const key = Buffer.alloc(keyBits / 8, 0x36)
      hash(algorithm, value, blockKey).copy(key)
      return key
    },
  })
}

async function openAgile(info, encrypted, password) {
  const cipher = passwordCipher()
  // A file can also be readable with certificates; the library expects the password entry alone.
  const xml = info.subarray(8).toString('utf8').replace(/<keyEncryptor\b[^>]*keyEncryptor\/certificate"[\s\S]*?<\/keyEncryptor>/g, '')
  const encryptionInfoBuffer = Buffer.concat([info.subarray(0, 8), Buffer.from(xml, 'utf8')])
  const { key, package: content } = await cipher.parseEncryptionInfo(encryptionInfoBuffer)
  if (!(Number(key.spinCount) >= 0 && Number(key.spinCount) <= MAX_SPIN_COUNT)) throw unsupported()
  if (![key, content].every((part) => part.cipherAlgorithm === 'AES' && part.cipherChaining === 'ChainingModeCBC')) throw unsupported()
  if (!cipher.verifyPassword(password, { key })) throw wrongPassword()
  return cipher.decrypt({ encryptionInfoBuffer, encryptedPackageBuffer: encrypted }, password)
}

function openStandard(info, encrypted, password) {
  const bits = { 0x660e: 128, 0x660f: 192, 0x6610: 256 }[info.readUInt32LE(20)]
  if (!bits) throw unsupported()
  // Version and flags, the header with its length in front, the salt size, then the verifier.
  const verifier = info.subarray(12 + info.readUInt32LE(8) + 4)
  if (verifier.length < 68) throw damaged()
  // The library decrypts AES-128 only, so just its password step is used.
  const key = standard.convertPasswordToKey(password, null, null, null, bits, 16, verifier.subarray(0, 16))
  const open = (value) => {
    const cipher = crypto.createDecipheriv(`aes-${bits}-ecb`, key, null).setAutoPadding(false)
    return Buffer.concat([cipher.update(value), cipher.final()])
  }
  if (!open(verifier.subarray(36, 68)).subarray(0, 20).equals(hash('sha1', open(verifier.subarray(16, 32))))) throw wrongPassword()
  const body = encrypted.subarray(8)
  return open(body.subarray(0, body.length - body.length % 16)).subarray(0, encrypted.readUInt32LE(0))
}

/** The DOCX inside. Errors have a `code`: WRONG_PASSWORD, PROTECTED_DAMAGED or PROTECTED_UNSUPPORTED. */
async function decryptPackage(bytes, password) {
  if (typeof password !== 'string' || !password) throw wrongPassword()
  try {
    const container = CFB.read(bytes, { type: 'buffer' })
    const stream = (name) => {
      const entry = CFB.find(container, name)
      return entry && entry.type === 2 ? Buffer.from(entry.content) : null
    }
    const encrypted = stream('/EncryptedPackage')
    const info = stream('/EncryptionInfo')
    // Rights management (an organization's server holds the key) has no password at all.
    if (encrypted && !info) throw unsupported()
    if (!encrypted || info.length < 8 || encrypted.length < 8 || encrypted.readUInt32LE(0) > encrypted.length - 8) throw damaged()
    const [major, minor] = [info.readUInt16LE(0), info.readUInt16LE(2)]
    if (major === 4 && minor === 4) return await openAgile(info, encrypted, password)
    if ([2, 3, 4].includes(major) && minor === 2) return openStandard(info, encrypted, password)
    throw unsupported()
  } catch (error) {
    throw /^(?:WRONG_PASSWORD|PROTECTED_)/.test(error?.code ?? '') ? error : damaged()
  }
}

const uint32 = (...values) => {
  const buffer = Buffer.alloc(values.length * 4)
  values.forEach((value, index) => buffer.writeUInt32LE(value, index * 4))
  return buffer
}
/** A length-prefixed UTF-16 string, padded to four bytes. */
const text = (value) => {
  const bytes = Buffer.from(value, 'utf16le')
  return Buffer.concat([uint32(bytes.length), bytes, Buffer.alloc(-bytes.length & 3)])
}

/** The streams that say how the package is encrypted: the format requires them, the library leaves them out. */
function dataSpaces() {
  const versions = uint32(1, 1, 1)
  const reference = Buffer.concat([uint32(1, 0), text('EncryptedPackage'), text('StrongEncryptionDataSpace')])
  const transform = Buffer.concat([uint32(1), text('{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}')])
  return {
    'Version': Buffer.concat([text('Microsoft.Container.DataSpaces'), versions]),
    'DataSpaceMap': Buffer.concat([uint32(8, 1, reference.length + 4), reference]),
    'DataSpaceInfo/StrongEncryptionDataSpace': Buffer.concat([uint32(8, 1), text('StrongEncryptionTransform')]),
    'TransformInfo/StrongEncryptionTransform/\x06Primary': Buffer.concat([uint32(transform.length + 4), transform, text('Microsoft.Container.EncryptionTransform'), versions, uint32(0, 0, 0, 4)]),
  }
}

/** Encrypts a DOCX the way current Word does (AES-256, SHA-512). */
function encryptPackage(bytes, password) {
  if (typeof password !== 'string' || !password || password.length > MAX_PASSWORD_LENGTH) throw new Error(`A password has 1 to ${MAX_PASSWORD_LENGTH} characters.`)
  const container = CFB.read(passwordCipher().encrypt(bytes, password), { type: 'buffer' })
  for (const [name, content] of Object.entries(dataSpaces())) CFB.utils.cfb_add(container, `/\x06DataSpaces/${name}`, content)
  return Buffer.from(CFB.write(container, { type: 'buffer' }))
}

module.exports = { MAX_PASSWORD_LENGTH, damaged, decryptPackage, encryptPackage, isProtectedPackage, unsupported, wrongPassword }
