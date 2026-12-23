// Vendored from simple/shared/electron/odf-password.cjs by simple/scripts/sync-shared.cjs. Do not edit here.
'use strict'

// Password-protected OpenDocument files (.odt, .ods and their templates), decrypted in memory.
// Two kinds exist: every part of the package encrypted by itself (ODF 1.2, all programs), and one
// "encrypted-package" that holds the whole document (LibreOffice 24.2 and later, Argon2id with
// AES-GCM). Nothing here touches the disk or keeps a password. The package has no way to say
// "wrong password" of its own, so a failed check of the first encrypted part is taken for one.
// jszip and hash-wasm come from the workspace this file is vendored to.

const crypto = require('node:crypto')
const zlib = require('node:zlib')

const MAX_PASSWORD_LENGTH = 255
const MAX_ITERATIONS = 10_000_000
const MAX_ARGON2 = { passes: 64, memoryKiB: 1024 * 1024, lanes: 64 }
const MAX_PLAIN_BYTES = 1024 * 1024 * 1024
const WHOLE_PACKAGE = 'encrypted-package'
const MANIFEST = 'META-INF/manifest.xml'

const failure = (code, message) => Object.assign(new Error(message), { code })
const wrongPassword = () => failure('WRONG_PASSWORD', 'The password is not correct.')
const damaged = () => failure('PROTECTED_DAMAGED', 'This password-protected document is damaged or incomplete.')
const unsupported = (detail) => failure('PROTECTED_UNSUPPORTED', detail || 'This document is encrypted in a way Simple can’t open.')
const hash = (algorithm, bytes) => crypto.createHash(algorithm).update(bytes).digest()

function decodeXml(value) {
  return value.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(amp|lt|gt|quot|apos));/gi, (_match, hex, decimal, name) => (
    name ? { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[name.toLowerCase()] : String.fromCodePoint(parseInt(hex || decimal, hex ? 16 : 10))
  ))
}

/** The attributes of the first `name` element (any prefix), by local name; null when there is none. */
function attributesOf(xml, name) {
  const tag = new RegExp(`<(?:[\\w.-]+:)?${name}\\b((?:[^>"']|"[^"]*"|'[^']*')*)>`).exec(xml)
  if (!tag) return null
  return Object.fromEntries([...tag[1].matchAll(/(?:[\w.-]+:)?([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map(([, key, double, single]) => [key, decodeXml(double ?? single)]))
}

/** The encrypted parts a manifest lists: Map of path → how it is encrypted. */
function encryptedEntries(manifest) {
  const entries = new Map()
  for (const [element] of manifest.matchAll(/<(?:[\w.-]+:)?file-entry\b(?:[^>"']|"[^"]*"|'[^']*')*?(?:\/>|>[\s\S]*?<\/(?:[\w.-]+:)?file-entry>)/g)) {
    const data = attributesOf(element, 'encryption-data')
    if (!data) continue
    entries.set(attributesOf(element, 'file-entry')['full-path'], {
      size: Number(attributesOf(element, 'file-entry').size),
      data,
      algorithm: attributesOf(element, 'algorithm') || {},
      derivation: attributesOf(element, 'key-derivation') || {},
      start: attributesOf(element, 'start-key-generation') || {},
    })
  }
  return entries
}

/** Whether these bytes are an OpenDocument package with encrypted parts (a cheap look, no unpacking of the parts). */
async function isEncryptedOdf(bytes) {
  const buffer = Buffer.from(bytes.buffer ?? bytes, bytes.byteOffset ?? 0, bytes.byteLength)
  if (buffer.length < 100 || buffer.readUInt32LE(0) !== 0x04034b50 || !buffer.includes(MANIFEST)) return false
  try {
    const manifest = await (await require('jszip').loadAsync(buffer)).file(MANIFEST)?.async('string')
    return Boolean(manifest) && encryptedEntries(manifest).size > 0
  } catch {
    return false
  }
}

const base64 = (value) => Buffer.from(String(value || ''), 'base64')

/** The key of one part. Parts made by one save share the slow step, so it runs once for each salt. */
async function deriveKey({ derivation, start }, password, cache) {
  const startAlgorithm = /sha256/i.test(start['start-key-generation-name'] || '') ? 'sha256' : 'sha1'
  const secret = hash(startAlgorithm, Buffer.from(password, 'utf8'))
  const length = Number(derivation['key-size']) || 16
  const salt = base64(derivation.salt)
  const name = String(derivation['key-derivation-name'] || '')
  if (length > 32) throw unsupported()
  if (/argon2id/i.test(name)) {
    const [passes, memoryKiB, lanes] = ['iterations', 'memory', 'lanes'].map((key) => Number(derivation[`argon2-${key}`]))
    if (!(passes >= 1 && passes <= MAX_ARGON2.passes && lanes >= 1 && lanes <= MAX_ARGON2.lanes && memoryKiB >= 8 * lanes && memoryKiB <= MAX_ARGON2.memoryKiB && salt.length >= 8)) throw unsupported()
    const id = `argon2id ${passes} ${memoryKiB} ${lanes} ${length} ${salt.toString('hex')}`
    if (!cache.has(id)) {
      const { argon2id } = require('hash-wasm')
      cache.set(id, argon2id({ password: secret, salt, parallelism: lanes, iterations: passes, memorySize: memoryKiB, hashLength: length, outputType: 'binary' }).then((key) => Buffer.from(key)))
    }
    return cache.get(id)
  }
  if (!/pbkdf2/i.test(name)) {
    // Without a derivation the key belongs to a certificate (OpenPGP), not to a password.
    throw unsupported('This document is encrypted for an OpenPGP certificate, not with a password. Open it in LibreOffice, save it with a password, and try again.')
  }
  const iterations = Number(derivation['iteration-count'])
  if (!(iterations >= 1 && iterations <= MAX_ITERATIONS) || !salt.length) throw unsupported()
  const id = `pbkdf2 ${startAlgorithm} ${iterations} ${length} ${salt.toString('hex')}`
  if (!cache.has(id)) {
    cache.set(id, new Promise((resolve, reject) => crypto.pbkdf2(secret, salt, iterations, length, 'sha1', (error, key) => (error ? reject(error) : resolve(key)))))
  }
  return cache.get(id)
}

function decryptBytes(bytes, algorithm, key) {
  const name = String(algorithm['algorithm-name'] || '')
  const vector = base64(algorithm['initialisation-vector'])
  if (/aes(128|192|256)-gcm/i.test(name)) {
    // The vector stands in front of the data and the authentication tag behind it.
    if (bytes.length < 28 || !bytes.subarray(0, 12).equals(vector)) throw damaged()
    const cipher = crypto.createDecipheriv(`aes-${key.length * 8}-gcm`, key, vector)
    cipher.setAuthTag(bytes.subarray(-16))
    try { return Buffer.concat([cipher.update(bytes.subarray(12, -16)), cipher.final()]) } catch { throw wrongPassword() }
  }
  if (/aes(128|192|256)-cbc/i.test(name)) {
    if (!bytes.length || bytes.length % 16 || vector.length !== 16) throw damaged()
    const cipher = crypto.createDecipheriv(`aes-${key.length * 8}-cbc`, key, vector).setAutoPadding(false)
    const plain = Buffer.concat([cipher.update(bytes), cipher.final()])
    const padding = plain.at(-1)
    // W3C padding: only the last byte counts, the ones before it are random.
    if (padding < 1 || padding > 16) throw wrongPassword()
    return plain.subarray(0, -padding)
  }
  if (/blowfish/i.test(name)) {
    if (vector.length !== 8) throw damaged()
    let cipher
    try { cipher = crypto.createDecipheriv('bf-cfb', key, vector) } catch { throw unsupported('This document uses the old Blowfish encryption, which is not available here.') }
    return Buffer.concat([cipher.update(bytes), cipher.final()])
  }
  throw unsupported()
}

/** Checks the digest over the first 1024 bytes of the packed data, where the manifest has one. */
function matchesChecksum(packed, data) {
  const type = String(data['checksum-type'] || '')
  if (!type) return true
  const algorithm = /sha256/i.test(type) ? 'sha256' : /sha512/i.test(type) ? 'sha512' : /sha1/i.test(type) ? 'sha1' : null
  if (!algorithm) throw unsupported()
  return hash(algorithm, packed.subarray(0, 1024)).equals(base64(data.checksum))
}

async function decryptEntry(bytes, entry, password, cache) {
  const packed = decryptBytes(bytes, entry.algorithm, await deriveKey(entry, password, cache))
  if (!matchesChecksum(packed, entry.data)) throw wrongPassword()
  try {
    return zlib.inflateRawSync(packed, { maxOutputLength: MAX_PLAIN_BYTES })
  } catch {
    throw entry.data['checksum-type'] ? damaged() : wrongPassword()
  }
}

/** The document without encryption. Errors have a `code`: WRONG_PASSWORD, PROTECTED_DAMAGED or PROTECTED_UNSUPPORTED. */
async function decryptOdf(bytes, password) {
  if (typeof password !== 'string' || !password || password.length > MAX_PASSWORD_LENGTH) throw wrongPassword()
  const JSZip = require('jszip')
  let archive
  let manifest
  try {
    archive = await JSZip.loadAsync(bytes)
    manifest = await archive.file(MANIFEST).async('string')
  } catch {
    throw damaged()
  }
  const entries = encryptedEntries(manifest)
  if (!entries.size) return Buffer.from(bytes)
  const cache = new Map()
  const read = async (name) => {
    const file = archive.file(name)
    if (!file) throw damaged()
    return file.async('nodebuffer').catch(() => { throw damaged() })
  }
  if (entries.has(WHOLE_PACKAGE)) return decryptEntry(await read(WHOLE_PACKAGE), entries.get(WHOLE_PACKAGE), password, cache)

  const output = new JSZip()
  const mimetype = archive.file('mimetype')
  if (mimetype) output.file('mimetype', await read('mimetype'), { compression: 'STORE' })
  let opened = 0
  for (const [name, file] of Object.entries(archive.files)) {
    if (file.dir || name === 'mimetype' || name === MANIFEST) continue
    const entry = entries.get(name)
    let content = await read(name)
    if (entry) {
      try {
        content = await decryptEntry(content, entry, password, cache)
      } catch (error) {
        // The password opened a part already, so this one is broken.
        throw opened && error.code === 'WRONG_PASSWORD' ? damaged() : error
      }
      opened += 1
    }
    output.file(name, content)
  }
  if (!opened) throw damaged()
  output.file(MANIFEST, manifest.replace(/<((?:[\w.-]+:)?encryption-data)\b[\s\S]*?<\/\1>/g, ''))
  return output.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 1 } })
}

module.exports = { MAX_PASSWORD_LENGTH, decryptOdf, isEncryptedOdf }
