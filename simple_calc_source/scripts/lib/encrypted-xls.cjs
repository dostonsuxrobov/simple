'use strict'

// Turns a plain .xls into a password-protected one, for the tests: XOR obfuscation, RC4 and
// RC4 CryptoAPI as MS-OFFCRYPTO describes them. The app itself only reads these old methods.
const crypto = require('node:crypto')
const XLSX = require('xlsx')
const xor = require('officecrypto-tool/src/crypto/xor_obfuscation')

const CLEAR = new Set([0x809, 0x2f, 404, 405, 225, 406, 312])
const BOUND_SHEET = 0x85
const digest = (name, ...parts) => crypto.createHash(name).update(Buffer.concat(parts)).digest()
const int16 = (value) => { const bytes = Buffer.alloc(2); bytes.writeUInt16LE(value); return bytes }
const int32 = (value) => { const bytes = Buffer.alloc(4); bytes.writeUInt32LE(value); return bytes }

function rc4(key) {
  const state = [...Array(256).keys()]
  const swap = (a, b) => { const value = state[a]; state[a] = state[b]; state[b] = value }
  for (let i = 0, j = 0; i < 256; i += 1) { j = (j + state[i] + key[i % key.length]) & 255; swap(i, j) }
  let i = 0
  let j = 0
  return (byte) => { i = (i + 1) & 255; j = (j + state[i]) & 255; swap(i, j); return byte ^ state[(state[i] + state[j]) & 255] }
}

function verifyingRc4(keyOf, hashName) {
  const cipher = rc4(keyOf(0))
  const verifier = crypto.randomBytes(16)
  return [verifier, digest(hashName, verifier)].map((part) => Buffer.from(part.map(cipher)))
}

/** The FilePass data of a method, and how it changes the byte at a stream position. */
function method(type, password) {
  const secret = Buffer.from(password, 'utf16le')
  if (type === 'xor') {
    let verifier = 0
    for (const byte of [password.length, ...Buffer.from(password, 'latin1')].reverse()) verifier = (((verifier & 0x4000) ? 1 : 0) | ((verifier * 2) & 0x7fff)) ^ byte
    const keys = [...xor.decrypt(password, Buffer.alloc(16), Array(16).fill(-1))].map((value) => ((value >> 3) | (value << 5)) & 255)
    return { filePass: Buffer.concat([int16(0), int16(0), int16(verifier ^ 0xce4b)]), change: (byte, at, record) => (((byte >> 3) | (byte << 5)) & 255) ^ keys[(at + record.size) % 16] }
  }
  const salt = crypto.randomBytes(16)
  let keyOf
  let filePass
  if (type === 'rc4') {
    const short = digest('md5', ...Array(16).fill(Buffer.concat([digest('md5', secret).subarray(0, 5), salt]))).subarray(0, 5)
    keyOf = (block) => digest('md5', short, int32(block))
    filePass = Buffer.concat([int16(1), int16(1), int16(1), salt, ...verifyingRc4(keyOf, 'md5')])
  } else {
    const bits = type === 'cryptoapi-40' ? 40 : 128
    const first = digest('sha1', salt, secret)
    keyOf = (block) => { const key = Buffer.alloc(16); digest('sha1', first, int32(block)).copy(key, 0, 0, bits / 8); return key }
    const provider = Buffer.from('Microsoft Enhanced Cryptographic Provider v1.0\0', 'utf16le')
    const header = Buffer.concat([int32(4), int32(0), int32(0x6801), int32(0x8004), int32(bits), int32(1), int32(0), int32(0), provider])
    const [verifier, verifierHash] = verifyingRc4(keyOf, 'sha1')
    filePass = Buffer.concat([int16(1), int16(2), int16(2), int32(4), int32(header.length), header, int32(16), salt, verifier, int32(20), verifierHash])
  }
  let block = -1
  let used = 0
  let cipher = null
  // The key stream runs over the whole stream, also under the bytes that stay readable.
  const skipTo = (at) => {
    if (Math.floor(at / 1024) !== block) { block = Math.floor(at / 1024); used = 0; cipher = rc4(keyOf(block)) }
    while (used < at % 1024) { cipher(0); used += 1 }
  }
  return { filePass, change: (byte, at) => { skipTo(at); used += 1; return cipher(byte) } }
}

/** @param {'xor'|'rc4'|'cryptoapi'|'cryptoapi-40'} type */
function encryptXls(bytes, password, type, { writeProtect = false } = {}) {
  const container = XLSX.CFB.read(bytes, { type: 'buffer' })
  const entry = XLSX.CFB.find(container, '/Workbook')
  const plain = Buffer.from(entry.content)
  const { filePass, change } = method(type, password)
  const first = 4 + plain.readUInt16LE(2)
  const added = Buffer.concat([...(writeProtect ? [int16(0x86), int16(0)] : []), int16(0x2f), int16(filePass.length), filePass])
  const output = Buffer.concat([plain.subarray(0, first), added, plain.subarray(first)])
  for (let offset = 0; offset + 4 <= output.length;) {
    const id = output.readUInt16LE(offset)
    const size = output.readUInt16LE(offset + 2)
    if (!id && !size) break
    const data = offset + 4
    if (id === BOUND_SHEET) output.writeUInt32LE(output.readUInt32LE(data) + added.length, data)
    if (!CLEAR.has(id)) for (let at = data + (id === BOUND_SHEET ? 4 : 0); at < data + size; at += 1) output[at] = change(output[at], at, { size })
    offset = data + size
  }
  entry.content = output
  entry.size = output.length
  return Buffer.from(XLSX.CFB.write(container, { type: 'buffer' }))
}

module.exports = { encryptXls }
