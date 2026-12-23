'use strict'

// Small Word 97-2003 files for the tests, written after MS-DOC, and their encrypted forms.
// The ciphers are officecrypto-tool's, not the ones under test; no file from another program is involved.
const crypto = require('node:crypto')
const CFB = require('cfb')
const rc4 = require('officecrypto-tool/src/crypto/rc4')
const cryptoApi = require('officecrypto-tool/src/crypto/rc4_cryptoapi')
const xor = require('officecrypto-tool/src/crypto/xor_obfuscation')

const uint32 = (...values) => { const bytes = Buffer.alloc(values.length * 4); values.forEach((value, index) => bytes.writeUInt32LE(value, index * 4)); return bytes }
const uint16 = (...values) => { const bytes = Buffer.alloc(values.length * 2); values.forEach((value, index) => bytes.writeUInt16LE(value, index * 2)); return bytes }

function container(streams) {
  const file = CFB.utils.cfb_new()
  for (const [name, content] of Object.entries(streams)) CFB.utils.cfb_add(file, `/${name}`, content)
  return Buffer.from(CFB.write(file, { type: 'buffer' }))
}

function streamsOf(bytes) {
  const file = CFB.read(bytes, { type: 'buffer' })
  return Object.fromEntries(['WordDocument', '1Table', 'Data'].flatMap((name) => {
    const entry = CFB.find(file, `/${name}`)
    return entry ? [[name, Buffer.from(entry.content)]] : []
  }))
}

/** A document of one text piece. `fib` sets words of the file header by their offset. */
function sampleDoc(text, fib = {}) {
  const body = Buffer.from(`${text}\r`, 'utf16le')
  const word = Buffer.concat([Buffer.alloc(2048), body, Buffer.alloc(-body.length & 511)])
  word.writeUInt16LE(0xa5ec, 0)
  word.writeUInt16LE(0x00c1, 2)
  word.writeUInt16LE(0x1200, 10)
  uint32(2048, 2048 + body.length).copy(word, 24)
  word.writeUInt16LE(14, 32)
  word.writeUInt16LE(22, 62)
  uint32(word.length).copy(word, 64)
  uint32(body.length / 2).copy(word, 76)
  word.writeUInt16LE(93, 152)
  // The piece table starts after the place of an encryption header, as in Word's own files.
  const clx = Buffer.concat([Buffer.from([2]), uint32(16, 0, body.length / 2), uint16(0), uint32(2048), uint16(0)])
  uint32(700, clx.length).copy(word, 0x1a2)
  for (const [offset, value] of Object.entries(fib)) word.writeUInt16LE(value, Number(offset))
  return container({ WordDocument: word, '1Table': Buffer.concat([Buffer.alloc(700), clx, Buffer.alloc(600)]) })
}

/** The pattern of an XOR password (at most 15 letters), worked out by the library. */
function xorPattern(password) {
  const letters = Buffer.from(password, 'latin1').toString('latin1')
  return [...xor.decrypt(letters, Buffer.alloc(16), Array(16).fill(-1))].map((value) => ((value << 5) | (value >> 3)) & 0xff)
}

/** The key Word stores in the file header for an XOR password. */
function xorKey(password) {
  let check = 0
  while (!xor.verifyPassword(password, check)) check += 1
  const seed = xorPattern(password).slice(0, 2).map((value, index) => ((value << 1 | value >> 7) & 0xff) ^ (index < password.length ? password.charCodeAt(index) : 0xbb))
  return uint32((seed[1] << 8 | seed[0]) * 0x10000 + check)
}

/** `kind`: 'xor', 'rc4', or 'cryptoapi' with the key size in `bits`. */
function encryptDoc(bytes, password, kind, bits = 128) {
  const streams = streamsOf(bytes)
  const salt = crypto.randomBytes(16)
  const secret = crypto.randomBytes(16)
  let seal
  let header = Buffer.alloc(0)
  if (kind === 'xor') {
    const pattern = xorPattern(password)
    seal = (data) => data.map((value, index) => (value && value ^ pattern[index % 16]) || value)
  } else if (kind === 'rc4') {
    seal = (data) => rc4.decrypt(password, salt, data)
    header = Buffer.concat([uint16(1, 1), salt, seal(Buffer.concat([secret, crypto.createHash('md5').update(secret).digest()]))])
  } else {
    seal = (data) => cryptoApi.decrypt(password, salt, bits, data)
    const details = Buffer.concat([uint32(4, 0, 0x6801, 0x8004, bits, 1, 0, 0), Buffer.from('Test Provider\0', 'utf16le')])
    const verifier = seal(Buffer.concat([secret, crypto.createHash('sha1').update(secret).digest()]))
    header = Buffer.concat([uint16(4, 2), uint32(4, details.length), details, uint32(16), salt, verifier.subarray(0, 16), uint32(20), verifier.subarray(16)])
  }
  const head = Buffer.from(streams.WordDocument.subarray(0, 68))
  head.writeUInt16LE(head.readUInt16LE(10) | 0x0100 | (kind === 'xor' ? 0x8000 : 0), 10)
  ;(kind === 'xor' ? xorKey(password) : uint32(header.length)).copy(head, 14)
  const sealed = Object.fromEntries(Object.entries(streams).map(([name, content]) => [name, Buffer.from(seal(content))]))
  head.copy(sealed.WordDocument)
  header.copy(sealed['1Table'])
  return container(sealed)
}

module.exports = { container, encryptDoc, sampleDoc, streamsOf, xorKey, xorPattern }
