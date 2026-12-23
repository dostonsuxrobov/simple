'use strict'

// Old Word files (.doc) with a password (MS-DOC 2.2.6, MS-OFFCRYPTO 2.3.5-2.3.7): XOR, RC4
// and RC4 CryptoAPI. Decryption is one pass over the streams, so a file cannot ask for
// more work than its size. Nothing here touches the disk or keeps a password.

const crypto = require('node:crypto')
const CFB = require('cfb')
const { damaged, unsupported, wrongPassword } = require('./docx-password.cjs')

const FIB = { WORD_97: 0xa5ec, WORD_95: 0xa5dc, FLAGS: 0x0a, KEY: 0x0e, TABLE_COUNT: 0x98, CLX: 0x1a2, END: 0x1aa }
const FLAG = { ENCRYPTED: 0x0100, TABLE_1: 0x0200, OBFUSCATED: 0x8000 }
// The start of the WordDocument stream stays readable.
const PLAIN_HEAD = 68
const BLOCK_BYTES = 512
const XOR_PASSWORD_LENGTH = 15
const XOR_PADDING = [0xbb, 0xff, 0xff, 0xba, 0xff, 0xff, 0xb9, 0x80, 0x00, 0xbe, 0x0f, 0x00, 0xbf, 0x0f, 0x00]

const hash = (algorithm, ...parts) => crypto.createHash(algorithm).update(Buffer.concat(parts)).digest()
const uint32 = (value) => { const bytes = Buffer.alloc(4); bytes.writeUInt32LE(value); return bytes }

function readContainer(bytes) {
  const container = CFB.read(bytes, { type: 'buffer' })
  return (name) => {
    const entry = CFB.find(container, `/${name}`)
    return entry && entry.type === 2 ? Buffer.from(entry.content ?? []) : null
  }
}

/** Whether these bytes are a Word 97-2003 file that needs a password. */
function isProtectedDoc(bytes) {
  let word
  try { word = readContainer(bytes)('WordDocument') } catch { return false }
  if (!word || word.length < PLAIN_HEAD || !(word.readUInt16LE(FIB.FLAGS) & FLAG.ENCRYPTED)) return false
  // Word 95 and older cannot be read at all, so there is no point in asking for the password.
  if (word.readUInt16LE(0) === FIB.WORD_95) throw unsupported()
  return word.readUInt16LE(0) === FIB.WORD_97
}

/** The 32-bit key of an XOR password: its check value (low half) and the seed of the pattern (high half). */
function xorKey(password) {
  const rotate = (value, bits, width) => ((value << bits) | (value >> (width - bits))) & (2 ** width - 1)
  const turn = (value) => { const next = rotate(value, 1, 16); return next & 1 ? next ^ 0x1020 : next }
  let [base, end, seed] = [0x8000, 0xffff, 0]
  for (const letter of [...password].reverse()) {
    for (let bit = 0; bit < 8; bit += 1) {
      base = turn(base)
      end = turn(end)
      if ((letter & 0x7f) & (1 << bit)) seed ^= base
    }
  }
  const check = password.reduce((value, letter, index) => value ^ rotate(letter, index + 1, 15), password.length ^ 0xce4b)
  return ((seed ^ end) * 0x10000) + check
}

/** The pattern of 16 bytes an XOR password stands for. */
function xorPattern(password) {
  const seed = Math.floor(xorKey(password) / 0x10000)
  return [...password, ...XOR_PADDING].slice(0, 16).map((letter, index) => {
    const value = letter ^ (index % 2 ? seed >> 8 : seed & 0xff)
    return (value >> 1) | ((value & 1) << 7)
  })
}

function xorCipher(text, expected) {
  // One byte per letter, and only the first 15 letters count.
  const password = [...Array(Math.min(text.length, XOR_PASSWORD_LENGTH)).keys()].map((index) => text.charCodeAt(index)).map((code) => code & 0xff || code >> 8)
  if (xorKey(password) !== expected) throw wrongPassword()
  const pattern = xorPattern(password)
  return (data) => {
    const output = Buffer.from(data)
    // Zero bytes, and bytes that would become zero, are stored as they are.
    for (let index = 0; index < output.length; index += 1) if (output[index] && output[index] !== pattern[index % 16]) output[index] ^= pattern[index % 16]
    return output
  }
}

/** RC4 with a new key for every block of 512 bytes. */
function rc4(keyOf, data, blockBytes = BLOCK_BYTES) {
  const output = Buffer.allocUnsafe(data.length)
  const state = new Uint8Array(256)
  for (let start = 0; start < data.length; start += blockBytes) {
    const key = keyOf(start / blockBytes)
    for (let index = 0; index < 256; index += 1) state[index] = index
    for (let index = 0, other = 0; index < 256; index += 1) {
      other = (other + state[index] + key[index % key.length]) & 0xff
      const value = state[index]; state[index] = state[other]; state[other] = value
    }
    const end = Math.min(start + blockBytes, data.length)
    for (let index = start, one = 0, other = 0; index < end; index += 1) {
      one = (one + 1) & 0xff
      const value = state[one]
      other = (other + value) & 0xff
      state[one] = state[other]; state[other] = value
      output[index] = data[index] ^ state[(state[one] + value) & 0xff]
    }
  }
  return output
}

function rc4Cipher(header, password) {
  const text = Buffer.from(password, 'utf16le')
  const version = [header.readUInt16LE(0), header.readUInt16LE(2)].join('.')
  let keyOf
  let algorithm
  let verifier
  if (version === '1.1') {
    algorithm = 'md5'
    verifier = header.subarray(20, 52)
    const salted = Buffer.concat([hash('md5', text).subarray(0, 5), header.subarray(4, 20)])
    const base = hash('md5', ...Array(16).fill(salted)).subarray(0, 5)
    keyOf = (block) => hash('md5', base, uint32(block))
  } else if (/^[234]\.2$/.test(version)) {
    algorithm = 'sha1'
    // Version and flags, the header with its length in front, then the salt and the verifier.
    const [cipher, hashing, keyBits] = [20, 24, 28].map((offset) => header.readUInt32LE(offset))
    const bits = keyBits || 40
    if (![0, 0x6801].includes(cipher) || ![0, 0x8004].includes(hashing) || bits % 8 || bits < 40 || bits > 128) throw unsupported()
    const details = header.subarray(12 + header.readUInt32LE(8))
    if (details.length < 60 || details.readUInt32LE(0) !== 16) throw damaged()
    verifier = Buffer.concat([details.subarray(20, 36), details.subarray(40, 60)])
    const base = hash('sha1', details.subarray(4, 20), text)
    keyOf = (block) => {
      const key = hash('sha1', base, uint32(block)).subarray(0, bits / 8)
      return bits === 40 ? Buffer.concat([key, Buffer.alloc(11)]) : key
    }
  } else throw unsupported()
  if (verifier.length < 32) throw damaged()
  const opened = rc4(keyOf, verifier)
  if (!hash(algorithm, opened.subarray(0, 16)).equals(opened.subarray(16))) throw wrongPassword()
  return (data) => rc4(keyOf, data)
}

/**
 * The same document without a password, holding just what its text is read from. Errors
 * have a `code`: WRONG_PASSWORD, PROTECTED_DAMAGED or PROTECTED_UNSUPPORTED. These old
 * formats have no integrity check: only damage to the structure of the text is noticed.
 */
function decryptDoc(bytes, password) {
  if (typeof password !== 'string' || !password) throw wrongPassword()
  try {
    const stream = readContainer(bytes)
    const word = stream('WordDocument')
    const flags = word.readUInt16LE(FIB.FLAGS)
    const tableName = flags & FLAG.TABLE_1 ? '1Table' : '0Table'
    const table = stream(tableName)
    const cipher = flags & FLAG.OBFUSCATED ? xorCipher(password, word.readUInt32LE(FIB.KEY)) : rc4Cipher(table, password)

    const openWord = cipher(word)
    word.copy(openWord, 0, 0, PLAIN_HEAD)
    openWord.writeUInt16LE(flags & ~(FLAG.ENCRYPTED | FLAG.OBFUSCATED), FIB.FLAGS)
    openWord.writeUInt32LE(0, FIB.KEY)
    const openTable = cipher(table)
    // The list of text pieces, without which there is no document.
    const [clx, clxBytes] = [openWord.readUInt32LE(FIB.CLX), openWord.readUInt32LE(FIB.CLX + 4)]
    if (openWord.readUInt16LE(FIB.TABLE_COUNT) < 0x5d || !clxBytes || clx + clxBytes > openTable.length || ![1, 2].includes(openTable[clx])) throw damaged()

    const output = CFB.utils.cfb_new()
    CFB.utils.cfb_add(output, '/WordDocument', openWord)
    CFB.utils.cfb_add(output, `/${tableName}`, openTable)
    return Buffer.from(CFB.write(output, { type: 'buffer' }))
  } catch (error) {
    throw /^(?:WRONG_PASSWORD|PROTECTED_)/.test(error?.code ?? '') ? error : damaged()
  }
}

module.exports = { decryptDoc, isProtectedDoc }
