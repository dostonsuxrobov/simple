'use strict'

// Changes a few parts of a .docx package and copies every other part as it is, still
// compressed: that keeps a thousand letters with a picture fast. Node built-ins only.

const zlib = require('node:zlib')
const { CombineError } = require('./combine-policy.cjs')

const MAX_PART_BYTES = 256 * 1024 * 1024
const damaged = (technical) => new CombineError('DAMAGED', "Simple couldn't read this Word document. It may be damaged, or not really a .docx file.", { technical })

/**
 * @param {Uint8Array} bytes
 * @returns {{names: string[], text: (name: string) => string|null, with: (changes: Map<string, string|null>) => Buffer}}
 *   with: the package with these parts replaced, or left out (null)
 */
function openPackage(bytes) {
  const buffer = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  let end = buffer.length - 22
  while (end >= 0 && !(buffer.readUInt32LE(end) === 0x06054b50 && end + 22 + buffer.readUInt16LE(end + 20) <= buffer.length)) end -= 1
  if (end < 0) throw damaged('No end of central directory.')
  const count = buffer.readUInt16LE(end + 10)
  const size = buffer.readUInt32LE(end + 12)
  const offset = buffer.readUInt32LE(end + 16)
  if (count === 0xffff || offset === 0xffffffff) throw damaged('ZIP64.')
  // Bytes in front of the package shift every offset.
  const shift = end - size - offset
  if (shift < 0) throw damaged('Wrong central directory.')
  const entries = new Map()
  let at = offset + shift
  try {
    for (let index = 0; index < count; index += 1) {
      if (buffer.readUInt32LE(at) !== 0x02014b50) throw new RangeError('central directory entry')
      const nameLength = buffer.readUInt16LE(at + 28)
      const name = buffer.toString('utf8', at + 46, at + 46 + nameLength)
      const compressed = buffer.readUInt32LE(at + 20)
      const local = buffer.readUInt32LE(at + 42) + shift
      if (buffer.readUInt32LE(local) !== 0x04034b50) throw new RangeError('local header')
      const start = local + 30 + buffer.readUInt16LE(local + 26) + buffer.readUInt16LE(local + 28)
      if (start + compressed > buffer.length) throw new RangeError('entry data')
      const flags = buffer.readUInt16LE(at + 8)
      if (flags & 1) throw new RangeError('encrypted entry')
      entries.set(name, {
        name: buffer.subarray(at + 46, at + 46 + nameLength), flags: flags & 0x800, method: buffer.readUInt16LE(at + 10), time: buffer.readUInt32LE(at + 12),
        crc: buffer.readUInt32LE(at + 16), size: buffer.readUInt32LE(at + 24), attributes: buffer.readUInt32LE(at + 38), data: buffer.subarray(start, start + compressed),
      })
      at += 46 + nameLength + buffer.readUInt16LE(at + 30) + buffer.readUInt16LE(at + 32)
    }
  } catch (error) { throw damaged(error.message) }

  const text = (name) => {
    const entry = entries.get(name)
    if (!entry) return null
    try {
      const data = entry.method === 0 ? entry.data : zlib.inflateRawSync(entry.data, { maxOutputLength: MAX_PART_BYTES })
      // Parts are written back as UTF-8.
      if (data[0] === 0xff && data[1] === 0xfe) return data.toString('utf16le', 2).replace(/(<\?xml[^>]*?encoding\s*=\s*["'])UTF-16/i, '$1UTF-8')
      return data.toString('utf8', data[0] === 0xef && data[1] === 0xbb && data[2] === 0xbf ? 3 : 0)
    } catch (error) { throw damaged(`${name}: ${error.message}`) }
  }

  const withChanges = (changes) => {
    const pieces = []
    const directory = []
    let position = 0
    let written = 0
    for (const [name, original] of entries) {
      let entry = original
      if (changes.has(name)) {
        const change = changes.get(name)
        if (change === null) continue
        const data = Buffer.from(change, 'utf8')
        entry = { ...original, method: 8, crc: zlib.crc32(data), size: data.length, data: zlib.deflateRawSync(data) }
      }
      const header = Buffer.alloc(30)
      header.writeUInt32LE(0x04034b50, 0)
      header.writeUInt16LE(20, 4)
      header.writeUInt16LE(entry.flags, 6)
      header.writeUInt16LE(entry.method, 8)
      header.writeUInt32LE(entry.time, 10)
      header.writeUInt32LE(entry.crc, 14)
      header.writeUInt32LE(entry.data.length, 18)
      header.writeUInt32LE(entry.size, 22)
      header.writeUInt16LE(entry.name.length, 26)
      const central = Buffer.alloc(46)
      central.writeUInt32LE(0x02014b50, 0)
      central.writeUInt16LE(20, 4)
      header.copy(central, 6, 4, 28)
      central.writeUInt32LE(entry.attributes, 38)
      central.writeUInt32LE(position, 42)
      pieces.push(header, entry.name, entry.data)
      directory.push(central, entry.name)
      position += 30 + entry.name.length + entry.data.length
      written += 1
    }
    const table = Buffer.concat(directory)
    const last = Buffer.alloc(22)
    last.writeUInt32LE(0x06054b50, 0)
    last.writeUInt16LE(written, 8)
    last.writeUInt16LE(written, 10)
    last.writeUInt32LE(table.length, 12)
    last.writeUInt32LE(position, 16)
    return Buffer.concat([...pieces, table, last])
  }

  return { names: [...entries.keys()], text, with: withChanges }
}

module.exports = { openPackage }
