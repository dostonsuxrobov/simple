// TIFF reading in plain Node, on a worker thread that ends with each picture. Written for what scanners, fax
// programs, cameras and image editors save: 1 to 16 bits per sample, grey, palette, RGB, CMYK, strips and
// tiles, one or several pages, classic and BigTIFF. JPEG pieces are decoded by jpeg-js (BSD-3-Clause).
const { Worker, isMainThread, parentPort, workerData } = require('node:worker_threads')
const path = require('node:path')
const zlib = require('node:zlib')
const { convertIccToSrgb } = require('./heic-decode.cjs')

const LIMITS = Object.freeze({ maxPixels: 50_000_000, maxSide: 20_000 })
const MAX_PAGES = 5000
const TYPE_SIZES = { 1: 1, 2: 1, 3: 2, 4: 4, 5: 8, 6: 1, 7: 1, 8: 2, 9: 4, 10: 8, 11: 4, 12: 8, 13: 4, 16: 8, 17: 8, 18: 8 }
const TAG = Object.freeze({
  subfile: 254, width: 256, height: 257, bits: 258, compression: 259, photometric: 262, fillOrder: 266, stripOffsets: 273,
  orientation: 274, samples: 277, rowsPerStrip: 278, stripCounts: 279, planar: 284, faxOptions: 292, predictor: 317, palette: 320,
  tileWidth: 322, tileHeight: 323, tileOffsets: 324, tileCounts: 325, extraSamples: 338, sampleFormat: 339, jpegTables: 347,
  xmp: 700, icc: 34675, exif: 34665, gps: 34853,
})
const COMPRESSION_NAMES = { 6: 'the old kind of JPEG compression', 34712: 'JPEG 2000 compression', 34925: 'LZMA compression', 50000: 'Zstandard compression', 50001: 'WebP compression' }

function damaged() {
  return Object.assign(new Error('This TIFF image is damaged and could not be read.'), { code: 'TIFF_DAMAGED' })
}
function unsupported(detail) {
  return Object.assign(new Error(`This TIFF image uses ${detail}, which cannot be opened here. Save it as PNG or JPEG in another program first.`), { code: 'TIFF_UNSUPPORTED' })
}

// #region directories (tags)

/** The file's image directories as Maps of tag to { type, count, start }; values are read only when asked for. */
function openTiff(bytes) {
  if (bytes.length < 8) throw damaged()
  const little = bytes[0] === 0x49
  const u16 = (at) => (little ? bytes.readUInt16LE(at) : bytes.readUInt16BE(at))
  const u32 = (at) => (little ? bytes.readUInt32LE(at) : bytes.readUInt32BE(at))
  const u64 = (at) => (little ? u32(at) + u32(at + 4) * 2 ** 32 : u32(at) * 2 ** 32 + u32(at + 4))
  const big = u16(2) === 43
  if (big && bytes.length < 16) throw damaged()
  const [countSize, entrySize, wordSize, word] = big ? [8, 20, 8, u64] : [2, 12, 4, u32]
  const readDirectory = (offset) => {
    if (!(offset >= 8 && offset + countSize <= bytes.length)) return null
    const count = big ? u64(offset) : u16(offset)
    const end = offset + countSize + count * entrySize
    if (!count || end > bytes.length) return null
    const tags = new Map()
    for (let entry = offset + countSize; entry < end; entry += entrySize) {
      const type = u16(entry + 2)
      const total = word(entry + 4)
      const size = (TYPE_SIZES[type] || 0) * total
      if (!size) continue
      const start = size <= wordSize ? entry + 4 + wordSize : word(entry + 4 + wordSize)
      if (start + size <= bytes.length) tags.set(u16(entry), { type, count: total, start })
    }
    return { tags, next: end + wordSize <= bytes.length ? word(end) : 0 }
  }
  const value = ({ type, start }, index = 0) => {
    const at = start + index * TYPE_SIZES[type]
    if (type === 3) return u16(at)
    if (type === 4 || type === 13) return u32(at)
    if (type === 16 || type === 18) return u64(at)
    return type === 1 || type === 2 || type === 7 ? bytes[at] : NaN
  }
  const directories = []
  const seen = new Set()
  for (let offset = word(big ? 8 : 4); offset && !seen.has(offset) && directories.length < MAX_PAGES;) {
    seen.add(offset)
    const directory = readDirectory(offset)
    if (!directory) break
    directories.push(directory.tags)
    offset = directory.next
  }
  const first = (tags, tag, fallback) => { const entry = tags.get(tag); return entry ? value(entry) : fallback }
  // Small previews (1) and masks (4) are not pages of their own.
  const pages = directories.filter((tags) => tags.has(TAG.width) && !(first(tags, TAG.subfile, 0) & 5))
  if (!pages.length) pages.push(...directories.filter((tags) => tags.has(TAG.width)))
  if (!pages.length) throw damaged()
  return { bytes, little, pages, value, first, readDirectory }
}

// #endregion directories

// #region compression

function unpackBits(input, expected) {
  const output = Buffer.alloc(expected)
  let read = 0
  let written = 0
  while (read < input.length && written < expected) {
    const header = input[read++]
    if (header < 128) {
      const length = Math.min(header + 1, expected - written, input.length - read)
      input.copy(output, written, read, read + length)
      read += header + 1
      written += length
    } else if (header > 128) {
      const length = Math.min(257 - header, expected - written)
      output.fill(input[read++] ?? 0, written, written + length)
      written += length
    }
  }
  return output.subarray(0, written)
}

function unpackLzw(input, expected) {
  if (input[0] === 0 && (input[1] & 1)) throw unsupported('a very old kind of LZW compression')
  const output = Buffer.alloc(expected)
  // Each code is a stretch of the output that was already written.
  const starts = new Uint32Array(4097)
  const lengths = new Uint32Array(4097)
  let written = 0
  let width = 9
  let next = 258
  let previous = -1
  let previousStart = 0
  let bits = 0
  let held = 0
  let read = 0
  while (written < expected) {
    while (held < width && read < input.length) { bits = ((bits & 0xffff) << 8) | input[read++]; held += 8 }
    if (held < width) break
    const code = (bits >>> (held - width)) & ((1 << width) - 1)
    held -= width
    if (code === 257) break
    if (code === 256) { width = 9; next = 258; previous = -1; continue }
    const start = written
    if (code < 256) output[written++] = code
    else {
      if (previous < 0 || code > next || (code === next && next > 4095)) return output.subarray(0, written)
      const repeats = code === next
      const from = repeats ? previousStart : starts[code]
      const length = repeats ? start - previousStart + 1 : lengths[code]
      for (let index = 0; index < length && written < expected; index += 1) output[written++] = output[from + index]
    }
    if (previous >= 0 && next < 4096) { starts[next] = previousStart; lengths[next] = start - previousStart + 1; next += 1 }
    previous = code
    previousStart = start
    // TIFF widens the codes one entry early.
    if (next + 1 >= 1 << width && width < 12) width += 1
  }
  return output.subarray(0, written)
}

function inflate(input, expected) {
  try {
    return zlib.inflateSync(input, { maxOutputLength: expected + 65536, finishFlush: zlib.constants.Z_SYNC_FLUSH })
  } catch { return Buffer.alloc(0) }
}

function reverseBits(input) {
  const output = Buffer.allocUnsafe(input.length)
  for (let index = 0; index < input.length; index += 1) {
    let value = input[index]
    value = ((value & 0xf0) >> 4) | ((value & 0x0f) << 4)
    value = ((value & 0xcc) >> 2) | ((value & 0x33) << 2)
    output[index] = ((value & 0xaa) >> 1) | ((value & 0x55) << 1)
  }
  return output
}

// Fax codes (ITU-T T.4) for runs of 0..63 and then 64, 128 .. 2560 pixels, white and black.
const WHITE_RUNS = (
  '00110101 000111 0111 1000 1011 1100 1110 1111 10011 10100 00111 01000 001000 000011 110100 110101 101010 101011 0100111 0001100 0001000 0010111 ' +
  '0000011 0000100 0101000 0101011 0010011 0100100 0011000 00000010 00000011 00011010 00011011 00010010 00010011 00010100 00010101 00010110 00010111 ' +
  '00101000 00101001 00101010 00101011 00101100 00101101 00000100 00000101 00001010 00001011 01010010 01010011 01010100 01010101 00100100 00100101 ' +
  '01011000 01011001 01011010 01011011 01001010 01001011 00110010 00110011 00110100 11011 10010 010111 0110111 00110110 00110111 01100100 01100101 ' +
  '01101000 01100111 011001100 011001101 011010010 011010011 011010100 011010101 011010110 011010111 011011000 011011001 011011010 011011011 010011000 ' +
  '010011001 010011010 011000 010011011 00000001000 00000001100 00000001101 000000010010 000000010011 000000010100 000000010101 000000010110 000000010111 ' +
  '000000011100 000000011101 000000011110 000000011111'
).split(' ')
const BLACK_RUNS = (
  '0000110111 010 11 10 011 0011 0010 00011 000101 000100 0000100 0000101 0000111 00000100 00000111 000011000 0000010111 0000011000 0000001000 ' +
  '00001100111 00001101000 00001101100 00000110111 00000101000 00000010111 00000011000 000011001010 000011001011 000011001100 000011001101 000001101000 ' +
  '000001101001 000001101010 000001101011 000011010010 000011010011 000011010100 000011010101 000011010110 000011010111 000001101100 000001101101 ' +
  '000011011010 000011011011 000001010100 000001010101 000001010110 000001010111 000001100100 000001100101 000001010010 000001010011 000000100100 ' +
  '000000110111 000000111000 000000100111 000000101000 000001011000 000001011001 000000101011 000000101100 000001011010 000001100110 000001100111 ' +
  '0000001111 000011001000 000011001001 000001011011 000000110011 000000110100 000000110101 0000001101100 0000001101101 0000001001010 0000001001011 ' +
  '0000001001100 0000001001101 0000001110010 0000001110011 0000001110100 0000001110101 0000001110110 0000001110111 0000001010010 0000001010011 ' +
  '0000001010100 0000001010101 0000001011010 0000001011011 0000001100100 0000001100101 00000001000 00000001100 00000001101 000000010010 000000010011 ' +
  '000000010100 000000010101 000000010110 000000010111 000000011100 000000011101 000000011110 000000011111'
).split(' ')
const FAX_MODES = { P: '0001', H: '001', 0: '1', 1: '011', 2: '000011', 3: '0000011', '-1': '010', '-2': '000010', '-3': '0000010' }
let faxTables = null

/** Lookup by the next 13 bits: value * 16 + code length, or 0. */
function faxTable(codes) {
  const table = new Int32Array(8192)
  for (const [value, code] of codes) {
    const start = parseInt(code, 2) << (13 - code.length)
    table.fill(value * 16 + code.length, start, start + (1 << (13 - code.length)))
  }
  return table
}

/**
 * Decodes fax data (compression 2, 3 or 4) into rows of bits where 1 is a black run. Stops at the first
 * damaged row; `rows` tells how many were read.
 */
function unpackFax(input, width, height, compression, options) {
  faxTables ??= {
    runs: [WHITE_RUNS, BLACK_RUNS].map((codes) => faxTable(codes.map((code, index) => [index < 64 ? index : (index - 63) * 64, code]))),
    // Modes are kept above zero: 1 = pass, 2 = horizontal, 7..13 = a step of -3..3.
    modes: faxTable(Object.entries(FAX_MODES).map(([mode, code]) => [mode === 'P' ? 1 : mode === 'H' ? 2 : 10 + Number(mode), code])),
  }
  const rowBytes = Math.ceil(width / 8)
  const output = Buffer.alloc(rowBytes * height)
  const total = input.length * 8
  let at = 0
  const peek = (count) => {
    const byte = at >>> 3
    const word = ((input[byte] ?? 0) << 16) | ((input[byte + 1] ?? 0) << 8) | (input[byte + 2] ?? 0)
    return (word >>> (24 - (at & 7) - count)) & ((1 << count) - 1)
  }
  /** The length of one run of a colour, or -1. */
  const run = (colour) => {
    for (let length = 0; ;) {
      const found = faxTables.runs[colour][peek(13)]
      if (!found || at >= total) return -1
      at += found & 15
      length += found >> 4
      if (found >> 4 < 64) return length
    }
  }
  /** Skips an end-of-line code with the zeros before it. False when the next thing is a row's own data. */
  const skipEndOfLine = () => {
    if (peek(11) !== 0) return false
    let end = at + 11
    while (end < total && !((input[end >>> 3] >> (7 - (end & 7))) & 1)) end += 1
    at = Math.min(total, end + 1)
    return true
  }
  // Places where the colour changes, starting with white to black.
  let above = [width]
  let rows = 0
  for (; rows < height && at < total; rows += 1) {
    let flat = compression !== 4
    if (compression === 2) at = (at + 7) & ~7
    else if (compression === 3) {
      const marked = skipEndOfLine()
      if (options & 1) { flat = marked ? peek(1) === 1 : rows === 0; if (marked) at += 1 }
    }
    const line = []
    let position = 0
    let colour = 0
    let broken = false
    if (flat) {
      while (position < width) {
        const length = run(colour)
        if (length < 0) { broken = true; break }
        position += length
        line.push(Math.min(width, position))
        colour ^= 1
      }
    } else {
      let started = false
      let reference = 0
      while (position < width) {
        const found = faxTables.modes[peek(13)]
        if (!found || at >= total) { broken = true; break }
        at += found & 15
        const mode = found >> 4
        // The change above: right of here, and of the colour opposite to the one being drawn.
        while (reference > 0 && above[reference - 1] > position) reference -= 1
        while (reference < above.length && (above[reference] < position || (above[reference] === position && started) || (reference & 1) !== colour)) reference += 1
        const change = above[reference] ?? width
        if (mode === 1) position = above[reference + 1] ?? width
        else if (mode === 2) {
          const first = run(colour)
          const second = first < 0 ? -1 : run(colour ^ 1)
          if (second < 0) { broken = true; break }
          line.push(Math.min(width, position + first), Math.min(width, position + first + second))
          position += first + second
        } else {
          const next = change + mode - 10
          if (next < position || next > width) { broken = true; break }
          position = next
          line.push(position)
          colour ^= 1
        }
        started = true
      }
    }
    if (broken) break
    for (let index = 0; index < line.length; index += 2) {
      const end = line[index + 1] ?? width
      for (let x = line[index]; x < end;) {
        if ((x & 7) === 0 && end - x >= 8) { output[rows * rowBytes + (x >> 3)] = 0xff; x += 8 } else { output[rows * rowBytes + (x >> 3)] |= 0x80 >> (x & 7); x += 1 }
      }
    }
    above = line
  }
  return output.subarray(0, rows * rowBytes)
}

/** A JPEG strip or tile as RGB samples. `tables` holds what the pieces of the file share. */
function unpackJpeg(piece, tables, colorTransform, maxPixels) {
  if (piece[0] !== 0xff || piece[1] !== 0xd8) return null
  let data = piece
  if (tables && tables.length > 4) {
    const end = tables[tables.length - 2] === 0xff && tables[tables.length - 1] === 0xd9 ? tables.length - 2 : tables.length
    data = Buffer.concat([tables.subarray(0, end), piece.subarray(2)])
  }
  const { decode } = require('jpeg-js')
  try {
    return decode(data, { useTArray: true, formatAsRGBA: false, colorTransform, maxResolutionInMP: maxPixels / 1e6 + 1, maxMemoryUsageInMB: 1024 })
  } catch { return null }
}

// #endregion compression

// #region pixels

function undoPredictor(data, rowBytes, samples, bits, little) {
  for (let start = 0; start + rowBytes <= data.length; start += rowBytes) {
    const end = start + rowBytes
    if (bits === 8) for (let at = start + samples; at < end; at += 1) data[at] = (data[at] + data[at - samples]) & 255
    else {
      const [low, high] = little ? [0, 1] : [1, 0]
      for (let at = start + samples * 2; at + 1 < end; at += 2) {
        const sum = data[at + low] + (data[at + high] << 8) + data[at - samples * 2 + low] + (data[at - samples * 2 + high] << 8)
        data[at + low] = sum & 255
        data[at + high] = (sum >> 8) & 255
      }
    }
  }
}

/** Turns stored pixels upright for a TIFF orientation of 2 to 8. */
function turnUpright(rgba, width, height, orientation) {
  const swap = orientation >= 5
  const source = new Uint32Array(rgba.buffer, rgba.byteOffset, width * height)
  const target = new Uint32Array(width * height)
  const outWidth = swap ? height : width
  const right = [2, 3, 7, 8].includes(orientation)
  const bottom = [3, 4, 6, 7].includes(orientation)
  for (let y = 0; y < height; y += 1) {
    const storedY = bottom ? height - 1 - y : y
    for (let x = 0; x < width; x += 1) {
      const storedX = right ? width - 1 - x : x
      target[swap ? storedX * outWidth + storedY : storedY * outWidth + storedX] = source[y * width + x]
    }
  }
  return { rgba: new Uint8Array(target.buffer), width: outWidth, height: swap ? width : height }
}

/**
 * Decodes one page (from 0) of a TIFF. Returns { width, height, rgba, page, pageCount, hasAlpha, bitDepth,
 * colorModel, iccConverted, icc, partial, exif, xmp }: `rgba` is a Uint8Array in sRGB, upright; `partial` means that some of the
 * picture is missing from the file.
 */
function decodeTiff(input, { page = 0, ...limits } = {}) {
  const { maxPixels, maxSide } = { ...LIMITS, ...limits }
  const file = openTiff(Buffer.from(input.buffer, input.byteOffset, input.byteLength))
  const { bytes, little, pages, value, first } = file
  const pageIndex = Number.isInteger(page) && page > 0 ? Math.min(page, pages.length - 1) : 0
  const tags = pages[pageIndex]
  const get = (tag, fallback) => first(tags, tag, fallback)
  const slice = (tag) => { const entry = tags.get(tag); return entry && TYPE_SIZES[entry.type] === 1 ? bytes.subarray(entry.start, entry.start + entry.count) : null }

  const width = get(TAG.width, 0)
  const height = get(TAG.height, 0)
  if (!(width > 0 && height > 0)) throw damaged()
  if (width > maxSide || height > maxSide || width * height > maxPixels) {
    throw Object.assign(new Error('This image is too large to edit safely. The limit is 50 megapixels and 20,000 pixels per side.'), { code: 'TIFF_TOO_LARGE' })
  }
  const compression = get(TAG.compression, 1)
  const fax = compression >= 2 && compression <= 4
  const jpeg = compression === 7
  const samples = get(TAG.samples, 1)
  const bits = fax ? 1 : get(TAG.bits, 1)
  const photometric = get(TAG.photometric, samples >= 3 ? 2 : fax ? 0 : 1)
  const planar = get(TAG.planar, 1) === 2 && samples > 1
  const predictor = get(TAG.predictor, 1)
  if (!fax && !jpeg && ![1, 5, 8, 32946, 32773].includes(compression)) throw unsupported(COMPRESSION_NAMES[compression] || `compression type ${compression}`)
  if (![1, 4].includes(get(TAG.sampleFormat, 1))) throw unsupported('numbers with a sign or a decimal point as its colours')
  const bitsEntry = tags.get(TAG.bits)
  for (let index = 1; bitsEntry && index < Math.min(samples, bitsEntry.count); index += 1) if (value(bitsEntry, index) !== bits) throw unsupported('a different number of bits for each colour')
  if (!(bits >= 1 && bits <= 16) || !(samples >= 1 && samples <= 64)) throw unsupported(`${bits}-bit colours`)
  if (fax && samples !== 1) throw damaged()
  if (photometric === 6 && !jpeg) throw unsupported('uncompressed YCbCr colours')
  if (![0, 1, 2, 3, 5, 6].includes(photometric)) throw unsupported(photometric === 8 || photometric === 9 ? 'Lab colours' : 'an unusual colour model')
  if (jpeg && (planar || bits !== 8 || ![1, 3].includes(samples) || photometric === 3 || photometric === 5)) throw unsupported('an unusual kind of JPEG compression')
  if (predictor !== 1 && !(predictor === 2 && (bits === 8 || bits === 16)) && (compression === 5 || compression === 8 || compression === 32946)) throw unsupported('an unusual kind of compression')
  const colours = photometric === 2 || photometric === 6 ? 3 : photometric === 5 ? 4 : 1
  if (samples < colours) throw damaged()

  // Opacity: 1 = colours are multiplied by it, 2 = not. RGB with an unexplained fourth sample means the same.
  const extraKind = samples > colours && photometric !== 3 && photometric !== 5 ? get(TAG.extraSamples, colours === 3 && samples === 4 ? 2 : 0) : 0
  const alphaSample = extraKind === 1 || extraKind === 2 ? colours : -1

  const tiled = tags.has(TAG.tileOffsets)
  const pieceWidth = tiled ? get(TAG.tileWidth, 0) : width
  const pieceHeight = tiled ? get(TAG.tileHeight, 0) : Math.min(get(TAG.rowsPerStrip, height) || height, height)
  const offsets = tags.get(tiled ? TAG.tileOffsets : TAG.stripOffsets)
  const counts = tags.get(tiled ? TAG.tileCounts : TAG.stripCounts)
  if (!offsets || !(pieceWidth > 0 && pieceHeight > 0) || pieceWidth * pieceHeight > maxPixels * 2) throw damaged()
  const across = Math.ceil(width / pieceWidth)
  const down = Math.ceil(height / pieceHeight)
  const planes = planar ? samples : 1
  const perPixel = planar ? 1 : samples
  const pieceRow = Math.ceil(pieceWidth * perPixel * bits / 8)
  const tables = jpeg ? slice(TAG.jpegTables) : null
  const reversed = get(TAG.fillOrder, 1) === 2 && !jpeg

  /** The decoded bytes of strip or tile `index`; short when the file is damaged there. */
  const readPiece = (index, rows) => {
    if (index >= offsets.count) return Buffer.alloc(0)
    const start = value(offsets, index)
    const length = counts && index < counts.count ? value(counts, index) : bytes.length - start
    if (!(start > 0 && start < bytes.length && length > 0)) return Buffer.alloc(0)
    let data = bytes.subarray(start, Math.min(bytes.length, start + length))
    if (reversed) data = reverseBits(data)
    const expected = pieceRow * (compression === 1 ? rows : pieceHeight)
    if (fax) return unpackFax(data, pieceWidth, rows, compression, get(TAG.faxOptions, 0))
    if (compression === 1) return Buffer.from(data.subarray(0, expected))
    const plain = compression === 5 ? unpackLzw(data, expected) : compression === 32773 ? unpackBits(data, expected) : inflate(data, expected)
    if (predictor === 2) undoPredictor(plain, pieceRow, perPixel, bits, little)
    return plain
  }

  // Samples go to their own channel first (grey, palette numbers and cyan to red, black ink to alpha).
  const rgba = new Uint8Array(width * height * 4)
  const channelOf = (sample) => (sample < colours ? sample : sample === alphaSample ? 3 : -1)
  const scale = bits < 8 && photometric !== 3 ? 255 / (2 ** bits - 1) : 1
  let missing = 0
  let present = 0
  for (let plane = 0; plane < planes; plane += 1) {
    if (planar && channelOf(plane) < 0) continue
    for (let index = 0; index < across * down; index += 1) {
      const left = (index % across) * pieceWidth
      const top = Math.floor(index / across) * pieceHeight
      const columns = Math.min(pieceWidth, width - left)
      const rows = Math.min(pieceHeight, height - top)
      if (jpeg) {
        const start = index < offsets.count ? value(offsets, index) : 0
        const picture = start > 0 && start < bytes.length ? unpackJpeg(bytes.subarray(start, counts && index < counts.count ? start + value(counts, index) : bytes.length), tables, photometric === 6, maxPixels) : null
        const filled = picture ? Math.min(rows, picture.height) : 0
        for (let row = 0; row < filled; row += 1) {
          let from = row * picture.width * 3
          let to = ((top + row) * width + left) * 4
          for (let x = 0; x < Math.min(columns, picture.width); x += 1) { rgba[to] = picture.data[from]; rgba[to + 1] = picture.data[from + 1]; rgba[to + 2] = picture.data[from + 2]; from += 3; to += 4 }
        }
        present += filled
        missing += rows - filled
        continue
      }
      const data = readPiece(plane * across * down + index, rows)
      const filled = Math.min(rows, Math.floor(data.length / pieceRow))
      present += filled
      missing += rows - filled
      for (let row = 0; row < filled; row += 1) {
        const line = row * pieceRow
        const target = ((top + row) * width + left) * 4
        for (let sample = 0; sample < perPixel; sample += 1) {
          const channel = channelOf(planar ? plane : sample)
          if (channel < 0) continue
          let to = target + channel
          if (bits === 8) for (let x = 0, from = line + sample; x < columns; x += 1, from += perPixel, to += 4) rgba[to] = data[from]
          else if (bits === 16) for (let x = 0, from = line + sample * 2 + (little ? 1 : 0); x < columns; x += 1, from += perPixel * 2, to += 4) rgba[to] = data[from]
          else {
            for (let x = 0, bit = sample * bits; x < columns; x += 1, bit += perPixel * bits, to += 4) {
              const byte = line + (bit >> 3)
              const word = (data[byte] << 16) | ((data[byte + 1] ?? 0) << 8) | (data[byte + 2] ?? 0)
              const number = (word >>> (24 - (bit & 7) - bits)) & ((1 << bits) - 1)
              rgba[to] = bits > 8 ? number >> (bits - 8) : number * scale + 0.5
            }
          }
        }
      }
    }
  }
  if (!present) throw damaged()

  finishColours(rgba, { photometric, colours, jpeg, extraKind, palette: photometric === 3 ? tags.get(TAG.palette) : null, value, entries: 2 ** bits })
  const hasAlpha = alphaSample >= 0 && settleAlpha(rgba, extraKind === 1)
  const orientation = get(TAG.orientation, 1)
  const upright = orientation >= 2 && orientation <= 8 ? turnUpright(rgba, width, height, orientation) : { rgba, width, height }
  const icc = slice(TAG.icc)
  const iccConverted = Boolean(icc) && photometric !== 5 && convertIccToSrgb(upright.rgba, icc)
  return {
    ...upright,
    page: pageIndex,
    pageCount: pages.length,
    hasAlpha,
    bitDepth: bits,
    colorModel: photometric === 5 ? 'cmyk' : colours === 1 && photometric !== 3 ? 'gray' : 'rgb',
    iccConverted,
    icc: iccConverted ? Uint8Array.from(icc) : null,
    partial: missing > 0,
    exif: exifOf(file, tags),
    xmp: slice(TAG.xmp) && Uint8Array.from(slice(TAG.xmp)),
  }
}

/** From stored samples to RGB (opacity stays where it is, or becomes full). */
function finishColours(rgba, { photometric, colours, jpeg, extraKind, palette, value, entries }) {
  if (photometric === 3 && (!palette || palette.count < entries * 3)) throw damaged()
  // Colour maps are 16 bits; some programs wrote 8.
  const map = palette ? Uint16Array.from({ length: entries * 3 }, (_, index) => value(palette, index)) : null
  const shift = map && map.some((entry) => entry > 255) ? 8 : 0
  const opaque = extraKind !== 1 && extraKind !== 2
  for (let at = 0; at < rgba.length; at += 4) {
    if (photometric === 5) {
      const light = 255 - rgba[at + 3]
      for (let channel = at; channel < at + 3; channel += 1) rgba[channel] = Math.round((255 - rgba[channel]) * light / 255)
    } else if (map) {
      const number = rgba[at]
      rgba[at] = map[number] >> shift
      rgba[at + 1] = map[entries + number] >> shift
      rgba[at + 2] = map[entries * 2 + number] >> shift
    } else if (colours === 1) {
      const grey = photometric === 0 ? 255 - rgba[at] : rgba[at]
      rgba[at] = grey
      rgba[at + 1] = grey
      rgba[at + 2] = grey
    }
    if (opaque) rgba[at + 3] = 255
  }
}

/** Undoes multiplied colours. False (and full opacity) when the opacity says nothing: all of it full, or all of it empty. */
function settleAlpha(rgba, multiplied) {
  let lowest = 255
  let highest = 0
  for (let at = 3; at < rgba.length; at += 4) { if (rgba[at] < lowest) lowest = rgba[at]; if (rgba[at] > highest) highest = rgba[at] }
  if (lowest === 255 || highest === 0) {
    if (highest === 0) for (let at = 3; at < rgba.length; at += 4) rgba[at] = 255
    return false
  }
  if (multiplied) for (let at = 0; at < rgba.length; at += 4) {
    const alpha = rgba[at + 3]
    if (alpha > 0 && alpha < 255) for (let channel = at; channel < at + 3; channel += 1) rgba[channel] = Math.min(255, Math.round(rgba[channel] * 255 / alpha))
  }
  return true
}

// #endregion pixels

// #region EXIF

/** What describes the picture (not how it is stored): title, camera, resolution, program, date, author, copyright. */
const DESCRIPTIVE_TAGS = [270, 271, 272, 282, 283, 296, 305, 306, 315, 33432]
/** Maker notes and interoperability data point to places in the original file. */
const UNMOVABLE_TAGS = [37500, 40965]

/** The picture's own notes as an EXIF block of their own, or null. */
function exifOf({ bytes, little, first, readDirectory }, tags) {
  const u16 = (number) => { const out = Buffer.alloc(2); little ? out.writeUInt16LE(number) : out.writeUInt16BE(number); return out }
  const u32 = (number) => { const out = Buffer.alloc(4); little ? out.writeUInt32LE(number) : out.writeUInt32BE(number); return out }
  const pick = (from, keep) => [...(from || [])].filter(([tag, entry]) => keep(tag) && entry.type <= 12 && entry.count * TYPE_SIZES[entry.type] <= 65536)
    .map(([tag, entry]) => ({ tag, type: entry.type, count: entry.count, data: bytes.subarray(entry.start, entry.start + entry.count * TYPE_SIZES[entry.type]) }))
  const linked = (tag) => pick(readDirectory(first(tags, tag, 0))?.tags, (entry) => !UNMOVABLE_TAGS.includes(entry))
  const main = pick(tags, (tag) => DESCRIPTIVE_TAGS.includes(tag))
  const sections = [main, linked(TAG.exif), linked(TAG.gps)]
  if (!sections.some((section) => section.length)) return null
  const sizeOf = (section, extra = 0) => 2 + (section.length + extra) * 12 + 4 + section.reduce((sum, { data }) => sum + (data.length > 4 ? data.length + (data.length & 1) : 0), 0)
  const links = [[TAG.exif, sections[1]], [TAG.gps, sections[2]]].filter(([, section]) => section.length)
  let place = 8 + sizeOf(main, links.length)
  for (const [tag, section] of links) { main.push({ tag, type: 4, count: 1, data: u32(place) }); place += sizeOf(section) }
  let offset = 8
  const write = (section) => {
    const ordered = [...section].sort((a, b) => a.tag - b.tag)
    let spill = offset + 2 + ordered.length * 12 + 4
    const entries = []
    const values = []
    for (const { tag, type, count, data } of ordered) {
      const padded = data.length > 4 ? Buffer.concat([data, Buffer.alloc(data.length & 1)]) : Buffer.concat([data, Buffer.alloc(4 - data.length)])
      entries.push(u16(tag), u16(type), u32(count), data.length > 4 ? u32(spill) : padded)
      if (data.length > 4) { values.push(padded); spill += padded.length }
    }
    offset = spill
    return Buffer.concat([u16(ordered.length), ...entries, u32(0), ...values])
  }
  return new Uint8Array(Buffer.concat([Buffer.from(little ? 'II' : 'MM'), u16(42), u32(8), write(main), ...links.map(([, section]) => write(section))]))
}

// #endregion EXIF

/** Decodes and throws only errors that can be shown. */
function decodeExplained(bytes, options) {
  try {
    return decodeTiff(bytes, options)
  } catch (error) {
    if (String(error?.code || '').startsWith('TIFF_')) throw error
    if (error instanceof RangeError && /alloc/i.test(error.message)) throw Object.assign(new Error('There is not enough free memory to open this TIFF image.'), { code: 'TIFF_NO_MEMORY' })
    throw damaged()
  }
}

if (!isMainThread && workerData?.simpleTiffDecode) {
  try {
    const decoded = decodeExplained(workerData.bytes, workerData.options)
    parentPort.postMessage({ decoded }, [decoded.rgba.buffer])
  } catch (error) {
    parentPort.postMessage({ failure: { code: error.code, message: error.message } })
  }
}

/** decodeTiff on a worker thread. An AbortSignal stops the work at once. */
async function decodeTiffFile(input, { signal, ...options } = {}) {
  // Bundled into another file there is no file of its own to start a worker from: decode here.
  if (path.basename(__filename) !== 'tiff-decode.cjs') return decodeExplained(input, options)
  const bytes = new Uint8Array(input)
  let worker = null
  let stop = null
  try {
    return await new Promise((resolve, reject) => {
      stop = () => reject(new Error('Another image was opened instead.'))
      if (signal?.aborted) { stop(); return }
      worker = new Worker(__filename, { workerData: { simpleTiffDecode: true, bytes, options }, transferList: [bytes.buffer] })
      signal?.addEventListener('abort', stop, { once: true })
      worker.once('message', ({ decoded, failure }) => (decoded ? resolve(decoded) : reject(Object.assign(new Error(failure.message), { code: failure.code }))))
      worker.once('error', () => reject(damaged()))
      worker.once('exit', () => reject(damaged()))
    })
  } finally {
    signal?.removeEventListener('abort', stop)
    await worker?.terminate()
  }
}

/** The size of the first page as it is stored, and the number of pages; null when it cannot be read. */
function tiffInfo(input) {
  try {
    const { pages, first } = openTiff(Buffer.from(input.buffer, input.byteOffset, input.byteLength))
    return { width: first(pages[0], TAG.width, 0), height: first(pages[0], TAG.height, 0), pageCount: pages.length }
  } catch { return null }
}

module.exports = { decodeTiff, decodeTiffFile, tiffInfo }
