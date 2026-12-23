// HEIC/HEIF decoding in plain Node (no Electron API), on a worker thread that ends with each photo: the
// WebAssembly memory of libheif only grows, and ending the thread is what gives it back. The library
// (libheif-js, LGPL-3.0) is loaded inside that thread, so nothing is loaded until a photo is opened.
// Also used as a copy by the PDF module, so it needs nothing else of this module.
const { Worker, isMainThread, parentPort, workerData } = require('node:worker_threads')

const LIMITS = Object.freeze({ maxBytes: 512 * 1024 * 1024, maxPixels: 50_000_000, maxSide: 20_000 })
/** A second photo may be read ahead while one opens; more would only add memory. */
const MAX_WORKERS = 2

const MESSAGES = Object.freeze({
  EMPTY: 'This image is empty.',
  FILE_TOO_LARGE: 'This image is larger than the 512 MB safety limit.',
  TOO_LARGE: 'This image is too large to edit safely. The limit is 50 megapixels and 20,000 pixels per side.',
  DAMAGED: 'This HEIC photo is damaged and could not be read.',
  NO_PICTURE: 'This HEIC file has no still picture in it.',
  UNSUPPORTED: 'This kind of HEIC photo cannot be opened here. Save it as JPEG or PNG in another program first.',
  NO_MEMORY: 'There is not enough free memory to open this HEIC photo.',
  CANCELLED: 'Another image was opened instead.',
})

function heicError(code, message = MESSAGES[code]) {
  return Object.assign(new Error(message), { code: `HEIC_${code}` })
}

// #region colour (ICC and nclx to sRGB)

/** Linear sRGB from XYZ, for a white of D50 (ICC profiles) and D65 (nclx). */
const XYZ_D50_TO_SRGB = [3.1341359, -1.6172206, -0.4907000, -0.9787955, 1.9162544, 0.0334427, 0.0719554, -0.2289768, 1.4053860]
const XYZ_D65_TO_SRGB = [3.2404542, -1.5371385, -0.4985314, -0.9692660, 1.8760108, 0.0415560, 0.0556434, -0.2040259, 1.0572252]
const ENCODE_STEPS = 16384
let encodeTable = null

const srgbToLinear = (value) => (value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4)
const linearToSrgb = (value) => (value <= 0.0031308 ? value * 12.92 : 1.055 * value ** (1 / 2.4) - 0.055)

function srgbEncodeTable() {
  if (!encodeTable) {
    encodeTable = new Uint8Array(ENCODE_STEPS + 1)
    for (let index = 0; index <= ENCODE_STEPS; index += 1) encodeTable[index] = Math.round(linearToSrgb(index / ENCODE_STEPS) * 255)
  }
  return encodeTable
}

function multiply(a, b) {
  const out = new Array(9)
  for (let row = 0; row < 3; row += 1) for (let column = 0; column < 3; column += 1) {
    out[row * 3 + column] = a[row * 3] * b[column] + a[row * 3 + 1] * b[column + 3] + a[row * 3 + 2] * b[column + 6]
  }
  return out
}

/** An ICC tone curve ('curv' or 'para') as a function of 0..1, or null when it is of another kind. */
function iccCurve(view, offset, size) {
  if (size < 12) return null
  const type = view.getUint32(offset)
  if (type === 0x63757276) { // 'curv'
    const count = view.getUint32(offset + 8)
    if (count === 0) return (value) => value
    if (12 + count * 2 > size) return null
    if (count === 1) {
      const gamma = view.getUint16(offset + 12) / 256
      return (value) => value ** gamma
    }
    return (value) => {
      const at = value * (count - 1)
      const low = Math.min(count - 2, Math.floor(at))
      const first = view.getUint16(offset + 12 + low * 2)
      return (first + (view.getUint16(offset + 14 + low * 2) - first) * (at - low)) / 65535
    }
  }
  if (type === 0x70617261) { // 'para'
    const kind = view.getUint16(offset + 8)
    const length = [1, 3, 4, 5, 7][kind]
    if (!length || 12 + length * 4 > size) return null
    const [g, a = 1, b = 0, c = 0, d = 0, e = 0, f = 0] = Array.from({ length }, (_, index) => view.getInt32(offset + 12 + index * 4) / 65536)
    if (kind === 0) return (value) => value ** g
    if (kind === 1) return (value) => (value >= -b / a ? (a * value + b) ** g : 0)
    if (kind === 2) return (value) => (value >= -b / a ? (a * value + b) ** g + c : c)
    return (value) => (value >= d ? (a * value + b) ** g + e : c * value + f)
  }
  return null
}

/** The curves and matrix (to linear sRGB) of an RGB or grey ICC profile, or null when it works another way. */
function parseIcc(icc) {
  if (!icc || icc.byteLength < 132) return null
  const view = new DataView(icc.buffer, icc.byteOffset, icc.byteLength)
  if (view.getUint32(36) !== 0x61637370) return null // 'acsp'
  const space = view.getUint32(16)
  const tags = new Map()
  const count = Math.min(view.getUint32(128), 200)
  for (let index = 0; index < count && 144 + index * 12 <= icc.byteLength; index += 1) {
    const offset = view.getUint32(136 + index * 12)
    const size = view.getUint32(140 + index * 12)
    if (offset + size <= icc.byteLength) tags.set(view.getUint32(132 + index * 12), { offset, size })
  }
  const curve = (tag) => { const at = tags.get(tag); return at ? iccCurve(view, at.offset, at.size) : null }
  if (space === 0x47524159) { // 'GRAY'
    const grey = curve(0x6b545243)
    return grey ? { curves: [grey, grey, grey], matrix: [1, 0, 0, 0, 1, 0, 0, 0, 1] } : null
  }
  if (space !== 0x52474220) return null // 'RGB '
  const columns = [0x7258595a, 0x6758595a, 0x6258595a].map((tag) => {
    const at = tags.get(tag)
    return at && at.size >= 20 ? [0, 1, 2].map((axis) => view.getInt32(at.offset + 8 + axis * 4) / 65536) : null
  })
  const curves = [0x72545243, 0x67545243, 0x62545243].map(curve)
  if (columns.includes(null) || curves.includes(null)) return null
  return { curves, matrix: multiply(XYZ_D50_TO_SRGB, [0, 1, 2].flatMap((axis) => columns.map((column) => column[axis]))) }
}

const NCLX_PRIMARIES = {
  1: [0.640, 0.330, 0.300, 0.600, 0.150, 0.060],
  5: [0.640, 0.330, 0.290, 0.600, 0.150, 0.060],
  6: [0.630, 0.340, 0.310, 0.595, 0.155, 0.070],
  9: [0.708, 0.292, 0.170, 0.797, 0.131, 0.046],
  12: [0.680, 0.320, 0.265, 0.690, 0.150, 0.060],
}

function primariesToSrgb([rx, ry, gx, gy, bx, by]) {
  const white = [0.3127 / 0.3290, 1, (1 - 0.3127 - 0.3290) / 0.3290]
  const m = [rx / ry, gx / gy, bx / by, 1, 1, 1, (1 - rx - ry) / ry, (1 - gx - gy) / gy, (1 - bx - by) / by]
  const cofactor = (a, b, c, d) => m[a] * m[d] - m[b] * m[c]
  const determinant = m[0] * cofactor(4, 5, 7, 8) - m[1] * cofactor(3, 5, 6, 8) + m[2] * cofactor(3, 4, 6, 7)
  const inverse = [
    cofactor(4, 5, 7, 8), -cofactor(1, 2, 7, 8), cofactor(1, 2, 4, 5),
    -cofactor(3, 5, 6, 8), cofactor(0, 2, 6, 8), -cofactor(0, 2, 3, 5),
    cofactor(3, 4, 6, 7), -cofactor(0, 1, 6, 7), cofactor(0, 1, 3, 4),
  ].map((value) => value / determinant)
  const scale = [0, 1, 2].map((row) => inverse[row * 3] * white[0] + inverse[row * 3 + 1] * white[1] + inverse[row * 3 + 2] * white[2])
  return multiply(XYZ_D65_TO_SRGB, m.map((value, index) => value * scale[index % 3]))
}

/** Bright-light transfers in units of paper white (203 nits, ITU-R BT.2408). */
function pqToLinear(value) {
  const power = value ** (1 / 78.84375)
  return (Math.max(0, power - 0.8359375) / (18.8515625 - 18.6875 * power)) ** (1 / 0.1593017578125) * 10000 / 203
}
function hlgToScene(value) {
  return value <= 0.5 ? value * value / 3 : (Math.exp((value - 0.55991073) / 0.17883277) + 0.28466892) / 12
}

/** What an nclx colour description needs to become sRGB, or null when the pixels already are. */
function parseNclx({ primaries, transfer }) {
  const hdr = transfer === 16 ? 'pq' : transfer === 18 ? 'hlg' : null
  const known = NCLX_PRIMARIES[primaries]
  if (!hdr && (!known || primaries === 1)) return null
  const curve = hdr === 'pq' ? pqToLinear : hdr === 'hlg' ? hlgToScene
    : transfer === 4 ? (value) => value ** 2.2 : transfer === 8 ? (value) => value : srgbToLinear
  return { curves: [curve, curve, curve], matrix: known ? primariesToSrgb(known) : [1, 0, 0, 0, 1, 0, 0, 0, 1], hdr }
}

/** True when a profile is sRGB (the usual one), so its pixels are kept exactly as they are. */
function isSrgb({ curves, matrix, hdr }) {
  if (hdr || matrix.some((value, index) => Math.abs(value - (index % 4 === 0 ? 1 : 0)) > 0.004)) return false
  for (let step = 0; step <= 16; step += 1) {
    if (curves.some((curve) => Math.abs(linearToSrgb(Math.max(0, curve(step / 16))) - step / 16) > 0.006)) return false
  }
  return true
}

/** Converts `source` (RGBA, `max` = its white level) to 8-bit sRGB in `target`, which may be the same array. */
function applyColour(source, target, max, { curves, matrix, hdr }) {
  const encode = srgbEncodeTable()
  const tables = curves.map((curve) => Float32Array.from({ length: max + 1 }, (_, value) => curve(value / max)))
  const [red, green, blue] = tables
  const [m0, m1, m2, m3, m4, m5, m6, m7, m8] = matrix
  for (let at = 0; at < source.length; at += 4) {
    let r = red[source[at]]
    let g = green[source[at + 1]]
    let b = blue[source[at + 2]]
    if (hdr === 'hlg') {
      const gain = 1000 / 203 * Math.max(1e-6, 0.2627 * r + 0.678 * g + 0.0593 * b) ** 0.2
      r *= gain; g *= gain; b *= gain
    }
    let x = m0 * r + m1 * g + m2 * b
    let y = m3 * r + m4 * g + m5 * b
    let z = m6 * r + m7 * g + m8 * b
    if (hdr) {
      // Highlights above paper white roll off instead of turning flat white; the hue stays.
      const peak = Math.max(x, y, z)
      if (peak > 0.75) {
        const scale = (0.75 + 0.25 * (1 - Math.exp((0.75 - peak) / 0.25))) / peak
        x *= scale; y *= scale; z *= scale
      }
    }
    target[at] = encode[x <= 0 ? 0 : x >= 1 ? ENCODE_STEPS : (x * ENCODE_STEPS + 0.5) | 0]
    target[at + 1] = encode[y <= 0 ? 0 : y >= 1 ? ENCODE_STEPS : (y * ENCODE_STEPS + 0.5) | 0]
    target[at + 2] = encode[z <= 0 ? 0 : z >= 1 ? ENCODE_STEPS : (z * ENCODE_STEPS + 0.5) | 0]
    if (source !== target) target[at + 3] = Math.round(source[at + 3] * 255 / max)
  }
}

/**
 * Converts RGBA pixels in place from an RGB or grey ICC profile to sRGB. False when nothing was changed:
 * the profile is sRGB already, or is a kind this does not read (tables instead of curves, CMYK).
 */
function convertIccToSrgb(rgba, icc) {
  const profile = parseIcc(icc)
  if (!profile || isSrgb(profile)) return false
  applyColour(rgba, rgba, 255, profile)
  return true
}

// #endregion colour

// #region worker (libheif)

const HEIF = Object.freeze({
  colorspaceRgb: 1, interleavedRgba: 11, interleavedRgba16: 15, channelInterleaved: 10,
  invalidInput: 2, unsupportedFile: 3, unsupportedFeature: 4, noMemory: 6, limitExceeded: 1000,
  profile: { rICC: 0x72494343, prof: 0x70726f66, nclx: 0x6e636c78 },
})
const CODEC_NAMES = { av01: 'AV1', vvc1: 'H.266 (VVC)', avc1: 'H.264', j2k1: 'JPEG 2000', unci: 'uncompressed data' }

function decodeWithLibheif(bytes, limits) {
  const fs = require('node:fs')
  const heif = require('libheif-js/libheif-wasm/libheif.js')({
    wasmBinary: fs.readFileSync(require.resolve('libheif-js/libheif-wasm/libheif.wasm')),
    print() {}, printErr() {},
  })
  // The memory views are read anew each time: they are replaced whenever the memory grows.
  const u32 = (pointer) => heif.HEAPU32[pointer >>> 2]
  const allocate = (size) => {
    const pointer = heif._malloc(size)
    if (!pointer) throw heicError('NO_MEMORY')
    return pointer
  }
  const scratch = allocate(256)
  const result = scratch + 128
  const fourcc = (value) => String.fromCharCode(value >>> 24, (value >>> 16) & 255, (value >>> 8) & 255, value & 255)

  const context = heif._heif_context_alloc()
  heif._heif_context_set_max_decoding_threads(context, 0)

  /** The codec name when the pictures in the file are of a kind this library build cannot decode. */
  const foreignCodec = () => {
    const count = Math.min(heif._heif_context_get_number_of_items(context), 4096)
    if (!count) {
      // The file was refused as a whole: the name of its decoder settings box still tells the kind.
      const head = Buffer.from(bytes.buffer, bytes.byteOffset, Math.min(bytes.byteLength, 65536)).toString('latin1')
      return head.includes('hvcC') ? null : head.includes('vvcC') ? CODEC_NAMES.vvc1 : head.includes('av1C') ? CODEC_NAMES.av01 : null
    }
    const list = allocate(count * 4)
    const found = heif._heif_context_get_list_of_item_IDs(context, list, count)
    const types = Array.from({ length: found }, (_, index) => fourcc(heif._heif_item_get_item_type(context, u32(list + index * 4)) >>> 0))
    heif._free(list)
    return types.includes('hvc1') ? null : CODEC_NAMES[types.find((type) => CODEC_NAMES[type])] || null
  }
  /** Calls a libheif function that returns a heif_error struct, and turns a failure into a plain message. */
  const check = (call) => {
    call(result)
    const code = u32(result)
    if (code === 0) return
    const subcode = u32(result + 4)
    if (code === HEIF.noMemory) throw heicError(subcode === HEIF.limitExceeded ? 'TOO_LARGE' : 'NO_MEMORY')
    const codec = foreignCodec()
    if (codec) throw heicError('UNSUPPORTED', `This HEIC photo is stored as ${codec}, which cannot be opened here. Save it as JPEG or PNG in another program first.`)
    throw heicError(subcode === HEIF.limitExceeded || code === HEIF.unsupportedFile || code === HEIF.unsupportedFeature ? 'UNSUPPORTED' : 'DAMAGED')
  }

  const input = allocate(bytes.byteLength)
  heif.HEAPU8.set(bytes, input)
  check((error) => heif._heif_context_read_from_memory_without_copy(error, context, input, bytes.byteLength, 0))
  if (heif._heif_context_get_number_of_top_level_images(context) < 1) throw heicError('NO_PICTURE')
  check((error) => heif._heif_context_get_primary_image_handle(error, context, scratch))
  const handle = u32(scratch)

  // Upright size: libheif applies the file's own rotation and mirroring. An EXIF orientation is only a note.
  const width = heif._heif_image_handle_get_width(handle)
  const height = heif._heif_image_handle_get_height(handle)
  if (!(width > 0 && height > 0)) throw heicError('DAMAGED')
  if (width > limits.maxSide || height > limits.maxSide || width * height > limits.maxPixels) throw heicError('TOO_LARGE')

  const profileType = heif._heif_image_handle_get_color_profile_type(handle) >>> 0
  let colour = null
  let icc = null
  if (profileType === HEIF.profile.prof || profileType === HEIF.profile.rICC) {
    const size = heif._heif_image_handle_get_raw_color_profile_size(handle)
    const pointer = allocate(size || 1)
    check((error) => heif._heif_image_handle_get_raw_color_profile(error, handle, pointer))
    icc = heif.HEAPU8.slice(pointer, pointer + size)
    colour = parseIcc(icc)
    heif._free(pointer)
  } else if (profileType === HEIF.profile.nclx) {
    check((error) => heif._heif_image_handle_get_nclx_color_profile(error, handle, scratch + 8))
    const nclx = u32(scratch + 8)
    colour = parseNclx({ primaries: u32(nclx + 4), transfer: u32(nclx + 8) })
    heif._heif_nclx_color_profile_free(nclx)
  }
  if (colour && isSrgb(colour)) colour = null

  const metadata = readMetadata()
  const bitDepth = Math.max(8, heif._heif_image_handle_get_luma_bits_per_pixel(handle))
  // Colours are converted from all the bits there are; bright-light pictures band visibly from 8.
  const deep = Boolean(colour) && bitDepth > 8
  check((error) => heif._heif_decode_image(error, handle, scratch, HEIF.colorspaceRgb, deep ? HEIF.interleavedRgba16 : HEIF.interleavedRgba, 0))
  const image = u32(scratch)
  if (heif._heif_image_get_width(image, HEIF.channelInterleaved) !== width || heif._heif_image_get_height(image, HEIF.channelInterleaved) !== height) throw heicError('DAMAGED')
  const plane = heif._heif_image_get_plane_readonly(image, HEIF.channelInterleaved, scratch)
  const stride = u32(scratch)
  if (!plane) throw heicError('DAMAGED')

  const rgba = new Uint8Array(width * height * 4)
  if (deep) {
    const max = 2 ** heif._heif_image_get_bits_per_pixel_range(image, HEIF.channelInterleaved) - 1
    for (let row = 0; row < height; row += 1) {
      const start = (plane + row * stride) >>> 1
      applyColour(heif.HEAPU16.subarray(start, start + width * 4), rgba.subarray(row * width * 4, (row + 1) * width * 4), max, colour)
    }
  } else {
    for (let row = 0; row < height; row += 1) rgba.set(heif.HEAPU8.subarray(plane + row * stride, plane + row * stride + width * 4), row * width * 4)
  }
  const hasAlpha = Boolean(heif._heif_image_handle_has_alpha_channel(handle))
  if (hasAlpha && heif._heif_image_handle_is_premultiplied_alpha(handle)) {
    for (let at = 0; at < rgba.length; at += 4) {
      const alpha = rgba[at + 3]
      if (alpha === 0 || alpha === 255) continue
      for (let channel = at; channel < at + 3; channel += 1) rgba[channel] = Math.min(255, Math.round(rgba[channel] * 255 / alpha))
    }
  }
  if (colour && !deep) applyColour(rgba, rgba, 255, colour)
  return { width, height, rgba, iccConverted: Boolean(colour), hasAlpha, bitDepth, icc: colour ? icc : null, ...metadata }

  /** The photo's EXIF (from its TIFF header on) and XMP blocks, or null. */
  function readMetadata() {
    const found = { exif: null, xmp: null }
    const count = Math.min(heif._heif_image_handle_get_number_of_metadata_blocks(handle, 0), 64)
    if (count < 1) return found
    const list = allocate(count * 4)
    const listed = heif._heif_image_handle_get_list_of_metadata_block_IDs(handle, 0, list, count)
    for (let index = 0; index < listed; index += 1) {
      const id = u32(list + index * 4)
      const text = (pointer) => { let end = pointer; while (end - pointer < 100 && heif.HEAPU8[end]) end += 1; return String.fromCharCode(...heif.HEAPU8.subarray(pointer, end)) }
      const type = text(heif._heif_image_handle_get_metadata_type(handle, id))
      const kind = type === 'Exif' ? 'exif' : type === 'mime' && text(heif._heif_image_handle_get_metadata_content_type(handle, id)) === 'application/rdf+xml' ? 'xmp' : null
      const size = heif._heif_image_handle_get_metadata_size(handle, id)
      if (!kind || found[kind] || size < 5 || size > 32 * 1024 * 1024) continue
      const pointer = allocate(size)
      heif._heif_image_handle_get_metadata(result, handle, id, pointer)
      if (u32(result) === 0) {
        // An Exif item starts with the distance to its TIFF header.
        const skip = kind === 'exif' ? 4 + new DataView(heif.HEAPU8.buffer, pointer, 4).getUint32(0) : 0
        if (skip < size) found[kind] = heif.HEAPU8.slice(pointer + skip, pointer + size)
      }
      heif._free(pointer)
    }
    heif._free(list)
    return found
  }
}

if (!isMainThread && workerData?.simpleHeicDecode) {
  try {
    const decoded = decodeWithLibheif(workerData.bytes, workerData.limits)
    parentPort.postMessage({ decoded }, [decoded.rgba.buffer])
  } catch (error) {
    const known = String(error?.code || '').startsWith('HEIC_')
    const memory = error instanceof RangeError || /out of memory|OOM|enlarge memory/i.test(String(error?.message))
    parentPort.postMessage({ failure: known ? { code: error.code.slice(5), message: error.message } : { code: memory ? 'NO_MEMORY' : 'DAMAGED' } })
  }
}

// #endregion worker

let active = 0
const waiting = []

function release() {
  active -= 1
  waiting.shift()?.()
}

/**
 * Decodes the main picture of HEIC/HEIF bytes. Resolves
 * { width, height, rgba, iccConverted, hasAlpha, bitDepth, icc, exif, xmp }: `rgba` is a Uint8Array in sRGB,
 * upright, with straight alpha; `iccConverted` says that the colours were converted (for example from Display P3)
 * and `icc` is the profile they came from, if any; `exif` (from its TIFF header on) and `xmp` are the photo's own
 * blocks or null.
 * Rejects with a message for the user and a code (HEIC_DAMAGED, HEIC_UNSUPPORTED, HEIC_TOO_LARGE, ...).
 * The size is checked before any pixel is decoded. An AbortSignal stops the work at once.
 */
async function decodeHeic(input, { signal, ...limits } = {}) {
  const bytes = new Uint8Array(ArrayBuffer.isView(input) ? new Uint8Array(input.buffer, input.byteOffset, input.byteLength) : input || 0)
  const allowed = { ...LIMITS, ...limits }
  if (!bytes.byteLength) throw heicError('EMPTY')
  if (bytes.byteLength > allowed.maxBytes) throw heicError('FILE_TOO_LARGE')
  if (active >= MAX_WORKERS) await new Promise((resolve) => waiting.push(() => { active += 1; resolve() }))
  else active += 1
  let worker = null
  let stop = null
  try {
    if (signal?.aborted) throw heicError('CANCELLED')
    return await new Promise((resolve, reject) => {
      worker = new Worker(__filename, { workerData: { simpleHeicDecode: true, bytes, limits: allowed }, transferList: [bytes.buffer] })
      stop = () => reject(heicError('CANCELLED'))
      signal?.addEventListener('abort', stop, { once: true })
      worker.once('message', ({ decoded, failure }) => (decoded ? resolve(decoded) : reject(heicError(failure.code, failure.message))))
      worker.once('error', (error) => reject(heicError(error?.code === 'ERR_WORKER_OUT_OF_MEMORY' ? 'NO_MEMORY' : 'DAMAGED')))
      worker.once('exit', () => reject(heicError('DAMAGED')))
    })
  } finally {
    signal?.removeEventListener('abort', stop)
    await worker?.terminate()
    release()
  }
}

module.exports = { convertIccToSrgb, decodeHeic }
