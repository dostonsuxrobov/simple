// HEIC and TIFF for the window: decoded off the main thread, then handed over as an uncompressed bitmap, which
// Chromium reads at once and everything that takes an image (viewer, layers, reading ahead) already understands.
const { decodeHeic } = require('./heic-decode.cjs')
const { decodeTiffFile } = require('./tiff-decode.cjs')

const HEADER_BYTES = 122

/** RGBA pixels (sRGB) as a BMP. An opaque one names no alpha channel, so it is drawn without blending. */
function rgbaToBmp(rgba, width, height, hasAlpha) {
  const bytes = Buffer.allocUnsafeSlow(HEADER_BYTES + rgba.byteLength)
  bytes.fill(0, 0, HEADER_BYTES)
  bytes.write('BM', 0, 'latin1')
  bytes.writeUInt32LE(bytes.length, 2)
  bytes.writeUInt32LE(HEADER_BYTES, 10)
  bytes.writeUInt32LE(108, 14)
  bytes.writeInt32LE(width, 18)
  bytes.writeInt32LE(-height, 22)
  bytes.writeUInt16LE(1, 26)
  bytes.writeUInt16LE(32, 28)
  bytes.writeUInt32LE(3, 30)
  bytes.writeUInt32LE(rgba.byteLength, 34)
  bytes.writeUInt32LE(0x000000ff, 54)
  bytes.writeUInt32LE(0x0000ff00, 58)
  bytes.writeUInt32LE(0x00ff0000, 62)
  bytes.writeUInt32LE(hasAlpha ? 0xff000000 : 0, 66)
  bytes.writeUInt32LE(0x73524742, 70)
  bytes.set(rgba, HEADER_BYTES)
  return bytes
}

/** What a save keeps from the original, in the shape of extractMetadata (image-metadata.cjs). */
function metadataOf(format, decoded) {
  return {
    format,
    exif: decoded.exif && Buffer.from(decoded.exif),
    xmp: decoded.xmp && Buffer.from(decoded.xmp),
    iptc: null,
    // The profile the colours were converted from: a save says so, and does not attach it again.
    icc: decoded.icc && Buffer.from(decoded.icc),
    iccName: null,
    density: null,
    pngText: [],
    pngSrgbIntent: null,
    pngColorChunks: false,
    bitDepth: Math.max(8, decoded.bitDepth),
    colorModel: decoded.colorModel || 'rgb',
    orientation: null,
    problems: [],
  }
}

/**
 * Decodes `bytes` of `format` ('heic' or 'tiff'). Options: `page` of a TIFF (from 1), `maxPixels` below the
 * usual limit, and an AbortSignal.
 */
async function decodeForWindow(format, bytes, { page = 1, maxPixels, signal } = {}) {
  const options = { signal, ...(maxPixels ? { maxPixels } : {}) }
  const decoded = format === 'heic' ? await decodeHeic(bytes, options) : await decodeTiffFile(bytes, { ...options, page: page - 1 })
  const notices = []
  if (decoded.partial) notices.push('This file ends too early: part of the picture may be missing.')
  if (decoded.colorModel === 'cmyk') notices.push('This picture has print colors (CMYK), shown here approximately.')
  return {
    data: rgbaToBmp(decoded.rgba, decoded.width, decoded.height, decoded.hasAlpha),
    width: decoded.width,
    height: decoded.height,
    opaque: !decoded.hasAlpha,
    page: (decoded.page ?? 0) + 1,
    pageCount: decoded.pageCount ?? 1,
    notices,
    metadata: metadataOf(format, decoded),
  }
}

module.exports = { decodeForWindow, rgbaToBmp }
