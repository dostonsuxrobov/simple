const test = require('node:test')
const assert = require('node:assert/strict')
const zlib = require('node:zlib')
const { decodeTiff, decodeTiffFile, tiffInfo } = require('../electron/tiff-decode.cjs')
const { QUARTERS, buildTiff, pageTags, quarters, written } = require('./tiff-fixtures.cjs')
const { buildIcc } = require('./heic-fixtures.cjs')

const pixel = (image, x, y) => [...image.rgba.subarray((y * image.width + x) * 4, (y * image.width + x) * 4 + 4)]
function assertQuarters(image, expected = QUARTERS, tolerance = 0, message = '') {
  const { width, height } = image
  ;[[0.2, 0.2], [0.8, 0.2], [0.2, 0.8], [0.8, 0.8]].forEach(([x, y], index) => {
    const actual = pixel(image, Math.floor(width * x), Math.floor(height * y))
    assert.ok(expected[index].every((value, channel) => Math.abs(actual[channel] - value) <= tolerance), `${message} quarter ${index}: ${actual} is not ${expected[index]}`)
  })
}
const rgbPage = (extra = {}, pieces = [quarters(20, 12)]) => ({ tags: pageTags(20, 12, extra), pieces })

test('RGB in both byte orders, and in the BigTIFF layout', () => {
  for (const options of [{ little: true }, { little: false }, { big: true }, { big: true, little: false }]) {
    const file = buildTiff([rgbPage()], options)
    const image = decodeTiff(file)
    assert.deepEqual([image.width, image.height, image.pageCount, image.hasAlpha, image.partial], [20, 12, 1, false, false])
    assertQuarters(image, QUARTERS, 0, JSON.stringify(options))
    assert.equal(pixel(image, 0, 0)[3], 255)
    assert.deepEqual(tiffInfo(file), { width: 20, height: 12, pageCount: 1 })
  }
})

test('fax pages (group 3 with one and two dimensions, group 4, run lengths) match the picture they were made from', () => {
  const white = (x, y) => (written.bits[y * 6 + (x >> 3)] >> (7 - (x & 7))) & 1
  for (const name of ['g4', 'g3', 'g3twoRows', 'rle']) {
    const image = decodeTiff(written[name])
    assert.deepEqual([image.width, image.height, image.partial], [48, 32, false], name)
    for (let y = 0; y < 32; y += 1) for (let x = 0; x < 48; x += 1) assert.equal(pixel(image, x, y)[0], white(x, y) * 255, `${name} at ${x}, ${y}`)
  }
})

test('LZW with prediction, Deflate, PackBits and JPEG', () => {
  assertQuarters(decodeTiff(written.lzw))
  assertQuarters(decodeTiff(written.jpeg), QUARTERS, 8)
  assertQuarters(decodeTiff(buildTiff([rgbPage({ compression: 8 }, [zlib.deflateSync(quarters(20, 12))])])))
  const packed = (data) => Buffer.concat(Array.from({ length: Math.ceil(data.length / 128) }, (_, index) => { const part = data.subarray(index * 128, index * 128 + 128); return Buffer.concat([Buffer.from([part.length - 1]), part]) }))
  assertQuarters(decodeTiff(buildTiff([rgbPage({ compression: 32773 }, [packed(quarters(20, 12))])])))
})

test('tiles, separate colour planes and several strips are put in their place', () => {
  const whole = quarters(20, 12)
  const tile = (left, top) => { const out = Buffer.alloc(16 * 16 * 3); for (let y = 0; y < 16; y += 1) for (let x = 0; x < 16; x += 1) if (left + x < 20 && top + y < 12) whole.copy(out, (y * 16 + x) * 3, ((top + y) * 20 + left + x) * 3, ((top + y) * 20 + left + x) * 3 + 3); return out }
  assertQuarters(decodeTiff(buildTiff([{ tags: { ...pageTags(20, 12), 322: [3, [16]], 323: [3, [16]] }, pieces: [tile(0, 0), tile(16, 0)] }])))
  const plane = (channel) => Buffer.from(Array.from({ length: 240 }, (_, index) => whole[index * 3 + channel]))
  assertQuarters(decodeTiff(buildTiff([rgbPage({ 284: [3, [2]] }, [plane(0), plane(1), plane(2)])])))
  assertQuarters(decodeTiff(buildTiff([rgbPage({ 278: [4, [5]] }, [whole.subarray(0, 300), whole.subarray(300, 600), whole.subarray(600)])])))
})

test('16-bit colours, grey in both senses, palettes, few bits and CMYK', () => {
  const deep = (little) => quarters(20, 12, (colour) => colour.flatMap((value) => (little ? [7, value] : [value, 7])))
  for (const little of [true, false]) {
    const image = decodeTiff(buildTiff([rgbPage({ bits: [16, 16, 16] }, [deep(little)])], { little }))
    assertQuarters(image)
    assert.equal(image.bitDepth, 16)
  }
  const greys = [10, 80, 160, 250]
  const grey = quarters(20, 12, (colour) => [greys[QUARTERS.indexOf(colour)]])
  assertQuarters(decodeTiff(buildTiff([rgbPage({ bits: [8], photometric: 1 }, [grey])])), greys.map((value) => [value, value, value]))
  assertQuarters(decodeTiff(buildTiff([rgbPage({ bits: [8], photometric: 0 }, [grey])])), greys.map((value) => [255 - value, 255 - value, 255 - value]))
  const map = [0, 1, 2].flatMap((channel) => Array.from({ length: 16 }, (_, index) => (QUARTERS[index]?.[channel] ?? 0) * 257))
  const nibbles = []
  for (let y = 0; y < 12; y += 1) for (let x = 0; x < 20; x += 2) nibbles.push(((x >= 10 ? 1 : 0) + (y >= 6 ? 2 : 0)) * 17)
  assertQuarters(decodeTiff(buildTiff([rgbPage({ bits: [4], photometric: 3, 320: [3, map] }, [Buffer.from(nibbles)])])))
  const inks = quarters(20, 12, (colour) => [...colour.map((value) => 230 - value), 25])
  const cmyk = decodeTiff(buildTiff([rgbPage({ bits: [8, 8, 8, 8], photometric: 5 }, [inks])]))
  assert.equal(cmyk.colorModel, 'cmyk')
  assertQuarters(cmyk, QUARTERS.map((colour) => colour.map((value) => Math.round((25 + value) * 230 / 255))), 1)
})

test('transparency: stored apart, multiplied into the colours, or meaningless', () => {
  const rgba = (multiply) => quarters(20, 12, (colour, x) => { const alpha = x < 10 ? 128 : 255; return [...colour.map((value) => (multiply ? Math.round(value * alpha / 255) : value)), alpha] })
  for (const kind of [1, 2]) {
    const image = decodeTiff(buildTiff([rgbPage({ bits: [8, 8, 8, 8], 338: [3, [kind]] }, [rgba(kind === 1)])]))
    assert.equal(image.hasAlpha, true)
    assertQuarters(image, QUARTERS, 1)
    assert.deepEqual([pixel(image, 2, 2)[3], pixel(image, 15, 2)[3]], [128, 255])
  }
  const empty = decodeTiff(buildTiff([rgbPage({ bits: [8, 8, 8, 8], 338: [3, [2]] }, [quarters(20, 12, (colour) => [...colour, 0])])]))
  assert.deepEqual([empty.hasAlpha, pixel(empty, 2, 2)[3]], [false, 255], 'a picture that is transparent all over is shown')
})

test('the orientation tag turns the picture upright', () => {
  const [a, b, c, d] = QUARTERS
  const expected = { 1: [a, b, c, d], 2: [b, a, d, c], 3: [d, c, b, a], 4: [c, d, a, b], 5: [a, c, b, d], 6: [c, a, d, b], 7: [d, b, c, a], 8: [b, d, a, c] }
  for (const [orientation, corners] of Object.entries(expected)) {
    const image = decodeTiff(buildTiff([rgbPage({ 274: [3, [Number(orientation)]] })]))
    assert.deepEqual([image.width, image.height], orientation >= 5 ? [12, 20] : [20, 12])
    assertQuarters(image, corners, 0, `orientation ${orientation}`)
  }
})

test('several pages: previews do not count, and each page can be asked for', () => {
  const grey = { tags: pageTags(6, 4, { bits: [8], photometric: 1 }), pieces: [Buffer.alloc(24, 77)] }
  const preview = { tags: { ...pageTags(4, 4, { bits: [8], photometric: 1 }), 254: [4, [1]] }, pieces: [Buffer.alloc(16, 5)] }
  const file = buildTiff([rgbPage(), preview, grey])
  assert.deepEqual([decodeTiff(file).page, decodeTiff(file).pageCount], [0, 2])
  const second = decodeTiff(file, { page: 1 })
  assert.deepEqual([second.width, second.height, second.page, pixel(second, 1, 1)[0]], [6, 4, 1, 77])
  assert.equal(decodeTiff(file, { page: 99 }).page, 1)
})

test('a Display P3 profile is converted to sRGB', () => {
  const image = decodeTiff(buildTiff([rgbPage({ 34675: [7, buildIcc()] })]))
  assert.equal(image.iccConverted, true)
  assertQuarters(image, [[250, 0, 0], [0, 234, 0], [26, 26, 240], [230, 230, 230]], 3)
})

test('camera and date notes come out as an EXIF block of their own', () => {
  const file = buildTiff([{ ...rgbPage({ 271: [2, 'Canon'], 282: [5, [[300, 1]]], 296: [3, [2]], 700: [1, Buffer.from('<x:xmpmeta/>')] }), exif: { 0x9003: [2, '2024:05:06 07:08:09'], 0x927c: [7, Buffer.alloc(20)] } }], { little: false })
  const image = decodeTiff(file)
  const { patchExif } = require('../electron/image-metadata.cjs')
  const { tiff } = patchExif(image.exif, { width: 20, height: 12 })
  assert.ok(tiff.includes('Canon') && tiff.includes('2024:05:06 07:08:09'))
  assert.equal(tiff.readUInt16BE(8), 4, 'make, resolution, its unit, EXIF, and nothing about how the pixels were stored')
  assert.equal(Buffer.from(image.xmp).toString(), '<x:xmpmeta/>')
})

test('damaged, too large and unusual files are refused with a plain message; a cut-off one shows what is there', () => {
  const file = buildTiff([rgbPage()])
  assert.throws(() => decodeTiff(file, { maxPixels: 100 }), { code: 'TIFF_TOO_LARGE', message: /50 megapixels/ })
  assert.throws(() => decodeTiff(buildTiff([{ tags: pageTags(30_000, 2), pieces: [Buffer.alloc(10)] }])), { code: 'TIFF_TOO_LARGE' })
  assert.throws(() => decodeTiff(file.subarray(0, 40)), { code: 'TIFF_DAMAGED', message: /damaged/ })
  assert.throws(() => decodeTiff(Buffer.from('II*\0\x08\0\0\0', 'latin1')), { code: 'TIFF_DAMAGED' })
  assert.throws(() => decodeTiff(buildTiff([rgbPage({ compression: 6 })])), { code: 'TIFF_UNSUPPORTED', message: /old kind of JPEG/ })
  assert.throws(() => decodeTiff(buildTiff([rgbPage({ photometric: 8 })])), { code: 'TIFF_UNSUPPORTED', message: /Lab colours/ })
  assert.throws(() => decodeTiff(buildTiff([rgbPage({ bits: [32, 32, 32], 339: [3, [3]] })])), { code: 'TIFF_UNSUPPORTED', message: /decimal point/ })
  const short = decodeTiff(buildTiff([rgbPage({}, [quarters(20, 12).subarray(0, 400)])]))
  assert.equal(short.partial, true)
  assert.deepEqual(pixel(short, 2, 2).slice(0, 3), QUARTERS[0])
  const loop = buildTiff([rgbPage(), rgbPage()])
  assert.equal(tiffInfo(loop).pageCount, 2)
  assert.equal(tiffInfo(Buffer.from('nothing here')), null)
})

test('the worker gives the same picture, passes messages on and can be stopped', async () => {
  const image = await decodeTiffFile(written.lzw)
  assertQuarters(image)
  await assert.rejects(decodeTiffFile(buildTiff([rgbPage({ compression: 6 })])), { code: 'TIFF_UNSUPPORTED' })
  const control = new AbortController()
  const stopped = decodeTiffFile(written.lzw, { signal: control.signal })
  control.abort()
  await assert.rejects(stopped, /Another image was opened/)
})
