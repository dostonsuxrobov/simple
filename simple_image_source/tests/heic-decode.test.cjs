const test = require('node:test')
const assert = require('node:assert/strict')
const { convertIccToSrgb, decodeHeic } = require('../electron/heic-decode.cjs')
const {
  SRGB_COLUMNS, auxAlpha, box, buildExif, buildHeic, buildIcc, exifItem, fullBox, grid, iccColour, imir, irot, ispe, nclxColour, picture, pixi, xmpItem,
} = require('./heic-fixtures.cjs')

const RED = [230, 26, 26], GREEN = [26, 230, 26], BLUE = [26, 26, 230], WHITE = [230, 230, 230], GREY = [128, 128, 128]

function pixel(image, x, y) {
  const at = (y * image.width + x) * 4
  return [...image.rgba.subarray(at, at + 4)]
}
function near(actual, expected, tolerance = 4, message = '') {
  assert.ok(expected.every((value, index) => Math.abs(actual[index] - value) <= tolerance), `${message} ${actual} is not near ${expected}`)
}
/** The colours of the four quarters: top left, top right, bottom left, bottom right. */
function quarters(image, expected, message) {
  const { width, height } = image
  const spots = [[0.2, 0.2], [0.8, 0.2], [0.2, 0.8], [0.8, 0.8]]
  spots.forEach(([x, y], index) => near(pixel(image, Math.floor(width * x), Math.floor(height * y)), expected[index], 5, message))
}

test('a plain HEIC photo decodes to upright opaque RGBA', async () => {
  const bytes = buildHeic({ items: [picture(1, 'quad')] })
  const before = Buffer.from(bytes)
  const image = await decodeHeic(bytes)
  assert.deepEqual([image.width, image.height, image.rgba.length], [96, 64, 96 * 64 * 4])
  assert.ok(image.rgba instanceof Uint8Array)
  quarters(image, [RED, GREEN, BLUE, WHITE])
  assert.equal(pixel(image, 5, 5)[3], 255)
  assert.deepEqual([image.iccConverted, image.hasAlpha, image.bitDepth, image.exif, image.xmp], [false, false, 8, null, null])
  assert.ok(bytes.equals(before), 'the caller keeps its bytes')
})

test('the 4:2:0 and 10-bit kinds decode too', async () => {
  quarters(await decodeHeic(buildHeic({ items: [picture(1, 'quad420')] })), [RED, GREEN, BLUE, WHITE])
  const deep = await decodeHeic(buildHeic({ items: [picture(1, 'quad10')] }))
  quarters(deep, [RED, GREEN, BLUE, WHITE])
  assert.equal(deep.bitDepth, 10)
})

test('rotation and mirroring are applied once, whatever the EXIF orientation says', async () => {
  const turned = await decodeHeic(buildHeic({
    items: [picture(1, 'quad', [irot(3)]), exifItem(2, buildExif({ orientation: 6 }))],
    references: [{ type: 'cdsc', from: 2, to: [1] }],
  }))
  assert.deepEqual([turned.width, turned.height], [64, 96])
  // Three quarter turns anticlockwise: the bottom left comes to the top left.
  quarters(turned, [BLUE, RED, WHITE, GREEN])
  quarters(await decodeHeic(buildHeic({ items: [picture(1, 'quad', [imir(1)])] })), [GREEN, RED, WHITE, BLUE])
  // EXIF alone does not turn a HEIC: only its own rotation counts.
  const still = await decodeHeic(buildHeic({
    items: [picture(1, 'quad'), exifItem(2, buildExif({ orientation: 6 }))],
    references: [{ type: 'cdsc', from: 2, to: [1] }],
  }))
  quarters(still, [RED, GREEN, BLUE, WHITE])
})

test('a grid of tiles is put together and cut to its size', async () => {
  const { item, reference } = grid(9, { rows: 2, columns: 2, width: 120, height: 100, tiles: [1, 2, 3, 4] })
  const tiles = ['red', 'green', 'blue', 'grey'].map((name, index) => picture(index + 1, name, [], { hidden: true }))
  const image = await decodeHeic(buildHeic({ items: [...tiles, item], references: [reference], primary: 9 }))
  assert.deepEqual([image.width, image.height], [120, 100])
  quarters(image, [RED, GREEN, BLUE, GREY])
})

test('the primary picture is taken from a file with several', async () => {
  const image = await decodeHeic(buildHeic({ items: [picture(1, 'red'), picture(2, 'blue'), picture(3, 'green')], primary: 2 }))
  near(pixel(image, 30, 30), BLUE)
})

test('transparency is read, also when the colours are stored multiplied by it', async () => {
  const items = () => [picture(1, 'quad'), picture(2, 'quad420', [auxAlpha()], { hidden: true })]
  const straight = await decodeHeic(buildHeic({ items: items(), references: [{ type: 'auxl', from: 2, to: [1] }] }))
  assert.equal(straight.hasAlpha, true)
  quarters(straight, [RED, GREEN, BLUE, WHITE])
  const alphas = [[20, 12], [76, 12], [20, 51], [76, 51]].map(([x, y]) => pixel(straight, x, y)[3])
  // The alpha picture holds red, green, blue and white: their brightness is the opacity.
  assert.ok(alphas[2] < alphas[0] && alphas[0] < alphas[1] && alphas[1] < alphas[3], String(alphas))
  const multiplied = await decodeHeic(buildHeic({ items: items(), references: [{ type: 'auxl', from: 2, to: [1] }, { type: 'prem', from: 1, to: [2] }] }))
  assert.equal(pixel(multiplied, 20, 12)[3], alphas[0])
  assert.ok(pixel(multiplied, 20, 12)[0] === 255, 'colours are divided by the opacity')
})

test('Display P3 becomes sRGB, from a profile and from a colour code; an sRGB profile changes nothing', async () => {
  const plain = await decodeHeic(buildHeic({ items: [picture(1, 'quad')] }))
  const p3 = await decodeHeic(buildHeic({ items: [picture(1, 'quad', [iccColour(buildIcc())])] }))
  assert.equal(p3.iccConverted, true)
  // Display P3 (230, 26, 26) is out of range in sRGB's red, and grey stays grey.
  quarters(p3, [[250, 0, 0], [0, 233, 0], [21, 24, 238], WHITE], 'P3 profile')
  assert.notDeepEqual(pixel(p3, 20, 12), pixel(plain, 20, 12))
  const coded = await decodeHeic(buildHeic({ items: [picture(1, 'quad', [nclxColour(12, 13, 5)])] }))
  assert.equal(coded.iccConverted, true)
  quarters(coded, [0, 1, 2, 3].map((index) => pixel(p3, index % 2 ? 76 : 20, index > 1 ? 51 : 12)), 'P3 code')
  const srgb = await decodeHeic(buildHeic({ items: [picture(1, 'quad', [iccColour(buildIcc({ columns: SRGB_COLUMNS }))])] }))
  assert.equal(srgb.iccConverted, false)
  assert.deepEqual(srgb.rgba, plain.rgba)
  const deep = await decodeHeic(buildHeic({ items: [picture(1, 'quad10', [iccColour(buildIcc())])] }))
  quarters(deep, [[250, 0, 0], [0, 233, 0], [21, 24, 238], WHITE], 'P3 in 10 bits')
})

test('bright-light (PQ and HLG) photos come out in normal range', async () => {
  for (const transfer of [16, 18]) {
    const image = await decodeHeic(buildHeic({ items: [picture(1, 'quad10', [nclxColour(9, transfer, 9)])] }))
    assert.equal(image.iccConverted, true)
    const [r, g, b] = pixel(image, 20, 12)
    assert.ok(r > g + 40 && r > b + 40, `red stays red: ${r} ${g} ${b}`)
    const white = pixel(image, 76, 51)
    assert.ok(Math.min(...white.slice(0, 3)) > 200 && Math.max(...white.slice(0, 3)) - Math.min(...white.slice(0, 3)) < 12, String(white))
  }
})

test('the EXIF block starts at its TIFF header, and XMP comes along', async () => {
  const exif = buildExif()
  const image = await decodeHeic(buildHeic({
    items: [picture(1, 'quad'), exifItem(2, exif), xmpItem(3, '<x:xmpmeta/>')],
    references: [{ type: 'cdsc', from: 2, to: [1] }, { type: 'cdsc', from: 3, to: [1] }],
  }))
  assert.ok(Buffer.from(image.exif).equals(exif))
  assert.equal(Buffer.from(image.xmp).toString(), '<x:xmpmeta/>')
})

test('too large, damaged, foreign and empty files are refused with a plain message', async () => {
  const tile = picture(1, 'red', [], { hidden: true })
  const { item, reference } = grid(9, { rows: 1, columns: 1, width: 64, height: 64, tiles: [1] })
  const file = buildHeic({ items: [tile, item], references: [reference], primary: 9 })
  await assert.rejects(decodeHeic(file, { maxPixels: 1000 }), { code: 'HEIC_TOO_LARGE', message: /50 megapixels/ })
  await assert.rejects(decodeHeic(file, { maxSide: 63 }), { code: 'HEIC_TOO_LARGE' })
  // Only the header claims this size; no pixel is decoded to find out.
  const claims = grid(9, { rows: 1, columns: 1, width: 12800, height: 12800, tiles: [1] })
  await assert.rejects(decodeHeic(buildHeic({ items: [tile, claims.item], references: [claims.reference], primary: 9 })), { code: 'HEIC_TOO_LARGE' })
  const whole = buildHeic({ items: [picture(1, 'quad')] })
  await assert.rejects(decodeHeic(whole.subarray(0, whole.length - 150)), { code: 'HEIC_DAMAGED', message: /damaged/ })
  await assert.rejects(decodeHeic(whole.subarray(0, 60)), { code: 'HEIC_DAMAGED' })
  await assert.rejects(decodeHeic(new Uint8Array(0)), { code: 'HEIC_EMPTY' })
  await assert.rejects(decodeHeic(Buffer.from('this is not a photo at all, only text')), (error) => /^HEIC_/.test(error.code) && !/libheif|undefined/.test(error.message))
  const av1 = { id: 1, type: 'av01', data: Buffer.from([0x12, 0, 0x0a, 0x0a, 0, 0, 0, 0]), props: [box('av1C', Buffer.from([0x81, 0, 0x0c, 0])), ispe(64, 64), pixi(8, 8, 8)] }
  await assert.rejects(decodeHeic(buildHeic({ items: [av1], brand: 'mif1', brands: ['mif1'] })), { code: 'HEIC_UNSUPPORTED', message: /stored as AV1/ })
  const vvc = { id: 1, type: 'vvc1', data: Buffer.alloc(40, 1), props: [fullBox('vvcC', 0, 0, Buffer.alloc(8)), ispe(64, 64), pixi(8, 8, 8)] }
  await assert.rejects(decodeHeic(buildHeic({ items: [vvc], brand: 'mif1', brands: ['mif1', 'vvic'] })), { code: 'HEIC_UNSUPPORTED', message: /H\.266/ })
})

test('several photos at once wait for their turn, and an overtaken one stops', async () => {
  const file = buildHeic({ items: [picture(1, 'quad')] })
  const all = await Promise.all(Array.from({ length: 6 }, () => decodeHeic(file)))
  assert.equal(all.every((image) => image.width === 96), true)
  const control = new AbortController()
  const stopped = decodeHeic(file, { signal: control.signal })
  control.abort()
  await assert.rejects(stopped, { code: 'HEIC_CANCELLED' })
  assert.equal((await decodeHeic(file)).width, 96)
})

test('an ICC profile that works with tables is left alone', () => {
  const pixels = new Uint8Array([10, 20, 30, 255])
  assert.equal(convertIccToSrgb(pixels, buildIcc().subarray(0, 140)), false)
  assert.equal(convertIccToSrgb(pixels, null), false)
  assert.deepEqual([...pixels], [10, 20, 30, 255])
  const gamma = Buffer.concat([Buffer.from('curv\0\0\0\0', 'latin1'), Buffer.from([0, 0, 0, 1, 2, 0x33, 0, 0])])
  assert.equal(convertIccToSrgb(pixels, buildIcc({ columns: SRGB_COLUMNS, curve: gamma })), true)
})
