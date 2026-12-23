// Small HEIC files for the tests, put together here from a few HEVC pictures of flat colours. The HEVC data was
// made for this project (encoded with x265 from generated pixels), so no photo of anyone is involved.
// `quad` is 96 x 64: red top left, green top right, blue bottom left, white bottom right. The others are
// 64 x 64 tiles of one colour.
const CODED = {
  quad: {
    hvcC: 'AQQIAAAAAAAAAAAAHvAA/P/4+AAADwMgAAEAF0ABDAH//wQIAAADAJ44AAADAAAeugJAIQABACpCAQEECAAAAwCeOAAAAwAAHpAGECCy3UklNc3AQ0GBAAADAAEAAAMAAQgiAAEACEQBwXKGDAIk',
    data: 'AAAA4CgBrwY4Wvz9N/iWB///uAb6H+u0cLvlabr8S9X/+qbv/+9/HZjhTl2gJ3OqiPjPAMzSxY2TbYF+AEdac+g6CJoQHaO6r0AS25ABCAXuM81R0LeODKgCSGrySXnMjFM75bA0ATBw3XhvE6Jm5NwJBrR1/umqo38PFZ//bFF/FYM+PXRhAp8mUP64qw8/evEb1Rj9oeC99e9m6P6oNr+K8n+BuQwAiED3SU2QU4CAiB7bXbvtjsn/ZIf//u682OP+v//5FCuew0B0eMvcQUh/mb9sILc4cpaCbRLO9fX/pkHe',
  },
  quad10: {
    hvcC: 'AQQIAAAAAAAAAAAAHvAA/P/6+gAADwMgAAEAF0ABDAH//wQIAAADAJw4AAADAAAeugJAIQABACtCAQEECAAAAwCcOAAAAwAAHpAGECCbLdSSU1zcBDQYEAAAAwAQAAADABCAIgABAAhEAcFyhgwCJA==',
    data: 'AAAAdygBrwY48g1vz9N/icH///uWx6H+vHiLvlabr8S9X/+n5P/++RHZiN4HY5le0vxJ9OPJ8z/tmxCvx8bZWv8lTyN/EW7f/2yjhCoGmPfsqeH/NYrHt+dBJv2EKcBK1I7pDA4D7/vLjzt8EjqUjGp89jXqIHN+ulfA',
  },
  quad420: {
    hvcC: 'AQNwAAAAAAAAAAAAHvAA/P34+AAADwMgAAEAGEABDAH//wNwAAADAJAAAAMAAAMAHroCQCEAAQArQgEBA3AAAAMAkAAAAwAAAwAeoDCBBZbqSSmubgIaDAgAAAMACAAAAwAIQCIAAQAHRAHBcrAiQA==',
    data: 'AAAA4CgBrwY4Wvz9N/iWB///uAb6H+u0cLvlabr8S9X/+qbv/+9/HZjhTl2gJ3OqiPjPAMzSxY2TbYF+AEdac+g6CJoQHaO6r0AS25ABCAXuM81R0LeODKgCSGrySXnMjFM75bA0ATBw3XhvE6Jm5NwJBrR1/umqo38PFZ//bFF/FYM+PXRhAp8mUP64qw8/evEb1Rj9oeC99e9m6P6oNr+K8n+BuQwAiED3SU2QU4CAiB7bXbvtjsn/ZIf//u682OP+v//5FCuew0B0eMvcQUh/mb9sILc4cpaCbRLO9fX/pkHe',
  },
  red: {
    hvcC: 'AQNwAAAAAAAAAAAAHvAA/P34+AAADwMgAAEAGEABDAH//wNwAAADAJAAAAMAAAMAHroCQCEAAQArQgEBA3AAAAMAkAAAAwAAAwAeoCCBBZbqSSmubgIaDAgAAAMACAAAAwAIQCIAAQAHRAHBcrAiQA==',
    data: 'AAAAGygBrwY4Wvz9N/iWB///uAb6H+u04qvEJj9fgA==',
  },
  green: {
    hvcC: 'AQNwAAAAAAAAAAAAHvAA/P34+AAADwMgAAEAGEABDAH//wNwAAADAJAAAAMAAAMAHroCQCEAAQArQgEBA3AAAAMAkAAAAwAAAwAeoCCBBZbqSSmubgIaDAgAAAMACAAAAwAIQCIAAQAHRAHBcrAiQA==',
    data: 'AAAAGigBrwY4Wvz7V+3df//9wl3//6TX6q8QmP1+',
  },
  blue: {
    hvcC: 'AQNwAAAAAAAAAAAAHvAA/P34+AAADwMgAAEAGEABDAH//wNwAAADAJAAAAMAAAMAHroCQCEAAQArQgEBA3AAAAMAkAAAAwAAAwAeoCCBBZbqSSmubgIaDAgAAAMACAAAAwAIQCIAAQAHRAHBcrAiQA==',
    data: 'AAAAGigBrwY4Wvz9N/wmN/kf6EDH//hDiq8QmP1+',
  },
  grey: {
    hvcC: 'AQNwAAAAAAAAAAAAHvAA/P34+AAADwMgAAEAGEABDAH//wNwAAADAJAAAAMAAAMAHroCQCEAAQArQgEBA3AAAAMAkAAAAwAAAwAeoCCBBZbqSSmubgIaDAgAAAMACAAAAwAIQCIAAQAHRAHBcrAiQA==',
    data: 'AAAADSgBrwY4W4r2qrrtIz4=',
  },
}

const u8 = (...values) => Buffer.from(values)
const u16 = (value) => { const out = Buffer.alloc(2); out.writeUInt16BE(value); return out }
const u32 = (value) => { const out = Buffer.alloc(4); out.writeUInt32BE(value >>> 0); return out }
const ascii = (value) => Buffer.from(value, 'latin1')
const box = (type, ...parts) => { const body = Buffer.concat(parts); return Buffer.concat([u32(body.length + 8), ascii(type), body]) }
const fullBox = (type, version, flags, ...parts) => box(type, u32((version << 24) | flags), ...parts)

const ispe = (width, height) => fullBox('ispe', 0, 0, u32(width), u32(height))
const pixi = (...bits) => fullBox('pixi', 0, 0, u8(bits.length, ...bits))
/** Quarter turns anticlockwise. */
const irot = (turns) => box('irot', u8(turns))
/** 0: top and bottom swap; 1: left and right swap. */
const imir = (axis) => box('imir', u8(axis))
const iccColour = (icc) => box('colr', ascii('prof'), icc)
const nclxColour = (primaries, transfer, matrix, full = true) => box('colr', ascii('nclx'), u16(primaries), u16(transfer), u16(matrix), u8(full ? 0x80 : 0))
const auxAlpha = () => fullBox('auxC', 0, 0, ascii('urn:mpeg:hevc:2015:auxid:1\0'))

/** A picture item made of one of the CODED pictures. */
function picture(id, name, props = [], extra = {}) {
  const quad = name.startsWith('quad')
  const depth = name === 'quad10' ? 10 : 8
  return {
    id, type: 'hvc1', data: Buffer.from(CODED[name].data, 'base64'),
    props: [box('hvcC', Buffer.from(CODED[name].hvcC, 'base64')), ispe(quad ? 96 : 64, 64), pixi(depth, depth, depth), ...props], ...extra,
  }
}

/** A grid item over tiles, and the reference that names them. */
function grid(id, { rows, columns, width, height, tiles, props = [] }) {
  const wide = width > 65535 || height > 65535
  const size = wide ? [u32(width), u32(height)] : [u16(width), u16(height)]
  return {
    item: { id, type: 'grid', data: Buffer.concat([u8(0, wide ? 1 : 0, rows - 1, columns - 1), ...size]), props: [ispe(width, height), pixi(8, 8, 8), ...props] },
    reference: { type: 'dimg', from: id, to: tiles },
  }
}

/** Puts items ({ id, type, data, props, hidden }) and references ({ type, from, to }) into a HEIC file. */
function buildHeic({ items, references = [], primary = items[0].id, brand = 'heic', brands = ['mif1', 'heic'] }) {
  const properties = []
  const associations = items.map((item) => item.props?.map((prop) => {
    let index = properties.findIndex((known) => known.equals(prop))
    if (index < 0) index = properties.push(prop) - 1
    const essential = ['hvcC', 'irot', 'imir', 'av1C'].includes(prop.toString('latin1', 4, 8))
    return u16((essential ? 0x8000 : 0) | (index + 1))
  }) || [])
  const ftyp = box('ftyp', ascii(brand), u32(0), ...brands.map(ascii))
  const meta = (start) => {
    let offset = start
    const locations = items.map((item) => {
      const entry = Buffer.concat([u16(item.id), u16(0), u16(1), u32(offset), u32(item.data.length)])
      offset += item.data.length
      return entry
    })
    return fullBox('meta', 0, 0,
      fullBox('hdlr', 0, 0, u32(0), ascii('pict'), Buffer.alloc(13)),
      fullBox('pitm', 0, 0, u16(primary)),
      fullBox('iloc', 0, 0, u8(0x44, 0x00), u16(items.length), ...locations),
      fullBox('iinf', 0, 0, u16(items.length), ...items.map((item) => fullBox('infe', 2, item.hidden ? 1 : 0, u16(item.id), u16(0), ascii(item.type), u8(0), item.contentType ? ascii(`${item.contentType}\0`) : Buffer.alloc(0)))),
      ...(references.length ? [fullBox('iref', 0, 0, ...references.map(({ type, from, to }) => box(type, u16(from), u16(to.length), ...to.map(u16))))] : []),
      box('iprp', box('ipco', ...properties), fullBox('ipma', 0, 1, u32(items.length), ...items.map((item, index) => Buffer.concat([u16(item.id), u8(associations[index].length), ...associations[index]])))),
    )
  }
  const start = ftyp.length + meta(0).length + 8
  return Buffer.concat([ftyp, meta(start), box('mdat', ...items.map((item) => item.data))])
}

/** A matrix/curve RGB profile; the default is Display P3 as iPhones write it. */
function buildIcc({ columns = [[0.51512, 0.2412, -0.00105], [0.29198, 0.69225, 0.04189], [0.1571, 0.06657, 0.78407]], curve = null } = {}) {
  const s15 = (value) => { const out = Buffer.alloc(4); out.writeInt32BE(Math.round(value * 65536)); return out }
  const xyz = (values) => Buffer.concat([ascii('XYZ '), u32(0), ...values.map(s15)])
  const tone = curve || Buffer.concat([ascii('para'), u32(0), u16(3), u16(0), ...[2.4, 1 / 1.055, 0.055 / 1.055, 1 / 12.92, 0.04045].map(s15)])
  const tags = [['rXYZ', xyz(columns[0])], ['gXYZ', xyz(columns[1])], ['bXYZ', xyz(columns[2])], ['rTRC', tone], ['gTRC', tone], ['bTRC', tone]]
  let offset = 132 + tags.length * 12
  const table = []
  for (const [name, data] of tags) { table.push(ascii(name), u32(offset), u32(data.length)); offset += data.length }
  const header = Buffer.alloc(128)
  header.writeUInt32BE(offset, 0)
  header.write('mntrRGB XYZ ', 12, 'latin1')
  header.write('acsp', 36, 'latin1')
  header.writeUInt32BE(0x04000000, 8)
  return Buffer.concat([header, u32(tags.length), ...table, ...tags.map(([, data]) => data)])
}
const SRGB_COLUMNS = [[0.4360, 0.2225, 0.0139], [0.3851, 0.7169, 0.0971], [0.1431, 0.0606, 0.7139]]

/** A small EXIF block (TIFF header on): Make, Orientation and the time the photo was taken. */
function buildExif({ orientation = 6, make = 'Apple', taken = '2024:05:06 07:08:09' } = {}) {
  const entry = (tag, type, count, value) => Buffer.concat([u16(tag), u16(type), u32(count), value])
  const makeBytes = ascii(`${make}\0`.padEnd(8, '\0'))
  const ifd0 = 8 + 2 + 3 * 12 + 4
  return Buffer.concat([
    ascii('MM'), u16(42), u32(8),
    u16(3), entry(0x010f, 2, make.length + 1, u32(ifd0)), entry(0x0112, 3, 1, Buffer.concat([u16(orientation), u16(0)])), entry(0x8769, 4, 1, u32(ifd0 + 8)), u32(0),
    makeBytes,
    u16(1), entry(0x9003, 2, 20, u32(ifd0 + 8 + 18)), u32(0),
    ascii(`${taken}\0`),
  ])
}
/** The Exif item of a HEIC: the block after a four-byte distance (and here an "Exif" header, as phones write). */
const exifItem = (id, exif) => ({ id, type: 'Exif', data: Buffer.concat([u32(6), ascii('Exif\0\0'), exif]), hidden: true })
const xmpItem = (id, xmp) => ({ id, type: 'mime', contentType: 'application/rdf+xml', data: Buffer.from(xmp), hidden: true })

module.exports = {
  SRGB_COLUMNS, auxAlpha, box, buildExif, buildHeic, buildIcc, exifItem, fullBox, grid, iccColour, imir, irot, ispe, nclxColour, picture, pixi, xmpItem,
}
