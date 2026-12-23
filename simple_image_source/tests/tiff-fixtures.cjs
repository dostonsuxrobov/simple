// Small TIFF files for the tests. buildTiff writes them here; the ones with fax, LZW and JPEG data were made with
// libtiff (through Python's Pillow) from generated pictures: `bits` is what the four fax files hold (1 = white),
// and the other two are 48 x 32 with red, green, blue and white quarters.
const WRITTEN = {
  g4: 'SUkqALQAAAAjgrop8MjhqbLhpYZHCFAfZczAUwJhkfBAy49hBlzwgjjhl7QTLg3I/pBkcG5HE7Lho6QZHDQRxey4EdIMjgQRx9lwX+GXB/hkcE+y4XsjgoI4i9lx9kcDBHNey92RwywSWy4GB4ZcNgIw+GXBgJlxwzAUIMjlBgmXcQwVlDlDlDlDlDlDlDlDlDlDlDlDlDlDlDlDlDlDlDlDhBQ6ERERERERERERERBwAQAQCQAAAQMAAQAAADAAAAABAQMAAQAAACAAAAACAQMAAQAAAAEAAAADAQMAAQAAAAQAAAAGAQMAAQAAAAEAAAARAQQAAQAAAAgAAAAWAQMAAQAAACAAAAAXAQQAAQAAAKwAAAAcAQMAAQAAAAEAAAAAAAAA',
  g3: 'SUkqAAABAAAAEcFcAE1TgqgAmsOGpMAE1bhpTABNSHCIDzABNRucBYEmACaiD7gw45gAmoRw2OcwATUV8cG70wATUY5uDcfmACakOKODccQAE1IcRw0DiAAmpjhxw0DigAmpjgjgQOKACascFxwIHGACascGHBccYAJqxwzuDjjABNWOGwcEHGACascG7hRxgAmpjgoHEHFABNTHAu4xxQATUhwMDmOIACakOGU8OIACajHDLHQ4QAE1FcDEBAATUI4bHhxAATUO4MOTjABNQeAsBByABNQYQDuwATUFQeABHQ6HQ6HQ6HQ6HQ6HQ6HQ6HQ6HQ6HQ6HQ6hAAmoK44AkAAAEDAAEAAAAwAAAAAQEDAAEAAAAgAAAAAgEDAAEAAAABAAAAAwEDAAEAAAADAAAABgEDAAEAAAABAAAAEQEEAAEAAAAIAAAAFgEDAAEAAAAgAAAAFwEEAAEAAAD4AAAAHAEDAAEAAAABAAAAAAAAAA==',
  g3twoRows: 'SUkqAAABAAAAAY4K4AEingABmsOGpMABWXDSgAGakOEQHmABWXMwFMCQAZqIPuDDjmABWEGXOAABmor44N3pgAFQTLg3I/ABmpDijg3HEAABdlw0YAGamOHHDQOKAAF2XAjAAZqxwXHAgcYAAXZcF8ABmrHDO4OOMAFwyOCYAAGascG7hRxgAVkcFBHEUAGamOBdxjigAVkcDBHNQAGakOGU8OIAAVkcMsElAAGaiuBiAgABQy4bARh4AAGah3BhycYAAUMwFCDI5AABmoMIB3YAAUQwUAGOh0Oh0Oh0Oh0Oh0Oh0Oh0Oh0Oh0Oh0Oh1CAABIREREREREREREREHAAoAAAEDAAEAAAAwAAAAAQEDAAEAAAAgAAAAAgEDAAEAAAABAAAAAwEDAAEAAAADAAAABgEDAAEAAAABAAAAEQEEAAEAAAAIAAAAFgEDAAEAAAAgAAAAFwEEAAEAAAD3AAAAHAEDAAEAAAABAAAAJAEEAAEAAAAFAAAAAAAAAA==',
  rle: 'SUkqAN4AAAAcFcA1TgqgNYcNSYA1bhpTNSHCIDzANRucBYEmNRB9wYccwDUI4bHOYDUV8cG70zUY5uDcfmA1IcUcG44gNSHEcNA4gDUxw44aBxQ1McEcCBxQNWOC44EDjDVjgw4LjjA1Y4Z3BxxgNWOGwcEHGDVjg3cKOMA1McFA4g4oNTHAu4xxQDUhwMDmOIA1IcMp4cQ1GOGWOhwgNRXAxAQ1COGx4cQ1DuDDk4w1B4CwEHI1BhAO7DUFQeAdDodDodDodDodDodDodDodDodDodDodDqEDUFccAACQAAAQMAAQAAADAAAAABAQMAAQAAACAAAAACAQMAAQAAAAEAAAADAQMAAQAAAAIAAAAGAQMAAQAAAAEAAAARAQQAAQAAAAgAAAAWAQMAAQAAACAAAAAXAQQAAQAAANUAAAAcAQMAAQAAAAEAAAAAAAAA',
  lzw: 'SUkqAOwAAACAOYNBoAQWDQeEQmFQuGQ2HQYaMyHxOKRWLQKCRaNRuNRGOR+QQ2MSGSSWPSWUR+RymWRWTy2YQ6VzGaQmXzWcQWZzmazeeTSdz+YT6hS2g0WU0SkSij0uSUqnSGm1GP1CqRyp1eOxKtSWs12KVawRSv2OHWKzTKB2mOWi2Quy2+bVy5RW43WIXS8Q+Bua9xNmXq/wy+4OHYHDQ7C4mF4jGQvF4+EY7JQjI5WC5TMQXL5jNZvO5XP5jQ5LR5XS4/T5LU4zV4/W4nX4zY4bZ4na4Pb4bc3/d4Pe3vf3/g3jh3uAgAALAAABAwABAAAAMAAAAAEBAwABAAAAIAAAAAIBAwADAAAAdgEAAAMBAwABAAAABQAAAAYBAwABAAAAAgAAABEBBAABAAAACAAAABUBAwABAAAAAwAAABYBAwABAAAAIAAAABcBBAABAAAA4wAAABwBAwABAAAAAQAAAD0BAwABAAAAAgAAAAAAAAAIAAgACAA=',
  jpeg: 'SUkqAIYAAAD/2P/AABEIACAAMANSEQBHEQBCEQD/2gAMA1IARwBCAAA/AP0Qr876/O+iiiiiiv536/ogooooooor+iCv536KKKKKKK/nfr+iCiiiiiiiiv536/ogoooooor+iCv6IKKKKKKKK/nfr+d+iiiiiiiv6IK/ogooooooor//2QALAAABAwABAAAAMAAAAAEBAwABAAAAIAAAAAIBAwADAAAAEAEAAAMBAwABAAAABwAAAAYBAwABAAAAAgAAABEBBAABAAAACAAAABUBAwABAAAAAwAAABYBAwABAAAAIAAAABcBBAABAAAAfQAAABwBAwABAAAAAQAAAFsBBwAhAQAAFgEAAAAAAAAIAAgACAD/2P/bAEMAAwICAgICAwICAgMDAwMEBgQEBAQECAYGBQYJCAoKCQgJCQoMDwwKCw4LCQkNEQ0ODxAQERAKDBITEhATDxAQEP/EAB8AAAEFAQEBAQEBAAAAAAAAAAABAgMEBQYHCAkKC//EALUQAAIBAwMCBAMFBQQEAAABfQECAwAEEQUSITFBBhNRYQcicRQygZGhCCNCscEVUtHwJDNicoIJChYXGBkaJSYnKCkqNDU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6g4SFhoeIiYqSk5SVlpeYmZqio6Slpqeoqaqys7S1tre4ubrCw8TFxsfIycrS09TV1tfY2drh4uPk5ebn6Onq8fLz9PX29/j5+v/Z',
  bits: 'f///////n///////7/////8A8/////8A/f+AD/8A/nx/8f8A/7P//n8A/8///58A/zf//+cA/vn///sA/f7///3//f8///3/+//f//7/+//n//7/9//7//9/9//8//9/9///P/9/9///3/9/9///5/9/+///+/7/+////P7//f///33//f///53//v///+v//z///+P//8///53///P//n5///x/8f+///+AD//P///////3VVVVVVVR///////+',
}
const written = Object.fromEntries(Object.entries(WRITTEN).map(([name, data]) => [name, Buffer.from(data, 'base64')]))

const SIZES = { 1: 1, 2: 1, 3: 2, 4: 4, 5: 8, 7: 1, 16: 8 }

/**
 * Writes a TIFF. Each page is { tags: { number: [type, values] }, pieces: [Buffer] } plus optional `exif` tags;
 * the places of the strips (or tiles, when tag 322 is there) are filled in.
 */
function buildTiff(pages, { little = true, big = false } = {}) {
  const parts = []
  let length = 0
  const add = (buffer) => { const at = length; parts.push(buffer); length += buffer.length; if (length & 1) { parts.push(Buffer.alloc(1)); length += 1 } return at }
  const number = (size, value) => {
    const out = Buffer.alloc(size)
    if (size === 1) out[0] = value
    else if (size === 2) little ? out.writeUInt16LE(value) : out.writeUInt16BE(value)
    else if (size === 4) little ? out.writeUInt32LE(value) : out.writeUInt32BE(value)
    else little ? out.writeBigUInt64LE(BigInt(value)) : out.writeBigUInt64BE(BigInt(value))
    return out
  }
  const word = big ? 8 : 4
  add(Buffer.concat([Buffer.from(little ? 'II' : 'MM'), number(2, big ? 43 : 42), ...(big ? [number(2, 8), number(2, 0)] : []), number(word, 0)]))
  const valueBytes = (type, values) => (Buffer.isBuffer(values) ? values : typeof values === 'string' ? Buffer.from(`${values}\0`, 'latin1')
    : Buffer.concat(values.map((value) => (type === 5 ? Buffer.concat([number(4, value[0]), number(4, value[1])]) : number(SIZES[type], value)))))
  /** Writes a directory and returns where it is, and where its link to the next one is. */
  const directory = (tags) => {
    const rows = Object.entries(tags).map(([tag, [type, values]]) => {
      const data = valueBytes(type, values)
      return Buffer.concat([number(2, Number(tag)), number(2, type), number(word, data.length / SIZES[type]),
        data.length <= word ? Buffer.concat([data, Buffer.alloc(word - data.length)]) : number(word, add(data))])
    })
    const at = add(Buffer.concat([number(big ? 8 : 2, rows.length), ...rows, number(word, 0)]))
    return { at, link: at + (big ? 8 : 2) + rows.length * (word * 2 + 4) }
  }
  const links = []
  let previous = big ? 8 : 4
  for (const { tags, pieces, exif } of pages) {
    const tiled = 322 in tags
    const places = pieces.map(add)
    const own = { ...tags, [tiled ? 324 : 273]: [4, places], [tiled ? 325 : 279]: [4, pieces.map((piece) => piece.length)] }
    if (exif) own[34665] = [4, [directory(exif).at]]
    const { at, link } = directory(Object.fromEntries(Object.entries(own).sort((a, b) => a[0] - b[0])))
    links.push([previous, at])
    previous = link
  }
  const file = Buffer.concat(parts)
  for (const [place, at] of links) number(word, at).copy(file, place)
  return file
}

const QUARTERS = [[230, 26, 26], [26, 230, 26], [26, 26, 230], [230, 230, 230]]
/** Which quarter of a picture a pixel is in. */
const quarterOf = (x, y, width, height) => (x >= width / 2 ? 1 : 0) + (y >= height / 2 ? 2 : 0)

/** The usual tags of a one-strip picture, with `extra` on top. */
function pageTags(width, height, { bits = [8, 8, 8], photometric = 2, compression = 1, samples = bits.length, ...extra } = {}) {
  return { 256: [4, [width]], 257: [4, [height]], 258: [3, bits], 259: [3, [compression]], 262: [3, [photometric]], 277: [3, [samples]], 278: [4, [height]], ...extra }
}

/** RGB pixels of the four quarters; `pixel` may turn a colour and place into other samples. */
function quarters(width, height, pixel = (colour) => colour) {
  const out = []
  for (let y = 0; y < height; y += 1) for (let x = 0; x < width; x += 1) out.push(...pixel(QUARTERS[quarterOf(x, y, width, height)], x, y))
  return Buffer.from(out)
}

module.exports = { QUARTERS, buildTiff, pageTags, quarters, written }
