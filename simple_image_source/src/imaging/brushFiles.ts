// src/imaging/brushFiles.ts
// Reads brush files of other programs: GIMP brushes (.gbr), image pipes (.gih) and parametric brushes (.vbr),
// and the sampled tips of Photoshop brush sets (.abr, versions 1, 2, 6, 7 and 10). Only the tips are in the
// published parts of the ABR format; their other settings start at sensible values. Everything is checked
// against the file's real length before it is read: brush files come from the internet. Pure and DOM-free.
import type { BrushRecipe } from './brushPresets.ts'
import { PLAIN_LOOK } from './brushLook.ts'
import type { BrushLook } from './brushLook.ts'
import type { StampTip, TipImage } from './brushTips.ts'

export interface ImportedBrush {
  readonly name: string
  readonly recipe: BrushRecipe
  /** Null for brushes that are drawn (.vbr). */
  readonly tip: StampTip | null
}

export interface ImportedBrushes {
  readonly brushes: readonly ImportedBrush[]
  /** Brushes in the file that could not be used. */
  readonly skipped: number
}

/** Longest side a tip is kept at; larger ones are reduced. */
export const MAX_TIP_EDGE = 1024
export const MAX_IMPORTED = 300
/** Largest side a file may claim. */
const MAX_FILE_EDGE = 16384
const MAX_FRAMES = 256

class Reader {
  readonly bytes: Uint8Array
  readonly view: DataView
  at: number

  constructor(bytes: Uint8Array, at = 0) {
    this.bytes = bytes
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
    this.at = at
  }

  get left(): number {
    return this.bytes.length - this.at
  }

  take(count: number): Uint8Array {
    if (!(count >= 0) || count > this.left) throw new Error('The brush file ends too early.')
    const out = this.bytes.subarray(this.at, this.at + count)
    this.at += count
    return out
  }

  u8(): number { return this.take(1)[0] }
  u16(): number { this.take(2); return this.view.getUint16(this.at - 2) }
  u32(): number { this.take(4); return this.view.getUint32(this.at - 4) }
  i32(): number { this.take(4); return this.view.getInt32(this.at - 4) }
  text(count: number): string { return String.fromCharCode(...this.take(count)) }
}

function clamp(value: number, min: number, max: number, fallback: number): number {
  return Number.isFinite(value) ? Math.min(max, Math.max(min, value)) : fallback
}

export function cleanName(name: string, fallback: string): string {
  const text = name.replace(/\p{Cc}+/gu, ' ').trim().slice(0, 80)
  return text || fallback
}

function utf8(bytes: Uint8Array): string {
  const end = bytes.indexOf(0)
  return new TextDecoder().decode(end < 0 ? bytes : bytes.subarray(0, end))
}

function sizeOk(width: number, height: number): boolean {
  return Number.isInteger(width) && Number.isInteger(height) && width > 0 && height > 0 && width <= MAX_FILE_EDGE && height <= MAX_FILE_EDGE
}

/** A tip small enough to keep: averaged down to MAX_TIP_EDGE when larger. */
export function fitTip(image: TipImage): TipImage {
  const longest = Math.max(image.width, image.height)
  if (longest <= MAX_TIP_EDGE) return image
  const factor = longest / MAX_TIP_EDGE
  const width = Math.max(1, Math.round(image.width / factor))
  const height = Math.max(1, Math.round(image.height / factor))
  const alpha = new Uint8Array(width * height)
  const rgb = image.rgb ? new Uint8Array(width * height * 3) : null
  for (let y = 0; y < height; y += 1) {
    const y0 = Math.floor((y * image.height) / height)
    const y1 = Math.max(y0 + 1, Math.floor(((y + 1) * image.height) / height))
    for (let x = 0; x < width; x += 1) {
      const x0 = Math.floor((x * image.width) / width)
      const x1 = Math.max(x0 + 1, Math.floor(((x + 1) * image.width) / width))
      let sum = 0
      let r = 0
      let g = 0
      let b = 0
      for (let j = y0; j < y1; j += 1) {
        for (let i = x0; i < x1; i += 1) {
          const at = j * image.width + i
          const a = image.alpha[at]
          sum += a
          if (image.rgb) {
            r += image.rgb[at * 3] * a
            g += image.rgb[at * 3 + 1] * a
            b += image.rgb[at * 3 + 2] * a
          }
        }
      }
      const to = y * width + x
      alpha[to] = Math.round(sum / ((x1 - x0) * (y1 - y0)))
      if (rgb && sum > 0) {
        rgb[to * 3] = Math.round(r / sum)
        rgb[to * 3 + 1] = Math.round(g / sum)
        rgb[to * 3 + 2] = Math.round(b / sum)
      }
    }
  }
  return { width, height, alpha, rgb }
}

/** The settings a brush made from a picture starts with. */
export function recipeForTip(size: number, spacing: number, look: Partial<BrushLook> = {}): BrushRecipe {
  return {
    size: clamp(Math.round(size), 1, 5000, 40),
    hardness: 1,
    flow: 1,
    spacing: clamp(spacing, 0.01, 10, 0.25),
    smoothing: 0.1,
    pressureSize: true,
    pressureOpacity: false,
    look: { ...PLAIN_LOOK, preset: '', ...look },
  }
}

// ---------------------------------------------------------------------------------------------
// GIMP
// ---------------------------------------------------------------------------------------------

const GIMP_MAGIC = 0x47494d50

interface GbrBrush {
  readonly name: string
  readonly spacing: number
  readonly image: TipImage
}

function halfFloat(value: number): number {
  const exponent = (value >> 10) & 31
  const fraction = value & 1023
  if (exponent === 31) return 1
  const size = exponent ? (1 + fraction / 1024) * 2 ** (exponent - 15) : (fraction / 1024) * 2 ** -14
  return value & 0x8000 ? 0 : Math.min(1, size)
}

function readGbr(reader: Reader): GbrBrush {
  const start = reader.at
  const headerSize = reader.u32()
  const version = reader.u32()
  const width = reader.u32()
  const height = reader.u32()
  let depth = reader.u32()
  if (version < 1 || version > 3 || !sizeOk(width, height)) throw new Error('This is not a GIMP brush.')
  let spacing = 25
  let known = 20
  if (version >= 2) {
    if (reader.u32() !== GIMP_MAGIC) throw new Error('This is not a GIMP brush.')
    spacing = reader.u32()
    known = 28
  }
  if (headerSize < known || headerSize > known + 65536) throw new Error('The brush header is damaged.')
  const name = utf8(reader.take(headerSize - known))
  if (reader.at !== start + headerSize) throw new Error('The brush header is damaged.')
  if (version === 3 && depth === 18) depth = 2
  const count = width * height
  if (depth !== 1 && depth !== 2 && depth !== 4) throw new Error('This kind of GIMP brush is not supported.')
  const body = reader.take(count * depth)
  const alpha = new Uint8Array(count)
  let rgb: Uint8Array | null = null
  if (depth === 1) alpha.set(body)
  else if (depth === 2) for (let i = 0; i < count; i += 1) alpha[i] = Math.round(halfFloat((body[i * 2] << 8) | body[i * 2 + 1]) * 255)
  else {
    rgb = new Uint8Array(count * 3)
    for (let i = 0; i < count; i += 1) {
      rgb[i * 3] = body[i * 4]
      rgb[i * 3 + 1] = body[i * 4 + 1]
      rgb[i * 3 + 2] = body[i * 4 + 2]
      alpha[i] = body[i * 4 + 3]
    }
  }
  return { name, spacing, image: { width, height, alpha, rgb } }
}

function readGih(bytes: Uint8Array, fallback: string): ImportedBrush {
  const lines: string[] = []
  let at = 0
  while (lines.length < 2) {
    const end = bytes.indexOf(10, at)
    if (end < 0 || end - at > 4096) throw new Error('This is not a GIMP image pipe.')
    lines.push(new TextDecoder().decode(bytes.subarray(at, end)))
    at = end + 1
  }
  const [, count, rest] = /^\s*(\d+)\s*(.*)$/.exec(lines[1]) ?? []
  const cells = Number(count)
  if (!(cells > 0)) throw new Error('This is not a GIMP image pipe.')
  const reader = new Reader(bytes, at)
  const frames: TipImage[] = []
  let first: GbrBrush | null = null
  for (let k = 0; k < Math.min(cells, MAX_FRAMES) && reader.left > 0; k += 1) {
    const one = readGbr(reader)
    if (!first) first = one
    frames.push(fitTip(one.image))
  }
  if (!first) throw new Error('This image pipe has no brushes.')
  // With one row of pictures the selection says how to pick; of several rows the pictures are simply mixed.
  const picks = [...rest.matchAll(/sel\d*(?:ection)?:(\w+)/g)].map((match) => match[1])
  const pick = picks.length === 1 && picks[0] === 'incremental' ? 'order' : picks.length === 1 && picks[0] === 'angular' ? 'direction' : 'random'
  const longest = Math.max(first.image.width, first.image.height)
  return { name: cleanName(lines[0], fallback), recipe: recipeForTip(longest, first.spacing / 100), tip: { frames, pick } }
}

function readVbr(bytes: Uint8Array, fallback: string): ImportedBrush {
  const lines = new TextDecoder().decode(bytes.subarray(0, 65536)).split(/\r?\n/).map((line) => line.trim())
  const shaped = lines[1] === '1.5'
  if (!shaped && lines[1] !== '1.0') throw new Error('This parametric brush is from an unknown version.')
  const shape = shaped ? (lines[3] ?? '').toLowerCase() : 'circle'
  const numbers = lines.slice(shaped ? 4 : 3).map(Number)
  const [spacing, radius] = numbers
  const [hardness, aspect, angle] = shaped ? numbers.slice(3) : numbers.slice(2)
  if (![spacing, radius, hardness].every(Number.isFinite)) throw new Error('This parametric brush is damaged.')
  return {
    name: cleanName(lines[2], fallback),
    tip: null,
    recipe: {
      ...recipeForTip(radius * 2, spacing / 100, {
        tip: shape === 'square' || shape === 'diamond' ? shape : 'round',
        roundness: clamp(1 / clamp(aspect, 1, 20, 1), 0.05, 1, 1),
        // GIMP turns brushes clockwise.
        angle: -(((clamp(angle, -360, 360, 0) + 180) % 360 + 360) % 360 - 180),
      }),
      hardness: clamp(hardness, 0, 1, 1),
    },
  }
}

// ---------------------------------------------------------------------------------------------
// Photoshop
// ---------------------------------------------------------------------------------------------

/** Rows packed with PackBits, each with its packed length listed first. */
function unpackRows(reader: Reader, rowBytes: number, rows: number): Uint8Array {
  const lengths: number[] = []
  for (let y = 0; y < rows; y += 1) lengths.push(reader.u16())
  const out = new Uint8Array(rowBytes * rows)
  for (let y = 0; y < rows; y += 1) {
    const packed = reader.take(lengths[y])
    let to = y * rowBytes
    const end = to + rowBytes
    for (let i = 0; i < packed.length && to < end;) {
      const code = packed[i]
      i += 1
      if (code < 128) {
        for (let k = 0; k <= code && i < packed.length && to < end; k += 1) out[to++] = packed[i++]
      } else if (code > 128) {
        const value = packed[i]
        i += 1
        for (let k = 0; k < 257 - code && to < end; k += 1) out[to++] = value
      }
    }
  }
  return out
}

/** The picture of a sampled tip: bounds, depth, compression, pixels. */
function readSample(reader: Reader): TipImage {
  const top = reader.i32()
  const left = reader.i32()
  const bottom = reader.i32()
  const right = reader.i32()
  const depth = reader.u16()
  const packed = reader.u8()
  const width = right - left
  const height = bottom - top
  if (!sizeOk(width, height) || (depth !== 8 && depth !== 16) || packed > 1) throw new Error('This tip cannot be read.')
  const bytesPerPixel = depth / 8
  // A row packs to 2 bytes per 128 at best: refuse sizes the file cannot hold before making room for them.
  if (packed && reader.left < height * (2 + Math.ceil((width * bytesPerPixel) / 128) * 2)) throw new Error('This tip cannot be read.')
  const raw = packed ? unpackRows(reader, width * bytesPerPixel, height) : reader.take(width * height * bytesPerPixel)
  const alpha = new Uint8Array(width * height)
  if (depth === 8) alpha.set(raw)
  else for (let i = 0; i < alpha.length; i += 1) alpha[i] = raw[i * 2]
  return { width, height, alpha, rgb: null }
}

function photoshopBrush(image: TipImage, spacing: number, name: string): ImportedBrush {
  const longest = Math.max(image.width, image.height)
  return { name, tip: { frames: [fitTip(image)], pick: 'random' }, recipe: recipeForTip(longest, spacing) }
}

function readAbr(bytes: Uint8Array, base: string): ImportedBrushes {
  const reader = new Reader(bytes)
  const version = reader.u16()
  const second = reader.u16()
  const brushes: ImportedBrush[] = []
  let skipped = 0
  const nextName = () => `${base} ${brushes.length + 1}`
  if (version === 1 || version === 2) {
    for (let k = 0; k < second && reader.left >= 6 && brushes.length < MAX_IMPORTED; k += 1) {
      const type = reader.u16()
      const size = reader.u32()
      const end = reader.at + size
      if (end > bytes.length) break
      try {
        const part = new Reader(bytes.subarray(0, end), reader.at)
        if (type === 1 && size >= 14) {
          // A drawn round tip.
          part.take(4)
          const spacing = part.u16()
          const diameter = part.u16()
          const roundness = part.u16()
          const angle = part.view.getInt16(part.at)
          part.take(2)
          const hardness = part.u16()
          brushes.push({
            name: nextName(),
            tip: null,
            recipe: { ...recipeForTip(diameter, spacing / 100, { roundness: clamp(roundness / 100, 0.05, 1, 1), angle: clamp(angle, -180, 180, 0) }), hardness: clamp(hardness / 100, 0, 1, 1) },
          })
        } else if (type === 2) {
          part.take(4)
          const spacing = part.u16()
          let name = ''
          if (version === 2) {
            const length = part.u32()
            if (length > 1024) throw new Error('This tip cannot be read.')
            for (let i = 0; i < length; i += 1) name += String.fromCharCode(part.u16())
          }
          part.take(1 + 8)
          brushes.push(photoshopBrush(readSample(part), spacing / 100, cleanName(name, nextName())))
        } else skipped += 1
      } catch {
        skipped += 1
      }
      reader.at = end
    }
    return { brushes, skipped }
  }
  if (![6, 7, 9, 10].includes(version) || (second !== 1 && second !== 2)) throw new Error('This version of Photoshop brushes is not supported.')
  while (reader.left >= 12) {
    if (reader.text(4) !== '8BIM') break
    const tag = reader.text(4)
    const size = reader.u32()
    if (size > reader.left) break
    const end = reader.at + size
    if (tag === 'samp') {
      while (reader.at + 4 < end && brushes.length < MAX_IMPORTED) {
        const length = reader.u32()
        const next = reader.at + length + ((4 - (length % 4)) % 4)
        if (length === 0 || reader.at + length > end) break
        try {
          // An id and fields whose meaning Adobe has not published come before the picture.
          brushes.push(photoshopBrush(readSample(new Reader(bytes.subarray(0, reader.at + length), reader.at + (second === 1 ? 47 : 301))), 0.25, nextName()))
        } catch {
          skipped += 1
        }
        reader.at = next
      }
      break
    }
    reader.at = Math.min(bytes.length, end + (size % 2))
  }
  return { brushes, skipped }
}

/** Extensions the brush importer reads. */
export const BRUSH_FILE_TYPES = '.abr,.gbr,.gih,.vbr'

/** The brushes in a file; throws a message for the user when there are none to use. */
export function readBrushFile(bytes: Uint8Array, fileName: string): ImportedBrushes {
  const base = cleanName(fileName.replace(/^.*[\\/]/, '').replace(/\.[^.]*$/, ''), 'Brush')
  const kind = /\.([^.]+)$/.exec(fileName)?.[1].toLowerCase() ?? ''
  let result: ImportedBrushes
  if (new TextDecoder().decode(bytes.subarray(0, 8)) === 'GIMP-VBR') result = { brushes: [readVbr(bytes, base)], skipped: 0 }
  else if (kind === 'gbr') {
    const one = readGbr(new Reader(bytes))
    const longest = Math.max(one.image.width, one.image.height)
    result = { brushes: [{ name: cleanName(one.name, base), tip: { frames: [fitTip(one.image)], pick: 'random' }, recipe: recipeForTip(longest, one.spacing / 100) }], skipped: 0 }
  } else if (kind === 'gih') result = { brushes: [readGih(bytes, base)], skipped: 0 }
  else if (kind === 'abr') result = readAbr(bytes, base)
  else throw new Error('Choose a Photoshop (.abr) or GIMP (.gbr, .gih, .vbr) brush file.')
  if (!result.brushes.length) throw new Error('No usable brushes were found in this file.')
  return result
}
