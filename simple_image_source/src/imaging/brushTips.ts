// src/imaging/brushTips.ts
// Picture tips and paper textures. The built-in ones are drawn by code the first time they are used, so the app
// ships no brush images; imported and home-made tips are registered here by the brush library. Pure, DOM-free.
import type { Dab } from './types.ts'
import type { DabStamp } from './brush.ts'
import type { BrushTextureId } from './brushLook.ts'
import { hash2, mulberry32 } from './random.ts'

/** One picture of a tip: how much paint each pixel lays down, and its own colour for colour brushes. */
export interface TipImage {
  readonly width: number
  readonly height: number
  /** 0..255 */
  readonly alpha: Uint8Array
  /** 3 bytes per pixel, or null when the tip paints with the foreground colour. */
  readonly rgb: Uint8Array | null
}

export interface StampTip {
  readonly frames: readonly TipImage[]
  /** How the next picture is chosen when there are several (GIMP image pipes). */
  readonly pick: 'random' | 'order' | 'direction'
}

const custom = new Map<string, StampTip>()
const builtIn = new Map<string, StampTip>()

export const SHAPE_TIPS: readonly string[] = Object.freeze(['round', 'square', 'diamond'])

/** Adds or replaces (null: removes) a tip under its full id ('custom:...'). */
export function registerTip(id: string, tip: StampTip | null): void {
  if (tip && tip.frames.length) custom.set(id, tip)
  else custom.delete(id)
}

/** The picture tip with this id; null for drawn shapes and for tips that no longer exist (they paint round). */
export function stampTip(id: string): StampTip | null {
  const known = custom.get(id) ?? builtIn.get(id)
  if (known) return known
  const draw = DRAWN[id]
  if (!draw) return null
  const frames = draw()
  const tip: StampTip = { frames, pick: 'random' }
  builtIn.set(id, tip)
  return tip
}

// ---------------------------------------------------------------------------------------------
// Stamping
// ---------------------------------------------------------------------------------------------

/** Halved copies of a tip picture (index 0 = the picture), made when a small dab first needs them. */
const reduced = new WeakMap<TipImage, TipImage[]>()

function halve(image: TipImage): TipImage {
  const width = Math.max(1, Math.ceil(image.width / 2))
  const height = Math.max(1, Math.ceil(image.height / 2))
  const alpha = new Uint8Array(width * height)
  const rgb = image.rgb ? new Uint8Array(width * height * 3) : null
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      let sum = 0
      let r = 0
      let g = 0
      let b = 0
      for (let j = 0; j < 2; j += 1) {
        for (let i = 0; i < 2; i += 1) {
          const sx = x * 2 + i
          const sy = y * 2 + j
          // Past an odd edge there is nothing (not a repeated edge pixel): the tip keeps its size.
          if (sx >= image.width || sy >= image.height) continue
          const at = sy * image.width + sx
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
      alpha[to] = Math.round(sum / 4)
      if (rgb && sum > 0) {
        rgb[to * 3] = Math.round(r / sum)
        rgb[to * 3 + 1] = Math.round(g / sum)
        rgb[to * 3 + 2] = Math.round(b / sum)
      }
    }
  }
  return { width, height, alpha, rgb }
}

function levelOf(image: TipImage, level: number): TipImage {
  if (level <= 0) return image
  let levels = reduced.get(image)
  if (!levels) {
    levels = [image]
    reduced.set(image, levels)
  }
  while (levels.length <= level) levels.push(halve(levels[levels.length - 1]))
  return levels[level]
}

/**
 * A tip placed as a dab: scaled so its longer side is the dab's diameter, squeezed by the roundness, turned
 * and flipped. Sampled bilinearly from the reduced copy closest to the dab's size.
 */
export function stampFor(tip: StampTip, dab: Dab, defaults: { readonly angle: number; readonly roundness: number }): DabStamp {
  const image = tip.frames[Math.max(0, dab.frame ?? 0) % tip.frames.length]
  const longest = Math.max(image.width, image.height)
  const scale = Math.max(0.5, dab.diameter) / longest
  const roundness = Math.max(0.05, Math.min(1, dab.roundness ?? defaults.roundness))
  const smallest = scale * roundness
  const level = smallest < 1 ? Math.min(Math.floor(Math.log2(1 / smallest) + 0.25), Math.floor(Math.log2(longest))) : 0
  const source = levelOf(image, level)
  const { alpha, rgb: own, width, height } = source
  const factor = 1 / 2 ** level
  const radians = -((dab.angle ?? defaults.angle) * Math.PI) / 180
  const cos = Math.cos(radians)
  const sin = Math.sin(radians)
  const kx = (factor / scale) * (dab.flipX ? -1 : 1)
  const ky = (factor / (scale * roundness)) * (dab.flipY ? -1 : 1)
  const midX = (image.width * factor) / 2 - 0.5
  const midY = (image.height * factor) / 2 - 0.5
  const halfWidth = (image.width * scale) / 2
  const halfHeight = (image.height * scale * roundness) / 2
  return {
    reach: Math.sqrt(halfWidth * halfWidth + halfHeight * halfHeight) + 1,
    colored: own !== null,
    sample(dx: number, dy: number, rgb?: Float32Array): number {
      const sx = (dx * cos + dy * sin) * kx + midX
      const sy = (dy * cos - dx * sin) * ky + midY
      if (!(sx > -1 && sy > -1 && sx < width && sy < height)) return 0
      const ix = Math.floor(sx)
      const iy = Math.floor(sy)
      const fx = sx - ix
      const fy = sy - iy
      const inLeft = ix >= 0
      const inRight = ix + 1 < width
      let top = 0
      let bottom = 0
      if (iy >= 0) {
        const row = iy * width + ix
        top = (inLeft ? alpha[row] : 0) * (1 - fx) + (inRight ? alpha[row + 1] : 0) * fx
      }
      if (iy + 1 < height) {
        const row = (iy + 1) * width + ix
        bottom = (inLeft ? alpha[row] : 0) * (1 - fx) + (inRight ? alpha[row + 1] : 0) * fx
      }
      const value = (top * (1 - fy) + bottom * fy) / 255
      if (rgb && own && value > 0) {
        // Colour from the nearest pixel that has any paint.
        let at = Math.min(height - 1, Math.max(0, Math.round(sy))) * width + Math.min(width - 1, Math.max(0, Math.round(sx)))
        if (alpha[at] === 0) {
          for (const near of [at + 1, at - 1, at + width, at - width]) if (near >= 0 && near < alpha.length && alpha[near] > 0) { at = near; break }
        }
        rgb[0] = own[at * 3]
        rgb[1] = own[at * 3 + 1]
        rgb[2] = own[at * 3 + 2]
      }
      return value
    },
  }
}

const outlines = new WeakMap<StampTip, Float32Array>()

/**
 * The outline of a tip's first picture for the cursor: line pieces (x1, y1, x2, y2) in units of the brush
 * size around its centre. Holes and specks too small to help are smoothed away.
 */
export function tipOutline(tip: StampTip): Float32Array {
  const known = outlines.get(tip)
  if (known) return known
  let image = tip.frames[0]
  while (Math.max(image.width, image.height) > 48) image = halve(image)
  const { width, height, alpha } = image
  const longest = Math.max(width, height)
  let limit = 0
  const at = (x: number, y: number) => {
    // A light blur closes the grain of dry brushes.
    let sum = 0
    for (let j = -1; j <= 1; j += 1) for (let i = -1; i <= 1; i += 1) {
      const px = x + i
      const py = y + j
      if (px >= 0 && py >= 0 && px < width && py < height) sum += alpha[py * width + px]
    }
    return sum / 9 - limit
  }
  // Thin and faint tips have an outline too.
  let strongest = 0
  for (let y = 0; y < height; y += 1) for (let x = 0; x < width; x += 1) strongest = Math.max(strongest, at(x, y))
  limit = Math.min(40, strongest * 0.4)
  const out: number[] = []
  for (let y = -2; y <= height; y += 1) {
    for (let x = -2; x <= width; x += 1) {
      const a = at(x, y)
      const b = at(x + 1, y)
      const c = at(x + 1, y + 1)
      const d = at(x, y + 1)
      const cuts: number[] = []
      if (a > 0 !== b > 0) cuts.push(x + a / (a - b), y)
      if (b > 0 !== c > 0) cuts.push(x + 1, y + b / (b - c))
      if (c > 0 !== d > 0) cuts.push(x + d / (d - c), y + 1)
      if (d > 0 !== a > 0) cuts.push(x, y + a / (a - d))
      for (let k = 0; k + 3 < cuts.length; k += 4) {
        for (let m = 0; m < 4; m += 2) out.push((cuts[k + m] + 0.5 - width / 2) / longest, (cuts[k + m + 1] + 0.5 - height / 2) / longest)
      }
    }
  }
  const lines = Float32Array.from(out)
  outlines.set(tip, lines)
  return lines
}

// ---------------------------------------------------------------------------------------------
// Drawing the built-in tips
// ---------------------------------------------------------------------------------------------

function clamp01(value: number): number {
  return value <= 0 ? 0 : value >= 1 ? 1 : value
}

function step(from: number, to: number, value: number): number {
  const t = clamp01((value - from) / (to - from))
  return t * t * (3 - 2 * t)
}

/** Smooth noise 0..1; `period` (in cells) makes it tile. */
function noise(x: number, y: number, seed: number, period = 0): number {
  const ix = Math.floor(x)
  const iy = Math.floor(y)
  const fx = x - ix
  const fy = y - iy
  const wrap = (value: number) => (period ? ((value % period) + period) % period : value)
  const at = (i: number, j: number) => hash2(wrap(ix + i), wrap(iy + j), seed)
  const u = fx * fx * (3 - 2 * fx)
  const v = fy * fy * (3 - 2 * fy)
  return (at(0, 0) * (1 - u) + at(1, 0) * u) * (1 - v) + (at(0, 1) * (1 - u) + at(1, 1) * u) * v
}

function layered(x: number, y: number, seed: number, octaves: number): number {
  let sum = 0
  let weight = 0
  let size = 1
  for (let k = 0; k < octaves; k += 1) {
    sum += noise(x / size, y / size, seed + k) * size
    weight += size
    size /= 2
  }
  return sum / weight
}

/** A square tip picture from a function of (x, y) in -1..1. */
function picture(size: number, paint: (x: number, y: number) => number): TipImage {
  const alpha = new Uint8Array(size * size)
  for (let j = 0; j < size; j += 1) {
    for (let i = 0; i < size; i += 1) {
      alpha[j * size + i] = Math.round(clamp01(paint(((i + 0.5) / size) * 2 - 1, ((j + 0.5) / size) * 2 - 1)) * 255)
    }
  }
  return { width: size, height: size, alpha, rgb: null }
}

/** Dots of varying size and strength, drawn over each other. */
function dots(size: number, list: readonly { readonly x: number; readonly y: number; readonly r: number; readonly a: number }[], soft: number): TipImage {
  const alpha = new Uint8Array(size * size)
  for (const dot of list) {
    const cx = ((dot.x + 1) / 2) * size
    const cy = ((dot.y + 1) / 2) * size
    const r = (dot.r / 2) * size
    for (let y = Math.max(0, Math.floor(cy - r - 1)); y < Math.min(size, cy + r + 1); y += 1) {
      for (let x = Math.max(0, Math.floor(cx - r - 1)); x < Math.min(size, cx + r + 1); x += 1) {
        const d = Math.hypot(x + 0.5 - cx, y + 0.5 - cy)
        const value = Math.round(255 * dot.a * (1 - step(r * (1 - soft) - 0.5, r + 0.5, d)))
        const at = y * size + x
        if (value > alpha[at]) alpha[at] = value
      }
    }
  }
  return { width: size, height: size, alpha, rgb: null }
}

/** Random points in a disk, a little denser towards the middle when `pull` > 0.5. */
function scatterDots(seed: number, count: number, spread: number, pull: number, radius: (random: () => number) => number, strength: (random: () => number) => number) {
  const random = mulberry32(seed)
  const out: { x: number; y: number; r: number; a: number }[] = []
  for (let k = 0; k < count; k += 1) {
    const turn = random() * Math.PI * 2
    const r = radius(random)
    const distance = random() ** pull * Math.max(0, spread - r)
    out.push({ x: Math.cos(turn) * distance, y: Math.sin(turn) * distance, r, a: strength(random) })
  }
  return out
}

/** One tapering, bending blade from (x, bottom) upwards. */
function blade(x: number, y: number, root: number, bend: number, top: number, thickness: number): number {
  const t = (0.95 - y) / (0.95 - top)
  if (t < 0 || t > 1) return 0
  const middle = root + bend * t * t
  const half = thickness * (1 - t) ** 0.7
  return 1 - step(half - 0.012, half + 0.012, Math.abs(x - middle))
}

function star(points: number, inner: number, size: number): TipImage {
  return picture(size, (x, y) => {
    const r = Math.hypot(x, y)
    const turn = (Math.atan2(x, -y) / (Math.PI * 2)) * points
    const t = Math.abs(turn - Math.round(turn)) * 2
    // The edge between an outer point (t = 0) and an inner corner (t = 1) is a straight line.
    const a = Math.PI / points
    const bx = inner * Math.cos(a)
    const by = inner * Math.sin(a)
    const angle = t * a
    const edge = (0.96 * by) / (by * Math.cos(angle) + (0.96 - bx) * Math.sin(angle))
    return 1 - step(edge - 0.015, edge + 0.015, r)
  })
}

const DRAWN: Readonly<Record<string, () => TipImage[]>> = Object.freeze({
  chalk: () => [1, 2, 3].map((seed) => picture(160, (x, y) => {
    const r = Math.hypot(x, y * 1.12)
    const edge = 0.86 + 0.2 * (noise(x * 5 + 9, y * 5 + 9, seed + 60) - 0.5)
    const grain = layered(x * 26 + 40, y * 26 + 40, seed + 20, 2)
    return (1 - step(edge - 0.14, edge, r)) * step(0.34, 0.56, grain)
  })),
  charcoal: () => [1, 2, 3].map((seed) => picture(160, (x, y) => {
    const r = Math.hypot(x, y * 2.1)
    const edge = 0.9 + 0.25 * (noise(x * 6 + 9, y * 6 + 9, seed + 160) - 0.5)
    const grain = 0.65 * noise(x * 34 + 40, y * 34 + 40, seed + 120) + 0.35 * noise(x * 9 + 70, y * 22 + 70, seed + 140)
    return (1 - step(edge - 0.3, edge, r)) * step(0.42, 0.68, grain) * 0.95
  })),
  bristle: () => [dots(192, scatterDots(11, 150, 0.98, 0.55, (random) => 0.012 + 0.032 * random() ** 2, (random) => 0.25 + 0.75 * random()), 0.7)],
  oil: () => [((fine: TipImage): TipImage => ({
    ...fine,
    // Bristles over a thin, uneven film of paint.
    alpha: fine.alpha.map((value, at) => {
      const x = (((at % fine.width) + 0.5) / fine.width) * 2 - 1
      const y = ((Math.floor(at / fine.width) + 0.5) / fine.width) * 2 - 1
      const film = (1 - step(0.8, 0.97, Math.hypot(x, y))) * (0.12 + 0.5 * noise(x * 13 + 30, y * 13 + 30, 77) ** 2)
      return Math.max(value, Math.round(film * 255))
    }),
  }))(dots(192, scatterDots(29, 210, 0.97, 0.5, (random) => 0.018 + 0.05 * random() ** 2, (random) => 0.35 + 0.65 * random()), 0.8))],
  sponge: () => [1, 2, 3].map((seed) => picture(192, (x, y) => {
    const r = Math.hypot(x, y)
    const edge = 0.88 + 0.35 * (noise(x * 4 + 9, y * 4 + 9, seed + 260) - 0.5)
    const holes = 0.55 * noise(x * 8 + 30, y * 8 + 30, seed + 220) + 0.45 * noise(x * 19 + 50, y * 19 + 50, seed + 240)
    return (1 - step(edge - 0.18, edge, r)) * step(0.44, 0.56, holes)
  })),
  spatter: () => [1, 2, 3, 4].map((seed) => dots(224, [
    ...scatterDots(seed * 97, 80, 0.98, 0.9, (random) => 0.008 + 0.02 * random(), (random) => 0.6 + 0.4 * random()),
    ...scatterDots(seed * 97 + 5, 16, 0.85, 1.1, (random) => 0.03 + 0.05 * random(), () => 1),
    ...scatterDots(seed * 97 + 9, 3, 0.4, 0.8, (random) => 0.1 + 0.09 * random(), () => 1),
  ], 0.15)),
  smoke: () => [1, 2, 3].map((seed) => picture(192, (x, y) => {
    const bent = layered(x * 2.2 + 20, y * 2.2 + 20, seed + 320, 3)
    const cloud = layered(x * 3 + 4 * bent + 40, y * 3 + 4 * bent + 40, seed + 340, 5)
    return (1 - step(0.15, 0.98, Math.hypot(x, y))) * step(0.3, 0.85, cloud)
  })),
  watercolor: () => [1, 2, 3].map((seed) => picture(192, (x, y) => {
    const turn = Math.atan2(y, x)
    const edge = 0.78 + 0.3 * (layered(Math.cos(turn) * 2 + 9, Math.sin(turn) * 2 + 9, seed + 420, 3) - 0.5)
    return (1 - step(edge - 0.09, edge + 0.04, Math.hypot(x, y))) * (0.72 + 0.28 * layered(x * 5 + 30, y * 5 + 30, seed + 440, 3))
  })),
  grass: () => [
    picture(192, (x, y) => Math.max(blade(x, y, 0.02, 0.3, -0.95, 0.06), blade(x, y, -0.05, -0.35, -0.6, 0.05), blade(x, y, 0.08, 0.6, -0.25, 0.045))),
    picture(192, (x, y) => Math.max(blade(x, y, 0, -0.25, -0.9, 0.055), blade(x, y, 0.06, 0.45, -0.7, 0.05))),
    picture(192, (x, y) => Math.max(blade(x, y, -0.04, 0.12, -0.96, 0.05), blade(x, y, -0.08, -0.6, -0.35, 0.05), blade(x, y, 0.05, 0.35, -0.5, 0.045))),
  ],
  leaf: () => [picture(192, (x, y) => {
    // Two arcs meeting in a point at each end, with the midrib and side veins left lighter.
    const along = (y + 0.95) / 1.7
    if (y > 0.75) return 1 - step(0.02, 0.045, Math.abs(x - 0.04 * (y - 0.75)))
    if (along <= 0) return 0
    const half = 0.5 * Math.sin(Math.PI * along ** 0.8)
    const inside = 1 - step(half - 0.02, half + 0.01, Math.abs(x))
    const rib = step(0.008, 0.028, Math.abs(x))
    const vein = Math.abs((((y + Math.abs(x) * 0.8) * 5.5) % 1 + 1) % 1 - 0.5) * 2
    return inside * (0.45 + 0.55 * rib * step(0.02, 0.2, vein))
  })],
  star: () => [star(5, 0.4, 160)],
  sparkle: () => [picture(160, (x, y) => {
    const a = Math.abs(x)
    const b = Math.abs(y)
    const cross = Math.max(0, 1 - a - 14 * b * (0.25 + a), 1 - b - 14 * a * (0.25 + b))
    return Math.min(1, 1.6 * cross) + 0.9 * Math.exp(-((a * a + b * b) * 40))
  })],
  snow: () => [picture(192, (x, y) => {
    const r = Math.hypot(x, y)
    const sixth = Math.PI / 3
    let turn = Math.atan2(y, x) % sixth
    if (turn < 0) turn += sixth
    const off = Math.min(turn, sixth - turn)
    const along = r * Math.cos(off)
    const side = r * Math.sin(off)
    let near = along < 0.95 ? side : 1
    for (const branch of [0.42, 0.66]) {
      const reach = branch === 0.42 ? 0.26 : 0.2
      const t = along - branch
      if (t > -0.02 && t < reach) near = Math.min(near, Math.abs(side - t * 0.8) * 0.78)
    }
    return 1 - step(0.018, 0.045, near)
  })],
  bubble: () => [picture(160, (x, y) => {
    const r = Math.hypot(x, y)
    return (1 - step(0.93, 0.98, r)) * (0.35 + 0.65 * step(0.74, 0.95, r))
  })],
  hatch: () => [picture(192, (x, y) => {
    const line = Math.abs((((x + y) * 5) % 1 + 1) % 1 - 0.5) * 2
    const broken = noise((x - y) * 6 + 30, (x + y) * 5 + 30, 520)
    return (1 - step(0.7, 0.98, Math.hypot(x, y))) * (1 - step(0.18, 0.36, line)) * step(0.15, 0.4, broken)
  })],
  hair: () => [dots(160, Array.from({ length: 13 }, (_, k) => ({ x: -0.9 + (k / 12) * 1.8, y: 0.25 * (hash2(k, 3, 9) - 0.5), r: 0.02 + 0.025 * hash2(k, 1, 9), a: 0.55 + 0.45 * hash2(k, 2, 9) })), 0.5)],
})

/** Ids of the built-in picture tips. */
export const PICTURE_TIPS: readonly string[] = Object.freeze(Object.keys(DRAWN))

// ---------------------------------------------------------------------------------------------
// Paper textures
// ---------------------------------------------------------------------------------------------

export const TEXTURE_SIZE = 256
const textures = new Map<BrushTextureId, Float32Array>()

function drawTexture(id: BrushTextureId, x: number, y: number): number {
  const n = TEXTURE_SIZE
  switch (id) {
    case 'canvas': {
      // An over-and-under weave of 8 px threads.
      const u = (x / 8) * Math.PI
      const v = (y / 8) * Math.PI
      const over = (Math.floor(x / 8) + Math.floor(y / 8)) % 2 === 0
      return (over ? Math.abs(Math.sin(u)) * (0.75 + 0.25 * Math.abs(Math.cos(v))) : Math.abs(Math.sin(v)) * (0.75 + 0.25 * Math.abs(Math.cos(u)))) + 0.25 * noise(x / 2, y / 2, 610, n / 2)
    }
    case 'grain':
      return 0.7 * noise(x / 2, y / 2, 620, n / 2) + 0.3 * hash2(x, y, 621)
    case 'dots': {
      const cell = 8
      const row = Math.floor(y / cell)
      const cx = ((x + (row % 2) * (cell / 2)) % cell) - cell / 2 + 0.5
      const cy = (y % cell) - cell / 2 + 0.5
      return 1 - Math.hypot(cx, cy) / (cell * 0.75)
    }
    default:
      return 0.5 * noise(x / 8, y / 8, 630, n / 8) + 0.3 * noise(x / 4, y / 4, 631, n / 4) + 0.35 * noise(x / 2, y / 2, 632, n / 2)
  }
}

/** A repeating height map 0..1 (1 = the peaks that take paint first), evenly spread over its range. */
export function textureMap(id: BrushTextureId): Float32Array | null {
  if (id === 'none') return null
  let map = textures.get(id)
  if (map) return map
  const n = TEXTURE_SIZE
  map = new Float32Array(n * n)
  for (let y = 0; y < n; y += 1) for (let x = 0; x < n; x += 1) map[y * n + x] = drawTexture(id, x, y)
  const sorted = Float32Array.from(map).sort()
  const low = sorted[Math.floor(sorted.length * 0.02)]
  const high = sorted[Math.floor(sorted.length * 0.98)]
  for (let i = 0; i < map.length; i += 1) map[i] = clamp01((map[i] - low) / (high - low || 1))
  textures.set(id, map)
  return map
}
