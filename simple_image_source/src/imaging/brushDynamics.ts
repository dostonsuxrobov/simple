// src/imaging/brushDynamics.ts
// Turns a brush look into dabs: what changes along the stroke (fade, speed, direction, jitter), scattering,
// symmetry copies, and what happens to the finished coverage (paper texture, wet edges). Pure, DOM-free; all
// randomness comes from the caller's seed, so a stroke can be repeated exactly.
import type { BrushTip, Dab, IntRect, Point, Rgb8 } from './types.ts'
import type { BrushDynamics, StrokePoint } from './brush.ts'
import type { BrushFollow, BrushLook, SymmetryMode } from './brushLook.ts'
import type { StampTip } from './brushTips.ts'
import { TEXTURE_SIZE, stampTip, textureMap } from './brushTips.ts'
import { hasColorDynamics } from './brushLook.ts'
import { hsvToRgb, rgbToHsv } from './color.ts'
import { mulberry32 } from './random.ts'

/** Pointer speed (screen px per ms) at which "speed" has its full effect. */
const FULL_SPEED = 3
/** Opacity left at full speed. */
const FAST_OPACITY = 0.15

export interface Symmetry {
  readonly mode: SymmetryMode
  /** Copies around the centre (radial and mandala). */
  readonly segments: number
  readonly center: Point
}

export interface StrokeLook {
  readonly look: BrushLook
  readonly tip: BrushTip
  readonly stamp: StampTip | null
  readonly dynamics: BrushDynamics
  /** Dabs differ in colour: the stroke must keep colours as well as coverage. */
  readonly colored: boolean
}

export interface StrokeLookOptions {
  readonly size: number
  readonly hardness: number
  readonly flow: number
  readonly pressureSize: boolean
  readonly pressureFlow: boolean
  readonly seed: number
  /** Screen pixels per document pixel (speed is felt on screen). */
  readonly zoom?: number
  readonly symmetry?: Symmetry | null
  /** Colours for colour dynamics; without them (eraser, masks, cloning) dabs have no colour. */
  readonly foreground?: Rgb8
  readonly background?: Rgb8
}

interface Copy {
  readonly mirror: boolean
  /** Degrees counter-clockwise, after mirroring left to right. */
  readonly turn: number
}

/** The copies of a stroke, the stroke itself first. */
export function symmetryCopies(mode: SymmetryMode, segments: number): readonly Copy[] {
  const self = { mirror: false, turn: 0 }
  const count = Math.max(2, Math.min(32, Math.round(segments)))
  switch (mode) {
    case 'vertical': return [self, { mirror: true, turn: 0 }]
    case 'horizontal': return [self, { mirror: true, turn: 180 }]
    case 'both': return [self, { mirror: true, turn: 0 }, { mirror: true, turn: 180 }, { mirror: false, turn: 180 }]
    case 'radial': return Array.from({ length: count }, (_, k) => ({ mirror: false, turn: (360 * k) / count }))
    case 'mandala': return Array.from({ length: count }, (_, k) => (360 * k) / count).flatMap((turn) => [{ mirror: false, turn }, { mirror: true, turn }])
    default: return [self]
  }
}

function copyDab(dab: Dab, copy: Copy, center: Point): Dab {
  if (!copy.mirror && copy.turn === 0) return dab
  const radians = (copy.turn * Math.PI) / 180
  const cos = Math.cos(radians)
  const sin = Math.sin(radians)
  const dx = (dab.x - center.x) * (copy.mirror ? -1 : 1)
  const dy = dab.y - center.y
  return {
    ...dab,
    x: center.x + dx * cos + dy * sin,
    y: center.y - dx * sin + dy * cos,
    angle: (copy.mirror ? -(dab.angle ?? 0) : dab.angle ?? 0) + copy.turn,
    flipX: copy.mirror ? !dab.flipX : dab.flipX,
  }
}

function varyColor(from: Rgb8, to: Rgb8, look: BrushLook, random: () => number): Rgb8 {
  const mix = look.colorJitter * random()
  let r = from.r + (to.r - from.r) * mix
  let g = from.g + (to.g - from.g) * mix
  let b = from.b + (to.b - from.b) * mix
  if (look.hueJitter > 0 || look.saturationJitter > 0 || look.brightnessJitter > 0) {
    const [h, s, v] = rgbToHsv(r / 255, g / 255, b / 255)
    const span = (amount: number) => amount * (random() * 2 - 1)
    const hue = (((h + span(look.hueJitter) * 180) % 360) + 360) % 360
    // A hue cannot be seen in black or grey: the more it may vary, the more colour the paint gets.
    const vivid = look.hueJitter * look.hueJitter
    const next = hsvToRgb(hue, Math.min(1, Math.max(vivid * 0.7, s + span(look.saturationJitter))), Math.min(1, Math.max(vivid * 0.85, v + span(look.brightnessJitter))))
    r = next[0] * 255
    g = next[1] * 255
    b = next[2] * 255
  }
  return { r, g, b }
}

/** Everything a stroke needs to paint with this look. */
export function strokeLook(look: BrushLook, options: StrokeLookOptions): StrokeLook {
  const stamp = stampTip(look.tip)
  const shape = look.tip === 'square' || look.tip === 'diamond' ? look.tip : 'round'
  const tip: BrushTip = {
    diameter: Math.max(1, options.size),
    hardness: options.hardness,
    roundness: look.roundness,
    angle: look.angle,
    shape,
    aliased: look.aliased,
  }
  const random = mulberry32(options.seed)
  const zoom = options.zoom && options.zoom > 0 ? options.zoom : 1
  const fade = Math.max(1, look.fade)
  const amountOf = (by: BrushFollow, at: StrokePoint) => (by === 'fade' ? Math.min(1, at.travelled / fade) : by === 'speed' ? Math.min(1, (at.speed * zoom) / FULL_SPEED) : 0)
  const copies = options.symmetry && options.symmetry.mode !== 'none' ? symmetryCopies(options.symmetry.mode, options.symmetry.segments) : null
  const center = options.symmetry?.center ?? { x: 0, y: 0 }
  const foreground = options.foreground
  const colors = foreground && hasColorDynamics(look)
  const frames = stamp ? stamp.frames.length : 1
  const plain = !stamp && look.roundness === 1 && look.angle === 0 && !look.followDirection && look.sizeJitter === 0 && look.angleJitter === 0
    && look.roundnessJitter === 0 && look.opacityBy === 'none' && look.opacityJitter === 0 && look.scatter === 0 && look.count === 1 && !colors && !copies
    && shape === 'round'
  let order = 0

  const expand = (at: StrokePoint, dab: Dab): readonly Dab[] => {
    const out: Dab[] = []
    const faded = look.opacityBy === 'none' ? 1 : 1 - amountOf(look.opacityBy, at) * (look.opacityBy === 'speed' ? 1 - FAST_OPACITY : 1)
    if (faded <= 0) return out
    const ux = Math.cos(at.direction)
    const uy = Math.sin(at.direction)
    for (let k = 0; k < look.count; k += 1) {
      const smallest = Math.min(dab.diameter, options.size * look.minSize)
      const diameter = look.sizeJitter > 0 ? Math.max(smallest, dab.diameter * (1 - look.sizeJitter * random())) : dab.diameter
      let { x, y } = dab
      if (look.scatter > 0) {
        const across = (random() * 2 - 1) * look.scatter * dab.diameter
        x -= uy * across
        y += ux * across
        if (look.scatterBoth) {
          const along = (random() * 2 - 1) * look.scatter * dab.diameter
          x += ux * along
          y += uy * along
        }
      }
      const frame = frames === 1 ? 0
        : stamp?.pick === 'order' ? order++ % frames
          : stamp?.pick === 'direction' ? Math.floor((((at.direction / (Math.PI * 2)) % 1 + 1.25) % 1) * frames)
            : Math.floor(random() * frames)
      const one: Dab = {
        x,
        y,
        diameter,
        flow: dab.flow,
        strength: faded * (look.opacityJitter > 0 ? 1 - look.opacityJitter * random() : 1),
        angle: look.angle + (look.followDirection ? -(at.direction * 180) / Math.PI : 0) + (look.angleJitter > 0 ? look.angleJitter * 180 * (random() * 2 - 1) : 0),
        roundness: look.roundnessJitter > 0 ? Math.max(0.05, look.roundness * (1 - look.roundnessJitter * random())) : look.roundness,
        flipX: look.flipX !== (look.flipJitter && random() < 0.5),
        flipY: look.flipY,
        frame,
        color: colors ? varyColor(foreground, options.background ?? foreground, look, random) : undefined,
      }
      if (copies) for (const copy of copies) out.push(copyDab(one, copy, center))
      else out.push(one)
    }
    return out
  }

  return {
    look,
    tip,
    stamp,
    colored: Boolean(colors || (foreground && stamp?.frames.some((frame) => frame.rgb))),
    dynamics: {
      flow: options.flow,
      pressureSize: options.pressureSize,
      pressureFlow: options.pressureFlow,
      needsDirection: look.followDirection || stamp?.pick === 'direction',
      scale: look.sizeBy === 'none' ? undefined : (at) => 1 - amountOf(look.sizeBy, at) * (1 - look.minSize),
      expand: plain ? undefined : expand,
    },
  }
}

/** True when the finished coverage needs finishCoverage. */
export function finishesCoverage(look: BrushLook): boolean {
  return look.wetEdges || (look.texture !== 'none' && look.textureDepth > 0)
}

/**
 * Presses a stroke's coverage (0..1, `rect`-sized, in place) into the paper and gathers it at wet edges. It
 * depends only on the coverage and the position in the document, so parts of a stroke always match.
 */
export function finishCoverage(coverage: Float32Array, rect: IntRect, look: BrushLook): void {
  const map = look.textureDepth > 0 ? textureMap(look.texture) : null
  const n = TEXTURE_SIZE
  const mask = n - 1
  const scale = 1 / look.textureScale
  for (let y = 0, i = 0; y < rect.height; y += 1) {
    const ty = (rect.y + y) * scale
    const iy = Math.floor(ty)
    const fy = ty - iy
    for (let x = 0; x < rect.width; x += 1, i += 1) {
      let s = coverage[i]
      if (!(s > 0)) continue
      if (map) {
        const tx = (rect.x + x) * scale
        const ix = Math.floor(tx)
        const fx = tx - ix
        const a = map[(iy & mask) * n + (ix & mask)]
        let height = a
        if (fx > 0 || fy > 0) {
          const b = map[(iy & mask) * n + ((ix + 1) & mask)]
          const c = map[((iy + 1) & mask) * n + (ix & mask)]
          const d = map[((iy + 1) & mask) * n + ((ix + 1) & mask)]
          height = (a * (1 - fx) + b * fx) * (1 - fy) + (c * (1 - fx) + d * fx) * fy
        }
        // Hollows take less paint, and thin paint reaches them last.
        s -= look.textureDepth * (1 - height) * (2 - s)
        if (s <= 0) {
          coverage[i] = 0
          continue
        }
      }
      if (look.wetEdges) {
        const t = s <= 0.15 ? 0 : (s - 0.15) / 0.85
        s = Math.min(1, 2.2 * s) * (1 - 0.6 * t * t * (3 - 2 * t))
      }
      coverage[i] = s
    }
  }
}
