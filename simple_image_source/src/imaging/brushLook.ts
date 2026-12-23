// src/imaging/brushLook.ts
// What makes one brush different from another: its tip, how the tip varies along a stroke (Photoshop's Shape
// Dynamics, Scattering, Texture, Color Dynamics, Transfer and Wet Edges; GIMP's dynamics, jitter and fade),
// and the symmetry a stroke is repeated with. Plain data, stored with the tool options and in saved brushes,
// so everything read back goes through sanitizeLook. Pure and DOM-free.

/** What a value follows along a stroke, besides pen pressure: nothing, the length painted, or the speed. */
export type BrushFollow = 'none' | 'fade' | 'speed'
export type BrushTextureId = 'none' | 'paper' | 'canvas' | 'grain' | 'dots'
export type SymmetryMode = 'none' | 'vertical' | 'horizontal' | 'both' | 'radial' | 'mandala'

export const BRUSH_FOLLOWS: readonly BrushFollow[] = Object.freeze(['none', 'fade', 'speed'] as const)
export const BRUSH_TEXTURES: readonly BrushTextureId[] = Object.freeze(['none', 'paper', 'canvas', 'grain', 'dots'] as const)
export const SYMMETRY_MODES: readonly SymmetryMode[] = Object.freeze(['none', 'vertical', 'horizontal', 'both', 'radial', 'mandala'] as const)

export interface BrushLook {
  /** The brush it was chosen from (highlighted in the list), or ''. */
  readonly preset: string
  /** 'round', 'square', 'diamond', a built-in picture tip, or 'custom:<id>'. */
  readonly tip: string
  /** Degrees, counter-clockwise. */
  readonly angle: number
  /** 0.05..1 (1 = as wide as tall). */
  readonly roundness: number
  readonly flipX: boolean
  readonly flipY: boolean

  readonly sizeBy: BrushFollow
  readonly sizeJitter: number
  /** The smallest size, as a part of the full size. */
  readonly minSize: number
  /** Turn with the direction of the stroke. */
  readonly followDirection: boolean
  /** 0..1 of a full turn either way. */
  readonly angleJitter: number
  readonly roundnessJitter: number
  readonly flipJitter: boolean

  readonly opacityBy: BrushFollow
  readonly opacityJitter: number
  /** Length of a fade in document pixels. */
  readonly fade: number

  /** How far dabs stray from the path, in brush sizes. */
  readonly scatter: number
  readonly scatterBoth: boolean
  /** Dabs at each step. */
  readonly count: number

  readonly texture: BrushTextureId
  readonly textureDepth: number
  readonly textureScale: number

  /** Towards the background colour, per dab. */
  readonly colorJitter: number
  readonly hueJitter: number
  readonly saturationJitter: number
  readonly brightnessJitter: number

  readonly wetEdges: boolean
  /** Keep adding paint while the pointer rests. */
  readonly airbrush: boolean
  readonly aliased: boolean
}

export const PLAIN_LOOK: BrushLook = Object.freeze({
  preset: 'round',
  tip: 'round',
  angle: 0,
  roundness: 1,
  flipX: false,
  flipY: false,
  sizeBy: 'none',
  sizeJitter: 0,
  minSize: 0.1,
  followDirection: false,
  angleJitter: 0,
  roundnessJitter: 0,
  flipJitter: false,
  opacityBy: 'none',
  opacityJitter: 0,
  fade: 600,
  scatter: 0,
  scatterBoth: false,
  count: 1,
  texture: 'none',
  textureDepth: 0.6,
  textureScale: 1,
  colorJitter: 0,
  hueJitter: 0,
  saturationJitter: 0,
  brightnessJitter: 0,
  wetEdges: false,
  airbrush: false,
  aliased: false,
} as BrushLook)

/** Allowed range of every numeric field (the settings panel uses the same limits). */
export const LOOK_RANGES = Object.freeze({
  angle: [-180, 180],
  roundness: [0.05, 1],
  sizeJitter: [0, 1],
  minSize: [0, 1],
  angleJitter: [0, 1],
  roundnessJitter: [0, 1],
  opacityJitter: [0, 1],
  fade: [10, 20000],
  scatter: [0, 10],
  count: [1, 16],
  textureDepth: [0, 1],
  textureScale: [0.25, 8],
  colorJitter: [0, 1],
  hueJitter: [0, 1],
  saturationJitter: [0, 1],
  brightnessJitter: [0, 1],
} as const satisfies Partial<Record<keyof BrushLook, readonly [number, number]>>)

/** A look from untrusted input: every missing, mistyped or out-of-range field takes its default. */
export function sanitizeLook(value: unknown, fallback: BrushLook = PLAIN_LOOK): BrushLook {
  const source = value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
  const out: Record<string, unknown> = {}
  for (const [key, standard] of Object.entries(fallback)) {
    const given = source[key]
    if (typeof standard === 'number') {
      const range = (LOOK_RANGES as Record<string, readonly [number, number]>)[key]
      out[key] = typeof given === 'number' && Number.isFinite(given) ? Math.min(range[1], Math.max(range[0], given)) : standard
    } else {
      out[key] = typeof given === typeof standard ? given : standard
    }
  }
  const look = out as unknown as BrushLook
  return {
    ...look,
    preset: look.preset.slice(0, 80),
    tip: look.tip.slice(0, 80) || 'round',
    count: Math.round(look.count),
    sizeBy: BRUSH_FOLLOWS.includes(look.sizeBy) ? look.sizeBy : 'none',
    opacityBy: BRUSH_FOLLOWS.includes(look.opacityBy) ? look.opacityBy : 'none',
    texture: BRUSH_TEXTURES.includes(look.texture) ? look.texture : 'none',
  }
}

/** True when dabs can have colours of their own. */
export function hasColorDynamics(look: BrushLook): boolean {
  return look.colorJitter > 0 || look.hueJitter > 0 || look.saturationJitter > 0 || look.brightnessJitter > 0
}
