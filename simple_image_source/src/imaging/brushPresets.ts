// src/imaging/brushPresets.ts
// The brushes that come with the editor. A brush sets everything about the stroke except colour, opacity,
// blend mode and symmetry. Sizes are for a picture about 1600 px long; brushForPicture scales them.
import type { BrushLook } from './brushLook.ts'
import { PLAIN_LOOK } from './brushLook.ts'

/** What choosing a brush sets. */
export interface BrushRecipe {
  readonly size: number
  readonly hardness: number
  readonly flow: number
  readonly spacing: number
  readonly smoothing: number
  readonly pressureSize: boolean
  readonly pressureOpacity: boolean
  readonly look: BrushLook
}

export interface BrushPreset {
  readonly id: string
  readonly name: string
  readonly recipe: BrushRecipe
}

export interface BrushGroup {
  readonly name: string
  readonly brushes: readonly BrushPreset[]
}

function brush(id: string, name: string, size: number, recipe: Partial<Omit<BrushRecipe, 'look' | 'size'>>, look: Partial<BrushLook> = {}): BrushPreset {
  return Object.freeze({
    id,
    name,
    recipe: Object.freeze({
      size,
      hardness: 1,
      flow: 1,
      spacing: 0.1,
      smoothing: 0.1,
      pressureSize: true,
      pressureOpacity: false,
      ...recipe,
      look: Object.freeze({ ...PLAIN_LOOK, ...look, preset: id }),
    }),
  })
}

export const BRUSH_GROUPS: readonly BrushGroup[] = Object.freeze([
  {
    name: 'Basic',
    brushes: [
      brush('round', 'Round', 24, { hardness: 0.8, spacing: 0.15 }),
      brush('hard-round', 'Hard Round', 24, {}),
      brush('soft-round', 'Soft Round', 60, { hardness: 0 }),
      brush('airbrush', 'Airbrush', 90, { hardness: 0, flow: 0.08, pressureSize: false, pressureOpacity: true }, { airbrush: true }),
      brush('pencil', 'Pencil', 3, { spacing: 0.1, smoothing: 0, pressureSize: false }, { aliased: true }),
      brush('square', 'Square', 30, { pressureSize: false, spacing: 0.05 }, { tip: 'square' }),
    ],
  },
  {
    name: 'Ink',
    brushes: [
      brush('ink-pen', 'Ink Pen', 10, { smoothing: 0.4, spacing: 0.05 }, { sizeBy: 'speed', minSize: 0.35 }),
      brush('brush-pen', 'Brush Pen', 26, { smoothing: 0.4, spacing: 0.04 }, { sizeBy: 'fade', minSize: 0.05, fade: 700, roundness: 0.75, angle: 40 }),
      brush('calligraphy', 'Calligraphy', 26, { smoothing: 0.3, spacing: 0.03, pressureSize: false }, { roundness: 0.18, angle: 42 }),
      brush('marker', 'Marker', 34, { spacing: 0.04, pressureSize: false, flow: 0.7, hardness: 0.7 }, { tip: 'square', roundness: 0.45, angle: 30, wetEdges: true }),
    ],
  },
  {
    name: 'Dry and wet',
    brushes: [
      brush('sketch-pencil', 'Sketching Pencil', 9, { spacing: 0.12, flow: 0.7, hardness: 0.5, pressureOpacity: true }, { texture: 'grain', textureDepth: 0.62, sizeJitter: 0.2, opacityJitter: 0.25 }),
      brush('chalk', 'Chalk', 46, { spacing: 0.1, flow: 0.8 }, { tip: 'chalk', angleJitter: 1, texture: 'paper', textureDepth: 0.35 }),
      brush('charcoal', 'Charcoal', 54, { spacing: 0.06, flow: 0.45, pressureOpacity: true }, { tip: 'charcoal', angle: 25, angleJitter: 0.05, texture: 'paper', textureDepth: 0.6 }),
      brush('dry-brush', 'Dry Brush', 60, { spacing: 0.02, flow: 0.6 }, { tip: 'bristle', followDirection: true, opacityBy: 'fade', fade: 1100, texture: 'canvas', textureDepth: 0.3 }),
      brush('oil', 'Oil Paint', 54, { spacing: 0.04, flow: 0.28 }, { tip: 'oil', followDirection: true, brightnessJitter: 0.08 }),
      brush('watercolor', 'Watercolor', 70, { spacing: 0.12, flow: 0.32 }, { tip: 'watercolor', angleJitter: 1, sizeJitter: 0.25, wetEdges: true, texture: 'paper', textureDepth: 0.18 }),
      brush('sponge', 'Sponge', 80, { spacing: 0.35, pressureSize: false }, { tip: 'sponge', angleJitter: 1, sizeJitter: 0.2, scatter: 0.1 }),
      brush('hatching', 'Hatching', 60, { spacing: 0.3, flow: 0.8 }, { tip: 'hatch', opacityJitter: 0.4, scatter: 0.12 }),
      brush('hair', 'Hair', 34, { spacing: 0.02, smoothing: 0.3 }, { tip: 'hair', roundness: 0.6, followDirection: true, angle: 90, sizeBy: 'fade', minSize: 0.15, fade: 800 }),
    ],
  },
  {
    name: 'Effects',
    brushes: [
      brush('spatter', 'Spatter', 90, { spacing: 0.4, pressureSize: false }, { tip: 'spatter', angleJitter: 1, sizeJitter: 0.55, scatter: 0.5, scatterBoth: true }),
      brush('smoke', 'Smoke', 150, { spacing: 0.12, flow: 0.12, pressureSize: false }, { tip: 'smoke', angleJitter: 1, sizeJitter: 0.4, scatter: 0.2, scatterBoth: true }),
      brush('grass', 'Grass', 80, { spacing: 0.22, pressureSize: false }, { tip: 'grass', angleJitter: 0.07, sizeJitter: 0.5, flipJitter: true, scatter: 0.15, colorJitter: 0.35, hueJitter: 0.05, brightnessJitter: 0.12 }),
      brush('leaves', 'Leaves', 60, { spacing: 0.7, pressureSize: false }, { tip: 'leaf', angleJitter: 1, sizeJitter: 0.6, roundnessJitter: 0.45, scatter: 1.1, scatterBoth: true, colorJitter: 0.5, hueJitter: 0.08, brightnessJitter: 0.1 }),
      brush('stars', 'Stars', 44, { spacing: 1.1, pressureSize: false }, { tip: 'star', angleJitter: 0.5, sizeJitter: 0.7, scatter: 1.3, scatterBoth: true }),
      brush('sparkles', 'Sparkles', 60, { spacing: 0.8, pressureSize: false }, { tip: 'sparkle', sizeJitter: 0.8, opacityJitter: 0.5, scatter: 1.2, scatterBoth: true }),
      brush('snow', 'Snow', 40, { spacing: 1, pressureSize: false }, { tip: 'snow', angleJitter: 1, sizeJitter: 0.7, opacityJitter: 0.4, scatter: 1.6, scatterBoth: true }),
      brush('bubbles', 'Bubbles', 60, { spacing: 0.9, flow: 0.7, pressureSize: false }, { tip: 'bubble', sizeJitter: 0.8, opacityJitter: 0.5, scatter: 1.3, scatterBoth: true }),
      brush('confetti', 'Confetti', 20, { spacing: 0.7, pressureSize: false }, { tip: 'square', angleJitter: 1, sizeJitter: 0.5, roundnessJitter: 0.7, scatter: 3, scatterBoth: true, hueJitter: 1, count: 2 }),
    ],
  },
])

const BY_ID: ReadonlyMap<string, BrushPreset> = new Map(BRUSH_GROUPS.flatMap((group) => group.brushes).map((preset) => [preset.id, preset]))

export function builtInBrush(id: string): BrushPreset | null {
  return BY_ID.get(id) ?? null
}

/** A recipe scaled to a picture: brushes look the same relative to a large photo as to a small one. */
export function brushForPicture(recipe: BrushRecipe, width: number, height: number): BrushRecipe {
  const factor = Math.min(8, Math.max(0.35, Math.max(width, height) / 1600))
  const round = (value: number) => (value < 20 ? Math.max(1, Math.round(value)) : Math.round(value / 2) * 2)
  return {
    ...recipe,
    size: Math.min(5000, round(recipe.size * factor)),
    look: { ...recipe.look, fade: Math.min(20000, Math.round(recipe.look.fade * factor)) },
  }
}
