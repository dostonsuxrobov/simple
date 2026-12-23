// src/imaging/strokePreview.ts
// A sample stroke of a brush, painted by the same engine as the canvas (brush list and settings panel).
import type { PixelBuffer, Rgb8, StrokeSample } from './types.ts'
import type { BrushRecipe } from './brushPresets.ts'
import { accumulateDab, placeDabs } from './brush.ts'
import type { DabCarry } from './brush.ts'
import { stampFor } from './brushTips.ts'
import { finishCoverage, finishesCoverage, strokeLook } from './brushDynamics.ts'

export interface PreviewOptions {
  readonly width: number
  readonly height: number
  readonly color: Rgb8
  readonly background: Rgb8
  /** Size of the brush in the preview, px. Default: fitted to the height. */
  readonly size?: number
}

/** An S-shaped stroke, pressed harder in the middle, on transparency. */
export function strokePreview(recipe: BrushRecipe, options: PreviewOptions): PixelBuffer {
  const { width, height } = options
  const { look } = recipe
  const wandering = look.scatter > 0.4
  const size = options.size ?? Math.max(2, Math.min(recipe.size, height * (wandering ? 0.3 : look.tip === 'round' || look.tip === 'square' ? 0.42 : 0.55)))
  const length = width * 1.1
  const plan = strokeLook({ ...look, fade: Math.min(look.fade, length * 1.15), airbrush: false }, {
    size,
    hardness: recipe.hardness,
    // A faint brush still has to be seen in one stroke.
    flow: Math.max(recipe.flow, 0.12),
    pressureSize: recipe.pressureSize,
    pressureFlow: recipe.pressureOpacity,
    seed: 7,
    zoom: 1,
    foreground: options.color,
    background: options.background,
  })
  const inset = Math.min(width / 4, size / 2 + 4)
  const samples: StrokeSample[] = []
  const steps = 60
  for (let k = 0; k <= steps; k += 1) {
    const t = k / steps
    samples.push({
      x: inset + (width - 2 * inset) * t,
      y: height / 2 - Math.sin(t * Math.PI * 2) * Math.max(0, height * 0.24 - (wandering ? size * 0.2 : 0)),
      pressure: 0.25 + 0.75 * Math.sin(Math.PI * t),
      // Slow at the ends, quick in the middle.
      time: (length / 1.6) * (t + 0.12 * Math.sin(t * Math.PI * 2)),
    })
  }
  const carry: DabCarry = { distance: 0, last: null }
  const coverage = new Float32Array(width * height)
  const colors = plan.colored ? new Float32Array(width * height * 3) : null
  for (const dab of placeDabs(samples, plan.tip, recipe.spacing, 0, carry, plan.dynamics)) {
    accumulateDab(coverage, width, height, 0, 0, dab, plan.tip, { stamp: plan.stamp ? stampFor(plan.stamp, dab, plan.tip) : null, colors, color: options.color })
  }
  const raw = colors ? Float32Array.from(coverage) : null
  if (finishesCoverage(look)) finishCoverage(coverage, { x: 0, y: 0, width, height }, look)
  const data = new Uint8ClampedArray(width * height * 4)
  for (let i = 0, p = 0; i < coverage.length; i += 1, p += 4) {
    const a = coverage[i]
    if (!(a > 0)) continue
    if (colors && raw) {
      data[p] = colors[i * 3] / raw[i]
      data[p + 1] = colors[i * 3 + 1] / raw[i]
      data[p + 2] = colors[i * 3 + 2] / raw[i]
    } else {
      data[p] = options.color.r
      data[p + 1] = options.color.g
      data[p + 2] = options.color.b
    }
    data[p + 3] = a * 255
  }
  return { width, height, data }
}
