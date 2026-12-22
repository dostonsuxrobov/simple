// src/advanced/tools/retouch.ts
// The retouching brushes (R), GIMP behaviour: Smudge, Blur, Sharpen, Dodge and Burn.
//   - Blur, Sharpen, Dodge and Burn change the pre-stroke pixels by the stroke's coverage times Strength, so
//     going over a spot again within one stroke never runs away; the next stroke continues from the result.
//   - Smudge drags colour along: it keeps a dab of paint that mixes with what it passes over (Strength is how
//     long the paint lasts).
//   - They work on the pixels of the active layer inside the selection; transparency locks and the Background
//     keep their alpha. One history step per stroke.
import type { BrushTip, IntRect, PixelBuffer, Point, StrokeSample } from '../../imaging/types.ts'
import type { StrokeSession, ToolContext, ToolPointerEvent, ViewTransform } from '../types.ts'
import { selectionCoverage } from '../selection.ts'
import type { AdvancedToolController, PaintTarget, StrokeEngine, StrokeRegion } from './shared.ts'
import {
  beginStrokeEngine,
  intersect,
  isToolContext,
  optionsOf,
  reportError,
  resolvePaintTarget,
  strokeSamples,
  toLocalRect,
  writeRegion,
} from './shared.ts'
import { brushCursor, drawBrushCursor } from './brush.ts'

export type RetouchKind = 'smudge' | 'blur-brush' | 'sharpen-brush' | 'dodge' | 'burn'

const TEXT: Readonly<Record<RetouchKind, { readonly label: string; readonly hint: string }>> = Object.freeze({
  'smudge': { label: 'Smudge', hint: 'Drag to push colours along.' },
  'blur-brush': { label: 'Blur', hint: 'Drag to soften details.' },
  'sharpen-brush': { label: 'Sharpen', hint: 'Drag to bring out details.' },
  'dodge': { label: 'Dodge', hint: 'Drag to lighten.' },
  'burn': { label: 'Burn', hint: 'Drag to darken.' },
})

// ---------------------------------------------------------------------------------------------
// Pixels
// ---------------------------------------------------------------------------------------------

/** One box-blur pass over premultiplied RGBA floats, along rows (`step` 4) or columns (`step` width * 4). */
function boxPass(src: Float32Array, width: number, height: number, radius: number, vertical: boolean): Float32Array {
  const out = new Float32Array(src.length)
  const lines = vertical ? width : height
  const length = vertical ? height : width
  const step = vertical ? width * 4 : 4
  const lineStep = vertical ? 4 : width * 4
  const scale = 1 / (2 * radius + 1)
  for (let line = 0; line < lines; line += 1) {
    const base = line * lineStep
    for (let c = 0; c < 4; c += 1) {
      const at = (i: number) => src[base + Math.min(length - 1, Math.max(0, i)) * step + c]
      let sum = 0
      for (let i = -radius; i <= radius; i += 1) sum += at(i)
      for (let i = 0; i < length; i += 1) {
        out[base + i * step + c] = sum * scale
        sum += at(i + radius + 1) - at(i - radius)
      }
    }
  }
  return out
}

/** Premultiplied, softened copy (two box passes each way: close to a Gaussian). */
export function softened(src: PixelBuffer, radius: number): Float32Array {
  let data = new Float32Array(src.data.length)
  for (let p = 0; p < data.length; p += 4) {
    const a = src.data[p + 3]
    data[p] = src.data[p] * a / 255
    data[p + 1] = src.data[p + 1] * a / 255
    data[p + 2] = src.data[p + 2] * a / 255
    data[p + 3] = a
  }
  for (let pass = 0; pass < 2; pass += 1) {
    data = boxPass(data, src.width, src.height, radius, false) as Float32Array<ArrayBuffer>
    data = boxPass(data, src.width, src.height, radius, true) as Float32Array<ArrayBuffer>
  }
  return data
}

/** How far a blur or sharpen brush looks around, from its size. */
export function retouchRadius(size: number): number {
  return Math.min(16, Math.max(1, Math.round(size / 12)))
}

/** Lookup table of Dodge (positive) and Burn (negative): midtones move most, black and white stay. */
export function toneTable(amount: number): Uint8ClampedArray {
  const table = new Uint8ClampedArray(256)
  const exponent = amount >= 0 ? 1 / (1 + amount) : 1 - amount
  for (let v = 0; v < 256; v += 1) table[v] = Math.round(255 * (v / 255) ** exponent)
  return table
}

/** The painter of a region for everything but Smudge: the full effect, mixed in by the coverage. */
function painterFor(kind: Exclude<RetouchKind, 'smudge'>, target: PaintTarget, size: number, strength: number): (region: StrokeRegion) => PixelBuffer {
  const radius = retouchRadius(size)
  const margin = 2 * radius
  const table = kind === 'dodge' ? toneTable(1) : kind === 'burn' ? toneTable(-1) : null
  return (region) => {
    const before = region.before as PixelBuffer
    const out = new Uint8ClampedArray(before.data)
    const { width, height } = before
    const amountAt = (i: number) => Math.min(1, region.coverage[i]) * strength * (region.selection ? region.selection.data[i] / 255 : 1)
    if (table) {
      for (let i = 0, p = 0; p < out.length; i += 1, p += 4) {
        const k = amountAt(i)
        if (!(k > 0)) continue
        for (let c = p; c < p + 3; c += 1) out[c] = before.data[c] + (table[before.data[c]] - before.data[c]) * k
      }
      return { width, height, data: out }
    }
    const wide = region.editor.readBefore({ x: region.localRect.x - margin, y: region.localRect.y - margin, width: width + 2 * margin, height: height + 2 * margin }) as PixelBuffer
    const soft = softened(wide, radius)
    for (let y = 0; y < height; y += 1) {
      for (let x = 0; x < width; x += 1) {
        const i = y * width + x
        const k = amountAt(i)
        if (!(k > 0)) continue
        const p = i * 4
        const q = ((y + margin) * wide.width + x + margin) * 4
        const a = before.data[p + 3]
        const softA = soft[q + 3]
        if (kind === 'blur-brush') {
          const alpha = target.preserveAlpha ? a : a + (softA - a) * k
          // Mixed premultiplied, so transparent neighbours never bleed their colour in.
          const weight = a * (1 - k) + softA * k
          if (weight > 0) for (let c = 0; c < 3; c += 1) out[p + c] = (before.data[p + c] * a * (1 - k) + soft[q + c] * 255 * k) / weight
          out[p + 3] = alpha
        } else if (a > 0 && softA > 0) {
          for (let c = 0; c < 3; c += 1) out[p + c] = before.data[p + c] + (before.data[p + c] - soft[q + c] * 255 / softA) * k * 1.5
        }
      }
    }
    return { width, height, data: out }
  }
}

// ---------------------------------------------------------------------------------------------
// Smudge
// ---------------------------------------------------------------------------------------------

/** Coverage of one dab (diameter x diameter), soft from `hardness` outwards. */
export function dabMask(diameter: number, hardness: number): Float32Array {
  const mask = new Float32Array(diameter * diameter)
  const radius = diameter / 2
  const core = Math.min(1, Math.max(0, hardness)) * radius
  for (let y = 0; y < diameter; y += 1) {
    for (let x = 0; x < diameter; x += 1) {
      const d = Math.hypot(x + 0.5 - radius, y + 0.5 - radius)
      const edge = Math.min(1, Math.max(0, radius - d + 0.5))
      const t = radius > core ? Math.min(1, Math.max(0, (radius - d) / (radius - core))) : 1
      mask[y * diameter + x] = Math.min(edge, d <= core ? 1 : t * t * (3 - 2 * t))
    }
  }
  return mask
}

interface SmudgeStroke {
  add(samples: readonly StrokeSample[]): void
  finish(commit: boolean): void
}

function beginSmudge(ctx: ToolContext, target: PaintTarget, size: number, hardness: number, strength: number): SmudgeStroke | null {
  let session: StrokeSession
  try {
    session = ctx.store.beginStroke(target.layer.id, target.target, TEXT.smudge.label, 'smudge')
  } catch (error) {
    reportError(ctx, error, 'This layer cannot be painted on right now.')
    return null
  }
  const diameter = Math.max(2, Math.round(size))
  const mask = dabMask(diameter, hardness)
  // Close dabs: wider ones show as bands. Strength is meant per eighth of the brush, whatever the spacing.
  const spacing = Math.max(1, diameter * 0.04)
  const lasting = strength ** (spacing / (diameter * 0.12))
  const selection = ctx.store.getState().selection
  /** The paint on the finger, premultiplied. */
  let paint: Float32Array | null = null
  let last: Point | null = null
  let travelled = 0
  let open = true

  const dab = (x: number, y: number) => {
    const rect: IntRect = { x: Math.round(x - diameter / 2), y: Math.round(y - diameter / 2), width: diameter, height: diameter }
    const under = session.editor.surface.read(toLocalRect(target, rect)) as PixelBuffer
    const pickUp = paint === null
    if (!paint) paint = new Float32Array(diameter * diameter * 4)
    for (let p = 0; p < paint.length; p += 4) {
      const a = under.data[p + 3]
      const keep = pickUp ? 0 : lasting
      for (let c = 0; c < 3; c += 1) paint[p + c] = paint[p + c] * keep + (under.data[p + c] * a / 255) * (1 - keep)
      paint[p + 3] = paint[p + 3] * keep + a * (1 - keep)
    }
    if (pickUp) return
    const area = target.clip ? intersect(rect, target.clip) : rect
    if (!area) return
    const limits = selection ? selectionCoverage(selection, area) : null
    const out = new Uint8ClampedArray(area.width * area.height * 4)
    for (let row = 0; row < area.height; row += 1) {
      for (let col = 0; col < area.width; col += 1) {
        const i = (row + area.y - rect.y) * diameter + col + area.x - rect.x
        const p = i * 4
        const o = (row * area.width + col) * 4
        const a = under.data[p + 3]
        const k = mask[i] * (limits ? limits.data[row * area.width + col] / 255 : 1)
        const alpha = a + (paint[p + 3] - a) * k
        out[o + 3] = target.preserveAlpha ? a : alpha
        for (let c = 0; c < 3; c += 1) {
          out[o + c] = alpha > 0 ? ((under.data[p + c] * a / 255) * (1 - k) + paint[p + c] * k) * 255 / alpha : under.data[p + c]
        }
      }
    }
    writeRegion(session.editor, target, area, { width: area.width, height: area.height, data: out })
  }

  return {
    add(samples) {
      if (!open) return
      for (const sample of samples) {
        if (!last) {
          dab(sample.x, sample.y)
          last = { x: sample.x, y: sample.y }
          continue
        }
        const from = last
        const length = Math.hypot(sample.x - from.x, sample.y - from.y)
        let at = spacing - travelled
        for (; at <= length; at += spacing) dab(from.x + (sample.x - from.x) * at / length, from.y + (sample.y - from.y) * at / length)
        travelled = length - (at - spacing)
        last = { x: sample.x, y: sample.y }
      }
    },
    finish(commit) {
      if (!open) return
      open = false
      paint = null
      if (commit) session.commit()
      else session.cancel()
    },
  }
}

// ---------------------------------------------------------------------------------------------
// The tools
// ---------------------------------------------------------------------------------------------

export function createRetouchTool(kind: RetouchKind): AdvancedToolController {
  let ctx: ToolContext | null = null
  let stroke: Pick<StrokeEngine, 'add' | 'finish'> | SmudgeStroke | null = null
  let hover: Point | null = null
  let cursor = ''

  const finish = () => {
    const current = stroke
    stroke = null
    if (!current) return
    try {
      current.finish(true)
    } catch (error) {
      if (ctx) reportError(ctx, error, 'The stroke could not be finished.')
    }
  }

  const feed = (event: ToolPointerEvent, final: boolean) => {
    if (!ctx || !stroke) return
    try {
      stroke.add(strokeSamples(event), final)
    } catch (error) {
      reportError(ctx, error, 'The stroke could not be painted.')
      finish()
    }
  }

  return {
    id: kind,
    activate(context: ToolContext): void {
      if (!isToolContext(context)) return
      ctx = context
      stroke = null
      hover = null
      cursor = brushCursor(context.view.getView(), optionsOf(context).retouch.size)
      context.setCursor(cursor)
      context.setHint(`${TEXT[kind].hint} [ and ] change the size, number keys the strength.`)
    },
    deactivate(): void {
      finish()
      hover = null
      ctx?.view.requestOverlay()
      ctx?.setHint(null)
      ctx = null
    },
    pointerDown(event: ToolPointerEvent): void {
      if (!ctx || event.button !== 0) return
      finish()
      const target = resolvePaintTarget(ctx, { allowMask: false })
      if (!target) return
      const { size, hardness, opacity } = optionsOf(ctx).retouch
      if (kind === 'smudge') {
        stroke = beginSmudge(ctx, target, size, hardness, opacity)
      } else {
        const tip: BrushTip = { diameter: Math.max(1, size), hardness, roundness: 1, angle: 0 }
        stroke = beginStrokeEngine(ctx, target, {
          label: TEXT[kind].label,
          icon: kind,
          tip,
          spacing: 0.2,
          smoothing: 0,
          dynamics: { pressureSize: false, pressureFlow: event.pointerType === 'pen', flow: 1 },
          paint: painterFor(kind, target, size, opacity),
        })
      }
      hover = { x: event.doc.x, y: event.doc.y }
      feed(event, false)
      ctx.view.requestOverlay()
    },
    pointerMove(event: ToolPointerEvent): void {
      if (!ctx) return
      hover = { x: event.doc.x, y: event.doc.y }
      if (stroke && event.buttons === 0) finish()
      else feed(event, false)
      ctx.view.requestOverlay()
    },
    pointerUp(event: ToolPointerEvent): void {
      if (!ctx || !stroke) return
      feed(event, true)
      finish()
      ctx.view.requestOverlay()
    },
    pointerCancel(): void {
      finish()
      ctx?.view.requestOverlay()
    },
    keyDown: () => false,
    keyUp: () => false,
    drawOverlay(context: CanvasRenderingContext2D, view: ViewTransform): void {
      if (!ctx) return
      const { size } = optionsOf(ctx).retouch
      const next = brushCursor(view, size)
      if (next !== cursor) {
        cursor = next
        ctx.setCursor(next)
      }
      drawBrushCursor(context, view, hover, size)
    },
    hasSession: () => false,
    commitSession: finish,
    cancelSession: finish,
  }
}
