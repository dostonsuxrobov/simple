// src/advanced/tools/brush.ts (WP5)
// Brush (B) and Eraser (E). Dab stamping from imaging/brush.ts on a per-stroke coverage grid, applied to
// the pre-stroke pixels so opacity caps a stroke exactly (design 5.9):
//   - options: size, hardness, opacity, flow, spacing, smoothing (averaged, or a string the brush is pulled
//     on), pen pressure for size / opacity, blend mode (brush), and the look: tip, dynamics, scattering,
//     texture, colour, wet edges, airbrush, pencil (imaging/brushLook.ts); symmetry repeats the stroke;
//     painting stays inside the selection;
//   - Shift+click paints a straight line from the end of the previous stroke (shown before the click;
//     with Ctrl in steps of 15 degrees); Alt+click picks the
//     foreground colour (brush);
//   - the eraser lowers alpha; on the Background or a transparency-locked layer it paints the background
//     colour; on a targeted layer mask the brush paints the foreground grey and the eraser the background
//     grey (Photoshop);
//   - the stroke is drawn live and becomes exactly one history step when the pointer is released (an
//     interrupted stroke is committed, never dropped).
import type { Point, StrokeSample } from '../../imaging/types.ts'
import type { BrushLook, SymmetryMode } from '../../imaging/brushLook.ts'
import { stampTip, tipOutline } from '../../imaging/brushTips.ts'
import type { EditTarget, LayerId, ToolContext, ToolPointerEvent, ViewTransform } from '../types.ts'
import type { AdvancedToolController, PaintTarget, StrokeEngine, StrokeRegion } from './shared.ts'
import {
  beginStrokeEngine,
  drawBrushRing,
  drawCrosshair,
  grayOf,
  isToolContext,
  optionsOf,
  paintMask,
  paintPixels,
  planStroke,
  reportError,
  resolvePaintTarget,
  strokeSamples,
  toScreen,
} from './shared.ts'
import { sampleColorAt } from './eyedropper.ts'
import type { MaskBuffer, PixelBuffer } from '../../imaging/types.ts'

/** Ring radius (CSS px) below which a crosshair shows instead of the brush outline. */
const MIN_RING = 3

export interface BrushCursorState {
  hover: Point | null
}

/** Pause between the dabs of a resting airbrush, ms. */
const AIRBRUSH_MS = 40
/** Longest string of the pulled brush, screen px. */
const STRING_PX = 90

/** Light and dark lines along `trace`, visible on any picture. */
function strokeTwice(context: CanvasRenderingContext2D, trace: () => void): void {
  context.save()
  try {
    context.setLineDash([])
    context.lineWidth = 3
    context.strokeStyle = 'rgba(255, 255, 255, 0.6)'
    context.beginPath()
    trace()
    context.stroke()
    context.lineWidth = 1
    context.strokeStyle = 'rgba(0, 0, 0, 0.85)'
    context.beginPath()
    trace()
    context.stroke()
  } finally {
    context.restore()
  }
}

/** The outline of a tip that is not a plain circle. */
function drawTipOutline(context: CanvasRenderingContext2D, center: Point, radius: number, look: BrushLook): void {
  const stamp = stampTip(look.tip)
  const angle = -(look.angle * Math.PI) / 180
  const cos = Math.cos(angle)
  const sin = Math.sin(angle)
  const place = (u: number, v: number): [number, number] => {
    const x = u * (look.flipX ? -1 : 1)
    const y = v * (look.flipY ? -1 : 1) * look.roundness
    return [center.x + (x * cos - y * sin) * 2 * radius, center.y + (x * sin + y * cos) * 2 * radius]
  }
  const lines = stamp ? tipOutline(stamp) : null
  if (lines && !lines.length) {
    drawBrushRing(context, center, radius)
    return
  }
  strokeTwice(context, () => {
    if (lines) {
      for (let i = 0; i < lines.length; i += 4) {
        context.moveTo(...place(lines[i], lines[i + 1]))
        context.lineTo(...place(lines[i + 2], lines[i + 3]))
      }
      return
    }
    if (look.tip === 'square' || look.tip === 'diamond') {
      const corners = look.tip === 'square' ? [[-0.5, -0.5], [0.5, -0.5], [0.5, 0.5], [-0.5, 0.5]] : [[0, -0.5], [0.5, 0], [0, 0.5], [-0.5, 0]]
      corners.forEach(([u, v], k) => (k ? context.lineTo(...place(u, v)) : context.moveTo(...place(u, v))))
      context.closePath()
      return
    }
    context.ellipse(center.x, center.y, radius, Math.max(0.5, radius * look.roundness), angle, 0, Math.PI * 2)
  })
}

/** Shared brush-ring overlay for the painting tools. */
export function drawBrushCursor(context: CanvasRenderingContext2D, view: ViewTransform, hover: Point | null, size: number, look?: BrushLook): void {
  if (!hover) return
  const center = toScreen(view, hover)
  const radius = (size / 2) * view.zoom
  if (radius < MIN_RING) drawCrosshair(context, center, 6)
  else if (!look || (look.tip === 'round' && look.roundness >= 0.999)) drawBrushRing(context, center, radius)
  else drawTipOutline(context, center, radius, look)
}

/** The lines a stroke is mirrored at, or the spokes it is repeated around. */
export function drawSymmetry(context: CanvasRenderingContext2D, view: ViewTransform, mode: SymmetryMode, segments: number, width: number, height: number): void {
  if (mode === 'none') return
  const middle = toScreen(view, { x: width / 2, y: height / 2 })
  const a = toScreen(view, { x: 0, y: 0 })
  const b = toScreen(view, { x: width, y: height })
  context.save()
  try {
    context.lineWidth = 1
    context.setLineDash([5, 5])
    context.beginPath()
    if (mode === 'vertical' || mode === 'both') {
      context.moveTo(middle.x, a.y)
      context.lineTo(middle.x, b.y)
    }
    if (mode === 'horizontal' || mode === 'both') {
      context.moveTo(a.x, middle.y)
      context.lineTo(b.x, middle.y)
    }
    if (mode === 'radial' || mode === 'mandala') {
      const reach = Math.min(b.x - a.x, b.y - a.y) / 2
      for (let k = 0; k < segments; k += 1) {
        const turn = (k / segments) * Math.PI * 2 - Math.PI / 2
        context.moveTo(middle.x, middle.y)
        context.lineTo(middle.x + Math.cos(turn) * reach, middle.y + Math.sin(turn) * reach)
      }
    }
    context.strokeStyle = 'rgba(255, 255, 255, 0.8)'
    context.stroke()
    context.lineDashOffset = 5
    context.strokeStyle = 'rgba(0, 0, 0, 0.6)'
    context.stroke()
  } finally {
    context.restore()
  }
}

/** `to` moved onto the nearest line through `from` at a multiple of 15 degrees. */
export function snapLine(from: Point, to: Point): Point {
  const step = Math.PI / 12
  const angle = Math.round(Math.atan2(to.y - from.y, to.x - from.x) / step) * step
  const length = Math.hypot(to.x - from.x, to.y - from.y)
  return { x: from.x + Math.cos(angle) * length, y: from.y + Math.sin(angle) * length }
}

/** Follows `samples` like something pulled on a string of this length; returns where it was dragged. */
export function pullString(samples: readonly StrokeSample[], from: Point, length: number): StrokeSample[] {
  const out: StrokeSample[] = []
  let { x, y } = from
  for (const sample of samples) {
    const dx = sample.x - x
    const dy = sample.y - y
    const distance = Math.hypot(dx, dy)
    if (distance <= length || distance === 0) continue
    x += (dx * (distance - length)) / distance
    y += (dy * (distance - length)) / distance
    out.push({ ...sample, x, y })
  }
  return out
}

export function brushCursor(view: ViewTransform, size: number): string {
  return (size / 2) * view.zoom >= MIN_RING ? 'none' : 'crosshair'
}

export function createBrushTool(kind: 'brush' | 'eraser'): AdvancedToolController {
  let ctx: ToolContext | null = null
  let engine: StrokeEngine | null = null
  let hover: Point | null = null
  let lastStroke: { layerId: LayerId; target: EditTarget; point: Point } | null = null
  let cursor = ''
  /** Where the pulled brush is (its string runs to the pointer), or null. */
  let pulled: Point | null = null
  let airbrush: ReturnType<typeof setInterval> | null = null
  let painted = 0
  /** Shift is held between strokes: the line a click would paint. */
  let lineTo: Point | null = null
  /** Where the click of a snapped line was: the pointer resting there must not bend the line's end. */
  let lineEnd: Point | null = null

  const options = () => (ctx ? (kind === 'brush' ? optionsOf(ctx).brush : optionsOf(ctx).eraser) : null)

  const updateCursor = () => {
    const current = options()
    if (!ctx || !current) return
    cursor = brushCursor(ctx.view.getView(), current.size)
    ctx.setCursor(cursor)
  }

  /** The end of the last stroke when a straight line can start there. */
  const lineStart = (): Point | null => {
    if (!ctx || !lastStroke) return null
    const state = ctx.store.getState()
    return state.activeLayerId === lastStroke.layerId && state.editTarget === lastStroke.target ? lastStroke.point : null
  }

  const stringLength = () => {
    const opts = options()
    if (!ctx || !opts) return 0
    return (opts.smoothing * STRING_PX) / Math.max(1e-6, ctx.view.getView().zoom)
  }

  const feed = (samples: readonly StrokeSample[], final: boolean) => {
    if (!engine) return
    painted = Date.now()
    if (!pulled) {
      engine.add(samples, final)
      return
    }
    // The brush stops where the string left it: lifting the pointer does not drag it further.
    const moved = pullString(samples, pulled, stringLength())
    const last = moved[moved.length - 1]
    if (last) pulled = { x: last.x, y: last.y }
    engine.add(moved, true)
  }

  const finish = () => {
    if (airbrush !== null) clearInterval(airbrush)
    airbrush = null
    pulled = null
    const current = engine
    engine = null
    if (!current || !current.open) return
    try {
      current.finish(true)
      const point = current.lastPoint
      if (point) lastStroke = { layerId: current.target.layer.id, target: current.target.target, point }
    } catch (error) {
      if (ctx) reportError(ctx, error, 'The stroke could not be finished.')
    }
  }

  const painter = (target: PaintTarget) => {
    if (!ctx) return null
    const editor = ctx.editor.getState()
    const opts = kind === 'brush' ? optionsOf(ctx).brush : optionsOf(ctx).eraser
    const foreground = editor.foreground
    const background = editor.background
    return (region: StrokeRegion): PixelBuffer | MaskBuffer => {
      if (target.channels === 1) {
        const value = grayOf(kind === 'brush' ? foreground : background)
        return paintMask(region.before as MaskBuffer, region.coverage, value, opts.opacity, region.selection)
      }
      const before = region.before as PixelBuffer
      if (kind === 'eraser') {
        // Locked transparency (the Background): the eraser paints the background colour instead.
        if (target.preserveAlpha) {
          return paintPixels(before, region.coverage, { color: background, opacity: opts.opacity, mode: 'normal', preserveAlpha: true, selection: region.selection })
        }
        return paintPixels(before, region.coverage, { color: background, opacity: opts.opacity, mode: 'normal', erase: true, selection: region.selection })
      }
      return paintPixels(before, region.coverage, {
        color: foreground,
        colors: region.colors,
        opacity: opts.opacity,
        mode: opts.blendMode,
        preserveAlpha: target.preserveAlpha,
        selection: region.selection,
        seed: region.docRect.x * 73856093 ^ region.docRect.y * 19349663,
      })
    }
  }

  return {
    id: kind,
    activate(context: ToolContext): void {
      if (!isToolContext(context)) return
      ctx = context
      engine = null
      hover = null
      updateCursor()
      context.setHint(kind === 'brush'
        ? 'Drag to paint. Right-click for brushes, right-drag to resize. Shift-click draws a line; Alt-click picks a colour.'
        : 'Drag to erase. Right-click for brushes, right-drag to resize. On the Background it paints the background colour.')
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
      if (engine) finish()
      if (event.alt && kind === 'brush') {
        sampleColorAt(ctx, event, false)
        return
      }
      const opts = options()
      if (!opts) return
      const target = resolvePaintTarget(ctx, kind === 'brush' ? { auto: { name: 'Brush', label: 'Brush Tool', icon: 'brush' } } : {})
      if (!target) return
      const paint = painter(target)
      if (!paint) return
      const editor = ctx.editor.getState()
      // Colours vary only where colour is painted: not on masks, and not while erasing.
      const plan = planStroke(ctx, opts, event, kind === 'brush' && target.channels !== 1 ? { foreground: editor.foreground, background: editor.background } : undefined)
      const next = beginStrokeEngine(ctx, target, {
        label: kind === 'brush' ? 'Brush Tool' : 'Eraser',
        icon: kind,
        plan,
        tip: plan.tip,
        spacing: opts.spacing,
        smoothing: opts.pulled ? 0 : opts.smoothing,
        dynamics: plan.dynamics,
        color: editor.foreground,
        paint,
      })
      if (!next) return
      engine = next
      hover = { x: event.doc.x, y: event.doc.y }
      try {
        const straight = event.shift && lastStroke && lastStroke.layerId === target.layer.id && lastStroke.target === target.target
        const samples = strokeSamples(event)
        lineTo = null
        if (straight && lastStroke) {
          const from = lastStroke.point
          const end = event.ctrl ? { ...samples[samples.length - 1], ...snapLine(from, event.doc) } : samples[samples.length - 1]
          engine.add([{ x: from.x, y: from.y, pressure: samples[0].pressure, time: event.time }, end], true)
          lineEnd = event.ctrl ? { x: event.doc.x, y: event.doc.y } : null
        } else {
          lineEnd = null
          engine.add(samples)
          if (opts.pulled) pulled = { x: event.doc.x, y: event.doc.y }
        }
        painted = Date.now()
        if (plan.look.airbrush) {
          airbrush = setInterval(() => {
            if (!engine || Date.now() - painted < AIRBRUSH_MS) return
            try {
              engine.hold()
            } catch (error) {
              if (ctx) reportError(ctx, error, 'The stroke could not be painted.')
              finish()
            }
          }, AIRBRUSH_MS)
        }
      } catch (error) {
        reportError(ctx, error, 'The stroke could not be painted.')
        finish()
      }
      ctx.view.requestOverlay()
    },
    pointerMove(event: ToolPointerEvent): void {
      if (!ctx) return
      hover = { x: event.doc.x, y: event.doc.y }
      if (engine) {
        if (event.buttons === 0) {
          finish()
        } else {
          try {
            if (lineEnd && Math.hypot(event.doc.x - lineEnd.x, event.doc.y - lineEnd.y) * ctx.view.getView().zoom > 4) lineEnd = null
            if (!lineEnd) feed(strokeSamples(event), false)
          } catch (error) {
            reportError(ctx, error, 'The stroke could not be painted.')
            finish()
          }
        }
      }
      const from = !engine && event.shift && event.buttons === 0 ? lineStart() : null
      lineTo = from ? (event.ctrl ? snapLine(from, hover) : hover) : null
      ctx.view.requestOverlay()
    },
    pointerUp(event: ToolPointerEvent): void {
      if (!ctx || !engine) return
      try {
        if (!lineEnd) feed(strokeSamples(event), true)
      } catch (error) {
        reportError(ctx, error, 'The stroke could not be painted.')
      }
      finish()
      ctx.view.requestOverlay()
    },
    pointerCancel(): void {
      // An interrupted stroke keeps what was painted (one history step).
      finish()
      ctx?.view.requestOverlay()
    },
    keyDown: () => false,
    keyUp: () => false,
    drawOverlay(context: CanvasRenderingContext2D, view: ViewTransform): void {
      const opts = options()
      if (!opts) return
      // The ring replaces the cursor once it is big enough to see (zoom and size change it).
      const next = brushCursor(view, opts.size)
      if (ctx && next !== cursor) {
        cursor = next
        ctx.setCursor(next)
      }
      if (ctx) {
        const { width, height } = ctx.store.getState()
        drawSymmetry(context, view, opts.symmetry ?? 'none', opts.segments ?? 6, width, height)
      }
      const from = lineTo ? lineStart() : null
      if (from && lineTo) {
        const a = toScreen(view, from)
        const b = toScreen(view, lineTo)
        strokeTwice(context, () => {
          context.moveTo(a.x, a.y)
          context.lineTo(b.x, b.y)
        })
      }
      if (pulled && hover) {
        const a = toScreen(view, pulled)
        const b = toScreen(view, hover)
        strokeTwice(context, () => {
          context.moveTo(a.x, a.y)
          context.lineTo(b.x, b.y)
        })
      }
      drawBrushCursor(context, view, pulled ?? hover, opts.size, opts.look)
    },
    hasSession: () => false,
    commitSession(): void {
      finish()
    },
    cancelSession(): void {
      finish()
    },
  }
}
