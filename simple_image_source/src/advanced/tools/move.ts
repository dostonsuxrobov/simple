// src/advanced/tools/move.ts (WP5)
// Move tool (V), Photoshop behaviour (design 5.9):
//   - drag moves the active layer (whole pixels, O(1): only its offset changes; a linked mask follows; an
//     unlinked, targeted mask moves alone); text and shape layers stay editable;
//   - with a selection on a pixel layer the selected pixels float: the source is cleared (filled with the
//     background colour on the Background), the pixels move with the selection, and repeated moves or nudges
//     keep the original pixels underneath intact until the selection changes;
//   - Alt-drag copies (the layer, or the selected pixels); Shift keeps the move horizontal, vertical or
//     diagonal; Auto-Select picks the topmost layer with a pixel under the pointer (outlined while hovering);
//   - smart guides: edges and centres snap to the canvas and the other layers (Ctrl holds that off);
//   - arrow keys nudge by 1 px (10 px with Shift); a burst of nudges is one history step;
//   - "Show Transform Controls" draws the bounding box; dragging a handle scales, just outside a corner turns.
// The drag is previewed through the compositor at the display level, so the layer keeps its place in the
// stack, its blend mode and opacity while it moves; releasing records exactly one history step.
import type { IntRect, Point } from '../../imaging/types.ts'
import type { DocumentState, Layer, LayerId, ToolContext, ToolPointerEvent, Transaction, ViewTransform } from '../types.ts'
import { LIMITS } from '../types.ts'
import { duplicateBlock, nextLayerName, pixelEditBlocker } from '../document.ts'
import { blockOf, isGroup, parentIdOf, positionLock, shownInGroups, treeBounds } from '../groups.ts'
import { ensureMemory, layerBytes } from '../memory.ts'
import { translateSelection } from '../selection.ts'
import type { SnapLines, TransformFrame } from '../toolGeometry.ts'
import { createTransformFrame, hitTestDirect, nudgeDelta, snapBox, snapToAngle, transformHandlePoint } from '../toolGeometry.ts'
import type { AdvancedToolController, FloatingPixels, FloatingPreviewer, PixelSource } from './shared.ts'
import {
  activeLayerOf,
  composeFloating,
  createFloatingPreviewer,
  drawSnapGuides,
  findLayer,
  floatingIsCurrent,
  floatingMerged,
  handleCursor,
  intersect,
  isBackgroundLayer,
  isToolContext,
  layerIndexOf,
  layerPixelBounds,
  liftFloating,
  movedLayerPreview,
  movingLayers,
  nextSelectionVersion,
  optionsOf,
  pixelSourceOf,
  placedAt,
  reportError,
  ROTATE_CURSOR,
  screenToDocDistance,
  setInteractive,
  shiftLayers,
  snapTargets,
  strokeFramePath,
  toLevelRect,
  topmostLayerAt,
  toScreen,
  translateRect,
  union,
  visibleLevelRect,
} from './shared.ts'
import type { FreeTransformController } from './transform.ts'
import { createFreeTransform, drawFrame, SNAP_PX, TURN_REACH_PX } from './transform.ts'

interface LayerDrag {
  readonly kind: 'layer'
  readonly layerId: LayerId
  /** Everything that moves: the layer alone, or the groups and layers chosen with all they hold. */
  readonly ids: readonly LayerId[]
  readonly tops: readonly LayerId[]
  readonly start: Point
  dx: number
  dy: number
  readonly duplicate: boolean
  readonly maskOnly: boolean
  readonly source: PixelSource | null
  readonly bounds: IntRect | null
  /** Smart guides: what the layer snaps to, and the lines it meets now. */
  readonly lines: SnapLines
  guides: SnapLines | null
}

interface FloatDrag {
  readonly kind: 'floating'
  readonly start: Point
  dx: number
  dy: number
  readonly base: Point
  readonly previewer: FloatingPreviewer
}

function lockedMessage(state: DocumentState, moved: Layer): string {
  const layer = positionLock(state.layers, moved) ?? moved
  return isBackgroundLayer(layer)
    ? `"${layer.name}" is locked in place. Convert it to a normal layer (Layer > Layer from Background), or select an area to move pixels.`
    : `"${layer.name}" is locked in place. Unlock its position in the Layers panel first.`
}

interface GuideDrag {
  readonly kind: 'guide'
  readonly start: Point
  readonly axis: 'xs' | 'ys'
  readonly from: number
  at: number
}

/** Layers a drag cannot move: the Background, and what is locked in place itself or with its group. */
function fixedLayer(state: DocumentState, layer: Layer): boolean {
  return isBackgroundLayer(layer) || positionLock(state.layers, layer) !== null
}

/** The picture everything else sits on: a fixed layer, or the bottom one when it fills the canvas. */
function backdrop(state: DocumentState, layer: Layer): boolean {
  if (fixedLayer(state, layer)) return true
  const bounds = layer === state.layers[0] ? layerPixelBounds(layer) : null
  return bounds !== null && bounds.x <= 0 && bounds.y <= 0 && bounds.x + bounds.width >= state.width && bounds.y + bounds.height >= state.height
}

function directHit(ctx: ToolContext, frame: TransformFrame, point: Point): ReturnType<typeof hitTestDirect> {
  return hitTestDirect(frame, point, screenToDocDistance(ctx, 7), screenToDocDistance(ctx, TURN_REACH_PX))
}

function outlineOf(view: ViewTransform, r: IntRect): Point[] {
  return [{ x: r.x, y: r.y }, { x: r.x + r.width, y: r.y }, { x: r.x + r.width, y: r.y + r.height }, { x: r.x, y: r.y + r.height }].map((p) => toScreen(view, p))
}

export interface LayerCopies {
  readonly tops: LayerId[]
  readonly ids: LayerId[]
  /** Puts the copies above the layers they were made from and makes the top one active. */
  readonly insert: (tx: Transaction) => void
}

/** Copies of layers (groups with all they hold), or null after saying why there is no room. */
export function copyLayers(ctx: ToolContext, tops: readonly LayerId[]): LayerCopies | null {
  const state = ctx.store.getState()
  const blocks = tops.map((id) => blockOf(state.layers, id)).filter((block) => block.length)
  const originals = blocks.flat()
  if (!originals.length) return null
  if (state.layers.length + originals.length > LIMITS.maxLayers) {
    ctx.host.notify(`A document can have at most ${LIMITS.maxLayers} layers. Merge or delete some layers first.`, 'error')
    return null
  }
  const bytes = originals.reduce((sum, layer) => sum + layerBytes(layer).pixels + layerBytes(layer).mask, 0)
  const room = ensureMemory(ctx.store, bytes, originals.length > 1 ? 'copy these layers' : 'copy this layer')
  if (!room.ok) {
    ctx.host.notify(room.message, 'error')
    return null
  }
  const names: { layers: Pick<Layer, 'name'>[] } = { layers: [...state.layers] }
  const copies = blocks.map((block) => {
    const top = block[block.length - 1]
    const made = duplicateBlock(state, top.id, nextLayerName(names, `${top.name} copy`))
    names.layers.push(...made)
    return { after: top, made }
  })
  return {
    tops: copies.map(({ made }) => made[made.length - 1].id),
    ids: copies.flatMap(({ made }) => made.map((layer) => layer.id)),
    insert(tx) {
      const last = copies[copies.length - 1].after
      // One parent: the copies go together above the topmost original, in the same order.
      const together = copies.every(({ after }) => parentIdOf(after) === parentIdOf(last))
      for (const { after, made } of together ? [...copies].reverse() : copies) {
        const at = layerIndexOf(tx.state, together ? last.id : after.id) + 1
        // Groups first: each layer then finds its group directly above.
        for (const layer of [...made].reverse()) tx.insertLayer(layer, at)
      }
      tx.setActiveLayer(copies[copies.length - 1].made[copies[copies.length - 1].made.length - 1].id)
    },
  }
}

export function createMoveTool(): AdvancedToolController {
  let ctx: ToolContext | null = null
  let drag: LayerDrag | FloatDrag | GuideDrag | null = null
  let floating: { pixels: FloatingPixels; offset: Point } | null = null
  let transform: FreeTransformController | null = null
  /** The layer a click would pick (outlined), while it is not the active one. */
  let hover: { layer: Layer; bounds: IntRect } | null = null
  /** A press waiting for the open transform to be applied. */
  let held: ToolPointerEvent | null = null
  /** A press on a layer that stays put: only dragging it says why. */
  let refused: { message: string; screen: Point } | null = null

  /**
   * The layer Auto-Select picks at a point. Dragging inside the frame of the active layer keeps it when only
   * the Background or another fixed layer shows through there (between letters, in a hole).
   */
  const pickAt = (state: DocumentState, point: Point): Layer | null => {
    const hit = topmostLayerAt(state, point)
    const active = activeLayerOf(state)
    // What belongs to the chosen group or layers is dragged with them, not picked out of them.
    if (active && hit && movingNow(state).ids.includes(hit.id)) return active
    if (!active || !shownInGroups(state.layers, active) || (hit && !backdrop(state, hit))) return hit
    const bounds = fixedLayer(state, active) ? null : movingBounds(state)
    const inside = bounds && point.x >= bounds.x && point.y >= bounds.y && point.x < bounds.x + bounds.width && point.y < bounds.y + bounds.height
    return inside ? active : hit
  }

  /** The layers a drag takes along now. */
  const movingNow = (state: DocumentState) => movingLayers(state, ctx?.editor.getState().chosenLayers ?? [])

  /** Bounds of everything a drag takes along. */
  const movingBounds = (state: DocumentState): IntRect | null => movingNow(state).tops.reduce<IntRect | null>((all, top) => union(all, treeBounds(state.layers, top, true)), null)

  const setHover = (event: ToolPointerEvent | null) => {
    if (!ctx) return
    const state = ctx.store.getState()
    const hit = event && optionsOf(ctx).move.autoSelect !== event.ctrl ? pickAt(state, event.doc) : null
    const layer = hit && hit.id !== state.activeLayerId && !backdrop(state, hit) ? hit : null
    if (layer === (hover?.layer ?? null)) return
    const bounds = layer ? layerPixelBounds(layer) : null
    hover = layer && bounds ? { layer, bounds } : null
    ctx.view.requestOverlay()
  }

  /** The ruler guide under the pointer. */
  const guideAt = (point: Point): GuideDrag | null => {
    if (!ctx) return null
    const { guides } = ctx.store.getState()
    const reach = screenToDocDistance(ctx, 4)
    for (const axis of ['xs', 'ys'] as const) {
      const value = axis === 'xs' ? point.x : point.y
      const from = guides[axis].find((line) => Math.abs(line - value) <= reach)
      if (from !== undefined) return { kind: 'guide', start: { x: point.x, y: point.y }, axis, from, at: from }
    }
    return null
  }

  /** Puts a dragged guide down; outside the canvas it is removed. */
  const dropGuide = (d: GuideDrag) => {
    if (!ctx || d.at === d.from) return
    ctx.store.transact(d.at < 0 || d.at > ctx.store.getState()[d.axis === 'xs' ? 'width' : 'height'] ? 'Remove Guide' : 'Move Guide', 'move', (tx) => {
      const { guides } = tx.state
      tx.setGuides({ ...guides, [d.axis]: [...guides[d.axis].filter((line) => line !== d.from), d.at] })
    })
  }

  const clearPreview = () => {
    if (!ctx) return
    ctx.compositor.setPreview(null)
    setInteractive(ctx, false)
  }

  const controlsFrame = () => {
    if (!ctx || !optionsOf(ctx).move.showTransformControls) return null
    const state = ctx.store.getState()
    const layer = activeLayerOf(state)
    if (!layer || layer.kind === 'adjustment' || !shownInGroups(state.layers, layer) || movingNow(state).tops.length > 1) return null
    if (fixedLayer(state, layer) && !(state.selection && layer.kind === 'raster')) return null
    const bounds = state.selection && layer.kind === 'raster' ? state.selection.bounds : treeBounds(state.layers, layer, true)
    return bounds ? createTransformFrame(bounds) : null
  }

  /** Writes the floating pixels at `offset` (one history step, or merged into a burst of nudges). */
  const mergeFloating = (offset: Point, label: string, coalesceKey?: string): boolean => {
    if (!ctx || !floating) return false
    const context = ctx
    const f = floating.pixels
    const state = context.store.getState()
    if (!floatingIsCurrent(f, state)) {
      floating = null
      return false
    }
    const placed = placedAt(f, offset.x, offset.y)
    const result = composeFloating(f, placed)
    const selection = translateSelection(f.selection, offset.x, offset.y, nextSelectionVersion(state))
    context.store.transact(label, 'move', (tx) => {
      if (result) tx.editPixels(f.layerId, 'pixels').writePixels(result.rect.x - f.origin.x, result.rect.y - f.origin.y, result.pixels)
      tx.setSelection(selection)
    }, coalesceKey ? { coalesceKey } : undefined)
    floatingMerged(f, placed.rect, context.store.getState().selection)
    floating.offset = offset
    return true
  }

  /** The floating session for the active layer's selection (lifting it when needed), or null after a message. */
  const ensureFloating = (layer: Layer, copy: boolean): boolean => {
    if (!ctx) return false
    const state = ctx.store.getState()
    if (layer.kind !== 'raster' || !state.selection) return false
    if (floating && (copy || floating.pixels.layerId !== layer.id || !floatingIsCurrent(floating.pixels, state))) floating = null
    if (floating) return true
    const lifted = liftFloating(state, layer, state.selection, { cut: !copy, fill: layer.isBackground ? ctx.editor.getState().background : null })
    if (!lifted) {
      ctx.host.notify('The selected area is empty.', 'error')
      return false
    }
    floating = { pixels: lifted, offset: { x: 0, y: 0 } }
    return true
  }

  const updateLayerPreview = (d: LayerDrag) => {
    if (ctx && d.ids.length > 1) {
      // Copies stay an outline until they are dropped.
      ctx.compositor.setPreview(d.duplicate ? null : { kind: 'shift', layerId: d.layerId, ids: d.ids, dx: d.dx, dy: d.dy })
      return
    }
    if (!ctx || !d.source || !d.bounds || d.maskOnly) {
      ctx?.view.requestOverlay()
      return
    }
    const state = ctx.store.getState()
    const level = ctx.compositor.level
    const visible = visibleLevelRect(ctx, state, level)
    let area = union(toLevelRect(d.bounds, level), toLevelRect(translateRect(d.bounds, d.dx, d.dy), level))
    if (area && visible) area = intersect(area, visible)
    if (!area || !visible) {
      ctx.compositor.setPreview({ kind: 'layer-props', layerId: d.layerId, visible: d.duplicate })
      return
    }
    ctx.compositor.setPreview(movedLayerPreview(d.layerId, d.source, d.dx, d.dy, level, area, d.duplicate))
  }

  const updateFloatPreview = (d: FloatDrag) => {
    if (!ctx || !floating) return
    const f = floating.pixels
    const total = { x: d.base.x + d.dx, y: d.base.y + d.dy }
    const placed = { rect: translateRect(f.rect, total.x, total.y), pixels: f.lifted, key: f.lifted }
    ctx.compositor.setPreview(d.previewer.preview(ctx, ctx.store.getState(), ctx.compositor.level, placed))
  }

  const commitLayerMove = (d: LayerDrag) => {
    if (!ctx || (!d.dx && !d.dy)) return
    const context = ctx
    const state = context.store.getState()
    const layer = findLayer(state, d.layerId)
    if (!layer) return
    if (d.duplicate) {
      const made = copyLayers(context, d.tops)
      if (!made) return
      context.store.transact('Move', 'move', (tx) => {
        made.insert(tx)
        shiftLayers(tx, made.ids, d.dx, d.dy)
      })
      context.editor.update({ chosenLayers: made.tops })
      return
    }
    if (d.maskOnly && layer.mask) {
      const mask = layer.mask
      context.store.transact('Move', 'move', (tx) => tx.setMask(layer.id, { ...mask, offsetX: mask.offsetX + d.dx, offsetY: mask.offsetY + d.dy }))
      return
    }
    context.store.transact('Move', 'move', (tx) => shiftLayers(tx, d.ids, d.dx, d.dy))
  }

  /** Another layer a click here would pick. It goes before turning the active one. */
  const otherLayerAt = (point: Point, ctrl: boolean): Layer | null => {
    if (!ctx || optionsOf(ctx).move.autoSelect === ctrl) return null
    const state = ctx.store.getState()
    const hit = pickAt(state, point)
    return hit && hit.id !== state.activeLayerId && !backdrop(state, hit) ? hit : null
  }

  const startTransform = (event: ToolPointerEvent): boolean => {
    if (!ctx) return false
    const frame = controlsFrame()
    if (!frame) return false
    const hit = directHit(ctx, frame, event.doc)
    if (hit.kind !== 'handle' && (hit.kind !== 'rotate' || otherLayerAt(event.doc, event.ctrl))) return false
    hover = null
    const controller = createFreeTransform({
      direct: true,
      onEnd: () => {
        if (transform === controller) transform = null
        ctx?.setCursor('move')
        ctx?.view.requestOverlay()
      },
    })
    controller.activate(ctx)
    if (!controller.hasSession()) return true
    transform = controller
    controller.pointerDown(event)
    return true
  }

  const cancelDrag = () => {
    drag = null
    clearPreview()
    ctx?.view.requestOverlay()
  }

  const controller: AdvancedToolController = {
    id: 'move',
    activate(context: ToolContext): void {
      if (!isToolContext(context)) return
      ctx = context
      drag = null
      floating = null
      hover = null
      refused = null
      context.setCursor('move')
      context.setHint('Click a layer and drag it; pull a handle to resize, just outside a corner to turn. Alt-drag copies, Ctrl stops snapping, arrows nudge.')
    },
    deactivate(): void {
      if (drag) cancelDrag()
      transform?.deactivate()
      transform = null
      floating = null
      ctx?.view.requestOverlay()
      ctx?.setHint(null)
      ctx = null
    },
    pointerDown(event: ToolPointerEvent): void {
      if (!ctx) return
      refused = null
      if (transform) {
        const session = transform
        // Pressing away from the frame applies the change; the press then counts for what is there, and
        // keeps dragging it when the button is still down.
        const at = event.button === 0 ? session.hitAt(event.doc) : 'inside'
        if (at === 'outside' || (at === 'rotate' && otherLayerAt(event.doc, event.ctrl))) {
          const context = ctx
          held = event
          session.commitSession()
          void (session.whenIdle?.() ?? Promise.resolve()).then(() => {
            if (ctx !== context || transform) return
            if (held === event) {
              held = null
              controller.pointerDown(event)
              return
            }
            if (optionsOf(context).move.autoSelect === event.ctrl) return
            const state = context.store.getState()
            const hit = pickAt(state, event.doc)
            if (hit && hit.id !== state.activeLayerId) context.store.transact('Select Layer', 'layer', (tx) => tx.setActiveLayer(hit.id))
          })
          return
        }
        session.pointerDown(event)
        return
      }
      if (event.button !== 0) return
      hover = null
      try {
        if (startTransform(event)) return
        const guide = guideAt(event.doc)
        if (guide) {
          drag = guide
          return
        }
        const context = ctx
        let state = context.store.getState()
        if (optionsOf(context).move.autoSelect !== event.ctrl) {
          const hit = pickAt(state, event.doc)
          if (hit && hit.id !== state.activeLayerId) {
            context.store.transact('Select Layer', 'layer', (tx) => tx.setActiveLayer(hit.id))
            state = context.store.getState()
          }
        }
        const layer = activeLayerOf(state)
        if (!layer) {
          context.host.notify('Select a layer to move.', 'error')
          return
        }
        const { tops, ids } = movingNow(state)
        if (!shownInGroups(state.layers, layer)) {
          context.host.notify(`"${layer.name}" is hidden. Show it before moving it.`, 'error')
          return
        }
        if (state.selection && layer.kind === 'raster' && tops.length === 1) {
          if (state.editTarget === 'mask') {
            context.host.notify('Moving selected pixels of a layer mask is not supported. Select the layer thumbnail to move its pixels.', 'error')
            return
          }
          const blocker = pixelEditBlocker(layer, 'pixels', state)
          if (blocker) {
            context.host.notify(blocker, 'error')
            return
          }
          if (!ensureFloating(layer, event.alt) || !floating) return
          drag = { kind: 'floating', start: { x: event.doc.x, y: event.doc.y }, dx: 0, dy: 0, base: floating.offset, previewer: createFloatingPreviewer(floating.pixels) }
          setInteractive(context, true)
          return
        }
        floating = null
        const maskOnly = tops.length === 1 && state.editTarget === 'mask' && Boolean(layer.mask) && !layer.mask?.linked && layer.kind !== 'adjustment'
        const fixed = tops.find((top) => fixedLayer(state, top))
        if (!maskOnly && !event.alt && fixed) {
          refused = { message: lockedMessage(state, fixed), screen: { x: event.screen.x, y: event.screen.y } }
          return
        }
        if (layer.kind === 'adjustment' && !layer.mask && !event.alt) return
        drag = {
          kind: 'layer',
          layerId: layer.id,
          ids,
          tops: tops.map((top) => top.id),
          start: { x: event.doc.x, y: event.doc.y },
          dx: 0,
          dy: 0,
          duplicate: event.alt,
          maskOnly,
          source: pixelSourceOf(layer),
          bounds: movingBounds(state),
          lines: maskOnly ? { xs: [], ys: [] } : snapTargets(context, event.alt ? [] : ids),
          guides: null,
        }
        setInteractive(context, true)
      } catch (error) {
        cancelDrag()
        reportError(ctx, error, 'The layer could not be moved.')
      }
    },
    pointerMove(event: ToolPointerEvent): void {
      if (!ctx) return
      if (transform) {
        transform.pointerMove(event)
        return
      }
      if (!drag) {
        if (refused && event.buttons !== 0 && Math.hypot(event.screen.x - refused.screen.x, event.screen.y - refused.screen.y) > 4) {
          ctx.host.notify(refused.message, 'error')
          refused = null
        }
        const frame = controlsFrame()
        const at = frame ? directHit(ctx, frame, event.doc) : null
        const hit = at?.kind === 'rotate' && otherLayerAt(event.doc, event.ctrl) ? null : at
        if (frame && hit?.kind === 'handle') ctx.setCursor(handleCursor(transformHandlePoint(frame, hit.handle), { x: frame.source.x + frame.source.width / 2, y: frame.source.y + frame.source.height / 2 }))
        else {
          const guide = hit?.kind === 'rotate' ? null : guideAt(event.doc)
          ctx.setCursor(hit?.kind === 'rotate' ? ROTATE_CURSOR : guide ? (guide.axis === 'xs' ? 'ew-resize' : 'ns-resize') : 'move')
        }
        setHover(event.buttons === 0 && hit?.kind !== 'handle' && hit?.kind !== 'rotate' ? event : null)
        return
      }
      if (event.buttons === 0) {
        cancelDrag()
        return
      }
      if (drag.kind === 'guide') {
        drag.at = Math.round(drag.axis === 'xs' ? event.doc.x : event.doc.y)
        ctx.view.requestOverlay()
        return
      }
      let delta = { x: event.doc.x - drag.start.x, y: event.doc.y - drag.start.y }
      if (event.shift) delta = snapToAngle({ x: 0, y: 0 }, delta, 45)
      let guides: SnapLines | null = null
      if (drag.kind === 'layer' && drag.bounds && !event.ctrl) {
        const free = { x: !event.shift || Math.abs(delta.y) < 1e-6, y: !event.shift || Math.abs(delta.x) < 1e-6 }
        const box = { x: drag.bounds.x + delta.x, y: drag.bounds.y + delta.y, width: drag.bounds.width, height: drag.bounds.height }
        const snapped = snapBox(box, { xs: free.x ? drag.lines.xs : [], ys: free.y ? drag.lines.ys : [] }, screenToDocDistance(ctx, SNAP_PX))
        delta = { x: delta.x + snapped.dx, y: delta.y + snapped.dy }
        guides = snapped.guides
      }
      const dx = Math.round(delta.x)
      const dy = Math.round(delta.y)
      if (drag.kind === 'layer') {
        drag.guides = guides
        ctx.view.requestOverlay()
      }
      if (dx === drag.dx && dy === drag.dy) return
      drag.dx = dx
      drag.dy = dy
      try {
        if (drag.kind === 'layer') updateLayerPreview(drag)
        else updateFloatPreview(drag)
      } catch (error) {
        reportError(ctx, error, 'The move could not be previewed.')
      }
    },
    pointerUp(event: ToolPointerEvent): void {
      if (!ctx) return
      held = null
      if (transform) {
        const session = transform
        session.pointerUp(event)
        // A press that changed nothing leaves nothing open.
        if (!session.changed()) session.cancelSession()
        return
      }
      refused = null
      const current = drag
      if (!current) return
      drag = null
      clearPreview()
      const context = ctx
      try {
        if (current.kind === 'guide') dropGuide(current)
        else if (current.kind === 'layer') commitLayerMove(current)
        else if (current.dx || current.dy) mergeFloating({ x: current.base.x + current.dx, y: current.base.y + current.dy }, 'Move')
      } catch (error) {
        reportError(context, error, 'The move could not be applied.')
      }
      context.view.requestOverlay()
    },
    pointerCancel(): void {
      held = null
      if (transform) {
        transform.pointerCancel()
        return
      }
      cancelDrag()
    },
    keyDown(event: KeyboardEvent): boolean {
      if (!ctx) return false
      if (transform) return transform.keyDown(event)
      if (event.key === 'Escape' && drag) {
        cancelDrag()
        return true
      }
      const delta = nudgeDelta(event.key, event.shiftKey)
      if (!delta || event.ctrlKey || event.altKey || event.metaKey || drag) return false
      const context = ctx
      try {
        const state = context.store.getState()
        const layer = activeLayerOf(state)
        if (!layer) return false
        const { tops, ids } = movingNow(state)
        if (state.selection && layer.kind === 'raster' && tops.length === 1) {
          const blocker = state.editTarget === 'mask' ? 'Nudging selected pixels of a layer mask is not supported.' : pixelEditBlocker(layer, 'pixels', state)
          if (blocker) {
            context.host.notify(blocker, 'error')
            return true
          }
          if (!ensureFloating(layer, false) || !floating) return true
          mergeFloating({ x: floating.offset.x + delta.x, y: floating.offset.y + delta.y }, 'Nudge', 'nudge-move')
          return true
        }
        floating = null
        const fixed = tops.find((top) => fixedLayer(state, top))
        if (fixed) {
          context.host.notify(lockedMessage(state, fixed), 'error')
          return true
        }
        context.store.transact('Nudge', 'move', (tx) => shiftLayers(tx, ids, delta.x, delta.y), { coalesceKey: 'nudge-move' })
      } catch (error) {
        reportError(context, error, 'The layer could not be moved.')
      }
      return true
    },
    keyUp(event: KeyboardEvent): boolean {
      return transform ? transform.keyUp(event) : false
    },
    drawOverlay(context: CanvasRenderingContext2D, view: ViewTransform): void {
      if (transform) {
        transform.drawOverlay(context, view)
        return
      }
      if (drag?.kind === 'guide') {
        drawSnapGuides(context, view, ctx ? ctx.store.getState() : { width: 0, height: 0 }, drag.axis === 'xs' ? { xs: [drag.at], ys: [] } : { xs: [], ys: [drag.at] })
        return
      }
      if (drag) {
        if (drag.kind !== 'layer' || !drag.bounds || !ctx || !(drag.dx || drag.dy)) return
        drawSnapGuides(context, view, ctx.store.getState(), drag.guides)
        strokeFramePath(context, outlineOf(view, translateRect(drag.bounds, drag.dx, drag.dy)), true)
        return
      }
      if (hover && ctx) {
        const live = ctx.store.getState()
        // Drawn only while it still is what a click would pick (the document may have changed since).
        if (live.layers.includes(hover.layer) && live.activeLayerId !== hover.layer.id) strokeFramePath(context, outlineOf(view, hover.bounds), true)
      }
      const frame = controlsFrame()
      if (frame) drawFrame(context, view, frame, false)
      else if (ctx && optionsOf(ctx).move.showTransformControls && movingNow(ctx.store.getState()).tops.length > 1) {
        const bounds = movingBounds(ctx.store.getState())
        if (bounds) strokeFramePath(context, outlineOf(view, bounds), true)
      }
    },
    hasSession: () => Boolean(transform && transform.hasSession()),
    commitSession(): void {
      transform?.commitSession()
    },
    cancelSession(): void {
      if (transform) transform.cancelSession()
      else if (drag) cancelDrag()
    },
    isBusy: () => Boolean(transform && transform.isBusy?.()),
    whenIdle: () => (transform && transform.whenIdle ? transform.whenIdle() : Promise.resolve()),
  }
  return controller
}
