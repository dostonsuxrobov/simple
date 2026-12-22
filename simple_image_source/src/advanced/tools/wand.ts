// src/advanced/tools/wand.ts (WP5)
// Magic Wand (W): click selects pixels similar to the clicked one (tolerance, contiguous, anti-alias;
// sample the current layer or all layers). Selection modifiers as for the marquees. The flood fill runs in
// the imaging worker. Select by Color is the same without "contiguous": the colour everywhere in the picture.
// One history step; never marks the document modified.
import type { ToolContext, ToolPointerEvent } from '../types.ts'
import { nudgeDelta, selectionOpFromModifiers } from '../toolGeometry.ts'
import type { AdvancedToolController } from './shared.ts'
import {
  commitSelectionShape,
  createJobTracker,
  isToolContext,
  optionsOf,
  reportError,
  sampleDocumentPixels,
} from './shared.ts'
import { moveSelectionOutline } from './marquee.ts'

export function createWandTool(kind: 'magic-wand' | 'select-color' = 'magic-wand'): AdvancedToolController {
  const everywhere = kind === 'select-color'
  let ctx: ToolContext | null = null
  const jobs = createJobTracker(() => ctx?.setCursor(jobs.busy ? 'progress' : 'crosshair'))

  return {
    id: kind,
    activate(context: ToolContext): void {
      if (!isToolContext(context)) return
      ctx = context
      context.setCursor('crosshair')
      context.setHint(everywhere
        ? 'Click a colour to select it everywhere in the picture. Shift adds, Alt subtracts. Tolerance is in the options bar.'
        : 'Click to select similar colours. Shift adds, Alt subtracts. Tolerance is in the options bar.')
    },
    deactivate(): void {
      ctx?.setHint(null)
      ctx = null
    },
    pointerDown(event: ToolPointerEvent): void {
      if (!ctx || event.button !== 0 || jobs.busy) return
      const context = ctx
      const state = context.store.getState()
      const x = Math.floor(event.doc.x)
      const y = Math.floor(event.doc.y)
      if (x < 0 || y < 0 || x >= state.width || y >= state.height) return
      const options = optionsOf(context).wand
      const { op } = selectionOpFromModifiers(event.shift, event.alt, Boolean(state.selection), options.op)
      jobs.run(async () => {
        const src = await sampleDocumentPixels(context, state, options.sample)
        const mask = await context.imaging.run('flood', {
          src,
          seed: { x, y },
          options: { tolerance: options.tolerance, contiguous: !everywhere && options.contiguous, antiAlias: options.antiAlias, compareAlpha: true },
        })
        const now = context.store.getState()
        if (now.width !== state.width || now.height !== state.height) return
        commitSelectionShape(context, everywhere ? 'Select by Color' : 'Magic Wand', kind, mask, op)
      }).catch((error) => reportError(context, error, 'The colour could not be selected.'))
    },
    pointerMove(): void {},
    pointerUp(): void {},
    pointerCancel(): void {},
    keyDown(event: KeyboardEvent): boolean {
      if (!ctx) return false
      const delta = nudgeDelta(event.key, event.shiftKey)
      if (!delta || event.ctrlKey || event.altKey || event.metaKey) return false
      try {
        return moveSelectionOutline(ctx, delta.x, delta.y, true)
      } catch (error) {
        reportError(ctx, error, 'The selection could not be moved.')
        return true
      }
    },
    keyUp: () => false,
    drawOverlay(): void {},
    hasSession: () => false,
    commitSession(): void {},
    cancelSession(): void {},
    isBusy: () => jobs.busy,
    whenIdle: () => jobs.whenIdle(),
  }
}
