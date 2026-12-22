// src/advanced/Rulers.tsx
// Rulers along the top and left edge of the canvas (View > Rulers, Ctrl+R). They follow the view, mark the
// pointer, and give guides: drag out of a ruler to put one down (Shift snaps it to the ruler's marks). A guide
// is moved with the Move tool and removed by dragging it off the picture; each of these is one undo step.
// Drawn only when the view, the size or the document changes; nothing runs while idle.
import { useEffect, useRef, useState } from 'react'
import type { PointerEvent as ReactPointerEvent } from 'react'
import type { DocumentStore } from './types.ts'
import type { ViewModel } from './CanvasView.tsx'

export const RULER_SIZE = 18

/** Distance between numbered marks in document pixels: 1, 2 or 5 times a power of ten, at least `minPx` apart. */
export function rulerStep(zoom: number, minPx = 56): number {
  const least = minPx / Math.max(zoom, 1e-6)
  const power = 10 ** Math.floor(Math.log10(least))
  for (const factor of [1, 2, 5, 10]) if (factor * power >= least) return Math.max(1, factor * power)
  return Math.max(1, 10 * power)
}

function drawRuler(canvas: HTMLCanvasElement, vertical: boolean, view: ViewModel): void {
  const { width, height, dpr } = view.getViewportSize()
  const length = vertical ? height : width
  const w = Math.max(1, Math.round((vertical ? RULER_SIZE : length) * dpr))
  const h = Math.max(1, Math.round((vertical ? length : RULER_SIZE) * dpr))
  if (canvas.width !== w || canvas.height !== h) {
    canvas.width = w
    canvas.height = h
  }
  const context = canvas.getContext('2d')
  if (!context) return
  const style = getComputedStyle(canvas)
  const transform = view.getView()
  const offset = vertical ? transform.offsetY : transform.offsetX
  const step = rulerStep(transform.zoom)
  // Marks between the numbers: tenths, or whole pixels when the numbers are closer than ten apart.
  const minor = step / Math.min(10, step)
  context.setTransform(dpr, 0, 0, dpr, 0, 0)
  context.clearRect(0, 0, w, h)
  context.strokeStyle = style.color
  context.fillStyle = style.color
  context.font = `10px ${style.fontFamily}`
  context.lineWidth = 1
  context.beginPath()
  const first = Math.floor(-offset / transform.zoom / step) * step
  const last = (length - offset) / transform.zoom
  for (let mark = first; mark <= last; mark += step) {
    for (let i = 0; i * minor < step; i += 1) {
      const at = Math.round((mark + i * minor) * transform.zoom + offset) + 0.5
      const size = i === 0 ? RULER_SIZE : i * minor * 2 === step ? 7 : 4
      if (vertical) {
        context.moveTo(RULER_SIZE - size, at)
        context.lineTo(RULER_SIZE, at)
      } else {
        context.moveTo(at, RULER_SIZE - size)
        context.lineTo(at, RULER_SIZE)
      }
    }
    const at = mark * transform.zoom + offset
    context.save()
    if (vertical) {
      context.translate(9, at + 3)
      context.rotate(-Math.PI / 2)
      context.textAlign = 'right'
    } else {
      context.translate(at + 3, 9)
    }
    context.fillText(String(mark), 0, 0)
    context.restore()
  }
  context.stroke()
}

export function Rulers({ store, view, disabled }: { readonly store: DocumentStore; readonly view: ViewModel; readonly disabled: boolean }) {
  const topRef = useRef<HTMLCanvasElement>(null)
  const leftRef = useRef<HTMLCanvasElement>(null)
  const rootRef = useRef<HTMLDivElement>(null)
  const markXRef = useRef<HTMLDivElement>(null)
  const markYRef = useRef<HTMLDivElement>(null)
  /** The guide being pulled out: its axis and place, in document and in screen pixels. */
  const [pulling, setPulling] = useState<{ readonly axis: 'xs' | 'ys'; readonly at: number; readonly screen: number } | null>(null)

  useEffect(() => {
    let frame = 0
    const draw = () => {
      frame = 0
      if (topRef.current) drawRuler(topRef.current, false, view)
      if (leftRef.current) drawRuler(leftRef.current, true, view)
    }
    const schedule = () => { if (!frame) frame = requestAnimationFrame(draw) }
    draw()
    const unsubscribe = view.subscribe(schedule)
    const area = rootRef.current?.parentElement
    const follow = (event: PointerEvent) => {
      const box = area?.getBoundingClientRect()
      if (!box) return
      if (markXRef.current) markXRef.current.style.transform = `translateX(${Math.round(event.clientX - box.left)}px)`
      if (markYRef.current) markYRef.current.style.transform = `translateY(${Math.round(event.clientY - box.top)}px)`
    }
    area?.addEventListener('pointermove', follow, { passive: true })
    return () => {
      unsubscribe()
      if (frame) cancelAnimationFrame(frame)
      area?.removeEventListener('pointermove', follow)
    }
  }, [view])

  const place = (event: ReactPointerEvent, axis: 'xs' | 'ys') => {
    const box = rootRef.current?.parentElement?.getBoundingClientRect()
    if (!box) return null
    const point = view.screenToDoc({ x: event.clientX - box.left, y: event.clientY - box.top })
    const step = event.shiftKey ? rulerStep(view.getView().zoom) / 10 : 1
    const at = Math.round((axis === 'xs' ? point.x : point.y) / Math.max(1, step)) * Math.max(1, step)
    const shown = view.docToScreen({ x: at, y: at })
    return { axis, at, screen: axis === 'xs' ? shown.x : shown.y }
  }

  const ruler = (axis: 'xs' | 'ys') => ({
    onPointerDown: (event: ReactPointerEvent<HTMLCanvasElement>) => {
      if (disabled || event.button !== 0) return
      event.preventDefault()
      event.currentTarget.setPointerCapture(event.pointerId)
      setPulling(place(event, axis))
    },
    onPointerMove: (event: ReactPointerEvent<HTMLCanvasElement>) => {
      if (pulling) setPulling(place(event, axis))
    },
    onPointerUp: (event: ReactPointerEvent<HTMLCanvasElement>) => {
      if (!pulling) return
      const end = place(event, axis)
      setPulling(null)
      const state = store.getState()
      if (!end || end.at < 0 || end.at > (axis === 'xs' ? state.width : state.height)) return
      store.transact('New Guide', 'move', (tx) => tx.setGuides({ ...tx.state.guides, [axis]: [...tx.state.guides[axis], end.at] }))
    },
    onPointerCancel: () => setPulling(null),
  })

  return (
    <div ref={rootRef} className="ae-rulers">
      <canvas ref={topRef} className="ae-ruler is-top" title="Drag down for a horizontal guide" {...ruler('ys')} />
      <canvas ref={leftRef} className="ae-ruler is-left" title="Drag right for a vertical guide" {...ruler('xs')} />
      <div className="ae-ruler-corner" aria-hidden="true" />
      <div className="ae-ruler-marks is-top" aria-hidden="true"><div ref={markXRef} /></div>
      <div className="ae-ruler-marks is-left" aria-hidden="true"><div ref={markYRef} /></div>
      {pulling && <div className={`ae-guide-new is-${pulling.axis}`} style={pulling.axis === 'xs' ? { left: pulling.screen } : { top: pulling.screen }}><span>{pulling.at}</span></div>}
    </div>
  )
}
