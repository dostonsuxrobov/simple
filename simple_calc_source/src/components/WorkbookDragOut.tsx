import { useCallback, useEffect, useRef, useState } from 'react'
import type { PointerEvent as ReactPointerEvent, ReactNode } from 'react'

/**
 * Dragging the workbook's name out of the window gives the workbook as a PDF file. The PDF is
 * made as soon as the drag starts; when the pointer leaves the window, the system's own drag
 * takes over with it. The window keeps working while a large workbook is still being made.
 */
export interface WorkbookDragOutOptions {
  /** Makes the PDF, or answers the one made before when nothing changed since. */
  prepare: () => Promise<string>
  start: (token: string) => Promise<void>
  onProblem: (error: unknown) => void
  onNotice: (message: string) => void
}

interface Drag {
  pointerId: number
  startX: number
  startY: number
  x: number
  y: number
  /** 'canceled': Escape was pressed; the pointer stays captured until the button is up, or the cells under it would be selected. */
  phase: 'press' | 'drag' | 'leaving' | 'canceled'
  file: Promise<string> | null
}

const DRAG_DISTANCE = 5

export function useWorkbookDragOut(options: WorkbookDragOutOptions): {
  press: (event: ReactPointerEvent<HTMLElement>) => void
  /** True while the system drags the PDF: a drop back on this window is not a file to open. */
  isOutside: () => boolean
  ghost: ReactNode
} {
  const live = useRef(options)
  live.current = options
  const drag = useRef<Drag | null>(null)
  const outside = useRef(false)
  const ghostRef = useRef<HTMLDivElement>(null)
  const [ghost, setGhost] = useState<'inside' | 'making' | null>(null)

  const placeGhost = useCallback(() => {
    const current = drag.current
    if (!current || !ghostRef.current) return
    // Kept in the window, so it can still be read after the pointer has left.
    const { offsetWidth, offsetHeight } = ghostRef.current
    const x = Math.max(4, Math.min(window.innerWidth - offsetWidth - 4, current.x + 14))
    const y = Math.max(4, Math.min(window.innerHeight - offsetHeight - 4, current.y + 12))
    ghostRef.current.style.transform = `translate(${x}px, ${y}px)`
  }, [])
  useEffect(placeGhost, [ghost, placeGhost])

  const end = useCallback(() => {
    const current = drag.current
    drag.current = null
    if (current && document.documentElement.hasPointerCapture(current.pointerId)) document.documentElement.releasePointerCapture(current.pointerId)
    delete document.body.dataset.draggingWorkbook
    setGhost(null)
  }, [])

  /** The pointer is out of the window: hand the file to the system. */
  const takeOut = useCallback(async (current: Drag) => {
    if (current.phase !== 'drag' || !current.file) return
    current.phase = 'leaving'
    setGhost('making')
    try {
      const token = await current.file
      if (drag.current !== current || current.phase !== 'leaving') return
      end()
      outside.current = true
      try {
        await live.current.start(token)
      } finally {
        // The drop can arrive a moment after the drag is over.
        window.setTimeout(() => { outside.current = false }, 500)
      }
    } catch (error) {
      if (drag.current === current) end()
      live.current.onProblem(error)
    }
  }, [end])

  useEffect(() => {
    const isOut = (x: number, y: number) => x <= 0 || y <= 0 || x >= window.innerWidth - 1 || y >= window.innerHeight - 1

    const move = (event: PointerEvent) => {
      const current = drag.current
      if (!current || event.pointerId !== current.pointerId) return
      current.x = event.clientX
      current.y = event.clientY
      if (current.phase === 'press') {
        if (Math.hypot(current.x - current.startX, current.y - current.startY) < DRAG_DISTANCE) return
        current.phase = 'drag'
        try { document.documentElement.setPointerCapture(current.pointerId) } catch { /* the button is already up */ }
        document.body.dataset.draggingWorkbook = 'true'
        setGhost('inside')
        // After the next frame, so the label shows before a large workbook is collected.
        current.file = new Promise((resolve, reject) => {
          window.requestAnimationFrame(() => window.setTimeout(() => live.current.prepare().then(resolve, reject)))
        })
        // Reported when the pointer leaves the window.
        current.file.catch(() => {})
      }
      event.preventDefault()
      event.stopPropagation()
      if (current.phase === 'canceled') return
      placeGhost()
      if (isOut(current.x, current.y)) { void takeOut(current); return }
      if (current.phase === 'leaving') {
        // Back before the file was ready.
        current.phase = 'drag'
        setGhost('inside')
      }
    }
    const up = (event: PointerEvent) => {
      const current = drag.current
      if (!current || event.pointerId !== current.pointerId) return
      const { phase, file } = current
      end()
      if (phase !== 'leaving') return
      live.current.onNotice('The PDF is still being made. A message appears when it is ready.')
      file?.then(() => live.current.onNotice('The PDF is ready now. Drag the name out of the window again.'), (error) => live.current.onProblem(error))
    }
    const cancel = (event: PointerEvent) => { if (drag.current?.pointerId === event.pointerId) end() }
    const key = (event: KeyboardEvent) => {
      if (event.key !== 'Escape' || !drag.current || drag.current.phase === 'press' || drag.current.phase === 'canceled') return
      event.preventDefault()
      event.stopPropagation()
      drag.current.phase = 'canceled'
      delete document.body.dataset.draggingWorkbook
      setGhost(null)
    }
    // Switching to another program with the button down.
    const blur = () => { if (drag.current) void takeOut(drag.current) }

    window.addEventListener('pointermove', move, true)
    window.addEventListener('pointerup', up, true)
    window.addEventListener('pointercancel', cancel, true)
    window.addEventListener('keydown', key, true)
    window.addEventListener('blur', blur)
    return () => {
      window.removeEventListener('pointermove', move, true)
      window.removeEventListener('pointerup', up, true)
      window.removeEventListener('pointercancel', cancel, true)
      window.removeEventListener('keydown', key, true)
      window.removeEventListener('blur', blur)
      end()
    }
  }, [end, placeGhost, takeOut])

  const press = useCallback((event: ReactPointerEvent<HTMLElement>) => {
    if (event.button !== 0 || !event.isPrimary || event.pointerType === 'touch' || drag.current) return
    drag.current = { pointerId: event.pointerId, startX: event.clientX, startY: event.clientY, x: event.clientX, y: event.clientY, phase: 'press', file: null }
  }, [])

  return {
    press,
    isOutside: () => outside.current,
    ghost: ghost && <div ref={ghostRef} className="workbook-drag-ghost" aria-hidden="true">{ghost === 'making' ? 'Making a PDF… keep holding' : 'Drop outside to save as PDF'}</div>,
  }
}
