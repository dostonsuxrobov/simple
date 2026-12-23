import { useCallback, useEffect, useRef } from 'react'

/** A press becomes a drag after this many pixels. */
const DRAG_DISTANCE = 5
/** A file dropped back on this window arrives a moment after the drag is over. */
const SETTLE_MS = 500

interface DragOut {
  /** Makes the file and returns its path; null when there is nothing to give. */
  prepare(): Promise<string | null>
  /** Changes with the picture: a file made for another one is not used. Empty: always make a new one. */
  version(): string
  onNotice(message: string): void
  onProblem(error: unknown): void
}

interface Session {
  readonly pointerId: number
  readonly startX: number
  readonly startY: number
  phase: 'press' | 'drag' | 'leaving'
}

/**
 * Dragging the picture out of the window. The file is made once the pointer moves; the system's own drag can only
 * start with the button down, so it starts when the pointer is out and the file is there. Returns the handler for
 * the press.
 */
export function useDragOut(options: DragOut) {
  const live = useRef(options)
  live.current = options
  const session = useRef<Session | null>(null)
  const file = useRef<{ version: string; path: Promise<string | null> } | null>(null)
  /** The system is dragging our picture: this window does not take it back. */
  const outside = useRef(false)

  const makeFile = useCallback(() => {
    const version = live.current.version()
    if (file.current && version && file.current.version === version) return file.current.path
    const made = { version, path: live.current.prepare() }
    file.current = made
    // Making it can finish a pending edit, and the file holds that edit. Problems are told when the pointer leaves.
    made.path.then(() => { made.version = live.current.version() }, () => { if (file.current === made) file.current = null })
    return made.path
  }, [])

  const end = useCallback(() => {
    const current = session.current
    if (!current) return
    session.current = null
    const root = document.documentElement
    if (root.hasPointerCapture(current.pointerId)) root.releasePointerCapture(current.pointerId)
    delete document.body.dataset.draggingOut
  }, [])

  const takeOut = useCallback(async (current: Session) => {
    if (current.phase !== 'drag') return
    current.phase = 'leaving'
    try {
      const path = await makeFile()
      if (session.current !== current || current.phase !== 'leaving') return
      end()
      if (!path) return
      // The program it is dropped on may move the file away, so it is used once.
      file.current = null
      outside.current = true
      try {
        await window.simpleImage.startDrag(path)
      } finally {
        window.setTimeout(() => { outside.current = false }, SETTLE_MS)
      }
    } catch (error) {
      if (session.current === current) end()
      live.current.onProblem(error)
    }
  }, [end, makeFile])

  useEffect(() => {
    const move = (event: PointerEvent) => {
      const current = session.current
      if (!current || event.pointerId !== current.pointerId) return
      const { clientX: x, clientY: y } = event
      if (current.phase === 'press') {
        if (Math.hypot(x - current.startX, y - current.startY) < DRAG_DISTANCE) return
        current.phase = 'drag'
        try { document.documentElement.setPointerCapture(current.pointerId) } catch { /* the button is already up */ }
        document.body.dataset.draggingOut = 'true'
        void makeFile()
      }
      if (x <= 0 || y <= 0 || x >= window.innerWidth - 1 || y >= window.innerHeight - 1) void takeOut(current)
      // Back before the file was ready.
      else if (current.phase === 'leaving') current.phase = 'drag'
    }
    const up = (event: PointerEvent) => {
      const current = session.current
      if (!current || event.pointerId !== current.pointerId) return
      const early = current.phase === 'leaving'
      end()
      if (early) live.current.onNotice('The file was still being made. Drag the name out once more.')
    }
    const cancel = (event: PointerEvent) => { if (session.current?.pointerId === event.pointerId) end() }
    const key = (event: KeyboardEvent) => {
      if (event.key !== 'Escape' || !session.current) return
      event.preventDefault()
      event.stopPropagation()
      end()
    }
    // Switching to another program with the button down.
    const blur = () => { if (session.current) void takeOut(session.current) }
    const back = (event: DragEvent) => {
      if (!outside.current) return
      event.preventDefault()
      event.stopPropagation()
      if (event.dataTransfer) event.dataTransfer.dropEffect = 'none'
    }
    const listeners: Array<[string, (event: never) => void]> = [
      ['pointermove', move], ['pointerup', up], ['pointercancel', cancel], ['keydown', key], ['blur', blur],
      ['dragenter', back], ['dragover', back], ['drop', back],
    ]
    for (const [type, listener] of listeners) window.addEventListener(type, listener as unknown as EventListener, true)
    return () => {
      for (const [type, listener] of listeners) window.removeEventListener(type, listener as unknown as EventListener, true)
      end()
    }
  }, [end, makeFile, takeOut])

  return useCallback((event: React.PointerEvent) => {
    if (event.button !== 0 || !event.isPrimary || event.pointerType === 'touch' || session.current) return
    event.preventDefault()
    session.current = { pointerId: event.pointerId, startX: event.clientX, startY: event.clientY, phase: 'press' }
  }, [])
}
