import { useCallback, useEffect, useRef, useState } from 'react'
import type { ReactNode } from 'react'
import { boxAtHeight, dragScrollSpeed, gridInsertPlace, isSamePlace, pageDropEdge, placeName } from '../lib/pageTransfer'

/**
 * Every page drag of the document window, in and out.
 *
 * Pages are dragged with the pointer: the press can be anywhere on a page (thumbnail, Organize card or the page
 * itself). Inside the window the drop moves the pages. When the pointer leaves the window the system's own drag
 * takes over with the pages as a PDF file, so they can be dropped in a folder, a mail or another window. Coming
 * back in, that file is recognised and moves the pages again.
 *
 * Files from outside are taken anywhere in the window; where they land is shown while they are over it.
 */
export interface PageTransferOptions {
  /** False while something else has the window (no document, a dialog, comparing). */
  enabled: boolean
  pageCount: number
  currentPage: number
  /** The pages that are dragged when `index` is; null: the whole document. */
  pagesFor: (index: number) => number[]
  onPick: (index: number) => void
  onMove: (indices: number[], insertIndex: number) => void
  onImport: (files: File[], insertIndex: number) => void
  onPlacePicture: (file: File, pageIndex: number, at: { x: number; y: number }) => void
  /** Makes the PDF of these pages (null: the whole document) and answers its path. */
  prepare: (indices: number[] | null) => Promise<string>
  /** Making the file is quick: do it as soon as a drag starts. */
  quickToPrepare: boolean
  onProblem: (error: unknown) => void
  onNotice: (message: string) => void
}

type Surface = 'grid' | 'list' | 'view' | 'window'

interface DropPlace {
  surface: Surface
  insertIndex: number
  line: { left: number; top: number; width: number; height: number } | null
  /** A picture that goes onto the page instead of becoming one. */
  picture?: { pageIndex: number; x: number; y: number }
}

interface Session {
  pointerId: number
  index: number | null
  indices: number[] | null
  origin: Element
  startX: number
  startY: number
  x: number
  y: number
  phase: 'press' | 'drag' | 'leaving'
  /** Over text a drag selects it; the page is picked up by holding still first. */
  hold: number
  file: Promise<string> | null
}

const DRAG_DISTANCE = 5
const HOLD_MS = 550
const PICTURE_WIDTH = 64

const hasFiles = (event: DragEvent) => Boolean(event.dataTransfer && Array.from(event.dataTransfer.types).includes('Files'))

/** One picture from outside: near the middle of a page it is placed there, at the page's ends it becomes a page. */
function isOnePicture(transfer: DataTransfer) {
  const items = Array.from(transfer.items).filter((item) => item.kind === 'file')
  return items.length === 1 && items[0].type.startsWith('image/')
}

function scrollerAt(x: number, y: number) {
  return document.elementFromPoint(x, y)?.closest<HTMLElement>('.organize-grid, .thumbnails, .viewer') ?? null
}

function placeAt(x: number, y: number, pageCount: number, currentPage: number, onePicture: boolean): DropPlace {
  const element = document.elementFromPoint(x, y)
  const elsewhere: DropPlace = { surface: 'window', insertIndex: Math.min(pageCount, currentPage + 1), line: null }
  const scroller = element?.closest<HTMLElement>('.organize-grid, .thumbnails, .viewer')
  if (!scroller || !pageCount) return elsewhere
  const area = scroller.getBoundingClientRect()

  if (scroller.classList.contains('thumbnails')) {
    const rows = scroller.querySelector('.thumbnail-virtual-spacer')?.getBoundingClientRect()
    if (!rows?.height) return elsewhere
    const height = rows.height / pageCount
    const insertIndex = Math.max(0, Math.min(pageCount, Math.round((y - rows.top) / height)))
    const top = Math.max(area.top + 2, Math.min(area.bottom - 5, rows.top + insertIndex * height - 1))
    return { surface: 'list', insertIndex, line: { left: area.left + 10, top, width: area.width - 24, height: 3 } }
  }

  if (scroller.classList.contains('organize-grid')) {
    const cards = scroller.children
    const count = Math.min(pageCount, cards.length)
    if (!count) return elsewhere
    const { insertIndex, beside, edge } = gridInsertPlace(count, (index) => cards[index].getBoundingClientRect(), x, y)
    const card = cards[beside].getBoundingClientRect()
    return { surface: 'grid', insertIndex, line: { left: (edge === 'before' ? card.left : card.right) - 2, top: card.top + 12, width: 3, height: card.height - 24 } }
  }

  const slots = scroller.getElementsByClassName('continuous-page-slot')
  if (!slots.length) return elsewhere
  const index = boxAtHeight(slots.length, (at) => slots[at].getBoundingClientRect(), y)
  const slot = slots[index].getBoundingClientRect()
  const paper = slots[index].querySelector('.page-surface, .continuous-page-placeholder')?.getBoundingClientRect() ?? slot
  const share = (y - slot.top) / Math.max(1, slot.height)
  if (onePicture && share > 0.12 && share < 0.88) {
    return {
      surface: 'view',
      insertIndex: index,
      line: null,
      picture: {
        pageIndex: index,
        x: Math.max(0, Math.min(1, (x - paper.left) / paper.width)),
        y: Math.max(0, Math.min(1, (y - paper.top) / paper.height)),
      },
    }
  }
  const after = pageDropEdge(y, slot.top, slot.height) === 'after'
  const left = Math.max(area.left + 8, paper.left)
  const right = Math.min(area.right - 16, paper.right)
  const top = Math.max(area.top + 4, Math.min(area.bottom - 8, after ? slot.bottom - 12 : slot.top + 3))
  return { surface: 'view', insertIndex: index + (after ? 1 : 0), line: { left, top, width: Math.max(40, right - left), height: 4 } }
}

/** What follows the pointer: a small picture of the page and how many there are. */
function fillPicture(canvas: HTMLCanvasElement | null, index: number | null) {
  if (!canvas) return
  const at = index ?? 0
  const source = [
    `[data-organize-page="${at}"] canvas`,
    `.thumbnail-item[data-page-index="${at}"] canvas`,
    `.continuous-page-slot[data-page-index="${at}"] canvas`,
  ].map((selector) => document.querySelector<HTMLCanvasElement>(selector)).find((one) => one && one.width > 1 && one.height > 1)
  canvas.hidden = !source
  if (!source) return
  const ratio = Math.min(2, window.devicePixelRatio || 1)
  const width = PICTURE_WIDTH
  const height = Math.max(20, Math.min(110, Math.round((width * source.height) / source.width)))
  canvas.width = width * ratio
  canvas.height = height * ratio
  canvas.style.width = `${width}px`
  canvas.style.height = `${height}px`
  canvas.getContext('2d')?.drawImage(source, 0, 0, canvas.width, canvas.height)
}

export function usePageTransfer(options: PageTransferOptions): {
  /** Call from pointerdown. `index` null drags the whole document; `hold` waits for a still press first. */
  press: (index: number | null, event: React.PointerEvent<HTMLElement>, hold?: boolean) => void
  layer: ReactNode
} {
  const live = useRef(options)
  live.current = options
  const session = useRef<Session | null>(null)
  /** Pages the system is dragging as a file right now. */
  const outside = useRef<{ indices: number[] | null } | null>(null)
  const ghostRef = useRef<HTMLDivElement>(null)
  const pictureRef = useRef<HTMLCanvasElement>(null)
  const [ghost, setGhost] = useState<{ index: number | null; count: number; leaving: boolean } | null>(null)
  const [place, setPlace] = useState<{ place: DropPlace; label: string } | null>(null)
  const scroll = useRef({ frame: 0, speed: 0, target: null as HTMLElement | null, x: 0, y: 0, until: 0 })
  const refresh = useRef<(x: number, y: number) => void>(() => {})

  const showPlace = useCallback((next: DropPlace | null, label = '') => {
    setPlace((current) => (next && current && JSON.stringify(current) === JSON.stringify({ place: next, label }) ? current : next ? { place: next, label } : null))
  }, [])

  const stopScroll = useCallback(() => {
    cancelAnimationFrame(scroll.current.frame)
    scroll.current.frame = 0
    scroll.current.speed = 0
  }, [])

  const autoScroll = useCallback((x: number, y: number) => {
    const state = scroll.current
    const target = scrollerAt(x, y)
    const area = target?.getBoundingClientRect()
    state.target = target
    state.speed = target && area ? dragScrollSpeed(y, area.top, area.bottom) : 0
    state.x = x
    state.y = y
    // A drag from another program ends without a word when it is cancelled.
    state.until = performance.now() + 400
    if (!state.speed || state.frame) return
    const tick = () => {
      state.frame = 0
      if (!state.speed || !state.target || (!session.current && performance.now() > state.until)) return
      const before = state.target.scrollTop
      state.target.scrollTop += state.speed
      if (state.target.scrollTop !== before) refresh.current(state.x, state.y)
      state.frame = requestAnimationFrame(tick)
    }
    state.frame = requestAnimationFrame(tick)
  }, [])

  /** Shows where pages (`indices`) or files (undefined) would go. Null: nowhere, the drop changes nothing. */
  const aim = useCallback((x: number, y: number, indices: number[] | null | undefined, onePicture = false): DropPlace | null => {
    const { pageCount, currentPage } = live.current
    const next = placeAt(x, y, pageCount, currentPage, onePicture)
    if (indices === undefined) {
      showPlace(next, next.picture ? 'Drop to place the picture here' : `Drop to add ${placeName(next.insertIndex, pageCount)}`)
      return next
    }
    // Pages of this document: only among its pages, and only where they are not already.
    if (!indices || next.surface === 'window' || isSamePlace(indices, next.insertIndex)) {
      showPlace(null)
      return null
    }
    showPlace(next, `Move ${placeName(next.insertIndex, pageCount)}`)
    return next
  }, [showPlace])

  const end = useCallback(() => {
    const current = session.current
    if (!current) return
    window.clearTimeout(current.hold)
    session.current = null
    if (current.phase !== 'press') {
      const root = document.documentElement
      if (root.hasPointerCapture(current.pointerId)) root.releasePointerCapture(current.pointerId)
    }
    delete document.body.dataset.draggingPages
    stopScroll()
    setGhost(null)
    showPlace(null)
  }, [showPlace, stopScroll])

  const moveGhost = useCallback((x: number, y: number) => {
    if (ghostRef.current) ghostRef.current.style.transform = `translate(${x + 14}px, ${y + 12}px)`
  }, [])

  const makeFile = useCallback((current: Session) => {
    if (!current.file) {
      current.file = live.current.prepare(current.indices)
      // Reported when the pointer leaves the window; a move inside needs no file.
      current.file.catch(() => {})
    }
    return current.file
  }, [])

  const pickUp = useCallback((current: Session) => {
    window.clearTimeout(current.hold)
    current.hold = 0
    current.phase = 'drag'
    // Whatever else followed this press (selecting text, panning) stops.
    current.origin.dispatchEvent(new PointerEvent('pointercancel', { bubbles: true, pointerId: current.pointerId, isPrimary: true }))
    window.getSelection()?.removeAllRanges()
    try { document.documentElement.setPointerCapture(current.pointerId) } catch { /* the button is already up */ }
    document.body.dataset.draggingPages = 'true'
    if (current.index !== null) live.current.onPick(current.index)
    setGhost({ index: current.index, count: current.indices?.length ?? live.current.pageCount, leaving: false })
    if (live.current.quickToPrepare) makeFile(current)
    refresh.current(current.x, current.y)
  }, [makeFile])

  /** The pointer is out of the window: give the pages to the system as a file. */
  const takeOut = useCallback(async (current: Session) => {
    if (current.phase !== 'drag') return
    current.phase = 'leaving'
    stopScroll()
    showPlace(null)
    setGhost((shown) => shown && { ...shown, leaving: true })
    try {
      const path = await makeFile(current)
      if (session.current !== current || current.phase !== 'leaving') return
      end()
      const taken = { indices: current.indices }
      outside.current = taken
      try {
        await window.simple.startPageDrag(path)
      } finally {
        // The drop can arrive a moment after the drag is over.
        window.setTimeout(() => { if (outside.current === taken) outside.current = null }, 500)
        showPlace(null)
      }
    } catch (error) {
      if (session.current === current) end()
      live.current.onProblem(error)
    }
  }, [end, makeFile, showPlace, stopScroll])

  useEffect(() => {
    refresh.current = (x, y) => {
      const current = session.current
      if (current?.phase === 'drag') aim(x, y, current.indices)
      else if (!current) aim(x, y, outside.current ? outside.current.indices : undefined)
    }
  }, [aim])

  useEffect(() => {
    const isOut = (x: number, y: number) => x <= 0 || y <= 0 || x >= window.innerWidth - 1 || y >= window.innerHeight - 1

    const move = (event: PointerEvent) => {
      const current = session.current
      if (!current || event.pointerId !== current.pointerId) return
      current.x = event.clientX
      current.y = event.clientY
      if (current.phase === 'press') {
        if (Math.hypot(current.x - current.startX, current.y - current.startY) < DRAG_DISTANCE) return
        if (current.hold) {
          end()
          return
        }
        pickUp(current)
      }
      event.preventDefault()
      event.stopPropagation()
      moveGhost(current.x, current.y)
      if (isOut(current.x, current.y)) {
        void takeOut(current)
        return
      }
      if (current.phase === 'leaving') {
        // Back before the file was ready.
        current.phase = 'drag'
        setGhost((shown) => shown && { ...shown, leaving: false })
      }
      // A large document takes a moment: start when the pointer is heading out.
      if (!scrollerAt(current.x, current.y) || Math.min(current.x, current.y, window.innerWidth - current.x, window.innerHeight - current.y) < 40) makeFile(current)
      refresh.current(current.x, current.y)
      autoScroll(current.x, current.y)
    }

    const up = (event: PointerEvent) => {
      const current = session.current
      if (!current || event.pointerId !== current.pointerId) return
      const { phase, indices } = current
      if (phase === 'press') {
        end()
        return
      }
      event.preventDefault()
      event.stopPropagation()
      // The click that ends a drag selects nothing.
      const swallow = (click: MouseEvent) => { click.preventDefault(); click.stopPropagation() }
      window.addEventListener('click', swallow, { capture: true, once: true })
      window.setTimeout(() => window.removeEventListener('click', swallow, true), 60)
      const target = phase === 'drag' ? aim(event.clientX, event.clientY, indices) : null
      end()
      if (phase === 'leaving') live.current.onNotice('The PDF was still being made. Drag the pages out once more: it is ready now.')
      else if (target && indices) live.current.onMove(indices, target.insertIndex)
    }

    const cancel = (event: PointerEvent) => {
      if (event.isTrusted && session.current?.pointerId === event.pointerId) end()
    }

    const key = (event: KeyboardEvent) => {
      if (event.key !== 'Escape' || !session.current || session.current.phase === 'press') return
      event.preventDefault()
      event.stopPropagation()
      end()
    }

    // Switching to another program with the button down.
    const blur = () => { if (session.current?.phase === 'drag') void takeOut(session.current) }

    const over = (event: DragEvent) => {
      if (!hasFiles(event) || !live.current.pageCount) return
      event.preventDefault()
      event.stopPropagation()
      const transfer = event.dataTransfer!
      if (!live.current.enabled) {
        transfer.dropEffect = 'none'
        return
      }
      transfer.dropEffect = 'copy'
      if (outside.current) aim(event.clientX, event.clientY, outside.current.indices)
      else aim(event.clientX, event.clientY, undefined, isOnePicture(transfer))
      autoScroll(event.clientX, event.clientY)
    }

    const leave = (event: DragEvent) => {
      if (!hasFiles(event) || event.relatedTarget) return
      stopScroll()
      showPlace(null)
    }

    const drop = (event: DragEvent) => {
      if (!hasFiles(event) || !live.current.pageCount) return
      event.preventDefault()
      event.stopPropagation()
      stopScroll()
      showPlace(null)
      if (!live.current.enabled) return
      const files = Array.from(event.dataTransfer!.files)
      if (outside.current) {
        const { indices } = outside.current
        outside.current = null
        const target = aim(event.clientX, event.clientY, indices)
        showPlace(null)
        if (target && indices) live.current.onMove(indices, target.insertIndex)
        return
      }
      if (!files.length) return
      const target = placeAt(event.clientX, event.clientY, live.current.pageCount, live.current.currentPage, files.length === 1 && files[0].type.startsWith('image/'))
      if (target.picture) live.current.onPlacePicture(files[0], target.picture.pageIndex, target.picture)
      else live.current.onImport(files, target.insertIndex)
    }

    const listeners: Array<[string, (event: never) => void]> = [
      ['pointermove', move], ['pointerup', up], ['pointercancel', cancel], ['keydown', key], ['blur', blur],
      ['dragenter', over], ['dragover', over], ['dragleave', leave], ['drop', drop],
    ]
    for (const [type, listener] of listeners) window.addEventListener(type, listener as unknown as EventListener, true)
    return () => {
      for (const [type, listener] of listeners) window.removeEventListener(type, listener as unknown as EventListener, true)
      end()
    }
  }, [aim, autoScroll, end, makeFile, moveGhost, pickUp, showPlace, stopScroll, takeOut])

  const press = useCallback((index: number | null, event: React.PointerEvent<HTMLElement>, hold = false) => {
    if (event.button !== 0 || !event.isPrimary || event.pointerType === 'touch' || event.shiftKey || event.ctrlKey || event.metaKey) return
    if (!live.current.enabled || !live.current.pageCount || session.current) return
    const current: Session = {
      pointerId: event.pointerId,
      index,
      indices: index === null ? null : live.current.pagesFor(index),
      origin: event.target as Element,
      startX: event.clientX,
      startY: event.clientY,
      x: event.clientX,
      y: event.clientY,
      phase: 'press',
      hold: 0,
      file: null,
    }
    session.current = current
    if (hold) current.hold = window.setTimeout(() => { if (session.current === current && current.phase === 'press') pickUp(current) }, HOLD_MS)
  }, [pickUp])

  useEffect(() => {
    if (!ghost) return
    fillPicture(pictureRef.current, ghost.index)
    if (session.current) moveGhost(session.current.x, session.current.y)
  }, [ghost?.index, ghost?.count, Boolean(ghost), moveGhost])

  const line = place?.place.line
  const middle = line ? line.left + line.width / 2 : 0
  const layer = (
    <div className="page-transfer-layer" aria-hidden="true">
      {line && <div className="page-drop-line" style={line} />}
      {place && (
        <div
          className="page-drop-label"
          data-insert-index={place.place.insertIndex}
          style={line
            ? { left: Math.max(100, Math.min(window.innerWidth - 100, middle)), top: Math.min(window.innerHeight - 40, line.top + (line.width > line.height ? 9 : line.height + 8)) }
            : { left: '50%', bottom: 48 }}
        >{place.label}</div>
      )}
      {ghost && (
        <div ref={ghostRef} className="page-drag-ghost">
          <canvas ref={pictureRef} />
          {ghost.count > 1 && <strong>{ghost.count}</strong>}
          <span>{ghost.leaving ? 'Making a PDF…' : ghost.index === null ? 'Drop outside to save a copy' : 'Drop outside to save as PDF'}</span>
        </div>
      )}
    </div>
  )
  return { press, layer }
}
