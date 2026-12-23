import { useEffect, useRef, useState } from 'react'
import type { MouseEvent, PointerEvent } from 'react'
import type { PDFDocumentProxy } from 'pdfjs-dist'
import { CopyPlus, FileOutput, FilePlus2, RotateCcw, RotateCw, Split, SquarePlus, Trash2 } from 'lucide-react'
import { emptyCanvas, holdPage } from '../lib/pageMemory'
import { cx } from '../lib/utils'
import { Separator } from './ui'

interface OrganizePagesProps {
  pdf: PDFDocumentProxy
  current: number
  selected: Set<number>
  rotations: Record<number, number>
  onSelect: (index: number, event: { shiftKey: boolean; ctrlKey: boolean; metaKey: boolean }) => void
  onSelectAll: () => void
  onOpenPage: (index: number) => void
  /** The press that may become a drag of this page, or of the selection it is part of. */
  onPagePress: (index: number, event: PointerEvent<HTMLElement>) => void
  onRotate: (degrees: number) => void
  onDelete: () => void
  onDuplicate: () => void
  onInsertBlank: () => void
  onInsertFiles: () => void
  onExtract: () => void
  onSplit: () => void
  onClose: () => void
}

/** A page picture, drawn only while its card is near the view. */
function PagePicture({ pdf, index, rotation, visible }: { pdf: PDFDocumentProxy; index: number; rotation: number; visible: boolean }) {
  const canvasRef = useRef<HTMLCanvasElement>(null)
  useEffect(() => {
    const canvas = canvasRef.current
    if (!canvas || !visible) return
    let cancelled = false
    let task: { cancel: () => void; promise: Promise<void> } | null = null
    const release = holdPage(pdf, index)
    void (async () => {
      const page = await pdf.getPage(index + 1)
      const turn = (((page.rotate || 0) + rotation) % 360 + 360) % 360
      const base = page.getViewport({ scale: 1, rotation: turn })
      const ratio = Math.min(window.devicePixelRatio || 1, 2)
      const viewport = page.getViewport({ scale: Math.min(148 / base.width, 176 / base.height) * ratio, rotation: turn })
      if (cancelled) return
      canvas.width = Math.max(1, Math.floor(viewport.width))
      canvas.height = Math.max(1, Math.floor(viewport.height))
      canvas.style.width = `${viewport.width / ratio}px`
      canvas.style.height = `${viewport.height / ratio}px`
      const context = canvas.getContext('2d', { alpha: false })
      if (!context) return
      // An opaque canvas is black until the page is drawn.
      context.fillStyle = '#fff'
      context.fillRect(0, 0, canvas.width, canvas.height)
      task = page.render({ canvasContext: context, viewport })
      await task.promise
    })().catch(() => { /* cancelled, or a page that cannot be drawn: its number still shows */ }).finally(release)
    return () => {
      cancelled = true
      task?.cancel()
      emptyCanvas(canvas)
    }
  }, [pdf, index, rotation, visible])
  return <canvas ref={canvasRef} aria-hidden="true" />
}

/** All pages as a grid: drag to reorder, or work on the selected ones. */
export function OrganizePages(props: OrganizePagesProps) {
  const { pdf, current, selected, rotations } = props
  const gridRef = useRef<HTMLDivElement>(null)
  const [near, setNear] = useState<Set<number>>(new Set())

  useEffect(() => {
    const grid = gridRef.current
    if (!grid) return
    const observer = new IntersectionObserver((entries) => setNear((previous) => {
      const next = new Set(previous)
      for (const entry of entries) {
        const index = Number((entry.target as HTMLElement).dataset.organizePage)
        if (entry.isIntersecting) next.add(index)
        else next.delete(index)
      }
      return next
    }), { root: grid, rootMargin: '300px' })
    grid.querySelectorAll('[data-organize-page]').forEach((card) => observer.observe(card))
    return () => observer.disconnect()
  }, [pdf])

  useEffect(() => {
    gridRef.current?.querySelector<HTMLElement>(`[data-organize-page="${current}"]`)?.scrollIntoView({ block: 'nearest' })
    // Only when the grid opens.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  const count = selected.size
  const action = (label: string, Icon: typeof RotateCw, run: () => void, disabled = !count) => (
    <button type="button" className="ui-button ghost sm" disabled={disabled} onClick={run}><Icon strokeWidth={1.8} aria-hidden="true" /><span>{label}</span></button>
  )

  return (
    <section className="organize-view" aria-label="Organize pages">
      <div className="tool-options" role="toolbar" aria-label="Page actions">
        <strong className="organize-count">{count} of {pdf.numPages} selected</strong>
        <button type="button" className="ui-button ghost sm" onClick={props.onSelectAll}>Select all</button>
        <Separator />
        {action('Left', RotateCcw, () => props.onRotate(-90))}
        {action('Right', RotateCw, () => props.onRotate(90))}
        {action('Duplicate', CopyPlus, props.onDuplicate)}
        {action('Delete', Trash2, props.onDelete, !count || count >= pdf.numPages)}
        <Separator />
        {action('Insert files', FilePlus2, props.onInsertFiles, false)}
        {action('Blank page', SquarePlus, props.onInsertBlank, false)}
        <Separator />
        {action('Extract', FileOutput, props.onExtract)}
        {action('Split', Split, props.onSplit, pdf.numPages < 2)}
        <span className="tool-hint" title="Drag pages to move them, or out of the window to save them as a PDF. Drop files here to add them.">Drag pages in or out</span>
        <button type="button" className="ui-button sm" onClick={props.onClose}>Done</button>
      </div>
      <div
        ref={gridRef}
        className="organize-grid"
        role="listbox"
        aria-label="Pages"
        aria-multiselectable="true"
      >
        {Array.from({ length: pdf.numPages }, (_, index) => (
          <div
            key={index}
            data-organize-page={index}
            role="option"
            aria-selected={selected.has(index)}
            aria-label={`Page ${index + 1}`}
            tabIndex={index === current ? 0 : -1}
            className={cx('organize-card', selected.has(index) && 'is-selected')}
            onPointerDown={(event) => props.onPagePress(index, event)}
            onClick={(event: MouseEvent) => props.onSelect(index, event)}
            onDoubleClick={() => props.onOpenPage(index)}
            onKeyDown={(event) => {
              const columns = Math.max(1, Math.round((gridRef.current?.clientWidth || 180) / 180))
              const step = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -columns, ArrowDown: columns }[event.key]
              if (step) {
                event.preventDefault()
                event.stopPropagation()
                const next = Math.max(0, Math.min(pdf.numPages - 1, index + step))
                props.onSelect(next, event)
                gridRef.current?.querySelector<HTMLElement>(`[data-organize-page="${next}"]`)?.focus()
              }
              if (event.key === 'Enter') { event.preventDefault(); props.onOpenPage(index) }
              if (event.key === 'Delete' && count && count < pdf.numPages) { event.preventDefault(); event.stopPropagation(); props.onDelete() }
            }}
          >
            <span className="organize-paper"><PagePicture pdf={pdf} index={index} rotation={rotations[index] || 0} visible={near.has(index)} /></span>
            <span className="organize-number">{index + 1}</span>
          </div>
        ))}
      </div>
    </section>
  )
}
