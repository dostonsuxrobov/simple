import { useEffect, useRef, useState } from 'react'
import type { DragEvent, MouseEvent } from 'react'
import type { PDFDocumentProxy } from 'pdfjs-dist'
import { CopyPlus, FileOutput, FilePlus2, RotateCcw, RotateCw, Split, SquarePlus, Trash2 } from 'lucide-react'
import { emptyCanvas, holdPage } from '../lib/pageMemory'
import { isImportableTransferFile, pageIndicesForTransfer } from '../lib/pageTransfer'
import { cx } from '../lib/utils'
import { Separator } from './ui'

const PAGE_DRAG_TYPE = 'application/x-simple-pdf-page'

interface OrganizePagesProps {
  pdf: PDFDocumentProxy
  current: number
  selected: Set<number>
  rotations: Record<number, number>
  onSelect: (index: number, event: { shiftKey: boolean; ctrlKey: boolean; metaKey: boolean }) => void
  onSelectAll: () => void
  onOpenPage: (index: number) => void
  onReorder: (indices: number[], insertIndex: number) => void
  onRotate: (degrees: number) => void
  onDelete: () => void
  onDuplicate: () => void
  onInsertBlank: () => void
  onInsertFiles: () => void
  onImportFiles: (files: File[], insertIndex: number) => void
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
  const draggedRef = useRef<number[]>([])
  const [near, setNear] = useState<Set<number>>(new Set())
  const [drop, setDrop] = useState<number | null>(null)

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

  function edgeIndex(event: DragEvent<HTMLElement>, index: number) {
    const bounds = event.currentTarget.getBoundingClientRect()
    return event.clientX < bounds.left + bounds.width / 2 ? index : index + 1
  }

  function dropAt(event: DragEvent<HTMLElement>, insertIndex: number) {
    event.preventDefault()
    event.stopPropagation()
    setDrop(null)
    const dragged = draggedRef.current
    draggedRef.current = []
    if (Array.from(event.dataTransfer.types).includes(PAGE_DRAG_TYPE)) {
      if (dragged.length) props.onReorder(dragged, insertIndex)
    } else if (event.dataTransfer.files.length) props.onImportFiles(Array.from(event.dataTransfer.files).filter(isImportableTransferFile), insertIndex)
  }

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
        <span className="tool-hint">Drag pages to move them</span>
        <button type="button" className="ui-button sm" onClick={props.onClose}>Done</button>
      </div>
      <div
        ref={gridRef}
        className="organize-grid"
        role="listbox"
        aria-label="Pages"
        aria-multiselectable="true"
        onDragOver={(event) => event.preventDefault()}
        onDrop={(event) => dropAt(event, pdf.numPages)}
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
            data-drop={drop === index ? 'before' : drop === index + 1 && index === pdf.numPages - 1 ? 'after' : undefined}
            draggable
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
            onDragStart={(event) => {
              const indices = pageIndicesForTransfer(selected, index)
              draggedRef.current = indices
              event.dataTransfer.effectAllowed = 'move'
              event.dataTransfer.setData(PAGE_DRAG_TYPE, indices.join(','))
            }}
            onDragEnd={() => { draggedRef.current = []; setDrop(null) }}
            onDragOver={(event) => {
              event.preventDefault()
              event.stopPropagation()
              event.dataTransfer.dropEffect = Array.from(event.dataTransfer.types).includes('Files') ? 'copy' : 'move'
              const next = edgeIndex(event, index)
              setDrop((previous) => previous === next ? previous : next)
            }}
            onDrop={(event) => dropAt(event, edgeIndex(event, index))}
          >
            <span className="organize-paper"><PagePicture pdf={pdf} index={index} rotation={rotations[index] || 0} visible={near.has(index)} /></span>
            <span className="organize-number">{index + 1}</span>
          </div>
        ))}
      </div>
    </section>
  )
}
