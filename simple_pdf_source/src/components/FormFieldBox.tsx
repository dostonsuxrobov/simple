import { useRef, useState } from 'react'
import type { KeyboardEvent, PointerEvent } from 'react'

interface Box { left: number; top: number; width: number; height: number }

const SMALLEST = 8

/** A form field while forms are designed: drag to move, pull the corner to resize, click to change. */
export function FormFieldBox({ box, name, required, page, onMove, onOpen, onDelete }: {
  box: Box
  name: string
  required: boolean
  page: { width: number; height: number }
  onMove: (box: Box) => void
  onOpen: () => void
  onDelete: () => void
}) {
  const [draft, setDraft] = useState<Box | null>(null)
  const press = useRef<{ x: number; y: number; resize: boolean; moved: boolean } | null>(null)

  function start(event: PointerEvent<HTMLElement>, resize: boolean) {
    if (event.button !== 0) return
    event.preventDefault()
    event.stopPropagation()
    event.currentTarget.focus({ preventScroll: true })
    event.currentTarget.setPointerCapture(event.pointerId)
    press.current = { x: event.clientX, y: event.clientY, resize, moved: false }
  }

  function drag(event: PointerEvent<HTMLElement>) {
    const from = press.current
    if (!from) return
    event.stopPropagation()
    const dx = event.clientX - from.x
    const dy = event.clientY - from.y
    if (!from.moved && Math.hypot(dx, dy) < 4) return
    from.moved = true
    setDraft(from.resize
      ? { ...box, width: Math.max(SMALLEST, Math.min(page.width - box.left, box.width + dx)), height: Math.max(SMALLEST, Math.min(page.height - box.top, box.height + dy)) }
      : { ...box, left: Math.max(0, Math.min(page.width - box.width, box.left + dx)), top: Math.max(0, Math.min(page.height - box.height, box.top + dy)) })
  }

  function drop(event: PointerEvent<HTMLElement>) {
    const from = press.current
    if (!from) return
    event.stopPropagation()
    press.current = null
    if (from.moved && draft) onMove(draft)
    else if (!from.resize) onOpen()
  }

  function cancel() {
    press.current = null
    setDraft(null)
  }

  function key(event: KeyboardEvent<HTMLElement>) {
    const run = event.key === 'Enter' ? onOpen : event.key === 'Delete' ? onDelete : event.key === 'Escape' && press.current ? cancel : null
    if (!run) return
    event.preventDefault()
    event.stopPropagation()
    run()
  }

  return (
    <div
      className="form-field-box"
      role="button"
      tabIndex={0}
      data-field-box={name}
      style={draft ?? box}
      title={`${name}\nClick to change, drag to move, Delete to remove`}
      aria-label={`Form field ${name}`}
      onClick={(event) => event.stopPropagation()}
      onPointerDown={(event) => start(event, false)}
      onPointerMove={drag}
      onPointerUp={drop}
      onPointerCancel={cancel}
      onKeyDown={key}
    >
      <span>{name}{required ? ' *' : ''}</span>
      <i onPointerDown={(event) => start(event, true)} onPointerMove={drag} onPointerUp={drop} onPointerCancel={cancel} />
    </div>
  )
}
