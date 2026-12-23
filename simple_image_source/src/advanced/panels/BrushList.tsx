// src/advanced/panels/BrushList.tsx
// The list of brushes (Brush panel and the picker in the options bar): the user's own first, then the built-in
// groups. Every entry shows a stroke painted by the real engine. Previews are painted only once they scroll
// into view, a few at a time between frames, and kept, so opening the list costs next to nothing.
import { useEffect, useRef, useState, useSyncExternalStore } from 'react'
import type { ReactNode } from 'react'
import { Trash2 } from 'lucide-react'
import type { Rgb8 } from '../../imaging/types.ts'
import type { BrushRecipe } from '../../imaging/brushPresets.ts'
import { BRUSH_GROUPS } from '../../imaging/brushPresets.ts'
import { strokePreview } from '../../imaging/strokePreview.ts'
import { brushLibrary, deleteBrush, loadBrushes, subscribeBrushes } from '../brushLibrary.ts'

const INK: Rgb8 = { r: 24, g: 24, b: 27 }
const PAPER: Rgb8 = { r: 200, g: 200, b: 204 }
const MAX_PREVIEWS = 400

const previews = new Map<string, ImageData>()
const waiting: (() => void)[] = []
let working = false

function work(): void {
  const started = performance.now()
  while (waiting.length && performance.now() - started < 10) waiting.shift()?.()
  if (waiting.length) setTimeout(work, 16)
  else working = false
}

function enqueue(job: () => void): () => void {
  waiting.push(job)
  if (!working) {
    working = true
    setTimeout(work, 0)
  }
  return () => {
    const at = waiting.indexOf(job)
    if (at >= 0) waiting.splice(at, 1)
  }
}

export function useBrushLibrary() {
  useEffect(() => { void loadBrushes() }, [])
  return useSyncExternalStore(subscribeBrushes, brushLibrary)
}

/** A sample stroke of a brush. Black on nothing, or the given colours for brushes that vary them. */
export function StrokePreview({ recipe, width, height, foreground, background }: {
  readonly recipe: BrushRecipe
  readonly width: number
  readonly height: number
  readonly foreground?: Rgb8
  readonly background?: Rgb8
}): ReactNode {
  const ref = useRef<HTMLCanvasElement>(null)
  // In ink, unless the brush is about colour.
  const { colorJitter, hueJitter, saturationJitter } = recipe.look
  const colored = colorJitter > 0 || hueJitter > 0 || saturationJitter > 0
  const color = colored && foreground ? foreground : INK
  const other = colored && background ? background : PAPER
  const dpr = Math.min(2, window.devicePixelRatio || 1)
  const w = Math.round(width * dpr)
  const h = Math.round(height * dpr)
  const key = JSON.stringify([w, h, colored ? [color, other] : 0, { ...recipe, size: Math.min(recipe.size, h), look: { ...recipe.look, preset: '' } }])
  useEffect(() => {
    const canvas = ref.current
    if (!canvas) return
    const show = (image: ImageData) => canvas.getContext('2d')?.putImageData(image, 0, 0)
    const known = previews.get(key)
    if (known) {
      show(known)
      return
    }
    let cancel: (() => void) | null = null
    const paint = () => {
      const { data } = strokePreview(recipe, { width: w, height: h, color, background: other })
      const image = new ImageData(data as Uint8ClampedArray<ArrayBuffer>, w, h)
      if (previews.size >= MAX_PREVIEWS) previews.delete(previews.keys().next().value as string)
      previews.set(key, image)
      show(image)
    }
    const observer = new IntersectionObserver((entries) => {
      if (!entries.some((entry) => entry.isIntersecting)) return
      observer.disconnect()
      cancel = enqueue(paint)
    })
    observer.observe(canvas)
    return () => {
      observer.disconnect()
      cancel?.()
    }
    // The key holds everything the picture depends on.
  }, [key])
  return <canvas ref={ref} width={w} height={h} style={{ width, height }} className="ae-stroke" aria-hidden="true" />
}

/** All brushes; `current` is highlighted. */
export function BrushList({ current, disabled, foreground, background, onChoose }: {
  readonly current: string
  readonly disabled?: boolean
  readonly foreground: Rgb8
  readonly background: Rgb8
  readonly onChoose: (id: string) => void
}): ReactNode {
  const library = useBrushLibrary()
  const rootRef = useRef<HTMLDivElement>(null)
  /** The brush whose delete button was pressed once. */
  const [deleting, setDeleting] = useState<string | null>(null)
  useEffect(() => {
    // Only this list scrolls: scrollIntoView would also move the panel around it.
    const root = rootRef.current
    const item = root?.querySelector<HTMLElement>('[aria-selected="true"]')
    if (!root || !item) return
    const top = item.getBoundingClientRect().top - root.getBoundingClientRect().top
    // The group's name stays at the top of the list, over the first 26 px.
    if (top < 26 || top + item.offsetHeight > root.clientHeight) root.scrollTop += top - 28
  }, [current, library.ready])
  const groups = [
    ...(library.brushes.length ? [{ name: 'My brushes', own: true, brushes: library.brushes }] : []),
    ...BRUSH_GROUPS.map((group) => ({ ...group, own: false })),
  ]
  return (
    <div
      ref={rootRef}
      className="ae-brushes"
      role="listbox"
      aria-label="Brushes"
      onKeyDown={(event) => {
        const step = { ArrowRight: 1, ArrowLeft: -1, ArrowDown: 2, ArrowUp: -2 }[event.key]
        if (!step) return
        const items = [...event.currentTarget.querySelectorAll<HTMLElement>('[role="option"]')]
        items[Math.min(items.length - 1, Math.max(0, items.indexOf(event.target as HTMLElement) + step))]?.focus()
        event.preventDefault()
        event.stopPropagation()
      }}
    >
      {groups.map((group) => (
        <div key={group.name} role="group" aria-label={group.name}>
          <div className="ae-brushes-head">{group.name}</div>
          <div className="ae-brushes-grid">
            {group.brushes.map((brush) => (
              <div key={brush.id} className="ae-brush">
                <button
                  type="button"
                  role="option"
                  aria-selected={brush.id === current}
                  tabIndex={brush.id === current ? 0 : -1}
                  disabled={disabled}
                  title={brush.name}
                  data-brush={brush.id}
                  onMouseDown={(event) => event.preventDefault()}
                  onClick={() => onChoose(brush.id)}
                >
                  <StrokePreview recipe={brush.recipe} width={108} height={34} foreground={foreground} background={background} />
                  <span>{brush.name}</span>
                </button>
                {group.own && (
                  <button
                    type="button"
                    className={`ae-brush-delete ${deleting === brush.id ? 'is-sure' : ''}`}
                    title={deleting === brush.id ? `Delete "${brush.name}" for good` : `Delete "${brush.name}"`}
                    aria-label={deleting === brush.id ? `Delete ${brush.name} for good` : `Delete ${brush.name}`}
                    disabled={disabled}
                    onMouseDown={(event) => event.preventDefault()}
                    onBlur={() => setDeleting(null)}
                    onPointerLeave={() => setDeleting(null)}
                    onClick={() => {
                      if (deleting !== brush.id) {
                        setDeleting(brush.id)
                        return
                      }
                      setDeleting(null)
                      void deleteBrush(brush.id)
                    }}
                  >{deleting === brush.id ? 'Delete?' : <Trash2 aria-hidden="true" />}</button>
                )}
              </div>
            ))}
          </div>
        </div>
      ))}
    </div>
  )
}
