import { useEffect, useMemo, useRef, useState } from 'react'
import type { PDFDocumentProxy } from 'pdfjs-dist'
import { ChevronDown, ChevronUp, LoaderCircle } from 'lucide-react'
import { documentWords, textChanges, type ComparedWord, type TextChange } from '../lib/compare'
import { cx, errorMessage } from '../lib/utils'

interface CompareViewProps {
  before: { pdf: PDFDocumentProxy; name: string }
  after: { pdf: PDFDocumentProxy; name: string }
  onClose: () => void
}

interface MarkedWord extends ComparedWord {
  change: number
}

function ComparePage({ pdf, index, width, words, kind, active, root }: { pdf: PDFDocumentProxy; index: number; width: number; words: MarkedWord[]; kind: 'removed' | 'added'; active: number; root: HTMLElement | null }) {
  const holderRef = useRef<HTMLDivElement>(null)
  const canvasRef = useRef<HTMLCanvasElement>(null)
  const [size, setSize] = useState({ width: 612, height: 792 })
  const [near, setNear] = useState(false)
  const scale = width / size.width

  useEffect(() => {
    let active = true
    void pdf.getPage(index + 1).then((page) => {
      const viewport = page.getViewport({ scale: 1 })
      if (active) setSize({ width: viewport.width, height: viewport.height })
    }).catch(() => {})
    return () => { active = false }
  }, [pdf, index])

  useEffect(() => {
    if (!holderRef.current || !root) return
    const observer = new IntersectionObserver(([entry]) => setNear(entry.isIntersecting), { root, rootMargin: '400px' })
    observer.observe(holderRef.current)
    return () => observer.disconnect()
  }, [root])

  useEffect(() => {
    const canvas = canvasRef.current
    if (!near || !canvas) return
    let task: { cancel: () => void } | null = null
    let cancelled = false
    void (async () => {
      const page = await pdf.getPage(index + 1)
      const viewport = page.getViewport({ scale: scale * Math.min(window.devicePixelRatio || 1, 2) })
      if (cancelled) return
      canvas.width = Math.floor(viewport.width)
      canvas.height = Math.floor(viewport.height)
      const context = canvas.getContext('2d', { alpha: false })
      if (!context) return
      // An opaque canvas is black until the page is drawn.
      context.fillStyle = '#fff'
      context.fillRect(0, 0, canvas.width, canvas.height)
      const render = page.render({ canvasContext: context, viewport })
      task = render
      await render.promise
    })().catch(() => {})
    return () => {
      cancelled = true
      task?.cancel()
      canvas.width = 1
      canvas.height = 1
    }
  }, [pdf, index, scale, near])

  return (
    <div ref={holderRef} className="compare-page" data-compare-page={index} data-page-width={size.width} style={{ width, height: size.height * scale }}>
      <canvas ref={canvasRef} aria-hidden="true" />
      {near && words.map((word, position) => (
        <span
          key={position}
          className={cx('compare-word', `is-${kind}`, word.change === active && 'is-active')}
          style={{ left: word.left * scale, top: word.top * scale, width: word.width * scale, height: word.height * scale }}
        />
      ))}
      <small>{index + 1}</small>
    </div>
  )
}

const excerpt = (words: ComparedWord[]) => {
  const text = words.map((word) => word.text).join(' ')
  return text.length > 90 ? `${text.slice(0, 90)}…` : text
}

/** Two documents side by side with the words that were removed from one and added in the other. */
export function CompareView({ before, after, onClose }: CompareViewProps) {
  const [changes, setChanges] = useState<TextChange[] | null>(null)
  const [error, setError] = useState('')
  const [active, setActive] = useState(-1)
  const [root, setRoot] = useState<HTMLDivElement | null>(null)
  const [width, setWidth] = useState(420)

  useEffect(() => {
    let cancelled = false
    setChanges(null)
    setActive(-1)
    void Promise.all([documentWords(before.pdf, () => cancelled), documentWords(after.pdf, () => cancelled)])
      .then(([left, right]) => {
        if (cancelled) return
        if (!left.length && !right.length) setError('Neither document has text to compare. Recognize the text of scanned pages first.')
        setChanges(textChanges(left, right))
      })
      .catch((reason) => { if (!cancelled) setError(errorMessage(reason)) })
    return () => { cancelled = true }
  }, [before.pdf, after.pdf])

  useEffect(() => {
    if (!root) return
    const measure = () => setWidth(Math.max(200, Math.floor((root.clientWidth - 72) / 2)))
    measure()
    const observer = new ResizeObserver(measure)
    observer.observe(root)
    return () => observer.disconnect()
  }, [root])

  const marked = useMemo(() => {
    const collect = (side: 'removed' | 'added') => {
      const pages = new Map<number, MarkedWord[]>()
      changes?.forEach((change, index) => change[side].forEach((word) => {
        const list = pages.get(word.pageIndex) || []
        list.push({ ...word, change: index })
        pages.set(word.pageIndex, list)
      }))
      return pages
    }
    return { removed: collect('removed'), added: collect('added') }
  }, [changes])

  function show(index: number) {
    if (!changes?.length || !root) return
    const next = (index + changes.length) % changes.length
    setActive(next)
    const change = changes[next]
    const word = change.added[0] || change.removed[0]
    const column = root.querySelector(change.added[0] ? '[data-side="after"]' : '[data-side="before"]')
    const page = column?.querySelector<HTMLElement>(`[data-compare-page="${word.pageIndex}"]`)
    if (!page) return
    const top = page.getBoundingClientRect().top - root.getBoundingClientRect().top + root.scrollTop
    root.scrollTo({ top: Math.max(0, top + word.top * page.offsetWidth / Number(page.dataset.pageWidth || 612) - root.clientHeight / 3) })
  }

  return (
    <section className="compare-view" aria-label="Compare documents">
      <div className="tool-options">
        <strong className="organize-count">{changes ? changes.length ? `${changes.length} ${changes.length === 1 ? 'difference' : 'differences'} in the text` : 'The text is the same' : 'Comparing…'}</strong>
        <button type="button" className="ui-button ghost sm icon" aria-label="Previous difference" disabled={!changes?.length} onClick={() => show(active - 1)}><ChevronUp aria-hidden="true" /></button>
        <button type="button" className="ui-button ghost sm icon" aria-label="Next difference" disabled={!changes?.length} onClick={() => show(active + 1)}><ChevronDown aria-hidden="true" /></button>
        <span className="tool-hint">Only text is compared, not pictures or layout</span>
        <button type="button" className="ui-button sm" onClick={onClose}>Done</button>
      </div>
      <div className="compare-body">
        <div className="compare-pages" ref={setRoot}>
          {([['before', before, marked.removed, 'removed'], ['after', after, marked.added, 'added']] as const).map(([side, document, words, kind]) => (
            <div key={side} className="compare-column" data-side={side}>
              <h3 title={document.name}>{document.name}</h3>
              {Array.from({ length: document.pdf.numPages }, (_, index) => (
                <ComparePage key={index} pdf={document.pdf} index={index} width={width} words={words.get(index) || []} kind={kind} active={active} root={root} />
              ))}
            </div>
          ))}
        </div>
        <aside className="side-panel compare-list" aria-label="Differences">
          {!changes && !error && <p className="side-panel-note"><LoaderCircle className="spin" size={14} /> Reading both documents…</p>}
          {error && <p className="side-panel-note" role="alert">{error}</p>}
          {changes?.slice(0, 1000).map((change, index) => (
            <button key={index} type="button" className={cx('compare-change', index === active && 'is-active')} onClick={() => show(index)}>
              <small>Page {((change.added[0] || change.removed[0]).pageIndex) + 1}</small>
              {change.removed.length > 0 && <del>{excerpt(change.removed)}</del>}
              {change.added.length > 0 && <ins>{excerpt(change.added)}</ins>}
            </button>
          ))}
          {changes && changes.length > 1000 && <p className="side-panel-note">The first 1,000 differences are listed; all are marked on the pages.</p>}
        </aside>
      </div>
    </section>
  )
}
