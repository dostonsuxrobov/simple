import type { PDFDocumentProxy } from 'pdfjs-dist'

/**
 * pdf.js keeps the instructions and decoded pictures of every page it has
 * drawn until told otherwise. Whoever shows a page holds it here; the last
 * few pages let go stay ready for a step back, the others are given up at once.
 */
const KEPT_PAGES = 4
const KEEP_MS = 3000

interface PageUse {
  holders: Map<number, number>
  /** Pages nobody shows any more, the longest unused first. */
  recent: number[]
  timer: number
}

const documents = new WeakMap<PDFDocumentProxy, PageUse>()

async function giveUp(pdf: PDFDocumentProxy, use: PageUse, index: number) {
  try {
    const page = await pdf.getPage(index + 1)
    if (!use.holders.has(index)) page.cleanup()
  } catch { /* the document was closed */ }
}

/** Keep a page's drawing data until the returned function is called. */
export function holdPage(pdf: PDFDocumentProxy, index: number): () => void {
  let use = documents.get(pdf)
  if (!use) documents.set(pdf, use = { holders: new Map(), recent: [], timer: 0 })
  const { holders, recent } = use
  const held = use
  holders.set(index, (holders.get(index) || 0) + 1)
  if (recent.includes(index)) recent.splice(recent.indexOf(index), 1)
  let released = false
  return () => {
    if (released) return
    released = true
    const left = (holders.get(index) || 1) - 1
    if (left) { holders.set(index, left); return }
    holders.delete(index)
    recent.push(index)
    if (recent.length > KEPT_PAGES) void giveUp(pdf, held, recent.shift()!)
    clearTimeout(held.timer)
    held.timer = setTimeout(() => { for (const page of recent.splice(0)) void giveUp(pdf, held, page) }, KEEP_MS) as unknown as number
  }
}

/** A canvas taken off the page keeps its pixels until the next garbage collection, unless it is emptied. */
export function emptyCanvas(canvas: HTMLCanvasElement | null) {
  if (canvas) canvas.width = canvas.height = 0
}
