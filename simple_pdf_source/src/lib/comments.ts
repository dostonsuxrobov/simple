import type { PDFDocumentProxy } from 'pdfjs-dist'
import type { CommentChange, CommentItem, CommentOverlay, CommentReply, CommentStatus, PdfOverlay, PdfRect } from '../types'

export const COMMENT_COLORS: Array<{ name: string; value: [number, number, number] }> = [
  { name: 'Yellow', value: [1, 0.86, 0.16] },
  { name: 'Green', value: [0.42, 0.85, 0.42] },
  { name: 'Blue', value: [0.33, 0.67, 1] },
  { name: 'Red', value: [0.86, 0.15, 0.15] },
  { name: 'Black', value: [0.1, 0.1, 0.1] },
]

export const STAMPS: Array<{ label: string; color: [number, number, number] }> = [
  { label: 'APPROVED', color: [0.09, 0.5, 0.24] },
  { label: 'REJECTED', color: [0.73, 0.11, 0.11] },
  { label: 'REVIEWED', color: [0.12, 0.32, 0.69] },
  { label: 'DRAFT', color: [0.35, 0.35, 0.35] },
  { label: 'FINAL', color: [0.09, 0.5, 0.24] },
  { label: 'CONFIDENTIAL', color: [0.73, 0.11, 0.11] },
  { label: 'PAID', color: [0.09, 0.5, 0.24] },
  { label: 'RECEIVED', color: [0.12, 0.32, 0.69] },
  { label: 'VOID', color: [0.73, 0.11, 0.11] },
  { label: 'COPY', color: [0.35, 0.35, 0.35] },
]

const AUTHOR_KEY = 'folio:comment-author:v1'
const STATUSES: CommentStatus[] = ['None', 'Accepted', 'Rejected', 'Cancelled', 'Completed']

/** The name written into comments. The user types it; the system user name is never used on its own. */
export function commentAuthor() {
  return localStorage.getItem(AUTHOR_KEY)?.trim() || 'Me'
}

export function saveCommentAuthor(name: string) {
  localStorage.setItem(AUTHOR_KEY, name.trim().slice(0, 100))
}

/** Annotation subtypes listed as comments, by the name shown for them. */
const FILE_KINDS: Record<string, string> = {
  Text: 'Note',
  Highlight: 'Highlight',
  Underline: 'Underline',
  StrikeOut: 'Strikethrough',
  Squiggly: 'Squiggly underline',
  Square: 'Rectangle',
  Circle: 'Oval',
  Ink: 'Drawing',
  Line: 'Line',
  Polygon: 'Polygon',
  PolyLine: 'Connected lines',
  FreeText: 'Text box',
  Stamp: 'Stamp',
  Caret: 'Insertion',
}
const RECOLORABLE = new Set(['Text', 'Highlight', 'Underline', 'StrikeOut', 'Square', 'Ink'])

export function isComment(overlay: PdfOverlay): overlay is CommentOverlay {
  return overlay.type !== 'text' && overlay.type !== 'object' && overlay.type !== 'redact'
}

export function isCommentAnnotation(annotation: { subtype?: string; inReplyTo?: string | null; replyType?: string }) {
  return Boolean(annotation.subtype && annotation.subtype in FILE_KINDS && !annotation.inReplyTo)
}

export function overlayKind(overlay: CommentOverlay) {
  switch (overlay.type) {
    case 'highlight': return 'Highlight'
    case 'markup': return overlay.style === 'rectangle' ? 'Rectangle' : overlay.style === 'underline' ? 'Underline' : 'Strikethrough'
    case 'ink': return 'Drawing'
    case 'note': return 'Note'
    case 'stamp': return `Stamp: ${overlay.label}`
    default: return `${overlay.mode === 'area' ? 'Area' : 'Distance'}: ${overlay.label}`
  }
}

/** Where an overlay lies on the page, in PDF space. */
export function overlayBounds(overlay: PdfOverlay): PdfRect {
  if (overlay.type !== 'ink' && overlay.type !== 'measure') return overlay.rect
  const xs = overlay.points.map((point) => point.x)
  const ys = overlay.points.map((point) => point.y)
  const x = Math.min(...xs)
  const y = Math.min(...ys)
  return { x, y, width: Math.max(...xs) - x, height: Math.max(...ys) - y }
}

export function unionRects(rects: PdfRect[]): PdfRect {
  const x = Math.min(...rects.map((rect) => rect.x))
  const y = Math.min(...rects.map((rect) => rect.y))
  return {
    x,
    y,
    width: Math.max(...rects.map((rect) => rect.x + rect.width)) - x,
    height: Math.max(...rects.map((rect) => rect.y + rect.height)) - y,
  }
}

export function pendingComments(overlays: PdfOverlay[]): CommentItem[] {
  return overlays.filter(isComment).map((overlay) => {
    const bounds = overlayBounds(overlay)
    return {
      id: overlay.id,
      source: 'pending',
      pageIndex: overlay.pageIndex,
      kind: overlayKind(overlay),
      author: overlay.author || 'Me',
      text: overlay.comment || '',
      created: overlay.created ?? null,
      color: overlay.color,
      recolorable: true,
      status: overlay.status || 'None',
      replies: overlay.replies || [],
      top: -(bounds.y + bounds.height),
    }
  })
}

/** Apply a change to a comment that is not saved yet; null when the comment is deleted. */
export function changedOverlay<T extends PdfOverlay>(overlay: T, change: CommentChange, author: string, id: string): T | null {
  const modified = Date.now()
  switch (change.action) {
    case 'edit': return { ...overlay, comment: change.text, modified }
    case 'reply': return { ...overlay, replies: [...((overlay as CommentOverlay).replies || []), { id, author, text: change.text, created: modified }], modified }
    case 'status': return { ...overlay, status: change.status, modified }
    case 'color': return { ...overlay, color: change.color, modified }
    default: return null
  }
}

/** "D:20260102030405+01'00'" as milliseconds. */
export function parsePdfDate(value: unknown): number | null {
  const match = /^(?:D:)?(\d{4})(\d{2})?(\d{2})?(\d{2})?(\d{2})?(\d{2})?([Zz+-])?(\d{2})?'?(\d{2})?/.exec(String(value || ''))
  if (!match) return null
  const [, year, month = '01', day = '01', hour = '00', minute = '00', second = '00', sign, offsetHour = '0', offsetMinute = '0'] = match
  const utc = Date.UTC(Number(year), Number(month) - 1, Number(day), Number(hour), Number(minute), Number(second))
  if (!Number.isFinite(utc)) return null
  if (sign !== '+' && sign !== '-') return utc
  return utc - (sign === '+' ? 1 : -1) * (Number(offsetHour) * 60 + Number(offsetMinute)) * 60000
}

interface PdfJsAnnotation {
  id: string
  subtype?: string
  rect?: number[]
  color?: ArrayLike<number> | null
  contentsObj?: { str?: string }
  titleObj?: { str?: string }
  creationDate?: string | null
  modificationDate?: string | null
  inReplyTo?: string | null
  state?: string | null
  stateModel?: string | null
}

/** The comments stored on one page, with their replies and latest review status. */
export function commentsFromAnnotations(annotations: PdfJsAnnotation[], pageIndex: number): CommentItem[] {
  const parents = new Map(annotations.filter((item) => item.inReplyTo).map((item) => [item.id, item.inReplyTo!]))
  // Replies can answer replies; list them all under the comment itself.
  const rootOf = (id: string) => {
    let root = id
    for (let step = 0; parents.has(root) && step < 50; step += 1) root = parents.get(root)!
    return root
  }
  const items = new Map<string, CommentItem>()
  for (const item of annotations) {
    if (!isCommentAnnotation(item)) continue
    const color = item.color ? Array.from(item.color, (channel) => channel / 255) : null
    items.set(item.id, {
      id: item.id,
      source: 'file',
      pageIndex,
      kind: /^[\d.,]+ sq \w+$/.test(item.contentsObj?.str || '') && item.subtype === 'Polygon' ? 'Area' : FILE_KINDS[item.subtype!],
      author: item.titleObj?.str || 'Unknown',
      text: item.contentsObj?.str || '',
      created: parsePdfDate(item.modificationDate || item.creationDate),
      color: color?.length === 3 ? color as [number, number, number] : null,
      recolorable: RECOLORABLE.has(item.subtype!),
      status: 'None',
      replies: [],
      top: item.rect ? -Math.max(item.rect[1], item.rect[3]) : 0,
    })
  }
  for (const item of annotations) {
    if (!item.inReplyTo) continue
    const parent = items.get(rootOf(item.id))
    if (!parent) continue
    if (item.state) {
      if (item.stateModel !== 'Marked' && STATUSES.includes(item.state as CommentStatus)) parent.status = item.state as CommentStatus
      continue
    }
    const reply: CommentReply = { id: item.id, author: item.titleObj?.str || 'Unknown', text: item.contentsObj?.str || '', created: parsePdfDate(item.creationDate || item.modificationDate) }
    parent.replies.push(reply)
  }
  return [...items.values()]
}

const fileComments = new WeakMap<PDFDocumentProxy, Promise<CommentItem[]>>()

/** Every comment already in the document, page by page (read once per document). */
export function documentComments(pdf: PDFDocumentProxy) {
  let pending = fileComments.get(pdf)
  if (!pending) {
    pending = (async () => {
      const items: CommentItem[] = []
      for (let index = 0; index < pdf.numPages; index += 1) {
        const page = await pdf.getPage(index + 1)
        items.push(...commentsFromAnnotations(await page.getAnnotations({ intent: 'any' }) as PdfJsAnnotation[], index))
      }
      return items
    })()
    pending.catch(() => fileComments.delete(pdf))
    fileComments.set(pdf, pending)
  }
  return pending
}

export function sortComments(items: CommentItem[]) {
  return [...items].sort((a, b) => a.pageIndex - b.pageIndex || a.top - b.top)
}
