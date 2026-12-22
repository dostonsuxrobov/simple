import type { PDFDocumentProxy } from 'pdfjs-dist'
import type { PdfRect } from '../types'
import { loadPdf, makeId, normalizeBytes } from './pdf'

// A name for each loaded document, so its bytes cross to the main process once
// instead of with every clicked line. The first request is remembered: others
// made meanwhile wait for it rather than sending the document again.
const revisions = new WeakMap<PDFDocumentProxy, { name: string; sent: Promise<unknown> | null }>()

/** The preview uses the same text-only removal as Save, on a disposable page. */
export async function textBackground(pdf: PDFDocumentProxy, pageIndex: number,
  edits: Array<{ type: 'text'; cover: boolean; originalRect: PdfRect; originalText?: string }>) {
  let revision = revisions.get(pdf)
  if (!revision) revisions.set(pdf, revision = { name: makeId('revision'), sent: null })
  const current = revision
  const request = async (withDocument: boolean) => window.simple.textBackground(
    withDocument ? await pdf.getData() : null, pageIndex, edits, current.name)
  const send = () => {
    const sending = request(true)
    current.sent = sending.catch(() => { current.sent = null })
    return sending
  }
  let data: Uint8Array | null = null
  if (current.sent) {
    await current.sent
    data = await request(false)
  }
  data ||= await send()
  if (!data) throw new Error('The text preview could not be prepared.')
  return loadPdf(normalizeBytes(data))
}
