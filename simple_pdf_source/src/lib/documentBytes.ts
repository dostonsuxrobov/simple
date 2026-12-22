import type { PDFDocumentProxy } from 'pdfjs-dist'

const lent = new WeakMap<PDFDocumentProxy, DocumentBytes>()

/**
 * The bytes of one state of the document; they never change. A document that
 * is shown exists once: pdf.js needs all of it, so its worker keeps the bytes
 * and gives a copy when something (saving, a page operation) asks for them.
 */
export class DocumentBytes {
  readonly byteLength: number
  private data: Uint8Array | null
  private holder: PDFDocumentProxy | null = null
  private returning: Promise<Uint8Array> | null = null

  constructor(data: Uint8Array) {
    this.data = data
    this.byteLength = data.byteLength
  }

  /** The bytes, to read only. */
  async read(): Promise<Uint8Array> {
    return this.data ?? this.returning ?? this.fetch()
  }

  /** A copy that may be handed over to a worker. */
  async copy(): Promise<Uint8Array> {
    const shared = this.data ?? this.returning
    return shared ? (await shared).slice() : this.fetch()
  }

  /** The opened document has the bytes from now on. Close it with closePdf(), which takes them back. */
  lendTo(pdf: PDFDocumentProxy) {
    this.holder = pdf
    this.data = null
    lent.set(pdf, this)
  }

  async takeBack(pdf: PDFDocumentProxy) {
    if (this.holder !== pdf) return
    this.returning ??= this.fetch()
    try {
      const data = await this.returning
      if (this.holder !== pdf) return
      this.data = data
      this.holder = null
    } finally {
      this.returning = null
    }
  }

  private async fetch(): Promise<Uint8Array> {
    const data = await this.holder!.getData()
    if (data.byteLength !== this.byteLength) throw new Error('The document could not be read back completely.')
    return data
  }
}

/** Close a document. Its bytes stay available: Undo may need them. */
export async function closePdf(pdf: PDFDocumentProxy) {
  await lent.get(pdf)?.takeBack(pdf)
  await pdf.destroy()
}
