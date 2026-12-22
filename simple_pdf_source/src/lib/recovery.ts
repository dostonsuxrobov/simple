import type { Bookmark, PdfFormValue, PdfOverlay } from '../types'
import type { DocumentBytes } from './documentBytes'
import { recoveredPart, recoveredParts, type RecoveryEntry, type RecoveryPart, type RecoveryPayload, type SimpleIO } from '../simple-io/io-client'

/** The edits that are kept next to the base PDF; the same ones Save writes. */
export interface RecoverableEdits {
  overlays: PdfOverlay[]
  formValues: Record<string, PdfFormValue>
  bookmarks: Bookmark[]
  bookmarksDirty: boolean
  pageRotations: Record<number, number>
  pageIndex: number
}

export interface RecoverableDocument {
  title: string
  base: DocumentBytes
  /** The base is byte for byte the file on disk. */
  baseIsFile: boolean
  edits: RecoverableEdits
}

const BASE_PART = 'base.pdf'
const EDITS_PART = 'edits.json'
const IDLE_MS = 3000
const LONGEST_WAIT_MS = 30000
/** Writing takes at most about a twentieth of the time, however large the PDF is. */
const REST_FACTOR = 20
const LONGEST_REST_MS = 120000
/**
 * Above this size an unchanged base is not copied: the copy refers to the file
 * itself and can be restored as long as that file stays as it was.
 */
const COPY_LIMIT = 20 * 1024 * 1024

/**
 * Keeps a copy of unsaved work for the case that the program ends unexpectedly.
 * One journal belongs to one open document; nothing is written while there is
 * nothing new.
 */
export class RecoveryJournal {
  private timer = 0
  private firstChange = 0
  private restUntil = 0
  private revision: number
  private stored = false
  private closed = false
  private running: Promise<void> | null = null

  constructor(
    private readonly io: SimpleIO,
    readonly docId: string,
    private readonly read: () => RecoverableDocument | null,
    revision = 0,
  ) {
    this.revision = revision
    this.stored = revision > 0
  }

  /** The document has unsaved changes the copy does not have yet. */
  changed() {
    if (this.closed) return
    const now = Date.now()
    this.firstChange ||= now
    const at = Math.max(Math.min(now + IDLE_MS, this.firstChange + LONGEST_WAIT_MS), this.restUntil)
    window.clearTimeout(this.timer)
    this.timer = window.setTimeout(() => { void this.flush() }, Math.max(0, at - now))
  }

  /** Write the changes that are still waiting now. */
  async flush() {
    window.clearTimeout(this.timer)
    if (this.running) await this.running
    if (this.closed || !this.firstChange) return
    this.running = this.write().finally(() => { this.running = null })
    await this.running
  }

  private async write() {
    const started = Date.now()
    this.firstChange = 0
    try {
      const document = this.read()
      if (!document) return
      const base: RecoveryPart = document.baseIsFile && document.base.byteLength > COPY_LIMIT
        ? { name: BASE_PART, ref: 'source', required: true }
        : { name: BASE_PART, data: await document.base.read() }
      this.revision += 1
      this.stored = true
      const result = await this.io.recovery.write({
        docId: this.docId,
        module: 'pdf',
        title: document.title,
        kind: 'PDF',
        format: 'pdf',
        revision: this.revision,
        parts: [base, { name: EDITS_PART, data: JSON.stringify(document.edits) }],
      })
      if (result && !result.ok && !result.dropped) console.warn('No recovery copy was written.', result)
    } catch (error) {
      console.warn('No recovery copy was written.', error)
    } finally {
      this.restUntil = Date.now() + Math.min((Date.now() - started) * REST_FACTOR, LONGEST_REST_MS)
    }
  }

  /** Everything was saved, or the changes are not wanted: remove the copy. Later changes start a new one. */
  async clear() {
    window.clearTimeout(this.timer)
    this.firstChange = 0
    if (!this.stored) return
    this.stored = false
    // A write still on its way has a revision up to this one and is dropped.
    await this.io.recovery.discard(this.docId, this.revision).catch(() => {})
  }

  /** The document is gone from this window. */
  async close() {
    await this.clear()
    this.closed = true
  }
}

/** Copies left by an earlier run, newest first. */
export async function recoverableEntries(io: SimpleIO): Promise<RecoveryEntry[]> {
  const entries = await io.recovery.list()
  return entries
    .filter((entry) => entry.orphaned !== false && (!entry.module || entry.module === 'pdf'))
    .sort((a, b) => new Date(b.updatedAt || 0).getTime() - new Date(a.updatedAt || 0).getTime())
}

/** The base PDF and the edits of a copy. `readFile` is used when the base is the unchanged file itself. */
export async function readRecovered(payload: RecoveryPayload, readFile: (path: string) => Promise<Uint8Array | null>): Promise<{ base: Uint8Array; edits: RecoverableEdits }> {
  if (payload.ok === false) throw new Error(payload.message || 'The recovery copy could not be read.')
  const reference = recoveredParts(payload).find((part) => part.name === BASE_PART)?.ref
  if (reference && reference.matches === false) throw new Error('The PDF was changed by another program, so these changes no longer fit it.')
  const base = reference ? await readFile(reference.path) : recoveredPart(payload, BASE_PART, 'bytes')
  const text = recoveredPart(payload, EDITS_PART)
  if (!base?.byteLength || !text) throw new Error('The recovery copy is not complete.')
  const edits = JSON.parse(text) as Partial<RecoverableEdits>
  return {
    base,
    edits: {
      overlays: Array.isArray(edits.overlays) ? edits.overlays : [],
      formValues: edits.formValues || {},
      bookmarks: Array.isArray(edits.bookmarks) ? edits.bookmarks : [],
      bookmarksDirty: edits.bookmarksDirty === true,
      pageRotations: edits.pageRotations || {},
      pageIndex: Number.isInteger(edits.pageIndex) ? edits.pageIndex! : 0,
    },
  }
}
